const fs = require("fs");
const {
  PublicClientApplication,
  InteractionRequiredAuthError,
} = require("@azure/msal-node");
const {
  CACHE_FILE,
  LAST_SENT_FILE,
  CONFIG_FILE,
  GRAPH_BASE_URL,
  LOGIN_BASE_URL,
  GRAPH_SCOPES,
  MORNING_CUTOFF_HOUR,
  MORNING_CUTOFF_MINUTE,
  DEFAULT_MORNING_MESSAGE,
} = require("./constants");

if (!fs.existsSync(CONFIG_FILE)) {
  console.error(`Missing ${CONFIG_FILE}. Please copy config.example.json to config.json first.`);
  process.exit(1);
}

const config = JSON.parse(fs.readFileSync(CONFIG_FILE, "utf8"));

const cachePlugin = {
  beforeCacheAccess: async (cacheContext) => {
    if (fs.existsSync(CACHE_FILE))
      cacheContext.tokenCache.deserialize(fs.readFileSync(CACHE_FILE, "utf8"));
  },

  afterCacheAccess: async (cacheContext) => {
    if (cacheContext.cacheHasChanged)
      fs.writeFileSync(CACHE_FILE, cacheContext.tokenCache.serialize());
  },
};

const pca = new PublicClientApplication({
  auth: {
    clientId: config.clientId,
    authority: `${LOGIN_BASE_URL}/${config.tenantId}`,
  },
  cache: {
    cachePlugin,
  },
});

function getToday() {
  const now = new Date();

  return `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(
    2,
    "0",
  )}-${String(now.getDate()).padStart(2, "0")}`;
}

function isBefore1030() {
  const now = new Date();
  const minutes = now.getHours() * 60 + now.getMinutes();

  return minutes < MORNING_CUTOFF_HOUR * 60 + MORNING_CUTOFF_MINUTE;
}

function isWeekend(now = new Date()) {
  const day = now.getDay();
  return day === 0 || day === 6;
}

async function getToken() {
  const accounts = await pca.getTokenCache().getAllAccounts();

  if (accounts.length > 0)
    try {
      console.log("Using existing Microsoft login...");

      return await pca.acquireTokenSilent({
        account: accounts[0],
        scopes: GRAPH_SCOPES,
      });
    } catch (error) {
      if (!(error instanceof InteractionRequiredAuthError))
        throw error;

      console.log("Existing login requires authentication again.");
    }

  console.log("Starting Microsoft login...");

  return await pca.acquireTokenByDeviceCode({
    scopes: GRAPH_SCOPES,
    deviceCodeCallback: (response) => {
      console.log("\n=================================");
      console.log(response.message);
      console.log("=================================\n");
    },
  });
}

async function main() {
  if (!config.clientId)
    throw new Error("clientId is missing in config.json");

  if (!config.tenantId)
    throw new Error("tenantId is missing in config.json");

  const isChannelTarget = Boolean(config.teamId && config.channelId);
  const isChatTarget = Boolean(config.chatId);

  if (!isChannelTarget && !isChatTarget)
    throw new Error(
      "Target destination missing in config.json. Provide either chatId OR (teamId and channelId).",
    );

  if (isWeekend()) {
    console.log("Today is a weekend (Saturday or Sunday). Skipping message.");
    return;
  }

  if (!isBefore1030()) {
    console.log("It is already 10:30 AM or later. Skipping message.");
    return;
  }

  const today = getToday();

  if (fs.existsSync(LAST_SENT_FILE)) {
    const lastSent = fs.readFileSync(LAST_SENT_FILE, "utf8").trim();

    if (lastSent === today) {
      console.log("Today's message was already sent. Skipping.");
      return;
    }
  }

  const token = await getToken();

  const targetUrl = isChannelTarget
    ? `${GRAPH_BASE_URL}/teams/${encodeURIComponent(
        config.teamId,
      )}/channels/${encodeURIComponent(config.channelId)}/messages`
    : `${GRAPH_BASE_URL}/chats/${encodeURIComponent(config.chatId)}/messages`;

  const targetTypeDescription = isChannelTarget
    ? `channel (${config.channelId}) in team (${config.teamId})`
    : `chat (${config.chatId})`;

  console.log(`Sending Teams message to ${targetTypeDescription}...`);

  const response = await fetch(targetUrl, {
    method: "POST",
    headers: {
      Authorization: `Bearer ${token.accessToken}`,
      "Content-Type": "application/json",
    },
    body: JSON.stringify({
      body: {
        content: DEFAULT_MORNING_MESSAGE,
      },
    }),
  });

  const data = await response.json();

  if (!response.ok) {
    console.error("\nTeams API error:");
    console.error(JSON.stringify(data, null, 2));
    process.exit(1);
  }

  fs.writeFileSync(LAST_SENT_FILE, today);

  console.log("✅ Teams message sent successfully.");
  console.log(`✅ Recorded ${today} in last-sent.txt`);
}

main().catch((error) => {
  console.error("\n❌ Error:");
  console.error(error);
  process.exit(1);
});
