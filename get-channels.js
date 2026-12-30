const fs = require("fs");
const {
  PublicClientApplication,
  InteractionRequiredAuthError,
} = require("@azure/msal-node");
const {
  CACHE_FILE,
  CONFIG_FILE,
  LOGIN_BASE_URL,
  GRAPH_BASE_URL,
  CHANNEL_DISCOVERY_SCOPES,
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

async function getToken() {
  const accounts = await pca.getTokenCache().getAllAccounts();

  if (accounts.length > 0)
    try {
      console.log("Using existing Microsoft login...");
      return await pca.acquireTokenSilent({
        account: accounts[0],
        scopes: CHANNEL_DISCOVERY_SCOPES,
      });
    } catch (error) {
      if (!(error instanceof InteractionRequiredAuthError))
        throw error;

      console.log("Existing login requires authentication again.");
    }

  console.log("Starting Microsoft login for Teams/Channels...");

  return await pca.acquireTokenByDeviceCode({
    scopes: CHANNEL_DISCOVERY_SCOPES,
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

  const tokenResult = await getToken();
  console.log("Login successful! Signed in as:", tokenResult.account?.username);

  console.log("Fetching joined teams...");
  const teamsResponse = await fetch(`${GRAPH_BASE_URL}/me/joinedTeams`, {
    headers: {
      Authorization: `Bearer ${tokenResult.accessToken}`,
    },
  });

  const teamsData = await teamsResponse.json();

  if (!teamsResponse.ok) {
    console.error("Graph API error retrieving teams:");
    console.error(JSON.stringify(teamsData, null, 2));
    process.exit(1);
  }

  if (!teamsData.value || teamsData.value.length === 0) {
    console.log("No teams found for this account.");
    return;
  }

  console.log(`\nFound ${teamsData.value.length} team(s):`);

  for (const team of teamsData.value) {
    console.log("\n==================================================");
    console.log(`Team Name: ${team.displayName}`);
    console.log(`Team ID:   ${team.id}`);
    console.log("==================================================");

    const channelsResponse = await fetch(
      `${GRAPH_BASE_URL}/teams/${team.id}/channels`,
      {
        headers: {
          Authorization: `Bearer ${tokenResult.accessToken}`,
        },
      },
    );

    const channelsData = await channelsResponse.json();

    if (!channelsResponse.ok) {
      console.error(`  Could not fetch channels for team "${team.displayName}":`);
      console.error(`  ${channelsData.error?.message || "Unknown error"}`);
      continue;
    }

    if (!channelsData.value || channelsData.value.length === 0) {
      console.log("  No channels found in this team.");
      continue;
    }

    for (const channel of channelsData.value) {
      console.log(`  Channel Name: ${channel.displayName}`);
      console.log(`  Channel ID:   ${channel.id}`);
      console.log("  ------------------------------------------------");
    }
  }

  console.log("\nTo send morning messages to a channel, update config.json with:");
  console.log('"teamId": "<Team ID>",');
  console.log('"channelId": "<Channel ID>"');
}

main().catch((error) => {
  console.error("\n❌ Error:");
  console.error(error);
  process.exit(1);
});
