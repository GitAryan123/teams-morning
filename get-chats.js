const fs = require("fs");
const { PublicClientApplication } = require("@azure/msal-node");
const {
  CONFIG_FILE,
  LOGIN_BASE_URL,
  GRAPH_BASE_URL,
  CHAT_DISCOVERY_SCOPES,
} = require("./constants");

if (!fs.existsSync(CONFIG_FILE)) {
  console.error(`Missing ${CONFIG_FILE}. Please copy config.example.json to config.json first.`);
  process.exit(1);
}

const config = JSON.parse(fs.readFileSync(CONFIG_FILE, "utf8"));

const pca = new PublicClientApplication({
  auth: {
    clientId: config.clientId,
    authority: `${LOGIN_BASE_URL}/${config.tenantId}`,
  },
});

async function main() {
  console.log("Starting Microsoft login...");

  const result = await pca.acquireTokenByDeviceCode({
    scopes: CHAT_DISCOVERY_SCOPES,
    deviceCodeCallback: (response) => {
      console.log("\n========== RAW DEVICE RESPONSE ==========");
      console.log(JSON.stringify(response, null, 2));
      console.log("=========================================\n");
    },
  });

  console.log("Login successful!");
  console.log("Signed in as:", result.account?.username);

  const response = await fetch(`${GRAPH_BASE_URL}/me/chats`, {
    headers: {
      Authorization: `Bearer ${result.accessToken}`,
    },
  });

  const data = await response.json();

  if (!response.ok) {
    console.error("Graph API error:");
    console.error(JSON.stringify(data, null, 2));
    return;
  }

  for (const chat of data.value) {
    console.log("\n-----------------------------");
    console.log("Chat name:", chat.topic || "(no topic)");
    console.log("Chat type:", chat.chatType);
    console.log("Chat ID:", chat.id);
  }
}

main().catch((error) => {
  console.error("\nAUTH ERROR:");
  console.error(error);
});
