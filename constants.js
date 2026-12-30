const CACHE_FILE = "./token-cache.json";
const LAST_SENT_FILE = "./last-sent.txt";
const CONFIG_FILE = "./config.json";

const GRAPH_BASE_URL = "https://graph.microsoft.com/v1.0";
const LOGIN_BASE_URL = "https://login.microsoftonline.com";

const GRAPH_SCOPES = [
  "User.Read",
  "Chat.ReadBasic",
  "ChatMessage.Send",
  "ChannelMessage.Send",
];

const CHAT_DISCOVERY_SCOPES = ["Chat.ReadBasic"];

const CHANNEL_DISCOVERY_SCOPES = [
  "User.Read",
  "Team.ReadBasic.All",
  "Channel.ReadBasic.All",
];

const MORNING_CUTOFF_HOUR = 10;
const MORNING_CUTOFF_MINUTE = 30;

const DEFAULT_MORNING_MESSAGE = "🌅 Good morning! Have a productive day 🚀";

module.exports = {
  CACHE_FILE,
  LAST_SENT_FILE,
  CONFIG_FILE,
  GRAPH_BASE_URL,
  LOGIN_BASE_URL,
  GRAPH_SCOPES,
  CHAT_DISCOVERY_SCOPES,
  CHANNEL_DISCOVERY_SCOPES,
  MORNING_CUTOFF_HOUR,
  MORNING_CUTOFF_MINUTE,
  DEFAULT_MORNING_MESSAGE,
};
