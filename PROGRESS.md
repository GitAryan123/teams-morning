# Project Progress: teams-morning

## Current Status
- **Teams Channel Support Added**: The bot now supports sending morning messages to Microsoft Teams channels (in addition to 1-on-1 and group chats).
- **Channel Discovery Script Added**: `npm run get-channels` (`get-channels.js`) to list joined teams and their channel IDs.
- **Architectural Cleanup**: Constants extracted into `constants.js` to keep logic files clean and adhere to repository conventions.

---

## Architectural Details
- **Authentication**: MSAL device code & silent token acquisition (`@azure/msal-node`) cached in `token-cache.json`.
- **Target Routing**:
  - Teams Channel: `POST /v1.0/teams/{teamId}/channels/{channelId}/messages` (requires `ChannelMessage.Send`)
  - Chat: `POST /v1.0/chats/{chatId}/messages` (requires `ChatMessage.Send`)
- **Required Delegated Scopes**:
  - `User.Read`
  - `Chat.ReadBasic`
  - `ChatMessage.Send`
  - `ChannelMessage.Send`
  - `Team.ReadBasic.All` (for `get-channels`)
  - `Channel.ReadBasic.All` (for `get-channels`)
- **Guards**:
  - Weekend check (skips Saturday/Sunday).
  - Time gate (skips on or after 10:30 AM local time).
  - Once-per-day check (recorded in `last-sent.txt`).

---

## Files Added / Updated
- `constants.js` (NEW): Central location for all constants, URLs, scopes, and time cutoff configuration.
- `get-channels.js` (NEW): Interactive script to list joined teams and channels with IDs.
- `send-teams.js` (UPDATED): Unified routing supporting both `chatId` and `teamId` + `channelId`.
- `get-chats.js` (UPDATED): Cleaned up to use `constants.js`.
- `config.example.json` (UPDATED): Added sample config for both chat and channel configurations.
- `package.json` (UPDATED): Added `get-channels` script.
- `AGENTS.md` & `README.md` (UPDATED): Documented channel support, new commands, and required permissions.
