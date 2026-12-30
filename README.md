# Teams Morning Message Bot 🌅

An automated script that sends a daily morning greeting to a specified Microsoft Teams chat or Teams channel using Microsoft Graph API and MSAL Node (`@azure/msal-node`).

---

## Features

- **OAuth 2.0 Device Code Flow**: Authenticates directly with your Microsoft 365 work/school account without exposing personal passwords.
- **Support for Both Chats and Channels**: Seamlessly send greetings to a 1-on-1 / group chat or to a specific channel inside a Team.
- **Persistent Token Cache**: Caches tokens locally in `token-cache.json` using MSAL's cache plugin so you only need to complete the interactive device code login once. Silent token refreshes occur automatically thereafter.
- **Time Window Restriction**: Ensures messages are only sent before **10:30 AM** (configured in [constants.js](file:///c:/teams-morning/constants.js)).
- **Once-Per-Day Guard**: Stores the last sent date in [last-sent.txt](file:///c:/teams-morning/last-sent.txt) to prevent duplicate messages if triggered multiple times.
- **Discovery Tools**: Includes helper scripts to discover both Teams chat IDs ([get-chats.js](file:///c:/teams-morning/get-chats.js)) and Team/channel IDs ([get-channels.js](file:///c:/teams-morning/get-channels.js)).

---

## Prerequisites

1. **Node.js**: v18.0.0 or higher recommended.
2. **Microsoft 365 Account**: An account with access to Microsoft Teams.
3. **Azure AD App Registration**:
   - Register an application in the [Azure Portal (Entra ID)](https://portal.azure.com/).
   - Under **Authentication**:
     - Platform configurations: Add a platform -> **Mobile and desktop applications** (e.g., redirect URI `https://login.microsoftonline.com/common/oauth2/nativeclient`).
     - Advanced settings -> **Allow public client flows**: Set **Enable the following mobile and desktop flows** to **Yes**.
   - Under **API Permissions**, add the following **Delegated** Microsoft Graph permissions:
     - `User.Read`
     - `Chat.ReadBasic`
     - `ChatMessage.Send`
     - `ChannelMessage.Send` *(required for posting to channels)*
     - `Team.ReadBasic.All` *(optional, for running `get-channels`)*
     - `Channel.ReadBasic.All` *(optional, for running `get-channels`)*
   - Grant admin consent if required by your organization.

---

## Installation & Setup

1. **Install Dependencies**:
   ```bash
   npm install
   ```

2. **Configure Credentials**:
   Copy [config.example.json](file:///c:/teams-morning/config.example.json) to `config.json`:
   ```bash
   cp config.example.json config.json
   ```

3. **Fill in [config.json](file:///c:/teams-morning/config.json)**:
   
   **Option A: For a Teams Channel (Recommended)**:
   ```json
   {
     "clientId": "your-azure-app-client-id",
     "tenantId": "your-azure-ad-tenant-id",
     "teamId": "xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx",
     "channelId": "19:xxxxxxxxxxxxxxxxxxxxxxxx@thread.tacv2"
   }
   ```

   **Option B: For a 1-on-1 or Group Chat**:
   ```json
   {
     "clientId": "your-azure-app-client-id",
     "tenantId": "your-azure-ad-tenant-id",
     "chatId": "19:your-chat-thread-id@thread.v2"
   }
   ```

---

## Discovering Your IDs

### Finding Team & Channel IDs
You have two easy options:

- **Method 1 (CLI)**:
  ```bash
  npm run get-channels
  ```
  Follow the device code login prompt to view all joined teams and their channel IDs.

- **Method 2 (Teams Desktop / Web)**:
  In Microsoft Teams, click the `...` menu next to your channel -> **Get link to channel** -> Copy link. The link contains:
  - `groupId=...` (this is your `teamId`)
  - `/channel/<channelId>/...` (the URL-decoded channel ID starting with `19:`)

### Finding Chat IDs (for 1-on-1 or group chats)
```bash
npm run get-chats
```

---

## Running the Bot

### Send Morning Message
```bash
npm start
# or
npm run send
```

**Execution Flow**:
1. Checks that `clientId`, `tenantId`, and a valid destination (`chatId` OR `teamId` + `channelId`) exist in `config.json`.
2. Checks that current time is before **10:30 AM**.
3. Checks [last-sent.txt](file:///c:/teams-morning/last-sent.txt) to confirm no message was already sent today (`YYYY-MM-DD`).
4. Attempts silent token acquisition from [token-cache.json](file:///c:/teams-morning/token-cache.json). If no valid session exists, initiates device code login in the terminal.
5. Sends greeting to the configured destination:
   - Channels: `POST /v1.0/teams/{teamId}/channels/{channelId}/messages`
   - Chats: `POST /v1.0/chats/{chatId}/messages`
6. Updates `last-sent.txt` with today's date upon successful delivery.

---

## Project Structure

```
teams-morning/
├── config.json             # Local credentials (gitignored)
├── config.example.json     # Configuration template
├── constants.js            # Shared constants (scopes, URLs, cutoff times)
├── get-channels.js         # Discovery script for Teams and channels
├── get-chats.js            # Discovery script for 1-on-1 and group chats
├── last-sent.txt           # Tracks last successful send date (gitignored)
├── package.json            # Node.js dependencies & scripts
├── send-teams.js           # Core execution script
├── test-device-code.js     # Low-level OAuth endpoint test script
├── token-cache.json        # Serialized MSAL token cache (gitignored)
├── AGENTS.md               # Developer conventions & guidelines
├── PROGRESS.md             # Project progress tracker
└── README.md               # Project documentation
```

---

## Security Notes

- **Never commit credentials**: `config.json` and `token-cache.json` contain sensitive tenant IDs, client IDs, and active session tokens. Keep them protected in [.gitignore](file:///c:/teams-morning/.gitignore).
- **Public Client Permissions**: The Azure AD app registration uses public client device code authentication; never embed client secrets in client-side or distributed scripts.
