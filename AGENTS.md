# Developer & Agent Guide: teams-morning

This document outlines project conventions, operational workflows, and security guardrails for working on the `teams-morning` codebase.

---

## Project Overview

A lightweight Node.js automation utility using `@azure/msal-node` and Microsoft Graph API to send daily morning notifications to a Microsoft Teams chat or a Teams channel.

### Core Architectural Concepts
- **Authentication**: Uses MSAL PublicClientApplication device-code flow (`pca.acquireTokenByDeviceCode`) and silent acquisition (`pca.acquireTokenSilent`).
- **Token Cache Persistence**: Tokens are serialized/deserialized to `token-cache.json` using MSAL's `cachePlugin`.
- **Destination Routing**: Supports either personal/group chat messages (`/v1.0/chats/{chatId}/messages`) or Team channel messages (`/v1.0/teams/{teamId}/channels/{channelId}/messages`).
- **Deduplication / State**: `last-sent.txt` stores the date formatted as `YYYY-MM-DD` of the last successful transmission.
- **Weekend Gate**: `isWeekend()` enforces that execution terminates gracefully without sending on Saturdays and Sundays.
- **Time Gate**: `isBefore1030()` enforces that execution terminates gracefully without sending if initiated at or after 10:30 AM local time.
- **Constants Separation**: All file paths, Graph scopes, endpoints, and cutoff limits reside strictly in `constants.js`.

---

## Commands & Scripts

All commands should be executed from the project root (`c:\teams-morning`):

- **Start / Send Morning Message**:
  ```bash
  npm start
  # or
  npm run send
  ```
- **List Teams Chats & Retrieve Chat IDs**:
  ```bash
  npm run get-chats
  ```
- **List Joined Teams & Retrieve Channel IDs**:
  ```bash
  npm run get-channels
  ```
- **Test Device Code Flow Directly**:
  ```bash
  npm run test-device-code
  ```

---

## Configuration & Secrets Handling

- **Required Config**: `config.json` must be present at runtime with:
  - `clientId`: Azure Active Directory App ID
  - `tenantId`: Azure Active Directory Tenant ID
  - And either:
    - `chatId`: Target Microsoft Teams chat thread ID (for chats)
    - `teamId` and `channelId`: Target Microsoft Team & Channel IDs (for channels)
- **Safety Policy**:
  - NEVER commit or hardcode actual values of `clientId`, `tenantId`, `chatId`, `teamId`, `channelId`, or the contents of `token-cache.json` into git or documentation.
  - Maintain `config.example.json` with dummy values for reference.
  - The `.gitignore` must ignore `config.json`, `token-cache.json`, `last-sent.txt`, `node_modules/`, and logs.

---

## Required Microsoft Graph Scopes

Delegated permissions in the Azure AD application registration:
- **Core Messaging**:
  - `User.Read`
  - `Chat.ReadBasic`
  - `ChatMessage.Send`
  - `ChannelMessage.Send`
- **Channel Discovery (`get-channels.js`)**:
  - `Team.ReadBasic.All`
  - `Channel.ReadBasic.All`
