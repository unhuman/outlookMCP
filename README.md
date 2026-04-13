# OutlookMCP

A TypeScript MCP (Model Context Protocol) server that exposes Microsoft Outlook Calendar data to Claude and other MCP-compatible clients. Designed to run headlessly via stdio — no GUI required.

## Features

- Connects to the Microsoft Graph API to retrieve calendar events
- OAuth2 authentication via MSAL Device Code Flow — no browser window required
- Automatic silent token refresh (access + refresh tokens); no daily re-authentication
- SSL certificate validation bypass for corporate proxy environments
- Configurable meeting filters for next-workday prep (all-day events, declined meetings, keywords)
- MCP tools for reading config, fetching events, and filtering next-workday meetings
- Powers the `/meetingPrepNextDay` Claude Code skill for automated meeting research

---

## Requirements

- Node.js 18 or later
- npm 9 or later
- A Microsoft 365 work or school account

---

## Installation

```zsh
cd /Users/HUman/github.git/unhuman/OutlookMCP
npm install
npm run build
```

### Register with Claude Code

```zsh
claude mcp add --scope user outlook-calendar node /Users/HUman/github.git/unhuman/OutlookMCP/build/index.js
```

This adds the server to `~/.claude.json` so it is available in all Claude Code sessions.

---

## First-Time Authentication

The server uses **MSAL Device Code Flow**. On first run (no token cache), it prints a URL and a short code. You open the URL in any browser, enter the code, and sign in with your Microsoft account. Tokens are then cached silently for up to 90 days.

> **Note:** The MCP server only authenticates when a tool is actually called — starting it directly won't trigger the Device Code prompt. Use the dedicated auth script instead.

**Run the auth script in a terminal:**

```zsh
cd /Users/HUman/github.git/unhuman/OutlookMCP
npm run auth
```

You will see output like:

```
[OutlookMCP] Starting Device Code authentication (app: 14d82eec...)

To sign in, use a web browser to open https://microsoft.com/devicelogin
and enter the code: ABC-DEFGH

Waiting for authentication...
[OutlookMCP] Authentication successful!
  Signed in as: Your Name
  Email:        your.name@company.com
  Token cache:  /Users/HUman/.outlookMCP/msal_token_cache.json

[OutlookMCP] You can now use the MCP server tools from Claude Code.
```

The token cache is saved to `~/.outlookMCP/msal_token_cache.json` and all subsequent tool calls from Claude Code use it silently without prompting.

### Re-authentication

If the token cache expires (typically after 90 days of inactivity, or if your admin revokes the session):

```zsh
npm run auth
```

---

## Configuration

Configuration is stored in `~/.outlookMCP/config.properties`. The file is created automatically with defaults on first run. All keys are in alphabetical order.

```properties
clientId=14d82eec-204b-4c2f-b7e8-296a70dab67e
clientSecret=
defaultIgnoreCertValidation=false
excludeMeetingKeywords=demo,grooming,office hours,planning,refinement,retro,retrospective,standup,status,tech lounge
ignoreAllDayEvents=true
ignoreCertValidation=false
loginHint=
meetingPrepFolder=! Meeting Preparations
obsidianVaultPath=
preferredTimezone=
redirectUri=http://localhost:8888
tenantId=common
tokenEndpoint=
userEmail=
```

### Key Settings

| Key | Default | Description |
|-----|---------|-------------|
| `clientId` | Graph PowerShell SDK ID | Pre-set to a well-known Microsoft first-party app ID. No Azure registration needed. Falls back to Graph Explorer and Azure CLI IDs if your tenant blocks this one. |
| `defaultIgnoreCertValidation` / `ignoreCertValidation` | `false` | Set either to `true` to skip SSL certificate validation. Use in corporate proxy environments that perform SSL inspection. |
| `excludeMeetingKeywords` | see above | Comma-separated, case-insensitive keywords. Meetings whose subject contains any of these are excluded from `get_next_workday_meetings`. |
| `ignoreAllDayEvents` | `true` | Exclude all-day events (holidays, OOO markers) from next-workday filtering. |
| `loginHint` | *(blank)* | Your work email. Speeds up Device Code authentication by pre-filling the sign-in form. |
| `meetingPrepFolder` | `! One on Ones (Other)` | Vault subfolder where `/meetingPrepNextDay` saves prep notes. Created automatically if missing. |
| `obsidianVaultPath` | *(blank)* | **Required for `/meetingPrepNextDay`.** Absolute path to your Obsidian vault root. |
| `preferredTimezone` | *(blank)* | IANA timezone for displaying event times (e.g. `America/New_York`). Blank uses each event's own timezone from Graph API. |
| `tenantId` | `common` | Your Azure AD tenant ID, or `common` for multi-tenant / personal accounts. |
| `userEmail` | *(blank)* | **Required for solo-meeting detection.** Your full work email. Meetings where you are the only attendee are excluded from next-workday results. |

### Minimum Required Configuration

Before using `get_next_workday_meetings` or `/meetingPrepNextDay`, set these two values:

```properties
userEmail=your.name@company.com
obsidianVaultPath=/path/to/your/obsidian/vault
```

---

## MCP Tools

| Tool | Description |
|------|-------------|
| `get_upcoming_events` | Get calendar events for today or the next N days (default: today). |
| `get_calendar_events` | Get calendar events for an explicit date range (YYYY-MM-DD). |
| `get_next_workday_meetings` | Get filtered events for the next workday. Skips all-day events, declined meetings, solo holds, and keyword-matched meetings. Used by `/meetingPrepNextDay`. |
| `get_config` | Read current config values (sensitive keys like `clientSecret` are omitted). |
| `set_config` | Update a single config value and persist to disk. Read-only keys (`clientId`, `clientSecret`, `redirectUri`, `tokenEndpoint`) must be edited in the file directly. |

---

## Architecture

```
OutlookMCP/
├── src/
│   ├── index.ts           # MCP server entry point; tool registration
│   ├── config-manager.ts  # Reads/writes ~/.outlookMCP/config.properties
│   ├── auth-manager.ts    # MSAL OAuth: Device Code Flow, silent refresh, token cache
│   └── outlook-client.ts  # Microsoft Graph API calendarView requests
├── scripts/
│   └── meetingPrepNextDay.sh  # Cron wrapper for /meetingPrepNextDay
├── build/                 # Compiled JavaScript (generated by tsc)
├── package.json
└── tsconfig.json
```

### Auth Flow

```
Tool call received
  └─ getAccessToken()
       ├─ Try acquireTokenSilent() from ~/.outlookMCP/msal_token_cache.json
       │    ├─ Access token valid → return immediately (no network)
       │    ├─ Access token expired, refresh token valid
       │    │    └─ MSAL silently exchanges refresh token → new tokens cached → return
       │    └─ Both expired → fall through to Device Code Flow
       └─ acquireTokenByDeviceCode()
            ├─ Try clientId from config first
            ├─ If tenant rejects (AADSTS65002): try Graph Explorer ID
            ├─ If still rejected: try Azure CLI ID
            └─ Print URL + code to stderr → poll until user authenticates → cache tokens
```

### Token Lifetime

- Access tokens expire after ~1 hour; MSAL refreshes them silently
- Refresh tokens last up to 90 days of inactivity, resetting on each use
- Device Code Flow is a one-time setup; daily/hourly use requires no user interaction

### Token Cache

- Stored at `~/.outlookMCP/msal_token_cache.json`
- File permissions: `0600` (owner read/write only)
- Directory permissions: `0700`

### SSL Bypass

When `ignoreCertValidation=true`:
- A custom `https.Agent({ rejectUnauthorized: false })` is injected into all Graph API calls
- A custom MSAL network module using the same agent handles all MSAL token endpoint calls

---

## The `/meetingPrepNextDay` Skill

A Claude Code skill at `~/.claude/commands/meetingPrepNextDay.md`.

**What it does:**
1. Reads `obsidianVaultPath` and `meetingPrepFolder` from config
2. Calls `get_next_workday_meetings` to get filtered meetings
3. For each meeting: researches the person or topic in the Obsidian vault, Slack, and Glean
4. Saves a structured prep note to `{obsidianVaultPath}/{meetingPrepFolder}/`
5. Skips meetings that already have a prep note for that date

**Meeting topic logic:**
- 2 attendees (you + one other) → 1:1 prep, named after the other person
- 3+ attendees → topic prep, named after the meeting subject

**Output format:** Markdown with YAML frontmatter, saved as `YYYY-MM-DD {topic} Prep.md`

**Invoke:**
```
/meetingPrepNextDay
```

### Automated Cron Setup

Once you have verified the skill works interactively, automate it with cron:

```zsh
crontab -e
```

Add (runs weekdays at 1pm):
```
0 13 * * 1-5 /Users/HUman/github.git/unhuman/OutlookMCP/scripts/meetingPrepNextDay.sh
```

The script:
- Auth failures produce a clear logged error rather than hanging (the server never attempts interactive Device Code Flow unless run via `npm run auth`)
- Logs output to `~/.outlookMCP/logs/meetingPrepNextDay-YYYY-MM-DD.log`
- Fails clearly if the token cache is expired (re-authenticate interactively to fix)

---

## Building

```zsh
npm run build    # compile TypeScript → build/
npm run dev      # watch mode (recompiles on save)
npm start        # run compiled server directly
```

---

## Maintenance

### After Code Changes

1. `npm run build`
2. Claude Code picks up the new `build/index.js` automatically on the next tool call (server is spawned per-session)

### Token Expired / Re-authenticate

```zsh
cd /Users/HUman/github.git/unhuman/OutlookMCP
npm run auth
```

### Clear Token Cache

```zsh
rm ~/.outlookMCP/msal_token_cache.json
```

### View Cron Logs

```zsh
ls ~/.outlookMCP/logs/
tail -f ~/.outlookMCP/logs/meetingPrepNextDay-$(date +%Y-%m-%d).log
```

### Config File Location

```
~/.outlookMCP/config.properties
```

Edit directly for any setting. Changes take effect the next time the MCP server starts (i.e., the next Claude Code session or tool call).
