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
- [Claude Code](https://claude.ai/code) installed and authenticated

---

## Quick Start

Complete these steps in order:

1. [Install and build](#installation)
2. [Authenticate with Microsoft](#first-time-authentication)
3. [Set required config values](#minimum-required-configuration) (`userEmail`, `obsidianVaultPath`, `serverPath`, `preferredTimezone`)
4. [Register the MCP server with Claude Code](#register-with-claude-code)
5. [Install the Claude Code skills](#installing-the-skills)
6. [Add permissions to `~/.claude/settings.json`](#required-claude-code-permissions-claudesettingsjson)
7. [Verify interactively](#the-meetingprepnextday-skill): run `/meetingPrepNextDay` in a Claude Code session
8. [Set up cron](#automated-cron-setup) for daily automation

---

## Installation

```zsh
git clone https://github.com/unhuman/OutlookMCP.git
cd OutlookMCP
npm install
npm run build
```

### Register with Claude Code

```zsh
claude mcp add --scope user outlook-calendar node /path/to/OutlookMCP/build/index.js
```

Replace `/path/to/OutlookMCP` with the actual path where you cloned the repo. This adds the server to `~/.claude.json` so it is available in all Claude Code sessions.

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
serverPath=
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
| `meetingPrepFolder` | `! Meeting Preparations` | Vault subfolder where `/meetingPrepNextDay` saves prep notes. Created automatically if missing. |
| `obsidianVaultPath` | *(blank)* | **Required.** Absolute path to your Obsidian vault root (e.g. `/Users/you/Documents/MyVault`). |
| `preferredTimezone` | *(blank)* | **Required for correct filenames.** IANA timezone string (e.g. `America/New_York`). Used to convert UTC event times to local time when naming prep note files. |
| `serverPath` | *(blank)* | **Required for cron.** Absolute path to the OutlookMCP repo root (e.g. `/Users/you/OutlookMCP`). Used by the cron wrapper script and displayed in auth error messages. |
| `tenantId` | `common` | Your Azure AD tenant ID, or `common` for multi-tenant / personal accounts. |
| `userEmail` | *(blank)* | **Required for solo-meeting detection.** Your full work email. Meetings where you are the only attendee are excluded from next-workday results. |

### Minimum Required Configuration

Before using `get_next_workday_meetings` or `/meetingPrepNextDay`, set these values in `~/.outlookMCP/config.properties`:

```properties
userEmail=your.name@company.com
obsidianVaultPath=/Users/you/Documents/MyVault
preferredTimezone=America/New_York
serverPath=/Users/you/OutlookMCP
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

## Claude Code Skills

This repo ships two Claude Code skills in the `claudeCommands/` directory. They must be installed into your user-scoped Claude Code commands folder before they can be invoked as slash commands.

### Installing the Skills

```zsh
cp claudeCommands/meetingPrepNextDay.md ~/.claude/commands/meetingPrepNextDay.md
cp claudeCommands/meetingPrep.md        ~/.claude/commands/meetingPrep.md
```

Verify they are loaded:

```zsh
ls ~/.claude/commands/
```

Both files should appear. Claude Code picks them up automatically — no restart required.

### Required: Claude Code Permissions (`~/.claude/settings.json`)

Both skills run in Claude Code sessions whose default permission mode is `plan`, meaning every file write, edit, and shell command requires interactive approval unless explicitly pre-allowed. This breaks headless/cron runs entirely, and makes interactive runs tedious.

If `~/.claude/settings.json` does not exist, create it from scratch. If it already exists, merge the `permissions` block into the existing JSON (keep any other keys you already have, such as `env`).

Add these entries to the `permissions.allow` array in `~/.claude/settings.json`:

```json
{
  "permissions": {
    "defaultMode": "plan",
    "allow": [
      "mcp__outlook-calendar__get_config",
      "mcp__outlook-calendar__get_next_workday_meetings",
      "mcp__outlook-calendar__get_upcoming_events",
      "mcp__outlook-calendar__get_calendar_events",
      "mcp__claude_ai_Slack__slack_search_public_and_private",
      "mcp__claude_ai_Slack__slack_read_thread",
      "mcp__claude_ai_Slack__slack_read_channel",
      "mcp__claude_ai_Glean__search",
      "mcp__claude_ai_Glean__read_document",
      "mcp__claude_ai_Glean__employee_search",
      "Write",
      "Edit",
      "Bash"
    ]
  }
}
```

**What each entry allows (without prompting):**

| Entry | Purpose |
|-------|---------|
| `mcp__outlook-calendar__*` | Read calendar and config from OutlookMCP |
| `mcp__claude_ai_Slack__*` | Search Slack for recent activity on meeting topics |
| `mcp__claude_ai_Glean__*` | Search Glean for recent docs, tickets, and emails |
| `Write` | Create new prep note files in the vault |
| `Edit` | Update existing vault files |
| `Bash` | Create output directory (`mkdir`) and delete completed prep notes (`rm`) |

> **Note:** MCP tool names support path/argument patterns (e.g. `mcp__server__tool`), but built-in tool names (`Write`, `Edit`, `Bash`) must be listed as bare names — path-scoped patterns like `Write(/path/**)` are silently ignored by Claude Code and the tool will still prompt.

Without these entries, the skills pause mid-run waiting for approval — in a cron run, nobody approves it and the note is never written.

### Required: Additional MCP Servers (Slack and Glean)

The skills search Slack and Glean for recent activity during research. These are separate MCP servers that must be connected to your Claude Code session.

- **Slack** — the `mcp__claude_ai_Slack__*` tools come from the `claude.ai Slack` MCP integration. Enable it in Claude Code settings or your MCP config.
- **Glean** — the `mcp__claude_ai_Glean__*` tools come from the `claude.ai Glean` MCP integration. Enable it similarly.

If either is unavailable, the skill logs "No relevant activity found" for that source and continues — it does not fail.

### Expected Obsidian Vault Structure

The skills search for meeting notes in specific subfolders of your vault. The folder names below are the defaults the skills look in — if your vault uses different names, update the skill files after installing them.

| Folder | What the skill looks for |
|--------|--------------------------|
| `! One on Ones/` | Recurring 1:1 notes (direct reports, regular peers) |
| `! One on Ones (Other)/` | Intermittent or one-off 1:1 notes |
| `! Shared Services/` | Cross-cutting team topics |
| `! Zoom Shared Meetings/` | Zoom-captured meeting notes and transcripts |
| `! Meeting Preparations/` | **Output folder** — where prep notes are saved (controlled by `meetingPrepFolder` config key) |
| `DotNET/` | .NET platform and engineering topics |
| `Ecommerce/` | Ecommerce domain concerns |
| `Retrospectives/` | Team retrospective notes |

The output folder (`! Meeting Preparations/` by default) is created automatically if it does not exist. The other folders are only searched — they are never created. If a folder does not exist in your vault, the skill simply finds no results from it and continues.

---

## The `/meetingPrepNextDay` Skill

Fetches next-workday meetings from Outlook and writes a research-backed prep note for each one. Designed to run both interactively and fully headlessly via cron.

**What it does:**
1. Reads `obsidianVaultPath`, `meetingPrepFolder`, and `preferredTimezone` from config
2. Calls `get_next_workday_meetings` to get filtered meetings (already excludes all-day events, declined meetings, solo holds, and keyword-matched subjects)
3. Deletes prep notes for any meetings that have already ended (uses actual end time or start + 1 hour)
4. For each remaining meeting: searches the Obsidian vault (past 60 days), Slack (past 7 days), and Glean (past 7 days) for relevant context
5. Writes a structured prep note and skips any meeting that already has one

**Meeting topic logic:**
- 2 attendees (you + one other) → 1:1 prep, named after the other person
- 3+ attendees → topic prep, named after the meeting subject

**Output filename format:**
```
{YYYYMMDD} {H:MMa/p} {topic} Prep.md
```
Examples: `20260414 8:00a Manu Mittal Prep.md`, `20260414 1:30p Gaetan Savoie Prep.md`, `20260414 12:00p SRED credits 2025-2030 Prep.md`

**Invoke interactively:**
```
/meetingPrepNextDay
```

### Automated Cron Setup

Once you have verified the skill works interactively, automate it with cron.

#### 1. Customize the wrapper script

Before setting up cron, edit two values in `scripts/meetingPrepNextDay.sh` to match your system:

**Find your `claude` binary path:**
```zsh
which claude
```

**Find your Node.js binary path** (needed because cron runs with a stripped PATH):
```zsh
which node | xargs dirname   # e.g. /Users/you/.local/share/mise/installs/node/20.12.2/bin
```

**Edit `scripts/meetingPrepNextDay.sh`:**
```bash
# Update these two lines near the top of the script:
export PATH="/your/claude/dir:/your/node/dir:/usr/local/bin:/usr/bin:/bin"
CLAUDE_BIN="/path/to/claude"   # e.g. /Users/you/.local/bin/claude
```

Example for a mise-managed Node.js installation:
```bash
export PATH="/Users/you/.local/bin:/Users/you/.local/share/mise/installs/node/20.12.2/bin:/usr/local/bin:/usr/bin:/bin"
CLAUDE_BIN="/Users/you/.local/bin/claude"
```

#### 2. Add the cron entry

```zsh
crontab -e
```

Add (runs weekdays at 1 PM):
```
0 13 * * 1-5 /path/to/OutlookMCP/scripts/meetingPrepNextDay.sh
```

Replace `/path/to/OutlookMCP` with the actual path where you cloned the repo.

The wrapper script (`scripts/meetingPrepNextDay.sh`):
- Passes `--permission-mode bypassPermissions` so no approval prompts appear
- Uses `env -u` to strip `CLAUDECODE`, `CLAUDE_CODE_SUBPROCESS_ENV_SCRUB`, and `CLAUDE_CODE_ENTRYPOINT` at the process-spawn boundary — shell `unset` and setting the vars to `0` both leave them present in the environment, which is enough to trigger Claude Code's subprocess hardening and override `bypassPermissions`. `env -u` removes them from the child process entirely so claude cannot see them
- Passes `--add-dir` so Claude Code can access the vault
- Injects the OutlookMCP server via `--mcp-config` so no persistent registration is needed for cron
- Logs everything to `~/.outlookMCP/logs/meetingPrepNextDay-YYYY-MM-DD.log`
- Auth failures produce a clear logged error rather than hanging; re-authenticate with `npm run auth`

**View cron logs:**
```zsh
tail -f ~/.outlookMCP/logs/meetingPrepNextDay-$(date +%Y-%m-%d).log
```

---

## The `/meetingPrep` Skill

Deep-researches a single person or topic for an upcoming meeting. Use this for one-off research outside the automated daily prep.

**What it does:**
1. Determines whether the input is a person (1:1 prep) or a topic (general research)
2. Searches the Obsidian vault (past 60 days), Slack (past 7 days), and Glean (past 7 days)
3. Synthesizes findings into a concise prep note with talking points and open items
4. Saves the note into the vault

**Invoke:**
```
/meetingPrep Vishal Gera
/meetingPrep quarterly planning discussion
/meetingPrep DotNET platform review
```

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
cd /path/to/OutlookMCP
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
