---
description: Fetch next workday's meetings from Outlook and run meeting prep research for each, saving notes to the Obsidian vault
model: claude-sonnet-4-6
---

You are preparing meeting briefs for every significant meeting on the next workday. Work through all meetings systematically and save a prep note for each one.

## Step 1: Read Configuration

Use the `get_config` tool from the **outlook-calendar** MCP server to read:
- `obsidianVaultPath` — base path to the Obsidian vault
- `meetingPrepFolder` — subfolder where prep notes are saved
- `serverPath` — path to the OutlookMCP repository root (used in auth error messages)

If `obsidianVaultPath` is empty or not set, stop and tell the user:
> obsidianVaultPath is not configured. Run: set_config obsidianVaultPath /path/to/your/vault

## Step 2: Get Next Workday's Meetings

Use the `get_next_workday_meetings` tool from the **outlook-calendar** MCP server.

This tool already applies all filters (all-day events, declined meetings, solo holds, and keyword exclusions). Trust its output — do not re-filter.

Note the `date` field in the response (YYYY-MM-DD) — use this for frontmatter. For **file names**, use the date formatted as `YYYYMMDD` (no dashes, e.g., `20260414`).

Also read `preferredTimezone` from config (e.g., `America/New_York`) — use it to convert meeting start/end times from UTC to local time when building filenames and displaying times.

### If the tool returns an authentication error

If the response contains "Authentication required" or any auth/token error, immediately:

1. Ensure the output directory exists: `{obsidianVaultPath}/{meetingPrepFolder}/`
2. Create a file named `** AUTH REQUIRED **.md` in that folder with this exact content:

```markdown
---
para-category: meeting-prep
created: {today's date YYYY-MM-DD}
tags:
  - meeting-prep
  - auth-required
---

# OutlookMCP Authentication Required

The `/meetingPrepNextDay` skill could not fetch calendar events because the
OutlookMCP server is not authenticated with Microsoft.

## How to Fix

Run the following command in a terminal:

```zsh
cd {serverPath from config} && npm run auth
```

This will display a Device Code authentication URL. Open it in your browser,
sign in with your Microsoft work account, and authentication will be cached
for approximately 90 days.

## What Happens Next

After authenticating, re-run `/meetingPrepNextDay` and meeting prep notes
will be created normally.

## Details

- **Config file:** `~/.outlookMCP/config.properties`
- **Token cache:** `~/.outlookMCP/msal_token_cache.json`
- **Logs:** `~/.outlookMCP/logs/`
```

3. Stop and report to the user:
> Authentication required. Created `** AUTH REQUIRED **.md` in `{meetingPrepFolder}`.
> Run `cd {serverPath} && npm run auth` in a terminal, then retry.

### If no meetings are returned (successful but empty)

Report:
> No meetings requiring preparation on {date}. Nothing to do.

## Step 3: Ensure Output Directory Exists

Construct the output path:
```
{obsidianVaultPath}/{meetingPrepFolder}/
```

Create this directory if it does not already exist.

## Step 3b: Delete Prep Notes for Completed Meetings

Before creating any new prep notes, clean up notes for meetings that have already ended:

1. Get the **current local time** (using `preferredTimezone` from config).
2. For each meeting in the MCP response:
   - Use the meeting's actual end time if available, otherwise assume **start time + 1 hour**.
   - Convert the end time to local time.
   - If the end time is **in the past** (meeting has already completed):
     - Compute the expected prep note filename (using the new format below).
     - If the file exists, **delete it**.
     - Log: `Deleted completed meeting prep: {topic} (ended {local end time})`
     - Skip this meeting — do not create a new prep note for it.
3. Also scan the output folder for any existing prep notes whose filename date+time matches the target date and indicates a meeting that has ended. Delete those as well.

Report total deleted count in the Step 5 summary.

## Step 4: For Each Meeting — Research and Save

Process meetings **sequentially**, one at a time. For each meeting:

### 4a. Determine the prep topic

- If the meeting has **2 attendees total** (you + one other): this is a 1:1 — use the other person's name as the topic.
- Otherwise: use the meeting subject as the topic.

### 4b. Check for an existing prep note — BEFORE doing any research

Build the filename using this format:
```
{YYYYMMDD} {H:MMa/p} {topic} Prep.md
```
Where:
- `YYYYMMDD` — date with no dashes (e.g., `20260414`)
- `H:MMa/p` — meeting start time in 12-hour local time, single-letter a/p suffix, no space before it (e.g., `8:00a`, `10:30a`, `1:30p`)
- `topic` — person name for 1:1s; meeting subject for group meetings

Example: `20260414 10:30a Brent Ryan Prep.md`

**Immediately** check if a file already exists at:
```
{obsidianVaultPath}/{meetingPrepFolder}/{YYYYMMDD} {H:MMa/p} {topic} Prep.md
```
If it exists: **stop processing this meeting entirely** — do NOT perform any vault, Slack, Glean, or web research (skip steps 4c and 4d), and move on to the next meeting. Log: `Skipping {topic} — prep note already exists.`

### 4c. Research (follow meetingPrep patterns)

**Vault search** — search `{obsidianVaultPath}` (the value you read from config in Step 1) for relevant `.md` files:
- For a person: glob `! One on Ones/` and `! One on Ones (Other)/` for their name; grep other folders for mentions
- For a topic: grep `! Shared Services/`, `! Zoom Shared Meetings/`, `DotNET/`, `Ecommerce/`, `Retrospectives/`
- Time window: past 60 days only; weight the 2–4 most recent files heavily

**Slack search** — use `slack_search_public_and_private` for the person or topic (past 7 days).
For high-signal threads, use `slack_read_thread` to get full context.

**Glean search** — use the Glean `search` tool for the person or topic with `updated:past_week`.
Use `read_document` on highly relevant results.

**Web search** — only for topic-based prep where external context adds value. Skip for 1:1 person prep.

### 4d. Write the prep note

Save to:
```
{obsidianVaultPath}/{meetingPrepFolder}/{YYYYMMDD} {H:MMa/p} {topic} Prep.md
```

Use this format:

```markdown
---
para-category: meeting-prep
created: {date}
meeting: {meeting subject}
start: {start time}
attendees: {comma-separated attendee names}
tags:
  - meeting-prep
---

# Meeting Prep: {topic} — {date}

## Context
[Who is this person / what is this topic? 1–2 sentences]

## Meeting Details
- **Time:** {start} – {end} ({timezone})
- **Location/Link:** {location or join URL if online}
- **Attendees:** {list}

## Recent History (last 2 months)
[Key themes, decisions, and open items from vault — most recent first]

## Patterns & Signals
[Recurring themes or tensions across meeting types]

## Recent Slack Activity (past 7 days)
[Key updates from Slack — or "No relevant activity found"]

## Recent Glean Activity (past 7 days)
[Relevant docs, tickets, emails — or "No relevant results found"]

## Open Items / Follow-ups
[Unresolved commitments or action items]

## Suggested Talking Points
[3–5 concrete agenda items. Include at most one link per point (Slack permalink, Jira, Glean, vault wikilink). Omit link if nothing clearly relevant.]

## Related Vault Notes
[Wikilinks to source files reviewed]
```

## Step 5: Summary Report

After processing all meetings, print a summary:

```
✓ Next-day meeting prep complete for {date}

Prepared ({count} meetings):
  - {H:MMa/p} {topic} → {filename}
  - {H:MMa/p} {topic} → {filename}

Deleted (already completed):
  - {count} prep notes removed for meetings that ended before now

Skipped:
  - {count} already had prep notes
  - {skipped from MCP} filtered by config (all-day, declined, keyword exclusions)

Output folder: {obsidianVaultPath}/{meetingPrepFolder}/
```

## Guidelines

- **Work sequentially** — complete one meeting fully before starting the next
- **Recency first** — weight the most recent 2–4 vault notes heavily
- **Be concise** — prep notes are for quick reference, not exhaustive documentation
- **Don't recreate** — if a prep file already exists for a meeting (step 4b), skip it entirely including all research; never overwrite an existing prep note
- **Timezones** — preserve the timezone from the calendar event when displaying times

## Example Invocations

- `/meetingPrepNextDay` — prep all meetings for the next workday
- `/meetingPrepNextDay` (run from cron at 1pm) — automated daily prep
