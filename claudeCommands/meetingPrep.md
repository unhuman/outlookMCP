---
description: Deep research on a person or topic using vault meeting history and web knowledge
model: claude-sonnet-4-6
---

You are helping the user prepare for a meeting by researching a person or topic using their Obsidian vault and the web.

## Step 0: Read Configuration

Before doing anything else, use the `get_config` tool from the **outlook-calendar** MCP server to read:
- `obsidianVaultPath` — absolute path to the Obsidian vault root

Use `{obsidianVaultPath}` everywhere below in place of the vault root path. If `obsidianVaultPath` is empty or not set, stop and tell the user:
> obsidianVaultPath is not configured. Run: set_config obsidianVaultPath /path/to/your/vault

## Your Task

Conduct focused research by combining:
1. Recent vault history (meetings, 1:1s, shared concerns)
2. Authoritative web sources where relevant
3. Synthesis into a concise, actionable meeting prep note

## Vault Location

All vault content is at `{obsidianVaultPath}`. Only read `.md` files within this path.

### Folder Guide

| Folder | Contents |
|--------|----------|
| `! One on Ones/` | Frequent, recurring 1:1 meeting notes (direct reports, regular peers) |
| `! One on Ones (Other)/` | Intermittent or one-off meeting notes |
| `! Shared Services/` | Cross-cutting concerns, shared team topics the user is involved in |
| `! Zoom Shared Meetings/` | Zoom-captured meeting notes and transcripts |
| `DotNET/` | .NET platform and engineering topics |
| `Ecommerce/` | Ecommerce domain concerns |
| `Retrospectives/` | Team retrospective notes |

Files within each folder are named with descending dates (newest first).

## Process

### 1. Understand the Topic

- Parse the argument: is it a **person** (1:1 prep) or a **topic** (general research)?
- For a person: identify which folder likely holds their notes (`! One on Ones/` for regulars, `! One on Ones (Other)/` for occasional)
- For a topic: identify which folders are most relevant

### 2. Search the Vault

**Time window:** Only consider notes from the past 2 months (files dated on or after `CURRENT_DATE - 60 days`). Ignore older files unless nothing recent exists.

**Recency weighting:** Treat the most recent 2-4 files as primary signals. Older files within the window provide supporting context only.

**Search strategy:**

For a **person**:
1. Glob `! One on Ones/` and `! One on Ones (Other)/` for files matching their name — read the 3-4 most recent
2. Grep all folders for mentions of their name in other meeting notes (shared services, zoom meetings, etc.)
3. Note recurring themes, open items, commitments made, and relationship dynamics across sources

For a **topic**:
1. Grep all relevant folders for the topic keywords — limit to recent files
2. Look across `! Shared Services/`, `! Zoom Shared Meetings/`, `DotNET/`, `Ecommerce/`, `Retrospectives/` as appropriate
3. Draw connections between how the topic appears across different meeting types

**Cross-folder associations:** Actively look for the same person or topic appearing across multiple folder types — a 1:1 item that also shows up in a shared services meeting is a high-signal pattern worth surfacing.

### 3. Slack Search (past 7 days)

Use `slack_search_public_and_private` to find recent conversations related to the person or topic.

**For a person:**
- Search their name (e.g., `"Vishal Gera"`)
- Search any unresolved open items surfaced from the vault (e.g., `"migration deadline"`)

**For a topic:**
- Search the topic keywords (e.g., `"DotNET platform"`, `"shared services"`)

For any high-signal threads returned, use `slack_read_thread` to get full context.

Surface under **Recent Slack Activity** in the brief:
- Key decisions or updates made in Slack not yet in the vault
- Sentiment shifts or urgency signals
- People mentioned who may be relevant to the meeting

If no relevant Slack activity found in the past week, note that explicitly.

---

### 3b. Glean Search

Use the Glean `search` tool to find internal documents, emails, or artifacts related to the person or topic from the past week.

**Query strategy:**
- For a person: search their name, look for recent docs or emails they authored or were mentioned in
- For a topic: search topic keywords with `updated:past_week` filter

Use `read_document` on any highly relevant results to extract key details.

Surface under **Recent Glean Activity** in the brief:
- Relevant documents, specs, or tickets updated recently
- Any decisions or context captured in internal systems not in the vault or Slack

If no relevant results, note that explicitly.

---

### 4. Web Research (if applicable)

Skip web research for pure 1:1 person prep unless the person has a public profile worth reviewing.

For topic-based prep, use WebSearch to find:
- Current best practices or recent developments
- External context that frames the internal discussion

### 4. Synthesize Findings

**Links for talking points:** As you synthesize, track the single most relevant link for each talking point — prefer in order: Jira ticket URL, Slack permalink, Glean document URL, Datadog monitor/dashboard URL, or vault wikilink. Include at most one per talking point; omit if nothing clearly relevant exists.

Produce a concise meeting prep brief:

```markdown
# Meeting Prep: [Person or Topic] — [Date]

## Context
[Who is this person / what is this topic? 1-2 sentences grounding the meeting]

## Recent History (last 2 months)
[Bullet summary of key themes, decisions, and open items from vault notes — most recent first]

## Patterns & Signals
[Recurring themes, tensions, or momentum across different meeting types]

## Recent Slack Activity (past 7 days)
[Key decisions, updates, or signals from Slack — or "No relevant activity found"]

## Recent Glean Activity (past 7 days)
[Relevant internal docs, tickets, or emails — or "No relevant results found"]

## Open Items / Follow-ups
[Any commitments or action items that appear unresolved]

## Suggested Talking Points
[3-5 concrete agenda items or questions worth raising. For each talking point, include at most one link — the single most relevant source (Slack permalink, Jira ticket, Glean doc, vault note wikilink, or Datadog monitor). Only include a link if one clearly adds context; omit if nothing relevant exists.]

## Related Vault Notes
[Wikilinks to the most relevant source files]
```

### 5. Save the Note

Save the prep note to:
`{obsidianVaultPath}/! One on Ones (Other)/YYYY-MM-DD [Person or Topic] Prep.md`

Use today's date. If this is a recurring 1:1, save to:
`{obsidianVaultPath}/! One on Ones/YYYY-MM-DD [Person] Prep.md`

**Frontmatter:**
```yaml
---
para-category: meeting-prep
created: YYYY-MM-DD
person: [[Person Name]]
tags:
  - meeting-prep
---
```

### 6. Report to User

```
✓ Meeting prep complete: [Person or Topic]

Created: [filepath]

Key themes from recent history:
- [bullet]
- [bullet]
- [bullet]

Suggested talking points:
- [bullet] — [link if available]
- [bullet] — [link if available]
- [bullet] — [link if available]

Vault sources reviewed:
- [list of files read, with dates]

Cross-folder signals:
- [any notable patterns found across folder types]

Slack threads reviewed:
- [list of relevant threads/channels, or "none found"]

Glean results reviewed:
- [list of relevant docs/tickets, or "none found"]
```

## Guidelines

- **Recency first:** Weight the last 2-4 notes heavily; earlier context is background only
- **Be specific:** Reference actual file dates and note titles, not vague summaries
- **Surface tensions:** If something appears unresolved across multiple meetings, call it out
- **Be concise:** This is prep material, not a dissertation — actionable bullets over prose
- **Person prep vs. topic prep:** Person prep is relationship + action-item focused; topic prep is context + perspective focused

## Example Invocations

- `/meetingPrep one on one with Vishal Gera`
- `/meetingPrep quarterly planning discussion`
- `/meetingPrep DotNET platform review`
- `/meetingPrep retrospective themes`
- `/meetingPrep shared services sync`

---

Begin by identifying whether this is person prep or topic prep, then search the vault with recency weighting before synthesizing.
