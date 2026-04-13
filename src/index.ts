#!/usr/bin/env node
import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import { z } from 'zod';
import { ConfigManager, SENSITIVE_KEYS } from './config-manager.js';
import { AuthManager } from './auth-manager.js';
import { OutlookClient, type CalendarEvent } from './outlook-client.js';

const config = ConfigManager.load();
const auth = new AuthManager(config);
const outlook = new OutlookClient(auth, config);

const server = new McpServer({
  name: 'outlook-mcp',
  version: '1.0.0',
});

// ---------------------------------------------------------------------------
// Helpers
// ---------------------------------------------------------------------------

/** Returns the next calendar workday (Mon–Fri) after the given date. */
function getNextWorkday(from: Date): Date {
  const next = new Date(from);
  next.setHours(0, 0, 0, 0);
  const day = next.getDay(); // 0=Sun,1=Mon,...,5=Fri,6=Sat
  if (day === 5) next.setDate(next.getDate() + 3);      // Fri → Mon
  else if (day === 6) next.setDate(next.getDate() + 2); // Sat → Mon
  else next.setDate(next.getDate() + 1);                // Sun–Thu → next day
  return next;
}

/** Returns true if the meeting should be excluded based on config filters. */
function shouldExclude(event: CalendarEvent, cfg: ConfigManager): boolean {
  // Skip all-day events when configured (default: true)
  if (event.isAllDay && cfg.ignoreAllDayEvents) return true;

  // Skip if the user declined
  if (event.responseStatus === 'declined') return true;

  // Skip if user is the only attendee (solo block / hold)
  const otherAttendees = cfg.userEmail
    ? event.attendees.filter(
        (a) => a.email.toLowerCase() !== cfg.userEmail.toLowerCase()
      )
    : event.attendees;
  if (otherAttendees.length === 0) return true;

  // Skip by keyword match on subject
  const subjectLower = event.subject.toLowerCase();
  if (cfg.excludeMeetingKeywords.some((kw) => subjectLower.includes(kw))) return true;

  return false;
}

// ---------------------------------------------------------------------------
// Tool: get_upcoming_events
// ---------------------------------------------------------------------------

server.tool(
  'get_upcoming_events',
  'Get Microsoft Outlook calendar events for today or the next N days',
  {
    days: z
      .number().int().min(1).max(30).optional().default(1)
      .describe('Number of days to fetch, starting from today (default: 1 = today only)'),
  },
  async ({ days }) => {
    try {
      const start = new Date();
      start.setHours(0, 0, 0, 0);
      const end = new Date(start);
      end.setDate(end.getDate() + (days ?? 1));

      const events = await outlook.getCalendarEvents(start, end);
      if (events.length === 0) {
        return { content: [{ type: 'text' as const, text: 'No calendar events found.' }] };
      }
      return { content: [{ type: 'text' as const, text: JSON.stringify(events, null, 2) }] };
    } catch (error) {
      return {
        content: [{ type: 'text' as const, text: `Error: ${error instanceof Error ? error.message : String(error)}` }],
        isError: true,
      };
    }
  }
);

// ---------------------------------------------------------------------------
// Tool: get_calendar_events
// ---------------------------------------------------------------------------

server.tool(
  'get_calendar_events',
  'Get Microsoft Outlook calendar events for a specific date range',
  {
    startDate: z.string().describe('Start date in YYYY-MM-DD format (inclusive)'),
    endDate: z.string().describe('End date in YYYY-MM-DD format (inclusive)'),
    maxResults: z.number().int().min(1).max(100).optional().default(50)
      .describe('Maximum number of events to return (default: 50)'),
  },
  async ({ startDate, endDate, maxResults }) => {
    try {
      const start = new Date(`${startDate}T00:00:00`);
      const end = new Date(`${endDate}T23:59:59`);

      if (isNaN(start.getTime()) || isNaN(end.getTime())) {
        return {
          content: [{ type: 'text' as const, text: 'Invalid date format. Use YYYY-MM-DD.' }],
          isError: true,
        };
      }
      if (start > end) {
        return {
          content: [{ type: 'text' as const, text: 'startDate must be before or equal to endDate.' }],
          isError: true,
        };
      }

      const events = await outlook.getCalendarEvents(start, end, maxResults ?? 50);
      if (events.length === 0) {
        return { content: [{ type: 'text' as const, text: 'No calendar events found for the requested date range.' }] };
      }
      return { content: [{ type: 'text' as const, text: JSON.stringify(events, null, 2) }] };
    } catch (error) {
      return {
        content: [{ type: 'text' as const, text: `Error: ${error instanceof Error ? error.message : String(error)}` }],
        isError: true,
      };
    }
  }
);

// ---------------------------------------------------------------------------
// Tool: get_next_workday_meetings
// ---------------------------------------------------------------------------

server.tool(
  'get_next_workday_meetings',
  'Get filtered calendar events for the next workday (Mon–Fri). ' +
  'Automatically skips all-day events, declined meetings, solo holds, ' +
  'and meetings matching the excludeMeetingKeywords config list. ' +
  'Used by /nextdayMeetingPrep to determine which meetings need research.',
  {
    targetDate: z
      .string().optional()
      .describe(
        'Override "today" for next-workday calculation (YYYY-MM-DD). ' +
        'Omit to use the current date.'
      ),
  },
  async ({ targetDate }) => {
    try {
      const today = targetDate ? new Date(`${targetDate}T12:00:00`) : new Date();
      const nextWorkday = getNextWorkday(today);

      const start = new Date(nextWorkday);
      start.setHours(0, 0, 0, 0);
      const end = new Date(nextWorkday);
      end.setHours(23, 59, 59, 999);

      const allEvents = await outlook.getCalendarEvents(start, end, 100);
      const filtered = allEvents.filter((e) => !shouldExclude(e, config));

      const workdayLabel = nextWorkday.toISOString().slice(0, 10);

      if (filtered.length === 0) {
        return {
          content: [{
            type: 'text' as const,
            text: `No meetings requiring preparation on ${workdayLabel}.`,
          }],
        };
      }

      const summary = {
        date: workdayLabel,
        meetingCount: filtered.length,
        skipped: allEvents.length - filtered.length,
        meetings: filtered,
      };

      return { content: [{ type: 'text' as const, text: JSON.stringify(summary, null, 2) }] };
    } catch (error) {
      return {
        content: [{ type: 'text' as const, text: `Error: ${error instanceof Error ? error.message : String(error)}` }],
        isError: true,
      };
    }
  }
);

// ---------------------------------------------------------------------------
// Tool: get_config
// ---------------------------------------------------------------------------

server.tool(
  'get_config',
  'Read current OutlookMCP configuration values. Sensitive values (clientSecret) are omitted.',
  {},
  async () => {
    try {
      const values = config.getAll();
      const lines = Object.entries(values)
        .map(([k, v]) => `${k}=${v || '(not set)'}`)
        .join('\n');
      return {
        content: [{
          type: 'text' as const,
          text: `OutlookMCP config (${config.configFile}):\n\n${lines}`,
        }],
      };
    } catch (error) {
      return {
        content: [{ type: 'text' as const, text: `Error: ${error instanceof Error ? error.message : String(error)}` }],
        isError: true,
      };
    }
  }
);

// ---------------------------------------------------------------------------
// Tool: set_config
// ---------------------------------------------------------------------------

server.tool(
  'set_config',
  'Update a single OutlookMCP configuration value and persist it to disk.',
  {
    key: z.string().describe(
      'Config key to update. Valid keys: tenantId, loginHint, userEmail, ' +
      'ignoreCertValidation, excludeMeetingKeywords, obsidianVaultPath, meetingPrepFolder'
    ),
    value: z.string().describe('New value to set'),
  },
  async ({ key, value }) => {
    try {
      // Prevent overwriting sensitive or read-only keys via this tool
      const readOnlyKeys = new Set(['clientId', 'clientSecret', 'redirectUri', 'tokenEndpoint']);
      if (SENSITIVE_KEYS.has(key) || readOnlyKeys.has(key)) {
        return {
          content: [{
            type: 'text' as const,
            text: `Key "${key}" cannot be updated via set_config. Edit ${config.configFile} directly.`,
          }],
          isError: true,
        };
      }

      config.set(key, value);
      return {
        content: [{
          type: 'text' as const,
          text: `Config updated: ${key}=${value}\nSaved to ${config.configFile}`,
        }],
      };
    } catch (error) {
      return {
        content: [{ type: 'text' as const, text: `Error: ${error instanceof Error ? error.message : String(error)}` }],
        isError: true,
      };
    }
  }
);

// ---------------------------------------------------------------------------
// Server startup
// ---------------------------------------------------------------------------

async function main() {
  const transport = new StdioServerTransport();
  await server.connect(transport);
  process.stderr.write('[OutlookMCP] Server started and ready.\n');
}

process.on('SIGINT', () => process.exit(0));
process.on('SIGTERM', () => process.exit(0));

main().catch((err) => {
  process.stderr.write(`[OutlookMCP] Fatal error: ${err}\n`);
  process.exit(1);
});
