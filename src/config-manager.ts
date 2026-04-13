import fs from 'fs';
import path from 'path';
import os from 'os';

const CONFIG_DIR = path.join(os.homedir(), '.outlookMCP');
const CONFIG_FILE = path.join(CONFIG_DIR, 'config.properties');

/** Keys that are never returned by get_config (sensitive values). */
export const SENSITIVE_KEYS = new Set(['clientSecret']);

const DEFAULTS: Record<string, string> = {
  clientId: '14d82eec-204b-4c2f-b7e8-296a70dab67e', // Microsoft Graph PowerShell SDK
  clientSecret: '',
  defaultIgnoreCertValidation: 'false',
  excludeMeetingKeywords: 'demo,grooming,office hours,planning,refinement,retro,retrospective,standup,status,tech lounge',
  ignoreAllDayEvents: 'true',
  ignoreCertValidation: 'false',
  loginHint: '',
  meetingPrepFolder: '! One on Ones (Other)',
  obsidianVaultPath: '',
  preferredTimezone: '',
  redirectUri: 'http://localhost:8888',
  serverPath: '',
  tenantId: 'common',
  tokenEndpoint: '',
  userEmail: '',
};

const DEFAULT_CONFIG_COMMENT = `# OutlookMCP Configuration (keys in alphabetical order)
#
# clientId: Pre-set to Microsoft's Graph PowerShell SDK app ID — no registration required.
#   If your tenant blocks it, the server automatically falls back to Graph Explorer
#   and Azure CLI app IDs. Override with your own Azure AD app registration if needed.
#
# clientSecret: Optional. Leave blank for public-client / Device Code auth.
#
# defaultIgnoreCertValidation / ignoreCertValidation: Set either to "true" to skip SSL
#   certificate validation. Use only in environments with corporate SSL inspection proxies.
#
# excludeMeetingKeywords: Comma-separated keywords (alphabetical, case-insensitive).
#   Any meeting whose subject contains one of these words is excluded from
#   get_next_workday_meetings results. Add or remove to suit your calendar.
#
# ignoreAllDayEvents: Set to "true" to exclude all-day events (holidays, OOO markers)
#   from get_next_workday_meetings results. Default: true.
#
# loginHint: Optional. Your work email address. Speeds up Device Code authentication.
#
# meetingPrepFolder: Subfolder within the vault where /nextdayMeetingPrep saves notes.
#   Created automatically if it does not exist.
#
# obsidianVaultPath: Absolute path to your Obsidian vault root.
#   Example: /Users/YourName/Documents/obsidianVault/Cvent
#
# preferredTimezone: IANA timezone name for displaying event times in prep notes.
#   Leave blank to use each event's own timezone as returned by the Graph API.
#   Example: America/New_York
#
# redirectUri: OAuth redirect URI. Default works for Device Code Flow.
#
# serverPath: Absolute path to the OutlookMCP repository root.
#   Used by skills to start and stop the MCP server process on demand.
#   Example: /Users/YourName/github.git/unhuman/OutlookMCP
#
# tenantId: Your Azure AD tenant ID, or "common" for multi-tenant / personal accounts.
#
# tokenEndpoint: Optional custom token endpoint. Leave blank for standard MSAL auth.
#
# userEmail: Your full work email (e.g. user@company.com).
#   Used to detect and skip meetings where you are the only attendee.
#
`;

function parseProperties(content: string): Record<string, string> {
  const props: Record<string, string> = {};
  for (const line of content.split('\n')) {
    const trimmed = line.trim();
    if (!trimmed || trimmed.startsWith('#')) continue;
    const eqIndex = trimmed.indexOf('=');
    if (eqIndex === -1) continue;
    const key = trimmed.substring(0, eqIndex).trim();
    const value = trimmed.substring(eqIndex + 1); // preserve spaces in values
    props[key] = value;
  }
  return props;
}

function serializeProperties(props: Record<string, string>): string {
  const lines = Object.entries(props)
    .sort(([a], [b]) => a.localeCompare(b))
    .map(([k, v]) => `${k}=${v}`);
  return DEFAULT_CONFIG_COMMENT + lines.join('\n') + '\n';
}

export class ConfigManager {
  private props: Record<string, string>;

  private constructor(props: Record<string, string>) {
    this.props = props;
  }

  static load(): ConfigManager {
    if (!fs.existsSync(CONFIG_DIR)) {
      fs.mkdirSync(CONFIG_DIR, { recursive: true, mode: 0o700 });
    }

    let props = { ...DEFAULTS };

    if (fs.existsSync(CONFIG_FILE)) {
      const content = fs.readFileSync(CONFIG_FILE, 'utf-8');
      const loaded = parseProperties(content);
      props = { ...DEFAULTS, ...loaded };
    } else {
      fs.writeFileSync(CONFIG_FILE, serializeProperties(props), { mode: 0o600 });
      process.stderr.write(
        `[OutlookMCP] Created default config at ${CONFIG_FILE}\n` +
        `[OutlookMCP] Set userEmail, obsidianVaultPath, and meetingPrepFolder before use.\n`
      );
    }

    return new ConfigManager(props);
  }

  // --- Auth ---
  get clientId(): string { return this.props['clientId'] ?? ''; }
  get clientSecret(): string { return this.props['clientSecret'] ?? ''; }
  get tenantId(): string { return this.props['tenantId'] || 'common'; }
  get redirectUri(): string { return this.props['redirectUri'] || 'http://localhost:8888'; }
  get tokenEndpoint(): string { return this.props['tokenEndpoint'] ?? ''; }
  get loginHint(): string { return this.props['loginHint'] ?? ''; }
  get userEmail(): string { return this.props['userEmail'] ?? ''; }
  get ignoreCertValidation(): boolean {
    return this.props['ignoreCertValidation'] === 'true' ||
      this.props['defaultIgnoreCertValidation'] === 'true';
  }

  // --- Meeting filtering ---
  get excludeMeetingKeywords(): string[] {
    const raw = this.props['excludeMeetingKeywords'] ?? '';
    return raw.split(',').map((k) => k.trim().toLowerCase()).filter(Boolean);
  }
  get ignoreAllDayEvents(): boolean {
    return this.props['ignoreAllDayEvents'] !== 'false';  // default true
  }

  // --- Display ---
  get preferredTimezone(): string { return this.props['preferredTimezone'] ?? ''; }

  // --- Obsidian output ---
  get obsidianVaultPath(): string { return this.props['obsidianVaultPath'] ?? ''; }
  get meetingPrepFolder(): string {
    return this.props['meetingPrepFolder'] || '! One on Ones (Other)';
  }
  get meetingPrepPath(): string {
    return path.join(this.obsidianVaultPath, this.meetingPrepFolder);
  }

  // --- Server lifecycle ---
  get serverPath(): string { return this.props['serverPath'] ?? ''; }

  // --- Config management ---
  get configDir(): string { return CONFIG_DIR; }
  get configFile(): string { return CONFIG_FILE; }

  /** Returns all non-sensitive config values as a plain object. */
  getAll(): Record<string, string> {
    const result: Record<string, string> = {};
    for (const [k, v] of Object.entries(this.props)) {
      if (!SENSITIVE_KEYS.has(k)) result[k] = v;
    }
    return result;
  }

  /** Updates a single config value and persists the file. */
  set(key: string, value: string): void {
    this.props[key] = value;
    this.save();
  }

  private save(): void {
    fs.writeFileSync(CONFIG_FILE, serializeProperties(this.props), { mode: 0o600 });
  }
}
