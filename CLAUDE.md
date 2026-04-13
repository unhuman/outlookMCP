# Claude Instructions — OutlookMCP

## Build

- Always build with `npm run build` after any source change. This compiles TypeScript to `build/`.
- Never edit files under `build/` directly — they are generated and overwritten on every build.
- The MCP server is spawned fresh per Claude Code session; a rebuild takes effect on the next session automatically.

## Authentication

- `npm run auth` — runs `build/authenticate.js`, triggers Device Code Flow if no token cache exists, confirms identity via `/me` call, and reports the signed-in user.
- The main MCP server (`build/index.js`) authenticates lazily — only when a tool is called. Running it directly will NOT trigger authentication.
- Do not use `npm start` for authentication.

## Version Management

Increment the version in `package.json` on every code change, **before** building:

- **Patch** (x.y.Z): Bug fixes, config additions, log changes, small tweaks
- **Minor** (x.Y.0): New MCP tools, new filtering logic, new skill changes
- **Major** (X.0.0): Breaking changes to tool names/parameters, auth architecture changes

## Code Changes

When making any source change:
1. Update the version in `package.json`
2. Update `README.md` if the change affects configuration, tools, or architecture
3. Run `npm run build` to verify no TypeScript errors

## Architecture

Four source files — keep concerns separated:

| File | Responsibility |
|------|---------------|
| `src/config-manager.ts` | All config I/O. Add new config fields here with a typed getter and a default in `DEFAULTS`. Always keep `DEFAULTS` keys in alphabetical order. |
| `src/auth-manager.ts` | MSAL token acquisition only. No Graph API calls here. |
| `src/outlook-client.ts` | Graph API calls only. No auth logic. Receives token from AuthManager. |
| `src/index.ts` | MCP tool registration only. Business logic (filtering, date math) lives here. No direct config file I/O. |

## Adding a New Config Field

1. Add the key + default value to `DEFAULTS` in `config-manager.ts` (alphabetical order)
2. Add a typed getter in `ConfigManager`
3. Add a comment entry to `DEFAULT_CONFIG_COMMENT` (alphabetical order)
4. Update `README.md` config table
5. Manually add the new key to `~/.outlookMCP/config.properties` (the file is only auto-created if it doesn't exist)

## Adding a New MCP Tool

1. Add `server.tool(name, description, schema, handler)` in `src/index.ts`
2. Keep handler logic self-contained — don't create new helper files for single-use logic
3. Always return `{ content: [{ type: 'text' as const, text: '...' }] }` on success
4. Always return `{ content: [...], isError: true }` on failure with a descriptive message
5. Document the new tool in `README.md`

## Config File Conventions

- Keys are always in alphabetical order (enforced by `serializeProperties`)
- Values are trimmed on read except for the value portion of `key=value` lines (spaces preserved)
- Boolean flags default to `'false'` strings; `ignoreCertValidation` pattern: `value !== 'false'` for true-by-default, `value === 'true'` for false-by-default
- Sensitive keys (currently just `clientSecret`) are listed in `SENSITIVE_KEYS` and omitted from `get_config` output

## Authentication Notes

- Do NOT add interactive prompts (dialogs, readline) to the auth flow — the server runs headlessly
- Device Code Flow output goes to `stderr` only, never `stdout` (stdout is the MCP protocol wire)
- The main MCP server **never** attempts interactive Device Code Flow — it returns a tool error with instructions to run `npm run auth` instead. Only `authenticate.ts` sets `OUTLOOK_MCP_INTERACTIVE=1` to unlock interactive auth.
- The `activePca` field on `AuthManager` remembers which MSAL client ID last worked in memory; it is not persisted across restarts (the MSAL token cache handles persistence)

## Stdout vs Stderr

- `stdout` is reserved exclusively for the MCP stdio protocol. Never write to `stdout` directly.
- All logging, debug output, and auth prompts must go to `stderr` only:
  ```typescript
  process.stderr.write('[OutlookMCP] message\n');
  ```

## TypeScript Notes

- `strict: true` is enabled — no implicit `any`
- ESM modules (`"type": "module"`) — all imports must use `.js` extensions even for `.ts` source files
- Target is `Node16` module resolution — use `import` not `require`
- The `server.tool()` overload with `(name, description, schema, callback)` produces a deprecation warning from the MCP SDK — this is cosmetic and does not affect functionality

## Related Files

| File | Purpose |
|------|---------|
| `~/.outlookMCP/config.properties` | Runtime configuration |
| `~/.outlookMCP/msal_token_cache.json` | MSAL OAuth token cache (0600 permissions) |
| `~/.outlookMCP/logs/` | Cron job output logs |
| `~/.claude/commands/meetingPrepNextDay.md` | The `/meetingPrepNextDay` Claude Code skill |
| `scripts/meetingPrepNextDay.sh` | Cron wrapper script |
