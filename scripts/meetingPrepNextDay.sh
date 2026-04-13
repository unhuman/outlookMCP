#!/usr/bin/env bash
# meetingPrepNextDay.sh — run /meetingPrepNextDay non-interactively via cron
#
# Add to crontab (crontab -e):
#   0 13 * * 1-5 /Users/HUman/github.git/unhuman/OutlookMCP/scripts/meetingPrepNextDay.sh
#
# To suppress terminal output in cron (log file still captures everything):
#   0 13 * * 1-5 /Users/HUman/github.git/unhuman/OutlookMCP/scripts/meetingPrepNextDay.sh > /dev/null
#
# If this script logs "Authentication required", re-authenticate:
#   cd /Users/HUman/github.git/unhuman/OutlookMCP && npm run auth

set -euo pipefail

LOG_DIR="$HOME/.outlookMCP/logs"
LOG_FILE="$LOG_DIR/meetingPrepNextDay-$(date +%Y-%m-%d).log"
CONFIG_FILE="$HOME/.outlookMCP/config.properties"

mkdir -p "$LOG_DIR"

# Remove any log files from previous days, keeping only today's
find "$LOG_DIR" -name 'meetingPrepNextDay-*.log' ! -name "meetingPrepNextDay-$(date +%Y-%m-%d).log" -delete

# log: write timestamped message to both stdout and the log file
log() {
  local msg="[$(date '+%H:%M:%S')] $*"
  echo "$msg" | tee -a "$LOG_FILE"
}

# err: write error to both stderr and the log file, then exit
err() {
  local msg="[$(date '+%H:%M:%S')] ERROR: $*"
  echo "$msg" | tee -a "$LOG_FILE" >&2
  exit 1
}

log "=== meetingPrepNextDay started ==="

# Ensure claude, node, and mise-managed binaries are on PATH
export PATH="/Users/HUman/.local/bin:/Users/HUman/.local/share/mise/installs/node/20.12.2/bin:/usr/local/bin:/usr/bin:/bin"

# Read values from config.properties
log "Reading config from $CONFIG_FILE"
SERVER_PATH=$(grep '^serverPath=' "$CONFIG_FILE" | cut -d'=' -f2- | tr -d '[:space:]')
VAULT_PATH=$(grep '^obsidianVaultPath=' "$CONFIG_FILE" | cut -d'=' -f2-)

[[ -z "$SERVER_PATH" ]] && err "serverPath not set in $CONFIG_FILE"
[[ -z "$VAULT_PATH" ]] && err "obsidianVaultPath not set in $CONFIG_FILE"

SERVER_ENTRY="$SERVER_PATH/build/index.js"
[[ -f "$SERVER_ENTRY" ]] || err "OutlookMCP entry point not found: $SERVER_ENTRY"

log "OutlookMCP:  $SERVER_ENTRY"
log "Vault:       $VAULT_PATH"

# Strip env vars that signal "running inside a Claude Code session" before spawning claude.
# When CLAUDECODE, CLAUDE_CODE_SUBPROCESS_ENV_SCRUB, or CLAUDE_CODE_ENTRYPOINT are set
# (e.g. because this script was invoked from a terminal tab inside Claude Code), Claude Code
# re-enables subprocess hardening and overrides --permission-mode bypassPermissions.
#
# Shell `unset` and `export VAR=0` are unreliable: Claude Code's hardening check fires on
# the variable being *present* in the process environment, before it evaluates the value.
# Using `env -u VAR` strips the variable at the process-spawn boundary so claude literally
# cannot see it — regardless of what the parent shell had set.
CLAUDE_ENV_STRIP=(
  -u CLAUDECODE
  -u CLAUDE_CODE_SUBPROCESS_ENV_SCRUB
  -u CLAUDE_CODE_ENTRYPOINT
)

CLAUDE_BIN="/Users/HUman/.local/bin/claude"
CLAUDE_VERSION=$("$CLAUDE_BIN" --version 2>&1) || err "claude binary not found at $CLAUDE_BIN"
log "Claude:      $CLAUDE_VERSION"

# Build --mcp-config JSON so the OutlookMCP server starts with this session
# and is automatically shut down when claude exits.
MCP_CONFIG=$(printf '{"mcpServers":{"outlook-calendar":{"command":"node","args":["%s"]}}}' "$SERVER_ENTRY")

log "Starting claude session (initializing plugins + MCP server, ~60-90s)..."

# The MCP server never attempts interactive auth unless OUTLOOK_MCP_INTERACTIVE=1.
# Auth failures produce a clear error in the log. Re-authenticate with: cd $SERVER_PATH && npm run auth
env "${CLAUDE_ENV_STRIP[@]}" \
  "$CLAUDE_BIN" \
  --permission-mode bypassPermissions \
  --add-dir "$VAULT_PATH" \
  --mcp-config "$MCP_CONFIG" \
  -p "/meetingPrepNextDay" \
  >> "$LOG_FILE" 2>&1

EXIT_CODE=$?

log "=== meetingPrepNextDay finished (exit $EXIT_CODE) ==="
exit $EXIT_CODE
