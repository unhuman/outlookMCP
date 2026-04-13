#!/usr/bin/env bash
# meetingPrepNextDay.sh — run /meetingPrepNextDay non-interactively via cron
#
# Add to crontab (crontab -e):
#   0 13 * * 1-5 /Users/HUman/github.git/unhuman/OutlookMCP/scripts/meetingPrepNextDay.sh
#
# If this script logs "Authentication required but running in non-interactive mode",
# re-authenticate by running in a terminal:
#   cd /Users/HUman/github.git/unhuman/OutlookMCP && npm run auth

set -euo pipefail

LOG_DIR="$HOME/.outlookMCP/logs"
LOG_FILE="$LOG_DIR/meetingPrepNextDay-$(date +%Y-%m-%d).log"

mkdir -p "$LOG_DIR"

echo "=== meetingPrepNextDay started at $(date) ===" >> "$LOG_FILE"

# Ensure claude, node, and mise-managed binaries are on PATH
export PATH="/Users/HUman/.local/bin:/Users/HUman/.local/share/mise/installs/node/20.12.2/bin:/usr/local/bin:/usr/bin:/bin"

# The MCP server never attempts interactive auth unless OUTLOOK_MCP_INTERACTIVE=1.
# Since that flag is not set here, auth failures produce a clear error in the log
# rather than hanging. Re-authenticate with: npm run auth

CLAUDE_BIN="/Users/HUman/.local/bin/claude"

if ! "$CLAUDE_BIN" --version >> "$LOG_FILE" 2>&1; then
  echo "ERROR: claude binary not found or not executable at $CLAUDE_BIN" >> "$LOG_FILE"
  exit 1
fi

"$CLAUDE_BIN" \
  --dangerously-skip-permissions \
  -p "/meetingPrepNextDay" \
  >> "$LOG_FILE" 2>&1

EXIT_CODE=$?

echo "=== meetingPrepNextDay finished at $(date), exit code: $EXIT_CODE ===" >> "$LOG_FILE"
exit $EXIT_CODE
