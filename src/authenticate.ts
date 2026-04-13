#!/usr/bin/env node
/**
 * Standalone authentication helper.
 * Run this once to complete Device Code Flow and cache tokens.
 * After this, the MCP server will authenticate silently on every tool call.
 *
 * Usage:
 *   node build/authenticate.js
 */
import { ConfigManager } from './config-manager.js';
import { AuthManager } from './auth-manager.js';

// Allow Device Code Flow — this script runs interactively in a terminal
process.env['OUTLOOK_MCP_INTERACTIVE'] = '1';

process.stderr.write('[OutlookMCP] Starting authentication...\n');

const config = ConfigManager.load();

if (!config.clientId) {
  process.stderr.write(
    `[OutlookMCP] ERROR: clientId is not set in ${config.configFile}\n`
  );
  process.exit(1);
}

const auth = new AuthManager(config);

try {
  const token = await auth.getAccessToken();
  // Confirm by making a lightweight /me call
  const response = await fetch('https://graph.microsoft.com/v1.0/me', {
    headers: { Authorization: `Bearer ${token}` },
  });
  if (response.ok) {
    const me = await response.json() as { displayName?: string; mail?: string; userPrincipalName?: string };
    process.stderr.write('\n[OutlookMCP] Authentication successful!\n');
    process.stderr.write(`  Signed in as: ${me.displayName ?? 'unknown'}\n`);
    process.stderr.write(`  Email:        ${me.mail ?? me.userPrincipalName ?? 'unknown'}\n`);
    process.stderr.write(`  Token cache:  ${config.configDir}/msal_token_cache.json\n\n`);
    process.stderr.write('[OutlookMCP] You can now use the MCP server tools from Claude Code.\n');
  } else {
    process.stderr.write(`[OutlookMCP] Token acquired but /me verification returned ${response.status}.\n`);
    process.stderr.write('[OutlookMCP] Token has been cached — the MCP server should still work.\n');
  }
} catch (err) {
  process.stderr.write(`\n[OutlookMCP] Authentication failed: ${err instanceof Error ? err.message : String(err)}\n`);
  process.exit(1);
}
