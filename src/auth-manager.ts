import {
  PublicClientApplication,
  type Configuration,
  InteractionRequiredAuthError,
  type ICachePlugin,
  type TokenCacheContext,
} from '@azure/msal-node';
import fs from 'fs';
import path from 'path';
import https from 'https';
import fetch from 'node-fetch';
import { ConfigManager } from './config-manager.js';

/**
 * Well-known Microsoft first-party app IDs that support Device Code Flow
 * without requiring a custom Azure AD app registration.  Tried in order;
 * some tenants block certain IDs (AADSTS65002), so we fall back automatically.
 *
 *   1. Microsoft Graph PowerShell SDK  (primary — broadest tenant support)
 *   2. Microsoft Graph Explorer
 *   3. Azure CLI                        (last resort)
 */
const GRAPH_CLIENT_IDS = [
  '14d82eec-204b-4c2f-b7e8-296a70dab67e', // Graph PowerShell SDK
  'de8bc8b5-d9f9-48b1-a8ad-b748da725064', // Graph Explorer
  '04b07795-8ddb-461a-bbee-02f9e1bf7b46', // Azure CLI
];

/** Error codes that indicate a client ID is blocked by the tenant policy. */
const TENANT_REJECTION_CODES = ['AADSTS65002', 'AADSTS700016', 'AADSTS50020'];

const SCOPES = [
  'https://graph.microsoft.com/Calendars.Read',
  'https://graph.microsoft.com/User.Read',
  'offline_access',
];

function createCachePlugin(cacheFilePath: string): ICachePlugin {
  return {
    beforeCacheAccess: async (cacheContext: TokenCacheContext): Promise<void> => {
      if (fs.existsSync(cacheFilePath)) {
        const cache = fs.readFileSync(cacheFilePath, 'utf-8');
        cacheContext.tokenCache.deserialize(cache);
      }
    },
    afterCacheAccess: async (cacheContext: TokenCacheContext): Promise<void> => {
      if (cacheContext.cacheHasChanged) {
        fs.writeFileSync(cacheFilePath, cacheContext.tokenCache.serialize(), { mode: 0o600 });
      }
    },
  };
}

/**
 * Custom MSAL network module that bypasses SSL certificate validation.
 * Used when ignoreCertValidation=true (e.g. corporate SSL-inspection proxies).
 */
function createTrustAllNetworkModule() {
  const agent = new https.Agent({ rejectUnauthorized: false });

  return {
    async sendGetRequestAsync<T>(
      url: string,
      options?: { headers?: Record<string, string> }
    ): Promise<{ headers: Record<string, string>; body: T; status: number }> {
      const response = await fetch(url, {
        method: 'GET',
        headers: options?.headers,
        agent: agent as Parameters<typeof fetch>[1] extends { agent?: infer A } ? A : never,
      });
      const headers: Record<string, string> = {};
      response.headers.forEach((value: string, key: string) => { headers[key] = value; });
      return { headers, body: (await response.json()) as T, status: response.status };
    },

    async sendPostRequestAsync<T>(
      url: string,
      options?: { headers?: Record<string, string>; body?: string }
    ): Promise<{ headers: Record<string, string>; body: T; status: number }> {
      const response = await fetch(url, {
        method: 'POST',
        headers: {
          'Content-Type': 'application/x-www-form-urlencoded',
          ...options?.headers,
        },
        body: options?.body,
        agent: agent as Parameters<typeof fetch>[1] extends { agent?: infer A } ? A : never,
      });
      const headers: Record<string, string> = {};
      response.headers.forEach((value: string, key: string) => { headers[key] = value; });
      return { headers, body: (await response.json()) as T, status: response.status };
    },
  };
}

function isTenantRejection(error: unknown): boolean {
  const msg = error instanceof Error ? error.message : String(error);
  return TENANT_REJECTION_CODES.some((code) => msg.includes(code));
}

export class AuthManager {
  private config: ConfigManager;
  private cacheFilePath: string;
  /** The PCA that last produced a valid token (used for silent refresh). */
  private activePca: PublicClientApplication | null = null;

  constructor(config: ConfigManager) {
    this.config = config;
    this.cacheFilePath = path.join(config.configDir, 'msal_token_cache.json');
  }

  private createPca(clientId: string): PublicClientApplication {
    const msalConfig: Configuration = {
      auth: {
        clientId,
        authority: `https://login.microsoftonline.com/${this.config.tenantId}`,
        ...(this.config.clientSecret ? { clientSecret: this.config.clientSecret } : {}),
      },
      cache: {
        cachePlugin: createCachePlugin(this.cacheFilePath),
      },
      system: {
        loggerOptions: {
          loggerCallback: () => { /* suppress MSAL internal logs */ },
          piiLoggingEnabled: false,
        },
        ...(this.config.ignoreCertValidation
          ? { networkClient: createTrustAllNetworkModule() }
          : {}),
      },
    };
    return new PublicClientApplication(msalConfig);
  }

  /**
   * Returns a valid access token.
   *
   * Strategy:
   *   1. Silent refresh via the PCA that last succeeded (no prompt).
   *      MSAL automatically exchanges an expired access token using the
   *      cached refresh token — no user interaction for up to ~90 days.
   *   2. If interaction is required, fall back to Device Code Flow.
   *      Tries each well-known client ID in order; skips IDs rejected by
   *      the tenant (AADSTS65002 etc.) and falls back to the next one.
   */
  async getAccessToken(): Promise<string> {
    // --- Phase 1: silent refresh ---
    // Use the PCA that last worked (or the configured client ID on first run).
    const silentPca = this.activePca ?? this.createPca(this.config.clientId);
    const accounts = await silentPca.getTokenCache().getAllAccounts();

    if (accounts.length > 0) {
      try {
        const result = await silentPca.acquireTokenSilent({
          scopes: SCOPES,
          account: accounts[0],
          ...(this.config.loginHint ? { loginHint: this.config.loginHint } : {}),
        });
        if (result?.accessToken) {
          this.activePca = silentPca;
          return result.accessToken;
        }
      } catch (e) {
        if (!(e instanceof InteractionRequiredAuthError)) throw e;
        process.stderr.write('[OutlookMCP] Silent token refresh requires re-authentication.\n');
      }
    }

    // --- Phase 2: Device Code Flow with client ID fallback ---
    // The MCP server runs headlessly — its stderr is captured by Claude Code's internal
    // logs and is NOT visible in the conversation. Attempting Device Code Flow here would
    // block the tool call for up to 15 minutes with no visible prompt to the user.
    //
    // Interactive auth is ONLY allowed when OUTLOOK_MCP_INTERACTIVE=1 is set explicitly
    // (i.e. when running `npm run auth` directly in a terminal).
    if (process.env['OUTLOOK_MCP_INTERACTIVE'] !== '1') {
      throw new Error(
        'Authentication required. No valid token cache found.\n' +
        'Run this command in a terminal to authenticate:\n\n' +
        '  cd /Users/HUman/github.git/unhuman/OutlookMCP && npm run auth\n\n' +
        'After authenticating, retry your request.'
      );
    }

    // Build the ordered list: configured ID first, then the remaining well-known IDs.
    const configuredId = this.config.clientId;
    const idsToTry = [
      configuredId,
      ...GRAPH_CLIENT_IDS.filter((id) => id !== configuredId),
    ];

    for (const clientId of idsToTry) {
      const pca = this.createPca(clientId);
      try {
        process.stderr.write(
          `[OutlookMCP] Starting Device Code authentication` +
          ` (app: ${clientId.substring(0, 8)}...).\n`
        );

        const result = await pca.acquireTokenByDeviceCode({
          scopes: SCOPES,
          deviceCodeCallback: (response) => {
            // response.message is the pre-formatted "visit URL, enter code" string
            process.stderr.write('\n' + response.message + '\n\n');
          },
          ...(this.config.loginHint ? { loginHint: this.config.loginHint } : {}),
        });

        if (result?.accessToken) {
          this.activePca = pca;
          process.stderr.write('[OutlookMCP] Authentication successful.\n');
          return result.accessToken;
        }
      } catch (e) {
        if (isTenantRejection(e)) {
          process.stderr.write(
            `[OutlookMCP] Client ID ${clientId.substring(0, 8)}... blocked by tenant policy; ` +
            `trying next...\n`
          );
          continue;
        }
        throw e;
      }
    }

    throw new Error(
      'Authentication failed: all available client IDs were rejected by your tenant. ' +
      'Set a custom clientId in ~/.outlookMCP/config.properties.'
    );
  }
}
