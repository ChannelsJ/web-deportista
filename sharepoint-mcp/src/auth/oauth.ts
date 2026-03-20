/**
 * OAuth authentication using MSAL Device Code Flow.
 *
 * This flow does NOT require admin consent for delegated permissions.
 * The user visits a URL, enters a code, and consents to the requested scopes.
 * A public client app registration is sufficient (no client secret needed).
 */
import {
  PublicClientApplication,
  DeviceCodeRequest,
  AuthenticationResult,
  AccountInfo,
  InteractiveRequest,
} from "@azure/msal-node";
import { authConfig } from "./config.js";
import {
  saveTokens,
  loadTokens,
  clearTokens,
  isTokenExpired,
  TokenCache,
} from "./token-store.js";

let msalApp: PublicClientApplication | null = null;

function getMsalApp(): PublicClientApplication {
  if (!msalApp) {
    msalApp = new PublicClientApplication({
      auth: {
        clientId: authConfig.clientId,
        authority: `https://login.microsoftonline.com/${authConfig.tenantId}`,
      },
      cache: {
        // We manage our own cache layer on top of MSAL's in-memory cache
      },
    });
  }
  return msalApp;
}

/**
 * Get a valid access token. Refreshes silently if expired.
 * Triggers Device Code Flow if no tokens are stored.
 */
export async function getAccessToken(
  deviceCodeCallback?: (message: string) => void
): Promise<string> {
  const app = getMsalApp();

  // 1. Try silent refresh from MSAL in-memory cache
  const accounts = await app.getTokenCache().getAllAccounts();
  if (accounts.length > 0) {
    try {
      const result = await app.acquireTokenSilent({
        scopes: authConfig.scopes,
        account: accounts[0],
      });
      if (result?.accessToken) {
        persistResult(result);
        return result.accessToken;
      }
    } catch {
      // Silent refresh failed, fall through
    }
  }

  // 2. Try refresh from our file-based cache
  const cached = loadTokens();
  if (cached && !isTokenExpired(cached)) {
    return cached.accessToken;
  }

  // 3. Try silent refresh using cached account info
  if (cached?.account) {
    try {
      const cacheAccounts = await app.getTokenCache().getAllAccounts();
      const account =
        cacheAccounts.find(
          (a) => a.homeAccountId === cached.account!.homeAccountId
        ) ?? null;

      if (account) {
        const result = await app.acquireTokenSilent({
          scopes: authConfig.scopes,
          account,
        });
        if (result?.accessToken) {
          persistResult(result);
          return result.accessToken;
        }
      }
    } catch {
      // Fall through to interactive flow
    }
  }

  // 4. Device Code Flow — user must authenticate
  return initiateDeviceCodeFlow(deviceCodeCallback);
}

async function initiateDeviceCodeFlow(
  onDeviceCode?: (message: string) => void
): Promise<string> {
  const app = getMsalApp();

  const request: DeviceCodeRequest = {
    scopes: authConfig.scopes,
    deviceCodeCallback: (response) => {
      const message =
        `\n🔐 SharePoint Authentication Required\n` +
        `\nVisit: ${response.verificationUri}\n` +
        `Enter code: ${response.userCode}\n` +
        `\nWaiting for authentication...\n`;

      if (onDeviceCode) {
        onDeviceCode(message);
      } else {
        console.error(message);
      }
    },
  };

  const result = await app.acquireTokenByDeviceCode(request);
  if (!result?.accessToken) {
    throw new Error("Device Code Flow did not return an access token.");
  }

  persistResult(result);
  return result.accessToken;
}

function persistResult(result: AuthenticationResult): void {
  const cache: TokenCache = {
    accessToken: result.accessToken,
    expiresAt: result.expiresOn?.getTime() ?? Date.now() + 3600 * 1000,
    account: result.account
      ? {
          homeAccountId: result.account.homeAccountId,
          username: result.account.username,
          name: result.account.name ?? undefined,
        }
      : undefined,
  };
  saveTokens(cache);
}

export async function logout(): Promise<void> {
  clearTokens();
  msalApp = null;
  console.log("Logged out. Token cache cleared.");
}

export async function getAuthenticatedUser(): Promise<string | null> {
  const cached = loadTokens();
  return cached?.account?.username ?? null;
}
