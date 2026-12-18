import {
  PublicClientApplication,
  InteractionRequiredAuthError,
  type AccountInfo,
} from '@azure/msal-browser';
import type { AppConfig } from './config';

/**
 * Delegated Microsoft Graph permissions — read-only, least privilege for this app:
 *  - User.Read        sign the employee in and show their name
 *  - Files.Read.All   read files the employee can already access (incl. folders shared with them)
 *  - Sites.Read.All   resolve SharePoint / OneDrive site addresses to document libraries
 * Delegated permissions mean Graph only ever returns what the signed-in employee is allowed to see.
 */
export const GRAPH_SCOPES = ['User.Read', 'Files.Read.All', 'Sites.Read.All'];

let pca: PublicClientApplication | null = null;

export async function initAuth(cfg: AppConfig): Promise<AccountInfo | null> {
  pca = new PublicClientApplication({
    auth: {
      clientId: cfg.clientId,
      authority: `https://login.microsoftonline.com/${cfg.tenantId}`,
      redirectUri: cfg.redirectUri,
      postLogoutRedirectUri: cfg.redirectUri,
    },
    // Tokens live only for this browser tab session.
    cache: { cacheLocation: 'sessionStorage' },
  });
  await pca.initialize();
  const result = await pca.handleRedirectPromise();
  if (result?.account) pca.setActiveAccount(result.account);
  const account = pca.getActiveAccount() ?? pca.getAllAccounts()[0] ?? null;
  if (account) pca.setActiveAccount(account);
  return account;
}

/** Sends the employee to the official Microsoft 365 sign-in page. Passwords never touch this app. */
export async function signIn(): Promise<void> {
  if (!pca) throw new Error('Authentication is not initialised');
  await pca.loginRedirect({ scopes: GRAPH_SCOPES, prompt: 'select_account' });
}

export async function signOut(): Promise<void> {
  if (!pca) return;
  await pca.logoutRedirect({ account: pca.getActiveAccount() ?? undefined });
}

export async function getGraphToken(): Promise<string> {
  if (!pca) throw new Error('Authentication is not initialised');
  const account = pca.getActiveAccount();
  if (!account) throw new Error('Please sign in first');
  try {
    const r = await pca.acquireTokenSilent({ scopes: GRAPH_SCOPES, account });
    return r.accessToken;
  } catch (e) {
    if (e instanceof InteractionRequiredAuthError) {
      await pca.acquireTokenRedirect({ scopes: GRAPH_SCOPES, account });
      return new Promise(() => {}); // page is navigating away
    }
    throw e;
  }
}
