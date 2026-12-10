import {
  InteractionRequiredAuthError,
  PublicClientApplication,
  type AccountInfo,
} from "@azure/msal-browser";

const CLIENT_ID = "ffb848e7-609d-4d88-895e-efccbea5727b";
const TENANT_ID = "d20c5d46-7e16-4fe4-95fa-7fdccd578178";
export const SP_ORIGIN = "https://dycotrade.sharepoint.com";
const SP_SCOPES = [`${SP_ORIGIN}/AllSites.Write`];
const GRAPH_SCOPES = ["User.Read"];

export const APP_CLIENT_ID = CLIENT_ID;

const msal = new PublicClientApplication({
  auth: {
    clientId: CLIENT_ID,
    authority: `https://login.microsoftonline.com/${TENANT_ID}`,
    redirectUri: window.location.origin + import.meta.env.BASE_URL,
  },
});

let ready: Promise<void> | undefined;
function init(): Promise<void> {
  ready ??= msal
    .initialize()
    .then(() => msal.handleRedirectPromise())
    .then((result) => {
      if (result?.account) msal.setActiveAccount(result.account);
    });
  return ready;
}

/** Redirects to Microsoft sign-in when needed; resolves once a token for SharePoint and Graph is available. */
export async function ensureSignedIn(): Promise<void> {
  await init();
  const account = msal.getActiveAccount() ?? msal.getAllAccounts()[0];
  if (!account) {
    await msal.loginRedirect({ scopes: GRAPH_SCOPES });
    return new Promise(() => {});
  }
  msal.setActiveAccount(account);
  await Promise.all([acquire(SP_SCOPES), acquire(GRAPH_SCOPES)]);
}

/** The signed-in account; only valid after ensureSignedIn has resolved. */
export function getAccount(): AccountInfo {
  const account = msal.getActiveAccount();
  if (!account) throw new Error("Je bent niet aangemeld.");
  return account;
}

export function getAccessToken(resource: "sharepoint" | "graph"): Promise<string> {
  return acquire(resource === "graph" ? GRAPH_SCOPES : SP_SCOPES);
}

async function acquire(scopes: string[]): Promise<string> {
  await init();
  const account = getAccount();
  try {
    const result = await msal.acquireTokenSilent({ scopes, account });
    return result.accessToken;
  } catch (error) {
    if (error instanceof InteractionRequiredAuthError) {
      await msal.acquireTokenRedirect({ scopes, account });
      return new Promise(() => {});
    }
    throw error;
  }
}
