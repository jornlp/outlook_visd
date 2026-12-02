import { createNestablePublicClientApplication, InteractionRequiredAuthError } from "@azure/msal-browser";
import { isVisd } from "./outlook.js";

const GRAPH = "https://graph.microsoft.com";
const scopes = ["Mail.ReadBasic"];
let clientPromise;

function getClient() {
  if (!VISD_CONFIG.clientId) throw new Error("The add-in needs a Microsoft Entra application ID.");
  if (!Office.context.requirements.isSetSupported("NestedAppAuth", "1.1")) {
    throw new Error("This Outlook account does not support Microsoft 365 single sign-on for add-ins.");
  }

  clientPromise ??= createNestablePublicClientApplication({
    auth: {
      clientId: VISD_CONFIG.clientId,
      authority: "https://login.microsoftonline.com/" + VISD_CONFIG.tenantId,
    },
  }).catch((error) => {
    clientPromise = undefined;
    throw error;
  });
  return clientPromise;
}

export async function acquireToken(interactive = false) {
  const client = await getClient();
  const loginHint = Office.context.mailbox.userProfile?.emailAddress;
  const request = { scopes, loginHint };
  try {
    return (await client.acquireTokenSilent(request)).accessToken;
  } catch (error) {
    if (!interactive || !(error instanceof InteractionRequiredAuthError)) throw error;
    return (await client.acquireTokenPopup(request)).accessToken;
  }
}

async function graphGet(url, accessToken) {
  // Pagination URLs come from Graph. Restrict where the bearer token can go.
  const endpoint = new URL(url, GRAPH);
  if (endpoint.origin !== GRAPH) throw new Error("Unexpected Microsoft Graph URL.");

  const controller = new AbortController();
  const timeout = setTimeout(() => controller.abort(), 8000);
  try {
    const response = await fetch(endpoint.href, {
      headers: { Authorization: "Bearer " + accessToken },
      signal: controller.signal,
      redirect: "error",
    });
    if (!response.ok) throw new Error("Microsoft Graph returned HTTP " + response.status + ".");
    return await response.json();
  } finally {
    clearTimeout(timeout);
  }
}

export async function originalHasVisd(messageId, token) {
  const query = new URLSearchParams({
    "$filter": "internetMessageId eq '" + messageId.replace(/'/g, "''") + "'",
    "$select": "categories",
    "$top": "50",
  });
  const result = await graphGet("/v1.0/me/messages?" + query, token);

  // Copies can share an Internet Message-ID. Apply VISD only when every match agrees.
  return Array.isArray(result.value) && result.value.length > 0 &&
    !result["@odata.nextLink"] &&
    result.value.every((message) => message.categories?.some(isVisd));
}
