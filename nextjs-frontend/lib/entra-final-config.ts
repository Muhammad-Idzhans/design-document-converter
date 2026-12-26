import { CacheLookupPolicy, InteractionRequiredAuthError, LogLevel, PublicClientApplication } from "@azure/msal-browser";
import { msalInstance } from "@/lib/msal";

import { collectEntraSnapshot, entraGraphReader, ENTRA_GRAPH_SCOPES, ENTRA_CATEGORIES, EntraAuthorizationError, GraphFailure,
  SECTIONS } from "./entra-graph-collection";

export { ENTRA_CATEGORIES, EntraAuthorizationError };
const GUID = /^[a-f0-9]{8}(?:-[a-f0-9]{4}){3}-[a-f0-9]{12}$/i;

function authorizationError(error: unknown): EntraAuthorizationError {
  const details = error instanceof Error ? error.message : "";
  const code = (error as { errorCode?: string } | null)?.errorCode;
  if (/AADSTS(?:65001|90094)\b/i.test(details) || code === "consent_required") {
    return new EntraAuthorizationError(true,
      "A client-tenant administrator must approve the Microsoft Graph permissions for Document Generator. Retry after approval.");
  }
  if (code === "access_denied" || /AADSTS(?:65004|50105|53003)\b/i.test(details)) {
    return new EntraAuthorizationError(false,
      "Microsoft denied access. Ask the client-tenant administrator to check the app assignment and tenant access policies.");
  }
  if (code === "user_cancelled") {
    return new EntraAuthorizationError(true, "Microsoft 365 authorization was cancelled. You can try again.");
  }
  if (error instanceof InteractionRequiredAuthError) {
    return new EntraAuthorizationError(true,
      "Microsoft 365 requires authorization for this client tenant. A tenant administrator may need to approve the Graph permissions.");
  }
  return new EntraAuthorizationError(false, "Microsoft 365 sign-in failed. Check the client tenant and try again.");
}

async function graphSession(tenant: string, interactive: boolean, signal?: AbortSignal) {
  const account = msalInstance.getActiveAccount();
  if (!account) throw new Error("Reconnect to the client tenant.");
  const request = { scopes: ENTRA_GRAPH_SCOPES, account, authority: "https://login.microsoftonline.com/" + tenant };
  const validate = (result: Awaited<ReturnType<typeof msalInstance.acquireTokenSilent>>) => {
    if (result.tenantId.toLowerCase() !== tenant.toLowerCase()
        || result.account?.localAccountId !== account.localAccountId) {
      throw new Error("Microsoft 365 authorization returned a different client tenant or account.");
    }
    return result.accessToken;
  };
  async function acquire(forceRefresh = false) {
    let result;
    try {
      result = await msalInstance.acquireTokenSilent({ ...request, forceRefresh });
    } catch (error) {
      const failure = authorizationError(error);
      if (!failure.requiresInteraction || !interactive || forceRefresh) throw failure;
      try {
        result = await msalInstance.acquireTokenPopup(request);
      } catch (popupError) {
        throw authorizationError(popupError);
      }
    }
    return validate(result);
  }
  return entraGraphReader(await acquire(), signal, () => acquire(true));
}

export async function getEntraCategories(tenant: string, interactive: boolean) {
  await graphSession(tenant, interactive);
  return ENTRA_CATEGORIES;
}

export const EXCHANGE_CATEGORIES: Readonly<Record<string, string>> = {
  "exchange:mailboxes": "All Mailboxes",
  "exchange:groups": "Groups",
  "exchange:alert-policies": "Alert Policies",
  "exchange:mail-flow": "Mail Flow Settings",
};
export const ALERT_POLICIES_CATEGORY = "exchange:alert-policies";

// Shows Alert Policies in the Exchange Online selector. Display only: the server's default-off
// ALERT_POLICY_COLLECTION_ENABLED switch authorizes the read.
export function localAlertPolicyCollectionEnabled() {
  return hostedM365() || localExchangeEnabled() && process.env.NEXT_PUBLIC_ALERT_POLICY_COLLECTION === "1";
}

export const DEFENDER_CATEGORIES: Readonly<Record<string, string>> = {
  "defender:anti-spam": "Inbound Anti-Spam",
  "defender:connection-filter": "Connection filter policy",
  "defender:outbound-anti-spam": "Anti-Spam outbound policy",
  "defender:anti-phishing": "Anti-Phishing",
  "defender:anti-malware": "Anti Malware",
  "defender:safe-attachments": "Safe Attachments",
  "defender:safe-links": "Safe Links",
  "defender:tenant-allow-block-list": "Tenant Allow/Block List",
  "defender:dkim": "DKIM Configuration",
};

export const PURVIEW_CATEGORIES: Readonly<Record<string, string>> = {
  "purview:sensitivity-labels": "Sensitivity Labels",
  "purview:label-publishing-policies": "Label Publishing Policies",
  "purview:dlp-policies": "Data Loss Prevention Policies",
  "purview:dlp-rules": "DLP Rules",
};

export const PURVIEW_GROUPS: Readonly<Record<string, ReadonlyArray<{ id: string; title: string }>>> = {
  "purview:sensitivity-labels": [
    { id: "general", title: "General Labels" }, { id: "m4d", title: "M4D Labels" },
    { id: "demo", title: "Demo Labels" }, { id: "mdv", title: "MDV Labels" },
    { id: "copilot-workshop", title: "Copilot Workshop Labels" },
    { id: "data-ai", title: "Data AI Labels" },
    { id: "other-tagged", title: "Other Tagged Labels" },
  ],
  "purview:label-publishing-policies": [
    { id: "demo", title: "Demo" }, { id: "mdv", title: "MDV" },
    { id: "data-ai", title: "Data AI" }, { id: "copilot-workshop", title: "Copilot Workshop" },
    { id: "general-other", title: "General / Other" },
  ],
  "purview:dlp-policies": [
    { id: "general", title: "General Policies" }, { id: "dspm-for-ai", title: "DSPM for AI" },
    { id: "m4d", title: "M4D" }, { id: "mdv", title: "MDV" }, { id: "demo", title: "Demo" },
    { id: "data-ai", title: "Data AI" }, { id: "copilot-workshop", title: "Copilot Workshop" },
    { id: "other-tagged", title: "Other Tagged Policies" },
  ],
};

export const purviewGroupKey = (category: string, group: string) => `purview-group:${category}:${group}`;
export const PURVIEW_SHARED_GROUP_IDS = PURVIEW_GROUPS["purview:sensitivity-labels"].map(group => group.id);
export const purviewSharedGroupKey = (group: string) => `purview-group:shared:${group}`;

export function isPurviewCategory(key: unknown) {
  return typeof key === "string" && Object.hasOwn(PURVIEW_CATEGORIES, key);
}

const INTUNE_CATEGORY_IDS = new Set(["intune:device-configuration", "intune:device-compliance", "intune:app-protection"]);
export function isIntuneCategory(key: unknown): key is string {
  return typeof key === "string" && INTUNE_CATEGORY_IDS.has(key);
}

async function acquireIntuneSession(tenant: string, stageC = false) {
  const account = msalInstance.getActiveAccount();
  const oid = account?.idTokenClaims?.oid;
  if (!account || !oid || account.idTokenClaims?.tid?.toLowerCase() !== tenant.toLowerCase()) {
    throw new Error("Reconnect the selected Intune account in the client tenant.");
  }
  let result;
  try {
    result = await msalInstance.acquireTokenSilent({ account,
      authority: `https://login.microsoftonline.com/${tenant}`,
      scopes: ["https://graph.microsoft.com/DeviceManagementConfiguration.Read.All",
        "https://graph.microsoft.com/DeviceManagementApps.Read.All", ...(stageC ? ["https://graph.microsoft.com/User.Read"] : [])],
      forceRefresh: true,
      storeInCache: { accessToken: false, idToken: false, refreshToken: false } });
  } catch (cause) { throw authorizationError(cause); }
  if (result.account?.homeAccountId !== account.homeAccountId || result.tenantId?.toLowerCase() !== tenant.toLowerCase()) {
    throw new Error("The delegated Intune token account did not match the selected account.");
  }
  return { token: result.accessToken, oid };
}

// One-shot SharePoint AllSites.Read feasibility diagnostic (2026-12-14), run manually from the browser console. Request
// shape only: the server-only SHAREPOINT_ACCESS_DIAGNOSTIC switch authorizes it. Normal SharePoint collection stays off.
export function localSharePointDiagnosticEnabled() {
  return process.env.NODE_ENV === "development" && process.env.NEXT_PUBLIC_SHAREPOINT_ACCESS_DIAGNOSTIC === "1"
    && typeof window !== "undefined" && window.location.origin === "http://localhost:3000";
}

// A delegated SharePoint token for the selected Client Tenant Connection account from the existing app registration,
// silent only and never cached; the server checks it and returns sanitized results only.
export async function runSharePointAccessDiagnostic(tenant: string, username: string, adminHost: unknown) {
  if (!localSharePointDiagnosticEnabled()) return { detail: "The SharePoint access diagnostic is disabled." };
  if (typeof adminHost !== "string" || !/^[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?-admin\.sharepoint\.com$/.test(adminHost)) {
    return { detail: "Pass the SharePoint admin host, for example contoso-admin.sharepoint.com." };
  }
  const account = msalInstance.getActiveAccount();
  const oid = account?.idTokenClaims?.oid;
  if (!account || typeof oid !== "string" || oid.toLowerCase() !== account.localAccountId.toLowerCase()
      || account.idTokenClaims?.tid?.toLowerCase() !== tenant.toLowerCase() || account.username !== username) {
    return { detail: "The selected account or tenant could not be verified. Reconnect the Client Tenant Connection." };
  }
  let result;
  try {
    result = await msalInstance.acquireTokenSilent({ account, authority: `https://login.microsoftonline.com/${tenant}`,
      scopes: [`https://${adminHost}/AllSites.Read`], forceRefresh: true,
      storeInCache: { accessToken: false, idToken: false, refreshToken: false } });
  } catch (cause) {
    const failure = cause as { errorCode?: string; subError?: string } | null;
    return { detail: failure?.errorCode === "consent_required" || failure?.subError === "consent_required"
      ? "AllSites.Read has not been approved for the selected tenant. No sign-in window was opened and nothing was read."
      : "The SharePoint token could not be acquired silently. No sign-in window was opened and nothing was read.",
    errorCode: typeof failure?.errorCode === "string" && /^[a-z_]{1,64}$/.test(failure.errorCode) ? failure.errorCode : null };
  }
  if (result.account?.homeAccountId !== account.homeAccountId || result.tenantId?.toLowerCase() !== tenant.toLowerCase()) {
    return { detail: "The SharePoint token account did not match the selected account. Nothing was read." };
  }
  const response = await fetch("/api/m365/sharepoint/access-diagnostic", { method: "POST", cache: "no-store",
    redirect: "error", headers: { "Content-Type": "application/json", "X-SharePoint-Selected-Tenant": tenant,
      "X-SharePoint-Selected-Operator": oid }, body: JSON.stringify({ token: result.accessToken, adminHost }) });
  return { httpStatus: response.status, ...await response.json().catch(() => ({})) };
}

// Dedicated privileged SharePoint diagnostic (2026-12-15), run manually from the browser console. Request shape only:
// the server-only SHAREPOINT_ADMIN_DIAGNOSTIC switch authorizes it. The AllSites.FullControl token never reaches this
// code: the server builds the authorization request, Microsoft Entra posts the one-time code to the server, and the
// server redeems and uses the token. This code only loads Microsoft's tenant-specific authorization URL in a hidden
// frame (prompt=none: no sign-in window) and waits for this origin's callback page to report that a response arrived.
export function localSharePointAdminDiagnosticEnabled() {
  return process.env.NODE_ENV === "development" && process.env.NEXT_PUBLIC_SHAREPOINT_ADMIN_DIAGNOSTIC === "1"
    && typeof window !== "undefined" && window.location.origin === "http://localhost:3000";
}

const SHAREPOINT_ADMIN_ROUTE = "/api/m365/sharepoint/admin-diagnostic";

async function postSharePointAdmin(body: Record<string, string>, headers: Record<string, string> = {}) {
  const response = await fetch(SHAREPOINT_ADMIN_ROUTE, { method: "POST", cache: "no-store", redirect: "error",
    credentials: "same-origin", headers: { "Content-Type": "application/json", ...headers }, body: JSON.stringify(body) });
  return { response, body: await response.json().catch(() => ({})) as Record<string, unknown> };
}

const validSharePointAdminHost = (adminHost: unknown): adminHost is string => typeof adminHost === "string"
  && /^[a-z0-9](?:[a-z0-9-]{0,61}[a-z0-9])?-admin\.sharepoint\.com$/.test(adminHost);
const SHAREPOINT_ADMIN_HOST_HINT = "Pass the SharePoint admin host, for example contoso-admin.sharepoint.com.";

// The selected Client Tenant Connection, checked against MSAL's active account; returns the operator's object ID.
function selectedSharePointAdminOperator(tenant: string, username: string) {
  const account = msalInstance.getActiveAccount();
  const oid = account?.idTokenClaims?.oid;
  if (!account || typeof oid !== "string" || oid.toLowerCase() !== account.localAccountId.toLowerCase()
      || account.idTokenClaims?.tid?.toLowerCase() !== tenant.toLowerCase() || account.username !== username) return null;
  return oid;
}

// Only Microsoft Entra's authorization endpoint for the selected tenant may be loaded.
function sharePointAdminAuthorizationTarget(authorizationUrl: string, tenant: string) {
  const target = new URL(authorizationUrl);
  return target.origin === "https://login.microsoftonline.com"
    && target.pathname.toLowerCase() === `/${tenant.toLowerCase()}/oauth2/v2.0/authorize` ? target : null;
}

// The callback page's message, validated: this application's origin, the fixed type, an allowlisted status, and
// either this request's ID or (a refusal before matching) none. Anything else is ignored.
function sharePointAdminCallbackStatus(origin: string, data: unknown, requestId: string) {
  const message = data as { type?: unknown; requestId?: unknown; status?: unknown } | null;
  if (origin !== window.location.origin || !message || typeof message !== "object"
      || message.type !== "sharepoint-admin-callback") return null;
  const status = message.status === "received" || message.status === "error" ? message.status : "rejected";
  if (message.requestId === requestId) return status;
  // The route refused the response before it could match it to a request, so it names no request.
  return message.requestId === null && status === "rejected" ? "rejected-unmatched" : null;
}

export async function runSharePointAdminDiagnostic(tenant: string, username: string, adminHost: unknown) {
  if (!localSharePointAdminDiagnosticEnabled()) return { detail: "The SharePoint administrative diagnostic is disabled." };
  if (!validSharePointAdminHost(adminHost)) return { detail: SHAREPOINT_ADMIN_HOST_HINT };
  const oid = selectedSharePointAdminOperator(tenant, username);
  if (!oid) return { detail: "The selected account or tenant could not be verified. Reconnect the Client Tenant Connection." };
  const started = await postSharePointAdmin({ action: "start", adminHost },
    { "X-SharePoint-Selected-Tenant": tenant, "X-SharePoint-Selected-Operator": oid });
  const requestId = started.body.requestId;
  const authorizationUrl = started.body.authorizationUrl;
  if (!started.response.ok || typeof requestId !== "string" || typeof authorizationUrl !== "string") {
    return { httpStatus: started.response.status, ...started.body };
  }
  const target = sharePointAdminAuthorizationTarget(authorizationUrl, tenant);
  if (!target) {
    await postSharePointAdmin({ action: "complete", requestId });
    return { detail: "The SharePoint sign-in request was not for the selected tenant. Nothing was read." };
  }
  const frame = document.createElement("iframe");
  frame.hidden = true;
  frame.setAttribute("aria-hidden", "true");
  frame.referrerPolicy = "no-referrer";
  // Sanitized frame observations (2026-12-15): only whether each loaded document belongs to this application's
  // origin; never a URL, parameter or response.
  const loads: SharePointAdminFrameLoad[] = [];
  const startedAt = Date.now();
  const callback = await new Promise<string>(resolve => {
    const finish = (status: string) => {
      window.clearTimeout(timer);
      window.removeEventListener("message", onMessage);
      frame.removeEventListener("load", onLoad);
      resolve(status);
    };
    const onLoad = () => { if (loads.length < 8) loads.push(sharePointAdminFrameDocument(frame)); };
    const onMessage = (event: MessageEvent) => {
      if (event.source !== frame.contentWindow) return;
      const status = sharePointAdminCallbackStatus(event.origin, event.data, requestId);
      if (status) finish(status);
    };
    const timer = window.setTimeout(() => finish("timeout"), 30_000);
    window.addEventListener("message", onMessage);
    frame.addEventListener("load", onLoad);
    frame.src = target.toString();
    document.body.appendChild(frame);
  });
  frame.remove();
  const observed = { loads, elapsedSeconds: Math.round((Date.now() - startedAt) / 100) / 10,
    finding: sharePointAdminFrameFinding(callback, loads) };
  // Always complete: the server consumes the request even after a failure, so nothing stays pending.
  const completed = await postSharePointAdmin({ action: "complete", requestId });
  return { callback, frame: observed, httpStatus: completed.response.status, ...completed.body };
}

type SharePointAdminFrameLoad = "app-origin" | "other-origin";

// Reading the origin of a document from another origin (Microsoft Entra, or a browser error page) throws.
function sharePointAdminFrameDocument(frame: HTMLIFrameElement): SharePointAdminFrameLoad {
  try {
    return frame.contentWindow?.location.origin === window.location.origin ? "app-origin" : "other-origin";
  } catch {
    return "other-origin";
  }
}

// What the hidden frame reached, from the callback outcome and the sequence of loaded documents. The first
// other-origin load is the Microsoft Entra page; what follows tells whether its response reached this application.
export function sharePointAdminFrameFinding(callback: string, loads: readonly SharePointAdminFrameLoad[]) {
  const reported = sharePointAdminCallbackFinding(callback);
  if (reported) return reported;
  const first = loads.indexOf("other-origin");
  if (first < 0) return "microsoft-page-not-loaded";
  const after = loads.slice(first + 1);
  if (!after.length) return "microsoft-page-only";
  return after[after.length - 1] === "app-origin" ? "app-page-without-callback-message" : "left-microsoft-page-not-app";
}

function sharePointAdminCallbackFinding(callback: string) {
  if (callback === "received" || callback === "error") return "callback-received";
  if (callback === "rejected") return "callback-rejected";
  if (callback === "rejected-unmatched") return "callback-rejected-before-matching";
  return null;
}

// Temporary Stage A feasibility diagnostic (owner-approved 2026-12-15), separately enabled and run manually from the
// console; it does not replace the hidden frame and is never used by Generate. The same server-built, prompt=none
// authorization request is loaded in a small window the operator's console command opens, so Microsoft Entra's
// response returns to this origin as a top-level navigation, which the browser's Local Network Access checks on
// frames do not cover. The parent page (and its Client Tenant Connection) never navigates; the code is redeemed and
// the token checked and discarded on the server; this page learns only the sanitized result.
export function localSharePointAdminPopupDiagnosticEnabled() {
  return localSharePointAdminDiagnosticEnabled() && process.env.NEXT_PUBLIC_SHAREPOINT_ADMIN_POPUP_DIAGNOSTIC === "1";
}

const SHAREPOINT_ADMIN_POPUP_CHANNEL = "sharepoint-admin-callback";
const SHAREPOINT_ADMIN_POPUP_POLL_MS = 500;
// After the window is seen closed (or cut off from this page by Cross-Origin-Opener-Policy, which looks the same),
// the callback page still has ten seconds to report on the channel before the run stops.
const SHAREPOINT_ADMIN_POPUP_CLOSED_POLLS = 20;
type SharePointAdminPopupDocument = "app-origin" | "other-origin" | "closed";

export async function runSharePointAdminPopupDiagnostic(tenant: string, username: string, adminHost: unknown,
  ready: () => Promise<unknown> = async () => undefined) {
  if (!localSharePointAdminPopupDiagnosticEnabled()) return { detail: "The SharePoint popup diagnostic is disabled." };
  return runSharePointAdminPopup(tenant, username, adminHost, ready, "token-check");
}

// Stage B administrative feasibility diagnostic (owner-approved for offline implementation 2026-12-15), separately
// enabled and run once from the console. The same popup flow as Stage A, with its own start request; the server records
// the purpose when the request starts, runs the four fixed reads itself, and returns a sanitized summary only. The
// AllSites.FullControl token never reaches this page.
export function localSharePointAdminPopupReadsEnabled() {
  return localSharePointAdminPopupDiagnosticEnabled() && process.env.NEXT_PUBLIC_SHAREPOINT_ADMIN_READS === "1";
}

export async function runSharePointAdminPopupReads(tenant: string, username: string, adminHost: unknown,
  ready: () => Promise<unknown> = async () => undefined) {
  if (!localSharePointAdminPopupReadsEnabled()) return { detail: "SharePoint Stage B administrative reads are disabled." };
  return runSharePointAdminPopup(tenant, username, adminHost, ready, "admin-reads");
}

async function runSharePointAdminPopup(tenant: string, username: string, adminHost: unknown,
  ready: () => Promise<unknown>, purpose: "token-check" | "admin-reads") {
  if (!validSharePointAdminHost(adminHost)) return { detail: SHAREPOINT_ADMIN_HOST_HINT };
  const startBody: Record<string, string> = purpose === "admin-reads"
    ? { action: "start", adminHost, mode: "popup", stage: "admin-reads" } : { action: "start", adminHost, mode: "popup" };
  // Opened first, before anything is awaited, so the console command's user activation is still valid. It starts
  // blank and same-origin; nothing is loaded into it until the server's authorization request has been checked.
  const popup = window.open("about:blank", "_blank", "popup,width=480,height=640");
  if (!popup) {
    return { mode: "popup", callback: "popup-blocked", popup: { documents: [], closedObserved: false, elapsedSeconds: 0,
      finding: "popup-blocked" }, detail: "The browser did not open the diagnostic window. Nothing was requested." };
  }
  const closePopup = () => { try { if (!popup.closed) popup.close(); } catch { /* already closed or cut off */ } };
  // Neither Microsoft Entra nor the callback page in that window can reach back into this page.
  try { popup.opener = null; } catch { /* not reachable: nothing to clear */ }
  await ready();
  const oid = selectedSharePointAdminOperator(tenant, username);
  if (!oid) {
    closePopup();
    return { detail: "The selected account or tenant could not be verified. Reconnect the Client Tenant Connection." };
  }
  const started = await postSharePointAdmin(startBody,
    { "X-SharePoint-Selected-Tenant": tenant, "X-SharePoint-Selected-Operator": oid });
  const requestId = started.body.requestId;
  const authorizationUrl = started.body.authorizationUrl;
  if (!started.response.ok || typeof requestId !== "string" || typeof authorizationUrl !== "string") {
    closePopup();
    return { mode: "popup", httpStatus: started.response.status, ...started.body };
  }
  const target = sharePointAdminAuthorizationTarget(authorizationUrl, tenant);
  if (!target || popup.closed) {
    closePopup();
    await postSharePointAdmin({ action: "complete", requestId });
    return { mode: "popup", detail: target ? "The diagnostic window was closed before the request. Nothing was read."
      : "The SharePoint sign-in request was not for the selected tenant. Nothing was read." };
  }
  // Sanitized observations only: whether the window shows this application's origin, another origin or is closed.
  const documents: SharePointAdminPopupDocument[] = [];
  let closedObserved = false;
  const startedAt = Date.now();
  const callback = await new Promise<string>(resolve => {
    let closedPolls = 0;
    const channel = new BroadcastChannel(SHAREPOINT_ADMIN_POPUP_CHANNEL);
    const finish = (status: string) => {
      window.clearTimeout(timer);
      window.clearInterval(poll);
      channel.onmessage = null;
      channel.close();
      resolve(status);
    };
    channel.onmessage = (event: MessageEvent) => {
      const status = sharePointAdminCallbackStatus(event.origin, event.data, requestId);
      if (status) finish(status);
    };
    const poll = window.setInterval(() => {
      const current = sharePointAdminPopupDocument(popup);
      if (documents.length < 8 && documents[documents.length - 1] !== current) documents.push(current);
      if (current !== "closed") return;
      closedObserved = true;
      closedPolls += 1;
      if (closedPolls >= SHAREPOINT_ADMIN_POPUP_CLOSED_POLLS) finish("popup-closed");
    }, SHAREPOINT_ADMIN_POPUP_POLL_MS);
    const timer = window.setTimeout(() => finish("timeout"), 30_000);
    popup.location.replace(target.toString());
  });
  closePopup();
  const observed = { documents, closedObserved, elapsedSeconds: Math.round((Date.now() - startedAt) / 100) / 10,
    finding: sharePointAdminPopupFinding(callback, documents) };
  // Always complete: the server consumes the request even after a failure, so nothing stays pending.
  const completed = await postSharePointAdmin({ action: "complete", requestId });
  return { mode: "popup", callback, popup: observed, httpStatus: completed.response.status, ...completed.body };
}

function sharePointAdminPopupDocument(popup: Window): SharePointAdminPopupDocument {
  try {
    if (popup.closed) return "closed";
    return popup.location.origin === window.location.origin ? "app-origin" : "other-origin";
  } catch {
    return "other-origin";
  }
}

// What the popup reached, from the callback outcome and the sequence of observed documents (the first is usually the
// blank starting page, which has this application's origin).
export function sharePointAdminPopupFinding(callback: string, documents: readonly SharePointAdminPopupDocument[]) {
  if (callback === "popup-blocked") return "popup-blocked";
  const reported = sharePointAdminCallbackFinding(callback);
  if (reported) return reported;
  const first = documents.indexOf("other-origin");
  if (callback === "popup-closed" || documents[documents.length - 1] === "closed") {
    return first < 0 ? "closed-before-microsoft-page" : "closed-after-microsoft-page";
  }
  if (first < 0) return "microsoft-page-not-loaded";
  return documents[documents.length - 1] === "app-origin" ? "app-page-without-callback-message" : "microsoft-page-only";
}

const TEAMS_CATEGORY_IDS = new Set(["teams:guest-access", "teams:external-access", "teams:messaging-policies",
  "teams:messaging-settings", "teams:meeting-policies"]);
// SharePoint On-Behalf-Of diagnostic (owner-approved for offline implementation 2026-12-16): console only, default off,
// never used by Generate. The Client Tenant Connection's own MSAL client silently obtains a token for the one scope the
// dedicated SharePoint registration exposes, SharePointConfiguration.Collect: this application's API token, not a
// SharePoint token. Only the cached refresh token is used (no access-token cache, no hidden frame, no popup, no
// redirect), and the token is never stored. The server validates it and exchanges it on behalf of the operator; the
// privileged SharePoint token never reaches this page. If silent acquisition fails, nothing is opened or retried.
const SHAREPOINT_COLLECTION_SCOPE = "SharePointConfiguration.Collect";
const SHAREPOINT_OBO_RECONNECT = "Reconnect the Client Tenant Connection, then run this again. No sign-in window was "
  + "opened and nothing was read.";

export function localSharePointOboDiagnosticEnabled() {
  return process.env.NODE_ENV === "development" && process.env.NEXT_PUBLIC_SHAREPOINT_OBO_DIAGNOSTIC === "1"
    && /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(process.env.NEXT_PUBLIC_SHAREPOINT_CLIENT_ID ?? "")
    && typeof window !== "undefined" && window.location.origin === "http://localhost:3000";
}

export function localSharePointOboReadsEnabled() {
  return localSharePointOboDiagnosticEnabled() && process.env.NEXT_PUBLIC_SHAREPOINT_OBO_READS === "1";
}

// The one-shot hidden site list validation (2026-12-16): the same silent API token and route, its own stage. This
// switch only exposes the console function; the server authorizes the run with its own switch.
export function localSharePointSiteListValidationEnabled() {
  return localSharePointOboDiagnosticEnabled() && process.env.NEXT_PUBLIC_SHAREPOINT_SITE_LIST_VALIDATION === "1";
}

export async function runSharePointOboDiagnostic(tenant: string, username: string, adminHost: unknown,
  stage: "token-check" | "admin-reads" | "site-list-validation") {
  const enabled = stage === "admin-reads" ? localSharePointOboReadsEnabled()
    : stage === "site-list-validation" ? localSharePointSiteListValidationEnabled()
      : stage === "token-check" && localSharePointOboDiagnosticEnabled();
  if (!enabled) return { detail: "The SharePoint On-Behalf-Of diagnostic is disabled." };
  if (!validSharePointAdminHost(adminHost)) return { detail: SHAREPOINT_ADMIN_HOST_HINT };
  const account = msalInstance.getActiveAccount();
  const oid = selectedSharePointAdminOperator(tenant, username);
  if (!account || !oid) {
    return { detail: `The selected account or tenant could not be verified. ${SHAREPOINT_OBO_RECONNECT}` };
  }
  let result;
  try {
    result = await msalInstance.acquireTokenSilent({ account, authority: `https://login.microsoftonline.com/${tenant}`,
      scopes: [`api://${process.env.NEXT_PUBLIC_SHAREPOINT_CLIENT_ID}/${SHAREPOINT_COLLECTION_SCOPE}`],
      cacheLookupPolicy: CacheLookupPolicy.RefreshToken,
      storeInCache: { accessToken: false, idToken: false, refreshToken: false } });
  } catch (cause) {
    const failure = cause as { errorCode?: unknown; subError?: unknown; errorMessage?: unknown } | null;
    const code = (value: unknown) => typeof value === "string" && /^[a-z_]{1,64}$/.test(value) ? value : null;
    return { detail: `The SharePoint collection authorization could not be obtained silently. ${SHAREPOINT_OBO_RECONNECT}`,
      errorCode: code(failure?.errorCode), subError: code(failure?.subError),
      aadsts: typeof failure?.errorMessage === "string" ? failure.errorMessage.match(/\bAADSTS\d{5,7}\b/)?.[0] ?? null : null };
  }
  if (result.account?.homeAccountId !== account.homeAccountId || result.tenantId?.toLowerCase() !== tenant.toLowerCase()) {
    return { detail: `The token was issued for a different account or tenant. ${SHAREPOINT_OBO_RECONNECT}` };
  }
  const response = await fetch("/api/m365/sharepoint/obo-diagnostic", { method: "POST", cache: "no-store",
    redirect: "error", credentials: "same-origin", headers: { "Content-Type": "application/json",
      "X-SharePoint-Selected-Tenant": tenant, "X-SharePoint-Selected-Operator": oid },
    body: JSON.stringify({ adminHost, stage, token: result.accessToken }) });
  return { httpStatus: response.status, ...await response.json().catch(() => ({})) as Record<string, unknown> };
}

export function isTeamsCategory(key: unknown): key is string {
  return typeof key === "string" && TEAMS_CATEGORY_IDS.has(key);
}

// Normal SharePoint & OneDrive generation (owner-approved 2026-12-16): the validated On-Behalf-Of path. During Generate
// the Client Tenant Connection silently obtains the same API token as the diagnostic (SharePointConfiguration.Collect,
// refresh token only, nothing stored, no window opened); the server exchanges it on behalf of the operator and runs the
// fixed read-only collection. The privileged SharePoint token never reaches this page.
const SHAREPOINT_CATEGORY_IDS = new Set(["sharepoint:active-sites", "sharepoint:deleted-sites", "sharepoint:sharing",
  "sharepoint:access-control"]);
const SHAREPOINT_RECONNECT = "Reconnect your Client Tenant Connection.";

export function isSharePointCategory(key: unknown): key is string {
  return typeof key === "string" && SHAREPOINT_CATEGORY_IDS.has(key);
}

// UI presentation and request shape only. The server enforces the separate, server-only SHAREPOINT_COLLECTION_ENABLED
// switch and every identity check.
export function localSharePointEnabled() {
  return /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(process.env.NEXT_PUBLIC_SHAREPOINT_CLIENT_ID ?? "")
    && (hostedM365() || process.env.NODE_ENV === "development" && process.env.NEXT_PUBLIC_SHAREPOINT_COLLECTION === "1"
      && typeof window !== "undefined" && window.location.origin === "http://localhost:3000");
}

// These values can report a skipped browser attempt only. They confer no permission and cannot mark a category denied.
const SHAREPOINT_CLIENT_OMISSIONS = ["consent-required", "interaction-required", "silent-session-unavailable",
  "service-temporarily-unavailable", "application-assignment-required"] as const;
type SharePointOmission = typeof SHAREPOINT_CLIENT_OMISSIONS[number];
type SharePointTokenFailure = SharePointOmission | "identity-or-token" | "conditional-access" | "configuration" | "unclassified";
const SAFE_MSAL_CODES = new Set(["consent_required", "interaction_required", "login_required", "no_tokens_found",
  "refresh_token_expired", "temporarily_unavailable", "server_error", "invalid_grant", "access_denied", "invalid_scope",
  "invalid_client", "unauthorized_client", "no_account_error", "post_request_failed", "no_network_connectivity"]);

function msalTokenFailure(cause: unknown) {
  const failure = cause as { errorCode?: unknown; subError?: unknown; errorMessage?: unknown; claims?: unknown } | null;
  const code = typeof failure?.errorCode === "string" && SAFE_MSAL_CODES.has(failure.errorCode) ? failure.errorCode : "other";
  const subcode = typeof failure?.subError === "string" && SAFE_MSAL_CODES.has(failure.subError) ? failure.subError : "other";
  const detail = typeof failure?.errorMessage === "string" ? failure.errorMessage : "";
  const providerCode = detail.match(/\bAADSTS[0-9]{5,8}\b/)?.[0];
  const aadsts = providerCode && /^AADSTS(?:50020|50034|50057|50126|50058|50074|50076|50079|50105|53000|53001|53002|53003|65001|65004|65005|700082|700084|500011|700016)$/.test(providerCode)
    ? providerCode : "other";
  const codes = [code, subcode];
  let reason: SharePointTokenFailure = "unclassified";
  if (/^AADSTS5300[0-3]$/.test(aadsts) || Boolean(failure?.claims)) reason = "conditional-access";
  else if (codes.some(value => ["invalid_scope", "invalid_client", "unauthorized_client"].includes(value))
      || ["AADSTS500011", "AADSTS700016", "AADSTS65005"].includes(aadsts)) reason = "configuration";
  else if (codes.includes("no_account_error") || /^AADSTS(?:50020|50034|50057|50126)$/.test(aadsts)) reason = "identity-or-token";
  else if (providerCode && aadsts === "other") reason = "unclassified";
  else if (codes.includes("consent_required") || ["AADSTS65001", "AADSTS65004"].includes(aadsts)) reason = "consent-required";
  else if (aadsts === "AADSTS50105") reason = "application-assignment-required";
  else if (codes.some(value => ["no_tokens_found", "refresh_token_expired"].includes(value))
      || ["AADSTS700082", "AADSTS700084"].includes(aadsts)) reason = "silent-session-unavailable";
  else if (codes.some(value => ["interaction_required", "login_required"].includes(value))
      || ["AADSTS50058", "AADSTS50074", "AADSTS50076", "AADSTS50079"].includes(aadsts)) reason = "interaction-required";
  else if (codes.includes("invalid_grant")) reason = "identity-or-token";
  else if (codes.includes("access_denied")) reason = "unclassified";
  else if (codes.some(value => ["temporarily_unavailable", "server_error", "post_request_failed", "no_network_connectivity"].includes(value))) {
    reason = "service-temporarily-unavailable";
  }
  return { reason, code, subcode, aadsts };
}

const SHAREPOINT_FAILURE_MESSAGE: Record<SharePointTokenFailure, string> = {
  "consent-required": "SharePoint & OneDrive consent is unavailable for this connection.",
  "interaction-required": "SharePoint & OneDrive requires sign-in. " + SHAREPOINT_RECONNECT,
  "silent-session-unavailable": "SharePoint & OneDrive could not refresh authorization silently. " + SHAREPOINT_RECONNECT,
  "service-temporarily-unavailable": "SharePoint & OneDrive authorization is temporarily unavailable.",
  "application-assignment-required": "SharePoint & OneDrive authorization requires an application assignment.",
  "configuration": "SharePoint & OneDrive could not verify its application registration or scope.",
  "conditional-access": "SharePoint & OneDrive token authorization was blocked by an authentication policy or claims challenge.",
  "identity-or-token": "SharePoint & OneDrive could not verify the account or token. " + SHAREPOINT_RECONNECT,
  "unclassified": "SharePoint & OneDrive: Unable to verify access.",
};

async function acquireSharePointCollectionToken(tenant: string, stageC = false, stage = "silent-acquisition"):
  Promise<{ token: string; oid: string } | { omission: SharePointOmission }> {
  const account = msalInstance.getActiveAccount();
  const oid = account?.idTokenClaims?.oid;
  if (!account || typeof oid !== "string" || (!stageC && oid.toLowerCase() !== account.localAccountId.toLowerCase())
      || account.idTokenClaims?.tid?.toLowerCase() !== tenant.toLowerCase()) {
    if (stageC) console.warn("[m365-sharepoint-token] stage=selection reason=identity-or-token");
    throw new Error(`The selected account or tenant could not be verified for SharePoint & OneDrive. ${SHAREPOINT_RECONNECT}`);
  }
  let result;
  try {
    result = await msalInstance.acquireTokenSilent({ account, authority: `https://login.microsoftonline.com/${tenant}`,
      scopes: [`api://${process.env.NEXT_PUBLIC_SHAREPOINT_CLIENT_ID}/${SHAREPOINT_COLLECTION_SCOPE}`],
      cacheLookupPolicy: CacheLookupPolicy.RefreshToken,
      storeInCache: { accessToken: false, idToken: false, refreshToken: false } });
  } catch (cause) {
    if (stageC) {
      const failure = msalTokenFailure(cause);
      console.warn("[m365-sharepoint-token]", { stage, ...failure });
      const omission = SHAREPOINT_CLIENT_OMISSIONS.find(reason => reason === failure.reason);
      if (omission) return { omission };
      throw new Error(SHAREPOINT_FAILURE_MESSAGE[failure.reason]);
    }
    // Only recognized MSAL/Entra failures inform the recovery message. Never surface the raw response.
    const failure = cause as { errorCode?: unknown; subError?: unknown; errorMessage?: unknown } | null;
    const codes = [failure?.errorCode, failure?.subError];
    const description = typeof failure?.errorMessage === "string" ? failure.errorMessage : "";
    if (codes.includes("consent_required") || /\bAADSTS65001\b/.test(description)) {
      throw new Error("SharePoint & OneDrive needs approval in the connected tenant.");
    }
    if (codes.some(code => typeof code === "string" && ["no_tokens_found", "refresh_token_expired", "no_account_error",
      "login_required", "interaction_required"].includes(code))
        || /\bAADSTS(?:50058|50076|50079|700082)\b/.test(description)) {
      throw new Error(`SharePoint & OneDrive: ${SHAREPOINT_RECONNECT}`);
    }
    if (codes.includes("temporarily_unavailable") || codes.includes("server_error")) {
      throw new Error("SharePoint & OneDrive authorization is temporarily unavailable. Try again later.");
    }
    throw new Error("SharePoint & OneDrive: Unable to verify access.");
  }
  if (result.account?.homeAccountId !== account.homeAccountId || result.tenantId?.toLowerCase() !== tenant.toLowerCase()
      || (stageC && !result.accessToken)
      || (stageC && (result.account.idTokenClaims?.oid?.toLowerCase() !== oid.toLowerCase()
        || result.account.idTokenClaims?.tid?.toLowerCase() !== tenant.toLowerCase()))) {
    if (stageC) {
      console.warn("[m365-sharepoint-token] stage=token-result reason=identity-or-token");
      throw new Error(SHAREPOINT_FAILURE_MESSAGE["identity-or-token"]);
    }
    throw new Error(`The SharePoint & OneDrive authorization was issued for a different account or tenant. ${SHAREPOINT_RECONNECT}`);
  }
  return { token: result.accessToken, oid };
}

// UI presentation only. The server enforces the separate, server-only TEAMS_COLLECTION_ENABLED switch.
export function localTeamsEnabled() {
  return hostedM365() ? TEAMS_CLIENT_ID !== "" : process.env.NODE_ENV === "development" && process.env.NEXT_PUBLIC_TEAMS_COLLECTION === "1"
    && typeof window !== "undefined" && window.location.origin === "http://localhost:3000";
}

// Request shape only: the server-only TEAMS_INTERACTIVE_SIGNIN switch authorizes interactive sign-in and then rejects
// any Teams token. In that mode the operator signs in to Microsoft Teams in a window on this computer during Generate.
function localTeamsInteractiveSignIn() {
  return !hostedM365() && localTeamsEnabled() && process.env.NEXT_PUBLIC_TEAMS_INTERACTIVE_SIGNIN === "1";
}

// Dedicated Teams app registration (owner-approved 2026-12-14): its client ID. The server approves it separately
// (server-only TEAMS_CLIENT_ID); this value only selects which MSAL client the browser uses.
const TEAMS_CLIENT_ID = process.env.NEXT_PUBLIC_TEAMS_CLIENT_ID?.trim() ?? "";
const TEAMS_GRAPH_SCOPES = ["https://graph.microsoft.com/Organization.Read.All", "https://graph.microsoft.com/User.Read"];
const TEAMS_ADMIN_SCOPE = "48ac35b8-9aa8-4d74-927d-1f4a14a0b239/user_impersonation";

// A second MSAL client for the dedicated registration only; the main ARM Login client (lib/msal.ts) is unchanged and
// keeps every other service. It lives for one acquisition, with a memory cache, so no account, token or interaction state
// is shared with the main client, another tenant or a connection check that is still running.
async function dedicatedTeamsClient() {
  const client = new PublicClientApplication({
    auth: { clientId: TEAMS_CLIENT_ID, authority: "https://login.microsoftonline.com/organizations",
      redirectUri: `${window.location.origin}/blank.html` },
    // clearCache also removes MSAL-prefixed keys from temporary storage. Its default
    // sessionStorage contains the main Client Tenant Connection's active selection.
    cache: { cacheLocation: "memoryStorage", temporaryCacheLocation: "memoryStorage" },
    system: { loggerOptions: { logLevel: LogLevel.Error, loggerCallback: () => { }, piiLoggingEnabled: false } },
  });
  await client.initialize();
  return client;
}

// Whether a silent failure can be solved by signing in: Microsoft asks for it, or the hidden frame got no answer (blocked
// third-party cookies). Missing approval, a missing app assignment, an access policy or a wrong account cannot.
function dedicatedTeamsSignInNeeded(cause: unknown) {
  const failure = cause as { errorCode?: string; subError?: string; errorMessage?: string } | null;
  if (dedicatedTeamsConsentMissing(cause)
      || /\bAADSTS(?:50020|50034|50057|50105|50126|53000|53001|53002|53003|65005|500011)\b/.test(failure?.errorMessage ?? "")) return false;
  return ["login_required", "interaction_required", "no_tokens_found", "refresh_token_expired", "monitor_window_timeout"]
    .includes(failure?.errorCode ?? "")
    || /\bAADSTS(?:50058|50074|50076|50079|700082|700084)\b/.test(failure?.errorMessage ?? "");
}

// AADSTS700016: the application does not exist in the tenant yet, because nobody there has approved it.
function dedicatedTeamsConsentMissing(cause: unknown) {
  const failure = cause as { errorCode?: string; subError?: string; errorMessage?: string } | null;
  return failure?.errorCode === "consent_required" || failure?.subError === "consent_required"
    || /\bAADSTS(?:65001|65004|90094|700016)\b/.test(failure?.errorMessage ?? "");
}

const TEAMS_APPROVAL = "An administrator of the client tenant must approve the Microsoft Teams app of Document Generator";
function dedicatedTeamsError(cause: unknown, windowUsed = false) {
  const failure = cause as { errorCode?: string; subError?: string } | null;
  const code = failure?.errorCode ?? "";
  if (dedicatedTeamsConsentMissing(cause)) {
    return Object.assign(new Error(`Microsoft Teams authorization failed. ${TEAMS_APPROVAL}. Then reconnect and try again. `
      + "No configuration was collected."), { cause });
  }
  if (windowUsed) {
    return Object.assign(new Error(["popup_window_error", "empty_window_error"].includes(code)
      ? "Microsoft Teams needs a sign-in window, but the browser blocked it. Select Generate again. If it is blocked "
        + "again, allow pop-up windows for this site. No configuration was collected."
      : code === "user_cancelled"
        ? "The Microsoft Teams sign-in window was closed before sign-in finished. Select Generate again to retry. If "
          + `Microsoft asked for approval: ${TEAMS_APPROVAL}. No configuration was collected.`
        : "Microsoft Teams authorization failed: the sign-in did not complete. Select Generate again to retry. "
          + "No configuration was collected."), { cause });
  }
  const reason = cause instanceof InteractionRequiredAuthError || ["login_required", "interaction_required"].includes(code)
    ? "Microsoft requires an interactive sign-in for the selected account"
    : code === "monitor_window_timeout"
      ? "the silent sign-in timed out; the browser may be blocking Microsoft sign-in cookies for this site"
      : "the silent sign-in failed";
  // The original MSAL failure stays attached (never shown) so the connection check can classify it.
  return Object.assign(new Error(`Microsoft Teams authorization failed: ${reason}. No sign-in window was opened. `
    + "Reconnect the Client Tenant Connection, then try again."), { cause });
}

// Graph and Teams tokens from the dedicated registration for the same account and tenant as the selected Client Tenant
// Connection, acquired silently from the existing Microsoft session. Never a fallback to the main client or to the native
// interactive sign-in. Only with allowWindow (Generate on the hosted site) and only when Microsoft needs interaction, one
// sign-in window of the same client replaces the silent step; its result passes the same checks. Browsers block a window that
// opens long after the click, and a blocked silent step takes ten seconds, so the page remembers which connection needed the
// window (also from the connection check) and then opens it at once.
const teamsSignInNeeded = new Set<string>();
async function acquireDedicatedTeamsTokens(tenant: string, account: NonNullable<ReturnType<typeof msalInstance.getActiveAccount>>,
  oid: string, stageC: boolean, allowWindow: boolean) {
  if (!/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(TEAMS_CLIENT_ID)) {
    throw new Error("The dedicated Microsoft Teams app registration is not configured correctly.");
  }
  const client = await dedicatedTeamsClient();
  const authority = `https://login.microsoftonline.com/${tenant}`;
  const matches = (result: { tenantId?: string; account?: { homeAccountId?: string; localAccountId?: string;
    idTokenClaims?: { oid?: string; tid?: string } } | null }) =>
    result.tenantId?.toLowerCase() === tenant.toLowerCase() && result.account?.homeAccountId === account.homeAccountId
      && (stageC || result.account?.localAccountId?.toLowerCase() === oid.toLowerCase())
      && result.account?.idTokenClaims?.oid?.toLowerCase() === oid.toLowerCase()
      && result.account?.idTokenClaims?.tid?.toLowerCase() === tenant.toLowerCase();
  const connection = `${account.homeAccountId}|${tenant}`;
  let windowUsed = false;
  const signIn = (scopes: string[]) => {
    windowUsed = true;
    return client.acquireTokenPopup({ scopes, authority, loginHint: account.username });
  };
  const orSignIn = (scopes: string[]) => (cause: unknown) => {
    if (dedicatedTeamsSignInNeeded(cause)) teamsSignInNeeded.add(connection);
    if (!allowWindow || windowUsed || !dedicatedTeamsSignInNeeded(cause)) throw cause;
    return signIn(scopes);
  };
  try {
    let graph, teams;
    try {
      graph = await (allowWindow && teamsSignInNeeded.has(connection) ? signIn(TEAMS_GRAPH_SCOPES)
        : client.ssoSilent({ scopes: TEAMS_GRAPH_SCOPES, authority, loginHint: account.username })
          .catch(orSignIn(TEAMS_GRAPH_SCOPES)));
      if (!matches(graph) || !graph.account) throw new Error("account");
      teams = await client.acquireTokenSilent({ account: graph.account, scopes: [TEAMS_ADMIN_SCOPE], authority,
        forceRefresh: true, storeInCache: { accessToken: false, idToken: false, refreshToken: false } })
        .catch(orSignIn([TEAMS_ADMIN_SCOPE]));
      if (!matches(teams)) throw new Error("account");
    } catch (cause) {
      if (cause instanceof Error && cause.message === "account") {
        throw new Error("The dedicated Microsoft Teams sign-in returned a different account or tenant than the selected "
          + "Client Tenant Connection. No configuration was collected.");
      }
      throw dedicatedTeamsError(cause, windowUsed);
    }
    return { graphToken: graph.accessToken, teamsToken: teams.accessToken };
  } finally {
    await client.clearCache().catch(() => { });
  }
}

// Two delegated tokens for the selected Client Tenant Connection account, never cached: Graph with the already
// consented Organization.Read.All and User.Read scopes, and Skype and Teams Tenant Admin API user_impersonation.
async function acquireTeamsSession(tenant: string, allowPopup = true, stageC = false): Promise<{ oid: string; graphToken?: string; teamsToken?: string }> {
  const account = msalInstance.getActiveAccount();
  const oid = account?.idTokenClaims?.oid;
  if (!account || typeof oid !== "string" || (!stageC && oid.toLowerCase() !== account.localAccountId.toLowerCase())
      || account.idTokenClaims?.tid?.toLowerCase() !== tenant.toLowerCase()) {
    throw new Error("Reconnect the selected Microsoft Teams account in the client tenant.");
  }
  // The two modes are exclusive (the server refuses both as well); there is no fallback between them.
  if (localTeamsInteractiveSignIn() && TEAMS_CLIENT_ID) {
    throw new Error("Microsoft Teams sign-in is misconfigured: enable either the dedicated Teams app registration or "
      + "interactive sign-in, not both.");
  }
  // Interactive sign-in: no token is acquired or sent, only the selected account's tenant and object ID, which the
  // server must match to the approved identity before the Microsoft Teams sign-in window opens.
  if (localTeamsInteractiveSignIn()) return { oid };
  if (TEAMS_CLIENT_ID) {
    return { ...await acquireDedicatedTeamsTokens(tenant, account, oid, stageC, allowPopup && hostedM365()), oid };
  }
  const acquire = async (scopes: string[]) => {
    const request = { account, scopes, authority: `https://login.microsoftonline.com/${tenant}`,
      storeInCache: { accessToken: false, idToken: false, refreshToken: false } };
    let result;
    try {
      try {
        result = await msalInstance.acquireTokenSilent({ ...request, forceRefresh: true });
      } catch (cause) {
        if (!allowPopup || !(cause instanceof InteractionRequiredAuthError)
            || cause.errorCode === "consent_required" || cause.subError === "consent_required") throw cause;
        result = await msalInstance.acquireTokenPopup({ ...request, loginHint: account.username });
      }
    } catch (cause) {
      const failure = cause as { errorCode?: string; subError?: string } | null;
      throw new Error(failure?.errorCode === "consent_required" || failure?.subError === "consent_required"
        ? "The selected tenant has not approved delegated Microsoft Teams access."
        : "Microsoft Teams authorization failed for the selected account. Reconnect and try again.");
    }
    if (result.account?.homeAccountId !== account.homeAccountId || result.tenantId?.toLowerCase() !== tenant.toLowerCase()
        || (stageC && (result.account.idTokenClaims?.oid?.toLowerCase() !== oid.toLowerCase()
          || result.account.idTokenClaims?.tid?.toLowerCase() !== tenant.toLowerCase()))) {
      throw new Error("The delegated Microsoft Teams token account did not match the selected account.");
    }
    return result.accessToken;
  };
  const graphToken = await acquire(["https://graph.microsoft.com/Organization.Read.All", "https://graph.microsoft.com/User.Read"]);
  const teamsToken = await acquire(["48ac35b8-9aa8-4d74-927d-1f4a14a0b239/user_impersonation"]);
  return { graphToken, teamsToken, oid };
}

// Stage C connection-time checks: silent only, no sign-in window, tokens never cached. A token result only shows that
// the request can be authorized. It never proves access to configuration, so success leaves the workload unknown.
export async function stageCSharePointAccess(tenant: string): Promise<"denied" | "unknown"> {
  if (!localSharePointEnabled()) return "unknown";
  try {
    // The dedicated API token is discarded here; Generate requests its own.
    const result = await acquireSharePointCollectionToken(tenant, true, "connection-check");
    // AADSTS50105 is Entra's refusal of the application to this account, so SharePoint & OneDrive is unavailable for
    // the connection. Consent, sign-in and temporary failures stay unknown and keep the controlled attempt at Generate.
    return "omission" in result && result.omission === "application-assignment-required" ? "denied" : "unknown";
  } catch { return "unknown"; }
}

export async function stageCIntuneAccessToken(tenant: string) {
  try { return (await acquireIntuneSession(tenant, true)).token; } catch { return null; }
}

// Silent only. Null means no token was issued, so nothing was checked. An account, tenant or scope that does not match the
// selected connection is a failed verification, not unknown access.
export async function stageCExchangeAccess(tenant: string): Promise<{ token: string; headers: Record<string, string> } | "unverified" | null> {
  if (!localExchangeEnabled()) return null;
  try {
    const { token, headers } = await acquireExchangeSession(tenant, false);
    return { token, headers };
  } catch (cause) {
    return cause instanceof Error && /^(The selected tenant has not approved|Exchange authorization failed)/.test(cause.message)
      ? null : "unverified";
  }
}

export async function stageCTeamsAccess(tenant: string): Promise<{ graphToken: string; teamsToken: string } | "denied" | null> {
  if (!localTeamsEnabled() || localTeamsInteractiveSignIn()) return null;
  try {
    const session = await acquireTeamsSession(tenant, false, true);
    return session.graphToken && session.teamsToken ? { graphToken: session.graphToken, teamsToken: session.teamsToken } : null;
  } catch (cause) {
    const failure = cause instanceof Error && cause.cause ? msalTokenFailure(cause.cause) : null;
    if (failure?.reason === "application-assignment-required") {
      console.warn("[m365-teams-token]", { stage: "connection-check", ...failure });
      return "denied";
    }
    return null;
  }
}

export function localPurviewCollectionEnabled() {
  return hostedM365() || localExchangeEnabled() && process.env.NEXT_PUBLIC_PURVIEW_COLLECTION === "1";
}

export function isDefenderCategory(key: unknown) {
  return typeof key === "string" && Object.hasOwn(DEFENDER_CATEGORIES, key);
}

export function localDefenderEnabled() {
  return hostedM365() || localExchangeEnabled() && process.env.NEXT_PUBLIC_DEFENDER_COLLECTION === "1";
}

export function isExchangeCategory(key: unknown) {
  return typeof key === "string" && Object.hasOwn(EXCHANGE_CATEGORIES, key);
}

// The Azure Test site, built with Microsoft 365 collection (see m365-stage-c.ts). The server's own switches decide what may
// be collected there; a category that is switched off is shown as unavailable.
function hostedM365() {
  return process.env.NODE_ENV === "production" && process.env.NEXT_PUBLIC_M365_HOSTED === "1" && typeof window !== "undefined";
}

export function localExchangeEnabled() {
  return hostedM365() || process.env.NODE_ENV === "development" && process.env.NEXT_PUBLIC_EXCHANGE_TOKEN_PROBE === "1"
    && typeof window !== "undefined" && ["localhost", "127.0.0.1"].includes(window.location.hostname);
}

async function acquireExchangeSession(tenant: string, interactive = true,
  selectedAccount?: ReturnType<typeof msalInstance.getActiveAccount>,
  stage: "before token" | "after Teams" | "after Intune" = "before token") {
  // Combined generation acquires other resource tokens first. Keep the account chosen at Generate and compare its
  // actual tenant/operator claims after those acquisitions; MSAL localAccountId is an account-cache key, not an OID.
  const account = selectedAccount === undefined ? msalInstance.getActiveAccount() : selectedAccount;
  const operatorId = account?.idTokenClaims?.oid;
  const accountTenant = account?.idTokenClaims?.tid;
  if (!account) throw new Error("The selected Exchange account is no longer active. No configuration was collected.");
  if (typeof operatorId !== "string" || !GUID.test(operatorId)) {
    throw new Error("The selected Exchange account has no verified operator claim. No configuration was collected.");
  }
  if (typeof accountTenant !== "string" || accountTenant.toLowerCase() !== tenant.toLowerCase()) {
    throw new Error("The selected Exchange tenant does not match the Client Tenant Connection. No configuration was collected.");
  }
  const assertSelection = (candidate: ReturnType<typeof msalInstance.getActiveAccount>,
    step: typeof stage | "after token" | "token result" | "before submission" | "after SharePoint") => {
    const failed = !candidate ? "accountPresent"
      : !account.homeAccountId || candidate.homeAccountId !== account.homeAccountId ? "homeAccountMatch"
      : typeof candidate.idTokenClaims?.oid !== "string" ? "operatorPresent"
      : candidate.idTokenClaims.oid.toLowerCase() !== operatorId.toLowerCase() ? "operatorMatch"
      : typeof candidate.idTokenClaims.tid !== "string" ? "tenantPresent"
      : candidate.idTokenClaims.tid.toLowerCase() !== tenant.toLowerCase() ? "tenantMatch" : null;
    if (failed) throw new Error(`Exchange preflight (${step}) ${failed}=false`);
  };
  assertSelection(msalInstance.getActiveAccount(), stage);
  const request = {
    scopes: ["https://outlook.office365.com/.default"], account,
    authority: "https://login.microsoftonline.com/" + tenant,
    storeInCache: { accessToken: false, idToken: false, refreshToken: false },
  };
  let result;
  try {
    try {
      result = await msalInstance.acquireTokenSilent({ ...request, forceRefresh: true });
    } catch (cause) {
      if (!interactive || !(cause instanceof InteractionRequiredAuthError)
          || cause.errorCode === "consent_required" || cause.subError === "consent_required") throw cause;
      result = await msalInstance.acquireTokenPopup({ ...request, loginHint: account.username });
    }
  } catch (cause) {
    const error = cause as { errorCode?: string; subError?: string } | null;
    throw new Error(error?.errorCode === "consent_required" || error?.subError === "consent_required"
      ? "The selected tenant has not approved delegated Exchange access."
      : "Exchange authorization failed for the selected account. Reconnect and try again.");
  }
  const assertActive = (step: "before submission" | "after SharePoint" = "before submission") =>
    assertSelection(msalInstance.getActiveAccount(), step);
  assertSelection(msalInstance.getActiveAccount(), "after token");
  assertSelection(result.account ?? null, "token result");
  if (result.tenantId.toLowerCase() !== tenant.toLowerCase()
      || !result.accessToken || !result.scopes.some(scope => /(^|\/)Exchange\.Manage$/i.test(scope))) {
    throw new Error("Exchange authorization returned a different account, tenant, or delegated scope.");
  }
  return { token: result.accessToken, assertActive, headers: {
    "X-Exchange-Selected-Tenant": accountTenant, "X-Exchange-Selected-Operator": operatorId,
  } };
}

export function localDefenderPilotEnabled() {
  return localExchangeEnabled() && process.env.NEXT_PUBLIC_DEFENDER_PILOT === "1";
}

export function localPurviewPilotEnabled() {
  return localExchangeEnabled() && (process.env.NEXT_PUBLIC_PURVIEW_PILOT === "1"
    || process.env.NEXT_PUBLIC_PURVIEW_READ_PILOT === "1");
}

export function localPurviewReadPilotEnabled() {
  return localExchangeEnabled() && process.env.NEXT_PUBLIC_PURVIEW_READ_PILOT === "1";
}

export function localPurviewTargetedPilotEnabled() {
  return localPurviewReadPilotEnabled() && process.env.NEXT_PUBLIC_PURVIEW_TARGETED_VALIDATION === "1";
}

export async function runPurviewImportPilot(tenant: string) {
  if (!localPurviewPilotEnabled()) throw new Error("The local Purview import pilot is disabled.");
  const session = await acquireExchangeSession(tenant, false);
  session.assertActive();
  const response = await fetch("/api/m365/exchange/purview-pilot", {
    method: "POST", cache: "no-store", credentials: "same-origin",
    headers: { "Content-Type": "application/json", ...session.headers },
    body: JSON.stringify({ tenant, token: session.token,
      mode: localPurviewTargetedPilotEnabled() ? "targeted" : "standard" }),
  });
  if (!response.ok) {
    const body = await response.json().catch(() => null);
    throw new Error(typeof body?.detail === "string" ? body.detail : "The Purview import pilot failed.");
  }
  session.assertActive();
  return response.json();
}

// Explicitly initiated Purview Property Diagnostic (shared diagnostic panel, Run Diagnostic only). Visible with
// NEXT_PUBLIC_PURVIEW_READ_PILOT=1 unless targeted validation is selected; the server additionally requires
// PURVIEW_COLLECTION_ENABLED=1 and the server-only PURVIEW_DETAIL_SHAPE_PILOT=1. It reuses the selected account's
// silently acquired Exchange token (no popup) and never throws: failures become a sanitized { detail, diagnostic }.
export function localPurviewPropertyDiagnosticEnabled() {
  return localPurviewReadPilotEnabled() && process.env.NEXT_PUBLIC_PURVIEW_TARGETED_VALIDATION !== "1";
}

const DIAGNOSTIC_KEYS = ["stage", "reason", "command", "workerStage", "workerFailure"];
const DIAGNOSTIC_VALUE = /^[A-Za-z0-9_.-]{1,64}$/;

export function sanitizePurviewDiagnostic(value: unknown): Record<string, string> | null {
  if (!value || typeof value !== "object" || Array.isArray(value)) return null;
  const entries = DIAGNOSTIC_KEYS.flatMap(key => {
    const item = (value as Record<string, unknown>)[key];
    return typeof item === "string" && DIAGNOSTIC_VALUE.test(item) ? [[key, item]] : [];
  });
  return entries.some(([key]) => key === "stage") ? Object.fromEntries(entries) : null;
}

export async function runPurviewPropertyDiagnostic(tenant: string): Promise<Record<string, unknown>> {
  if (!localPurviewPropertyDiagnosticEnabled()) {
    return { detail: "The Purview Property Diagnostic is disabled.", diagnostic: { stage: "client", reason: "diagnostic_disabled" } };
  }
  let stage = "token_acquisition";
  try {
    const session = await acquireExchangeSession(tenant, false);
    session.assertActive();
    stage = "request";
    const response = await fetch("/api/m365/exchange/purview-pilot", {
      method: "POST", cache: "no-store", credentials: "same-origin",
      headers: { "Content-Type": "application/json", ...session.headers },
      body: JSON.stringify({ tenant, token: session.token, mode: "property_diagnostic" }),
    });
    stage = "response";
    const body = await response.json().catch(() => null);
    session.assertActive();
    if (response.ok && body && typeof body === "object" && !Array.isArray(body)) return body as Record<string, unknown>;
    return { status: response.status,
      detail: typeof body?.detail === "string" ? body.detail : "The Purview Property Diagnostic failed.",
      diagnostic: sanitizePurviewDiagnostic(body?.diagnostic)
        ?? { stage: "response", reason: response.ok ? "invalid_response" : `http_${response.status}` } };
  } catch (error) {
    const code = (error as { errorCode?: unknown } | null)?.errorCode;
    return { detail: "The Purview Property Diagnostic could not complete.",
      diagnostic: { stage, reason: typeof code === "string" && DIAGNOSTIC_VALUE.test(code) ? code : "client_error" } };
  }
}

// Explicitly initiated Alert Policies diagnostic (local diagnostic panel, Run Diagnostic only). Reuses the selected account's
// silently acquired Exchange token without a popup; the server enforces its own ALERT_POLICY_DIAGNOSTIC switch.
export function localAlertPolicyDiagnosticEnabled() {
  return localExchangeEnabled() && process.env.NEXT_PUBLIC_ALERT_POLICY_DIAGNOSTIC === "1";
}

export async function runAlertPolicyDiagnostic(tenant: string) {
  if (!localAlertPolicyDiagnosticEnabled()) throw new Error("The local Alert Policies diagnostic is disabled.");
  const session = await acquireExchangeSession(tenant, false);
  session.assertActive();
  const response = await fetch("/api/m365/exchange/alert-policy-diagnostic", {
    method: "POST", cache: "no-store", credentials: "same-origin",
    headers: { "Content-Type": "application/json", ...session.headers },
    body: JSON.stringify({ tenant, token: session.token }),
  });
  const body = await response.json().catch(() => null);
  if (!response.ok) throw new Error(typeof body?.detail === "string" ? body.detail : "The Alert Policies diagnostic failed.");
  session.assertActive();
  return body;
}

// Explicitly initiated Groups property diagnostic (local panel, Run Diagnostic only). The Exchange part reuses the
// selected account's silently acquired Exchange token; the server enforces GROUP_PROPERTY_DIAGNOSTIC. The Graph part is one
// v1.0 read of at most 25 groups with the existing Group.ReadBasic.All grant. Both return counts only: no group names,
// addresses or identifiers leave this function.
export function localGroupPropertyDiagnosticEnabled() {
  return localExchangeEnabled() && process.env.NEXT_PUBLIC_GROUP_PROPERTY_DIAGNOSTIC === "1";
}

export const GRAPH_GROUP_DIAGNOSTIC_PATH = "/groups?$select=id,groupTypes,mailEnabled,securityEnabled,isAssignableToRole,"
  + "resourceProvisioningOptions,proxyAddresses&$top=25";
const GRAPH_GROUP_PROPERTIES = ["groupTypes", "mailEnabled", "securityEnabled", "isAssignableToRole",
  "resourceProvisioningOptions", "proxyAddresses"];

export function summarizeGraphGroups(values: unknown) {
  const groups = Array.isArray(values) ? values.slice(0, 25) : [];
  const properties: Record<string, { missing: number; null: number; boolean: number; array: number; other: number;
    trueCount: number }> = {};
  for (const name of GRAPH_GROUP_PROPERTIES) {
    properties[name] = { missing: 0, null: 0, boolean: 0, array: 0, other: 0, trueCount: 0 };
  }
  const groupTypes = { unified: 0, dynamicMembership: 0 };
  const resourceProvisioning = { team: 0, other: 0 };
  const proxyAddresses = { primarySmtp: 0, secondarySmtp: 0, x500: 0, spo: 0, otherPrefix: 0 };
  for (const item of groups) {
    const group = item && typeof item === "object" && !Array.isArray(item) ? item as Record<string, unknown> : {};
    for (const name of GRAPH_GROUP_PROPERTIES) {
      const stats = properties[name];
      if (!(name in group)) stats.missing++;
      else if (group[name] === null) stats.null++;
      else if (typeof group[name] === "boolean") { stats.boolean++; if (group[name] === true) stats.trueCount++; }
      else if (Array.isArray(group[name])) stats.array++;
      else stats.other++;
    }
    const types = Array.isArray(group.groupTypes) ? group.groupTypes : [];
    if (types.includes("Unified")) groupTypes.unified++;
    if (types.includes("DynamicMembership")) groupTypes.dynamicMembership++;
    for (const option of Array.isArray(group.resourceProvisioningOptions) ? group.resourceProvisioningOptions : []) {
      if (option === "Team") resourceProvisioning.team++; else resourceProvisioning.other++;
    }
    for (const address of Array.isArray(group.proxyAddresses) ? group.proxyAddresses : []) {
      const value = typeof address === "string" ? address : "";
      if (value.startsWith("SMTP:")) proxyAddresses.primarySmtp++;
      else if (value.startsWith("smtp:")) proxyAddresses.secondarySmtp++;
      else if (/^x500:/i.test(value)) proxyAddresses.x500++;
      else if (/^spo:/i.test(value)) proxyAddresses.spo++;
      else proxyAddresses.otherPrefix++;
    }
  }
  return { requestLimit: 25, count: groups.length, properties, groupTypes, resourceProvisioning, proxyAddresses };
}

export async function runGroupPropertyDiagnostic(tenant: string) {
  if (!localGroupPropertyDiagnosticEnabled()) throw new Error("The local Groups property diagnostic is disabled.");
  let exchange: unknown;
  try {
    const session = await acquireExchangeSession(tenant, false);
    session.assertActive();
    const response = await fetch("/api/m365/exchange/group-property-diagnostic", {
      method: "POST", cache: "no-store", credentials: "same-origin",
      headers: { "Content-Type": "application/json", ...session.headers },
      body: JSON.stringify({ tenant, token: session.token }),
    });
    const body = await response.json().catch(() => null);
    exchange = response.ok ? body
      : { detail: typeof body?.detail === "string" ? body.detail : "The Exchange Groups diagnostic failed." };
    session.assertActive();
  } catch (error) {
    exchange = { detail: error instanceof Error ? error.message : "The Exchange Groups diagnostic failed." };
  }
  let graph: unknown;
  try {
    const get = await graphSession(tenant, false);
    graph = summarizeGraphGroups((await get(GRAPH_GROUP_DIAGNOSTIC_PATH)).value);
  } catch (error) {
    graph = { detail: error instanceof GraphFailure ? `Graph read: ${error.status}.` : "The Graph group read failed." };
  }
  return { exchange, graph };
}

export async function runDefenderAuthorizationPilot(tenant: string) {
  if (!localDefenderPilotEnabled()) throw new Error("The local Defender authorization pilot is disabled.");
  const session = await acquireExchangeSession(tenant, false);
  session.assertActive();
  const response = await fetch("/api/m365/exchange/defender-pilot", {
    method: "POST", cache: "no-store", credentials: "same-origin",
    headers: { "Content-Type": "application/json", ...session.headers },
    body: JSON.stringify({ tenant, token: session.token }),
  });
  if (!response.ok) {
    const body = await response.json().catch(() => null);
    throw new Error(typeof body?.detail === "string" ? body.detail : "The Defender authorization pilot failed.");
  }
  session.assertActive();
  return response.json();
}

export async function startEntraGeneration(tenant: string, form: FormData, signal: AbortSignal,
  stageCRequest?: (path: string, init: RequestInit) => Promise<Response>) {
  const requested: unknown = JSON.parse(String(form.get("selected")));
  if (!Array.isArray(requested) || !requested.length ||
      !requested.every(key => typeof key === "string") || new Set(requested).size !== requested.length) {
    throw new Error("Choose one or more Microsoft 365 configuration categories to export.");
  }
  const selected = requested.filter((key: string) => !key.startsWith("purview-group:")) as string[];
  const sharePointSelected = selected.some(isSharePointCategory);
  if (stageCRequest && sharePointSelected && !localSharePointEnabled()) {
    console.warn("[m365-sharepoint-token] stage=client-config reason=configuration");
    throw new Error(SHAREPOINT_FAILURE_MESSAGE.configuration);
  }
  if (!selected.length || !selected.every((key) =>
      Object.hasOwn(SECTIONS, key) || isExchangeCategory(key) || isDefenderCategory(key) || isPurviewCategory(key) || isIntuneCategory(key)
      || (isTeamsCategory(key) && localTeamsEnabled()) || (isSharePointCategory(key) && localSharePointEnabled()))) {
    throw new Error("Choose one or more Microsoft 365 configuration categories to export.");
  }
  const groups: string[] = [];
  for (const key of requested as string[]) {
    if (!key.startsWith("purview-group:")) continue;
    const id = key.startsWith("purview-group:shared:") ? key.slice("purview-group:shared:".length) : "";
    if (!selected.some(isPurviewCategory) || !PURVIEW_SHARED_GROUP_IDS.includes(id)) {
      throw new Error("Select valid Microsoft Purview report groups.");
    }
    groups.push(id);
  }
  if (groups.length === PURVIEW_SHARED_GROUP_IDS.length) {
    form.set("selected", JSON.stringify(selected));
  } else {
    form.set("selected", JSON.stringify(requested));
  }
  form.delete("purviewGroups");
  let exchange;
  const exchangeRequested = selected.some(key => isExchangeCategory(key) || isDefenderCategory(key) || isPurviewCategory(key));
  const selectedExchangeAccount = exchangeRequested ? msalInstance.getActiveAccount() : null;
  const teamsSession = () => selected.some(isTeamsCategory)
    ? acquireTeamsSession(tenant, !stageCRequest || hostedM365(), Boolean(stageCRequest)) : null;
  // Hosted: Teams comes first. It may need a sign-in window, which browsers allow only shortly after the click.
  const hostedTeams = hostedM365() ? await teamsSession() : null;
  if (hostedTeams) signal.throwIfAborted();
  const intune = selected.some(isIntuneCategory) ? await acquireIntuneSession(tenant, Boolean(stageCRequest)) : null;
  const teams = hostedTeams ?? await teamsSession();
  if (exchangeRequested) {
    if (!localExchangeEnabled()) throw new Error("Exchange Online collection is available only in the local Windows development environment.");
    if (selected.some(isDefenderCategory) && !localDefenderEnabled()) {
      throw new Error("Microsoft Defender collection is unavailable in this runtime.");
    }
    if (selected.some(isPurviewCategory) && !localPurviewCollectionEnabled()) {
      throw new Error("Microsoft Purview collection awaits the approved local generation test.");
    }
    if (selected.includes(ALERT_POLICIES_CATEGORY) && !localAlertPolicyCollectionEnabled()) {
      throw new Error("Alert Policies collection is unavailable in this runtime.");
    }
    exchange = await acquireExchangeSession(tenant, !stageCRequest, selectedExchangeAccount,
      teams ? "after Teams" : intune ? "after Intune" : "before token");
    signal.throwIfAborted();
  }
  const captured = new Date().toISOString();
  const entra = selected.filter((key) => !isExchangeCategory(key) && !isDefenderCategory(key) && !isPurviewCategory(key)
    && !isIntuneCategory(key) && !isTeamsCategory(key) && !isSharePointCategory(key));
  if (!stageCRequest) {
    const rows = entra.length ? await collectEntraSnapshot(await graphSession(tenant, false, signal), tenant, captured, entra) : [];
    form.set("snapshot", JSON.stringify({ tenant, captured, rows }));
  }
  exchange?.assertActive();
  // Acquired last, just before the request, so the short-lived API token is fresh when the server checks it.
  const sharePointResult = sharePointSelected ? await acquireSharePointCollectionToken(tenant, Boolean(stageCRequest)) : null;
  const sharePoint = sharePointResult && "token" in sharePointResult ? sharePointResult : null;
  const sharePointOmission = sharePointResult && "omission" in sharePointResult ? sharePointResult.omission : null;
  if (sharePointOmission) {
    exchange?.assertActive("after SharePoint");
    signal.throwIfAborted();
    if (selected.every(isSharePointCategory)) throw new Error(SHAREPOINT_FAILURE_MESSAGE[sharePointOmission]);
  }
  let response;
  try {
    if (exchange) form.set("exchangeToken", exchange.token);
    if (intune) form.set("intuneToken", intune.token);
    if (teams?.graphToken && teams.teamsToken) {
      form.set("teamsGraphToken", teams.graphToken);
      form.set("teamsToken", teams.teamsToken);
    }
    if (sharePoint) {
      exchange?.assertActive("after SharePoint");
      form.set("sharePointToken", sharePoint.token);
    }
    response = await (stageCRequest ?? fetch)("/api/m365/entra/generate", { method: "POST", body: form, signal, cache: "no-store",
      headers: { ...(exchange?.headers ?? {}), ...(intune ? { "X-Intune-Selected-Tenant": tenant,
        "X-Intune-Selected-Operator": intune.oid } : {}), ...(teams ? { "X-Teams-Selected-Tenant": tenant,
        "X-Teams-Selected-Operator": teams.oid } : {}), ...(sharePoint ? { "X-SharePoint-Selected-Tenant": tenant,
        "X-SharePoint-Selected-Operator": sharePoint.oid } : {}),
        ...(sharePointOmission ? { "x-m365-sharepoint-omission": "1" } : {}) }, redirect: "error" });
  } finally {
    if (exchange) form.delete("exchangeToken");
    if (intune) form.delete("intuneToken");
    if (teams) { form.delete("teamsGraphToken"); form.delete("teamsToken"); }
    if (sharePoint) form.delete("sharePointToken");
  }
  if (!response.ok) {
    const body = await response.json().catch(() => null);
    if (response.status === 413 && body?.detail !== "The client logo exceeds 5 MB.") {
      const labels = [...new Set(selected)].map((category) => isExchangeCategory(category)
        ? EXCHANGE_CATEGORIES[category] : isDefenderCategory(category)
          ? DEFENDER_CATEGORIES[category] : isPurviewCategory(category)
            ? PURVIEW_CATEGORIES[category] : isIntuneCategory(category) || isTeamsCategory(category)
              || isSharePointCategory(category) ? category
              : SECTIONS[category].label).join(", ");
      // The renderer's own limit messages (per service and combined) name what to change; only the proxy's generic
      // size refusal is replaced by the selected labels.
      if (typeof body?.detail === "string" && body.detail !== "Select a smaller export scope.") throw new Error(body.detail);
      throw new Error(`Entra export cannot be completed: the request for ${labels} exceeds the export payload limit.`);
    }
    throw new Error(typeof body?.detail === "string" ? body.detail : "Microsoft 365 export failed.");
  }
  const task = await response.json();
  if (response.status !== 202 || typeof task?.task_id !== "string" || !/^entra-[a-f0-9]{32}$/.test(task.task_id)) {
    throw new Error("The Entra export did not return a valid generation task.");
  }
  signal.throwIfAborted();
  return task.task_id as string;
}
