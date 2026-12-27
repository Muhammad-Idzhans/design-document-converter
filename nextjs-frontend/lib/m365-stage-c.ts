import { getSession } from "next-auth/react";
﻿import { ensureMsalInitialized, msalInstance } from "@/lib/msal";
import { ENTRA_GRAPH_SCOPES, SECTIONS } from "./entra-graph-collection";

const GRAPH_USER = "https://graph.microsoft.com/User.Read";

export function stageCEnabled() {
  return hostedM365() || process.env.NODE_ENV === "development" && process.env.NEXT_PUBLIC_M365_STAGE_C === "1";
}

// The Azure Test site, built with Microsoft 365 collection. The server decides separately what may be collected.
function hostedM365() {
  return process.env.NODE_ENV === "production" && process.env.NEXT_PUBLIC_M365_HOSTED === "1";
}

const CONNECTION = "/api/m365/entra/connection";

export async function beginStageCConnection(): Promise<{ nonce: string }> {
  const requestChallenge = () => fetch(CONNECTION, { method: "POST", cache: "no-store", redirect: "error" });
  let response = await requestChallenge();
  if (response.status === 401 && (await response.json()).code === "session-refresh-required") {
    // Only NextAuth can migrate the encrypted session cookie. Retry once with its refreshed cookie.
    await getSession({ broadcast: false });
    response = await requestChallenge();
  }
  if (!response.ok) throw new Error("Sign in again and reconnect to verify Microsoft 365 access.");
  return response.json();
}

export async function finishStageCConnection(account: NonNullable<ReturnType<typeof msalInstance.getActiveAccount>>,
  tenant: string, idToken: string) {
  const operator = account.idTokenClaims?.oid?.toLowerCase();
  if (!operator || account.idTokenClaims?.tid?.toLowerCase() !== tenant || !idToken) return false;
  const delegated = await msalInstance.acquireTokenSilent({
    account, authority: "https://login.microsoftonline.com/" + tenant, scopes: [GRAPH_USER], forceRefresh: true,
    storeInCache: { accessToken: false, refreshToken: false, idToken: false },
  });
  if (delegated.account?.homeAccountId !== account.homeAccountId || delegated.tenantId.toLowerCase() !== tenant
      || delegated.account.idTokenClaims?.oid?.toLowerCase() !== operator || !delegated.accessToken) return false;
  const response = await fetch(CONNECTION, { method: "PUT", cache: "no-store", redirect: "error",
    headers: { "Content-Type": "application/json", "X-M365-Graph-Token": delegated.accessToken },
    body: JSON.stringify({ idToken }),
  });
  return response.ok;
}

export async function revokeStageCConnection() {
  const response = await fetch(CONNECTION, { method: "DELETE", cache: "no-store", redirect: "error" });
  return response.ok || response.status === 401;
}

function unavailable(status: number, detail: string) {
  return Response.json({ detail }, { status });
}

export async function fetchM365Task(path: string, init?: RequestInit) {
  if (!stageCEnabled()) return fetch(path, init);
  const url = new URL(path, window.location.origin);
  if (url.origin !== window.location.origin || !url.pathname.startsWith("/api/m365/entra/")) {
    throw new Error("Unable to verify access.");
  }
  // Without a connection the hosted site still opens saved documents, and the user's from before connections were verified.
  const reconnect = () => hostedM365() && url.pathname.startsWith("/api/m365/entra/tasks") && !init?.signal?.aborted
    ? fetch(url, { ...init, cache: "no-store", credentials: "same-origin", redirect: "error" })
    : unavailable(401, "Reconnect your Client Tenant Connection.");
  const headers = new Headers(init?.headers);
  try {
    await ensureMsalInitialized();
    const account = msalInstance.getActiveAccount();
    const tenant = account?.idTokenClaims?.tid;
    const operator = account?.idTokenClaims?.oid;
    if (!account || !tenant || !operator) return reconnect();
    const matches = (candidate: typeof account | null | undefined) => candidate?.homeAccountId === account.homeAccountId
      && candidate.idTokenClaims?.tid?.toLowerCase() === tenant.toLowerCase()
      && candidate.idTokenClaims?.oid?.toLowerCase() === operator.toLowerCase();
    const selected = url.pathname.endsWith("/generate") && init?.body instanceof FormData
      ? JSON.parse(String(init.body.get("selected"))) as string[] : [];
    const settings = { account, authority: "https://login.microsoftonline.com/" + tenant, forceRefresh: true,
      storeInCache: { accessToken: false, refreshToken: false, idToken: false } };
    let result;
    if (selected.some(key => Object.hasOwn(SECTIONS, key))) {
      result = await msalInstance.acquireTokenSilent({ ...settings, scopes: [GRAPH_USER, ...ENTRA_GRAPH_SCOPES] });
    } else if (url.pathname.endsWith("/access")) {
      result = await msalInstance.acquireTokenSilent({ ...settings,
        scopes: [GRAPH_USER, "https://graph.microsoft.com/Policy.Read.All"] }).catch(() =>
        msalInstance.acquireTokenSilent({ ...settings, scopes: [GRAPH_USER] }));
    } else {
      result = await msalInstance.acquireTokenSilent({ ...settings, scopes: [GRAPH_USER] });
    }
    if (!matches(result.account) || !matches(msalInstance.getActiveAccount())
        || result.tenantId.toLowerCase() !== tenant.toLowerCase() || !result.accessToken) {
      return unavailable(403, "Unable to verify access.");
    }
    headers.set("X-M365-Graph-Token", result.accessToken);
    init?.signal?.throwIfAborted();
  } catch {
    return reconnect();
  }
  return fetch(url, { ...init, headers, cache: "no-store", credentials: "same-origin", redirect: "error" });
}

const GENERATE = "/api/m365/entra/generate";
const POLL_MS = 3000;

// App Service ends a request after about four minutes, so the hosted site collects in the background and this waits for the
// result, which has the same status and body as the direct request. Leaving the page cancels the collection.
async function generateInBackground(init: RequestInit) {
  const headers = new Headers(init.headers);
  headers.set("X-M365-Background", "1");
  const started = await fetchM365Task(GENERATE, { ...init, headers });
  if (!started.ok) return started;
  const job = GENERATE + "/" + encodeURIComponent((await started.json()).job_id);
  const signal = init.signal ?? undefined;
  let failures = 0;
  try {
    for (;;) {
      await new Promise(resolve => setTimeout(resolve, POLL_MS));
      signal?.throwIfAborted();
      const response = await fetch(job, { cache: "no-store", redirect: "error", signal }).catch(() => null);
      signal?.throwIfAborted();
      if (response?.status === 404) {
        return unavailable(502, "The collection ended because the server restarted or the client tenant connection changed. No report was created. Generate again.");
      }
      // A short interruption does not stop the collection; the server cancels it when nobody asks for two minutes.
      if (!response?.ok) {
        if (++failures > 20) return unavailable(502, "The connection to the server was lost. No report was opened.");
        continue;
      }
      failures = 0;
      const result = await response.json();
      if (result.state === "done") return Response.json(result.body, { status: result.status });
    }
  } catch (cause) {
    if (signal?.aborted) void fetch(job, { method: "DELETE", keepalive: true }).catch(() => {});
    throw cause;
  }
}

export async function startStageCGeneration(tenant: string, form: FormData, signal: AbortSignal) {
  await ensureMsalInitialized();
  const selected = msalInstance.getActiveAccount();
  const operator = selected?.idTokenClaims?.oid?.toLowerCase();
  if (!selected || !operator || selected.idTokenClaims?.tid?.toLowerCase() !== tenant.toLowerCase()) {
    throw new Error("Reconnect your Client Tenant Connection.");
  }
  const { startEntraGeneration } = await import("./entra-final-config");
  return startEntraGeneration(tenant, form, signal, (path, init) => {
    const active = msalInstance.getActiveAccount();
    if (active?.homeAccountId !== selected.homeAccountId || active?.idTokenClaims?.oid?.toLowerCase() !== operator
        || active?.idTokenClaims?.tid?.toLowerCase() !== tenant.toLowerCase()) {
      throw new Error("The selected account or tenant changed. Restart the export.");
    }
    return hostedM365() && path === GENERATE ? generateInBackground(init) : fetchM365Task(path, init);
  });
}
