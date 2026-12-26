import { randomBytes } from "node:crypto";
import { getToken } from "next-auth/jwt";
import { NextRequest } from "next/server";
import { ADMIN_APP_ORIGIN, ADMIN_BINDING_COOKIE, ADMIN_DIAGNOSTIC_PATH, ADMIN_REQUEST_TTL_MS, adminConfiguration,
  completeAdminAuthentication, ENTRA_AUTHORITY, receiveAdminCallback, sharePointAdminDiagnosticEnabled,
  sharePointAdminPopupDiagnosticEnabled, sharePointAdminReadsAttemptUsed, sharePointAdminReadsEnabled,
  sharePointAdminStageBEnabled, startAdminAuthentication } from "../admin-auth";
import type { AdminRequestMode, AdminRequestPurpose } from "../admin-auth";
import { runSharePointWorker, sameGuid, sanitizeSharePointResult } from "../diagnostic";

export const runtime = "nodejs";
export const dynamic = "force-dynamic";
const HEADERS = { "Cache-Control": "no-store" };
const MAX_JSON = 2_000;
const MAX_FORM = 16_000;
const COOKIE = `Path=${ADMIN_DIAGNOSTIC_PATH}; HttpOnly; SameSite=Strict`;
const APP_HOST = new URL(ADMIN_APP_ORIGIN).host;

function fail(status: number, detail: string, extra: Record<string, unknown> = {}) {
  return Response.json({ detail, ...extra }, { status, headers: HEADERS });
}

// Dedicated privileged SharePoint diagnostic (owner-approved 2026-12-15), started manually from the browser console,
// never from the UI. Stage A: dedicated authentication and token validation only; PowerShell runs only to sign the
// certificate client assertion, and the SharePoint collection worker is not started. A temporary popup mode
// (SHAREPOINT_ADMIN_POPUP_DIAGNOSTIC) runs Stage A in an operator-opened window instead of the hidden frame. Stage B:
// the four fixed administrative reads, through the popup only, with both the popup and the SHAREPOINT_ADMIN_READS
// switches, once per server start; while the reads switch is set, Stage A is refused. Generates nothing; normal
// SharePoint collection stays disabled. This URL is also the registered Web redirect URI.
export async function POST(request: NextRequest) {
  // Local development only: the server must be reached as http://localhost:3000 (2026-12-15).
  if (!sharePointAdminDiagnosticEnabled() || request.headers.get("host") !== APP_HOST) return fail(404, "Not found.");
  const type = request.headers.get("content-type") ?? "";
  if (type.startsWith("application/x-www-form-urlencoded")) return authorizationResponse(request);
  if (type.startsWith("application/json")) return diagnosticRequest(request);
  return fail(400, "Submit a valid request.");
}

// Microsoft Entra's form_post into the hidden frame: a cross-site POST without the session cookie. It is accepted only
// for a known request (checked in receiveAdminCallback), redirects nowhere, echoes nothing it received, and can only be
// framed by this application. The page tells the parent frame, on this origin only, that a response arrived. With the
// separate popup diagnostic switch, a top-level document response (the operator-opened popup) is also accepted, and
// only for a popup request (checked in receiveAdminCallback); its page reports on this origin's broadcast channel.
async function authorizationResponse(request: NextRequest) {
  const origin = request.headers.get("origin");
  const destination = request.headers.get("sec-fetch-dest");
  const requestClass = callbackRequestClass(request);
  const delivery: AdminRequestMode = destination === "document" ? "popup" : "frame";
  // Every callback is logged, including those refused before matching (2026-12-15): fixed classes only, never a
  // header value, parameter, code or state.
  const log = (fields: Record<string, unknown>) =>
    console.warn(`[sharepoint-admin-callback] ${JSON.stringify({ ...fields, request: requestClass })}`);
  const destinationAllowed = destination === null || destination === "iframe"
    || (destination === "document" && sharePointAdminPopupDiagnosticEnabled());
  if (request.headers.has("authorization") || (origin !== null && origin !== ENTRA_AUTHORITY && origin !== "null")
      || !destinationAllowed) {
    log({ status: "rejected", reason: "request-headers", error: null, aadsts: null });
    return callbackPage(null, "rejected", 403, delivery);
  }
  const text = await request.text().catch(() => "");
  if (!text || text.length > MAX_FORM) {
    log({ status: "rejected", reason: text ? "oversized-body" : "empty-body", error: null, aadsts: null });
    return callbackPage(null, "rejected", 400, delivery);
  }
  const outcome = receiveAdminCallback(new URLSearchParams(text), { destination });
  log({ status: outcome.status, reason: outcome.reason, error: outcome.error, aadsts: outcome.aadsts });
  return callbackPage(outcome.requestId, outcome.status, 200, delivery);
}

const FETCH_DESTINATIONS = new Set(["iframe", "frame", "document", "empty"]);
const FETCH_SITES = new Set(["cross-site", "same-site", "same-origin", "none"]);

// How the callback request arrived, as fixed classes: whether Microsoft Entra's origin sent it, into a frame or a
// top-level document, cross-site or not. Unexpected values are reported as "other", never echoed.
function callbackRequestClass(request: NextRequest) {
  const origin = request.headers.get("origin");
  const destination = request.headers.get("sec-fetch-dest");
  const site = request.headers.get("sec-fetch-site");
  return {
    origin: origin === null ? "absent" : origin === ENTRA_AUTHORITY ? "entra" : origin === "null" ? "opaque"
      : origin === ADMIN_APP_ORIGIN ? "app" : "other",
    fetchDest: destination === null ? "absent" : FETCH_DESTINATIONS.has(destination) ? destination : "other",
    fetchSite: site === null ? "absent" : FETCH_SITES.has(site) ? site : "other",
    authorizationHeader: request.headers.has("authorization"),
  };
}

// The channel the popup's callback page reports on. A broadcast channel reaches only documents of this origin in the
// same browser storage partition, and still works when Cross-Origin-Opener-Policy has severed the popup from its opener.
const POPUP_CHANNEL = "sharepoint-admin-callback";

function callbackPage(requestId: string | null, status: string, httpStatus: number, delivery: AdminRequestMode) {
  const nonce = randomBytes(16).toString("base64");
  const message = JSON.stringify({ type: "sharepoint-admin-callback", requestId, status }).replace(/</g, "\\u003c");
  // The popup page reports once, then closes itself; it shows only fixed text.
  const script = delivery === "popup"
    ? `try { const channel = new BroadcastChannel(${JSON.stringify(POPUP_CHANNEL)}); channel.postMessage(${message}); `
      + "channel.close(); } catch (error) {} setTimeout(function () { window.close(); }, 250);"
    : `window.parent.postMessage(${message}, ${JSON.stringify(ADMIN_APP_ORIGIN)});`;
  const text = delivery === "popup" ? "<p>Document Generator: this window can be closed.</p>" : "";
  const html = `<!DOCTYPE html><html><head><meta charset="utf-8"><title>Document Generator</title></head><body>`
    + `${text}<script nonce="${nonce}">${script}</script></body></html>`;
  return new Response(html, { status: httpStatus, headers: { ...HEADERS, "Content-Type": "text/html; charset=utf-8",
    "Content-Security-Policy": `default-src 'none'; script-src 'nonce-${nonce}'; base-uri 'none'; form-action 'none'; `
      + "frame-ancestors 'self'",
    "Referrer-Policy": "no-referrer", "X-Content-Type-Options": "nosniff" } });
}

function cookieValue(header: string | null, name: string) {
  for (const part of (header ?? "").split(";")) {
    const [key, ...rest] = part.trim().split("=");
    if (key === name) return rest.join("=") || null;
  }
  return null;
}

async function diagnosticRequest(request: NextRequest) {
  const fetchSite = request.headers.get("sec-fetch-site");
  const origin = request.headers.get("origin");
  if (request.headers.has("authorization") || (fetchSite && fetchSite !== "same-origin")
      || (origin && origin !== ADMIN_APP_ORIGIN)) {
    return fail(403, "Use the signed-in Document Generator.");
  }
  const secret = process.env.NEXTAUTH_SECRET;
  if (!secret) return fail(503, "The diagnostic is not configured.");
  const session = await getToken({ req: request, secret });
  if (!session?.sub) return fail(401, "Sign in to Document Generator.");
  const text = await request.text().catch(() => "");
  if (!text || text.length > MAX_JSON) return fail(400, "Submit a valid request.");
  let body: unknown;
  try { body = JSON.parse(text); } catch { return fail(400, "Submit a valid request."); }
  const fields = body && typeof body === "object" && !Array.isArray(body) ? body as Record<string, unknown> : null;
  const keys = fields ? Object.keys(fields).sort().join(",") : "";
  if (fields?.action === "start" && keys === "action,adminHost" && typeof fields.adminHost === "string") {
    return start(request, session.sub, fields.adminHost, "frame", "token-check");
  }
  if (fields?.action === "start" && keys === "action,adminHost,mode" && fields.mode === "popup"
      && typeof fields.adminHost === "string") {
    return start(request, session.sub, fields.adminHost, "popup", "token-check");
  }
  // Stage B: its own exact body. The purpose is recorded on the server here; completion carries only the request ID.
  if (fields?.action === "start" && keys === "action,adminHost,mode,stage" && fields.mode === "popup"
      && fields.stage === "admin-reads" && typeof fields.adminHost === "string") {
    return start(request, session.sub, fields.adminHost, "popup", "admin-reads");
  }
  if (fields?.action === "complete" && keys === "action,requestId" && typeof fields.requestId === "string") {
    return complete(request, session.sub, fields.requestId);
  }
  return fail(400, "Submit a valid request.");
}

// The server's switches allow exactly one kind of request at a time: Stage A (frame, or popup with its switch) while
// the reads switch is unset, or Stage B (popup and reads switches both set). The reads switch without the popup switch
// is a conflict, and every request is refused.
function switchChecks(mode: AdminRequestMode, purpose: AdminRequestPurpose): Record<string, boolean> {
  const popupDiagnosticEnabled = sharePointAdminPopupDiagnosticEnabled();
  const readsEnabled = sharePointAdminReadsEnabled();
  if (purpose === "admin-reads") return { popupDiagnosticEnabled, readsEnabled };
  if (mode === "popup") return { popupDiagnosticEnabled, readsDisabled: !readsEnabled };
  return { readsDisabled: !readsEnabled };
}

function start(request: NextRequest, session: string, adminHost: string, mode: AdminRequestMode,
  purpose: AdminRequestPurpose) {
  const switches = switchChecks(mode, purpose);
  if (Object.values(switches).some(value => !value)) {
    console.warn(`[sharepoint-admin-auth] ${JSON.stringify({ outcome: "rejected",
      stage: purpose === "admin-reads" ? "stage-b-switches" : mode === "popup" ? "popup-mode" : "frame-mode",
      checks: switches })}`);
    return fail(403, purpose === "admin-reads" ? "SharePoint Stage B administrative reads are not enabled."
      : mode === "popup" ? "The SharePoint popup diagnostic is not enabled for Stage A."
        : "The hidden-frame diagnostic is Stage A only and is refused while SharePoint administrative reads are enabled.",
    { checks: switches });
  }
  const { checks, config } = adminConfiguration();
  if (!config) {
    console.warn(`[sharepoint-admin-auth] ${JSON.stringify({ outcome: "rejected", stage: "server-config", checks })}`);
    return fail(503, "The SharePoint administrative diagnostic is not configured.", { checks });
  }
  // The browser's selected Client Tenant Connection must equal the approved, server-side identity; it is compared,
  // never trusted.
  const binding = { selectedTenantApproved: sameGuid(request.headers.get("x-sharepoint-selected-tenant"), config.tenant),
    selectedOperatorApproved: sameGuid(request.headers.get("x-sharepoint-selected-operator"), config.operator),
    adminHostApproved: adminHost.toLowerCase() === config.adminHost };
  if (Object.values(binding).some(value => !value)) {
    console.warn(`[sharepoint-admin-auth] ${JSON.stringify({ outcome: "rejected", stage: "request-binding", checks: binding })}`);
    return fail(403, "The selected account, tenant or admin host is not approved.", { checks: binding });
  }
  // One Stage B attempt per server start: a repeated or concurrent attempt is refused, never queued or retried.
  if (purpose === "admin-reads" && sharePointAdminReadsAttemptUsed()) {
    console.warn(`[sharepoint-admin-auth] ${JSON.stringify({ outcome: "rejected", stage: "stage-b-attempt-limit" })}`);
    return fail(409, "The single SharePoint Stage B attempt for this server start has already been used. Review its "
      + "result; a further attempt needs separate approval and a server restart.");
  }
  const started = startAdminAuthentication(config, session, { mode, purpose });
  if (!started) return fail(429, "A SharePoint sign-in request is already pending. Wait two minutes, then try again.");
  // Confirms that an authorization request was issued; the request ID, URL, state and nonce are never logged.
  console.warn(`[sharepoint-admin-auth] ${JSON.stringify({ outcome: "started", stage: "authorization-request", mode,
    ...(purpose === "admin-reads" ? { purpose } : {}), expiresInSeconds: started.expiresInSeconds })}`);
  return Response.json({ requestId: started.requestId, authorizationUrl: started.authorizationUrl,
    expiresInSeconds: started.expiresInSeconds }, { status: 200, headers: { ...HEADERS,
    "Set-Cookie": `${ADMIN_BINDING_COOKIE}=${started.binding}; ${COOKIE}; Max-Age=${ADMIN_REQUEST_TTL_MS / 1000}` } });
}

async function complete(request: NextRequest, session: string, requestId: string) {
  const result = await completeAdminAuthentication(requestId, session,
    cookieValue(request.headers.get("cookie"), ADMIN_BINDING_COOKIE));
  const readsEnabled = sharePointAdminReadsEnabled();
  // powerShellReached: whether the SharePoint collection worker started (the certificate signer is reported separately).
  const auth = { ...result.auth, readsEnabled, powerShellReached: false };
  console.warn(`[sharepoint-admin-auth] ${JSON.stringify(auth)}`);
  const headers = { ...HEADERS, "Set-Cookie": `${ADMIN_BINDING_COOKIE}=; ${COOKIE}; Max-Age=0` };
  if (result.auth.outcome !== "verified") return Response.json({ auth }, { status: 403, headers });
  // Stage A ends here: the token is discarded unused. Only a verified Stage B request (recorded as admin-reads when
  // it started, answered in the popup, with Stage B still enabled) reaches the reads; the hidden frame never does.
  if (result.auth.purpose !== "admin-reads" || result.auth.requestMode !== "popup" || !sharePointAdminStageBEnabled()
      || !result.useToken) {
    return Response.json({ stage: "token-validated", auth }, { status: 200, headers });
  }
  // The token goes only to the fixed worker, on its stdin; the worker stops before any read unless SharePoint
  // confirms that the signed-in user is the approved operator.
  const worker = sanitizeSharePointResult(await result.useToken((token, identity) => runSharePointWorker({ token,
    adminUrl: identity.adminUrl, upn: identity.upn, requireServiceUser: true }, request.signal)));
  const readsOutcome = adminReadsOutcome(worker);
  console.warn(`[sharepoint-admin-worker] ${JSON.stringify({ readsOutcome, ...worker })}`);
  return Response.json({ stage: "admin-reads-finished", readsOutcome, auth: { ...auth, powerShellReached: true }, worker },
    { status: 200, headers });
}

// A fixed summary of how far the worker got. It describes what happened, not why: a read that failed with 401 or 403
// is reported as such, and its cause (role, permission, policy or token) is left to the review.
function adminReadsOutcome(worker: ReturnType<typeof sanitizeSharePointResult>) {
  if (worker.workerError) return "worker-error";
  if (worker.stage === "identity-mismatch" || worker.stage === "identity-unverified") return "stopped-at-identity";
  if (worker.stage !== "complete" || worker.serviceUser !== "matched") return "stopped-before-reads";
  const statuses = Object.values(worker.reads).map(read => read.status);
  const returned = statuses.filter(status => status === "succeeded" || status === "empty").length;
  return returned === statuses.length ? "all-reads-returned" : returned === 0 ? "no-reads-returned" : "some-reads-returned";
}
