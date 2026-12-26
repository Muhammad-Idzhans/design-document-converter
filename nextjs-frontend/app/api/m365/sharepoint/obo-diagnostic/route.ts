import { getToken } from "next-auth/jwt";
import { NextRequest } from "next/server";
import { ADMIN_APP_ORIGIN } from "../admin-auth";
import { runSharePointWorker, sameGuid, sanitizeSharePointResult } from "../diagnostic";
import { acquireSharePointTokenOnBehalfOf, beginOboRequest, endOboRequest, oboReadsAttemptUsed,
  sharePointOboConfiguration, sharePointOboDiagnosticEnabled, sharePointOboReadsEnabled, claimOboReadsAttempt }
  from "../obo-auth";
import { runSiteListValidation, sharePointSiteListValidationEnabled } from "../site-list-validation";

export const runtime = "nodejs";
export const dynamic = "force-dynamic";
const HEADERS = { "Cache-Control": "no-store" };
const MAX_JSON = 20_000;
const APP_HOST = new URL(ADMIN_APP_ORIGIN).host;
type Stage = "token-check" | "admin-reads" | "site-list-validation";

function fail(status: number, detail: string, extra: Record<string, unknown> = {}) {
  return Response.json({ detail, ...extra }, { status, headers: HEADERS });
}

const log = (name: string, fields: Record<string, unknown>) => console.warn(`[${name}] ${JSON.stringify(fields)}`);

// SharePoint On-Behalf-Of feasibility diagnostic (owner-approved for offline implementation 2026-12-16), started
// manually from the browser console, never from the UI or Generate. One server switch per stage: "token-check"
// validates the Client Tenant Connection's API token, exchanges it on behalf of the operator and checks the
// privileged token, then discards it; "admin-reads" (its own switch, once per server start) also runs the four fixed
// administrative reads after SharePoint confirms the approved operator. Generates nothing; normal SharePoint collection
// stays disabled, and the Stage A and Stage B diagnostics are refused in the same server run. "site-list-validation"
// (its own switch, 2026-12-16; once per server start, sharing the reads attempt) reads the admin center's hidden site
// list through the fixed worker in site-list-validation.ts and returns counts only; it is never used by Generate.
export async function POST(request: NextRequest) {
  // Local development only: the server must be reached as http://localhost:3000.
  if (!sharePointOboDiagnosticEnabled() || request.headers.get("host") !== APP_HOST) return fail(404, "Not found.");
  if (!(request.headers.get("content-type") ?? "").startsWith("application/json")) {
    return fail(400, "Submit a valid request.");
  }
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
  if (!fields || Object.keys(fields).sort().join(",") !== "adminHost,stage,token" || typeof fields.adminHost !== "string"
      || typeof fields.token !== "string" || (fields.stage !== "token-check" && fields.stage !== "admin-reads"
        && fields.stage !== "site-list-validation")) {
    return fail(400, "Submit a valid request.");
  }
  const stage: Stage = fields.stage;
  // One stage per server run: the reads switch admits only "admin-reads" and refuses "token-check"; the site list
  // validation switch admits only "site-list-validation", never together with the reads switch.
  const readsEnabled = sharePointOboReadsEnabled();
  const validationSwitch = process.env.SHAREPOINT_SITE_LIST_VALIDATION === "1";
  const switches = stage === "site-list-validation"
    ? { validationEnabled: sharePointSiteListValidationEnabled(), readsDisabled: !readsEnabled }
    : validationSwitch ? { validationDisabled: false }
      : stage === "admin-reads" ? { readsEnabled } : { readsDisabled: !readsEnabled };
  if (Object.values(switches).some(value => !value)) {
    log("sharepoint-obo-auth", { outcome: "rejected", stage: "switches", stageRequested: stage, checks: switches });
    return fail(403, stage === "site-list-validation" ? readsEnabled
      ? "The SharePoint site list validation is refused while On-Behalf-Of reads are enabled."
      : "The SharePoint site list validation is not enabled."
      : validationSwitch ? "Only the SharePoint site list validation is accepted while it is enabled."
        : stage === "admin-reads" ? "SharePoint On-Behalf-Of administrative reads are not enabled."
          : "The SharePoint On-Behalf-Of token check is refused while On-Behalf-Of reads are enabled.", { checks: switches });
  }
  // The administrative reads and the site list validation release the privileged token: one attempt per server start.
  const privileged = stage !== "token-check";
  const { checks, config } = sharePointOboConfiguration();
  if (!config) {
    log("sharepoint-obo-auth", { outcome: "rejected", stage: "server-config", stageRequested: stage, checks });
    return fail(503, "The SharePoint On-Behalf-Of diagnostic is not configured.", { checks });
  }
  // The browser's selected Client Tenant Connection must equal the approved, server-side identity; it is compared,
  // never trusted, and compared again with the validated token's own claims.
  const selected = { tenant: request.headers.get("x-sharepoint-selected-tenant"),
    operator: request.headers.get("x-sharepoint-selected-operator") };
  const binding = { selectedTenantApproved: sameGuid(selected.tenant, config.tenant),
    selectedOperatorApproved: sameGuid(selected.operator, config.operator),
    adminHostApproved: fields.adminHost.toLowerCase() === config.adminHost };
  if (Object.values(binding).some(value => !value)) {
    log("sharepoint-obo-auth", { outcome: "rejected", stage: "request-binding", stageRequested: stage, checks: binding });
    return fail(403, "The selected account, tenant or admin host is not approved.", { checks: binding });
  }
  if (privileged && oboReadsAttemptUsed()) {
    log("sharepoint-obo-auth", { outcome: "rejected", stage: "reads-attempt-limit", stageRequested: stage });
    return fail(409, "The single SharePoint On-Behalf-Of reads attempt for this server start has already been used. "
      + "Review its result; a further attempt needs separate approval and a server restart.");
  }
  // One request at a time; a concurrent request is refused, never queued or retried.
  if (!beginOboRequest()) return fail(429, "A SharePoint On-Behalf-Of request is already running. Wait, then try again.");
  try {
    // The reads attempt is used from here on, whatever the outcome.
    if (privileged) claimOboReadsAttempt();
    const result = await acquireSharePointTokenOnBehalfOf(fields.token, config, selected, { release: privileged });
    const auth = { ...result.auth, stageRequested: stage, powerShellReached: false };
    log("sharepoint-obo-auth", auth);
    if (result.auth.outcome !== "verified") {
      return Response.json({ stage: "obo-rejected", detail: result.auth.nextStep === "reconnect-client-tenant-connection"
        ? "SharePoint authorization on behalf of the operator was refused. Reconnect the Client Tenant Connection, then "
          + "try again. Nothing was read."
        : "SharePoint authorization on behalf of the operator was refused. Nothing was read. Review the result.", auth },
      { status: 403, headers: HEADERS });
    }
    // The token check ends here: the verified token was never released and is discarded.
    if (stage === "token-check" || !result.useToken) {
      return Response.json({ stage: "obo-token-validated", auth }, { status: 200, headers: HEADERS });
    }
    // The site list validation: the token goes only to its fixed worker, on its stdin; the result is counts only.
    if (stage === "site-list-validation") {
      const validation = await runSiteListValidation(result.useToken, request.signal);
      return Response.json({ stage: "site-list-validation-finished", outcome: validation.outcome,
        auth: { ...auth, powerShellReached: true }, validation }, { status: 200, headers: HEADERS });
    }
    // The token goes only to the fixed worker, on its stdin; the worker stops before any read unless SharePoint
    // confirms that the signed-in user is the approved operator.
    const worker = sanitizeSharePointResult(await result.useToken((token, identity) => runSharePointWorker({ token,
      adminUrl: identity.adminUrl, upn: identity.upn, requireServiceUser: true }, request.signal)));
    const readsOutcome = adminReadsOutcome(worker);
    log("sharepoint-obo-worker", { readsOutcome, ...worker });
    return Response.json({ stage: "obo-reads-finished", readsOutcome, auth: { ...auth, powerShellReached: true },
      worker }, { status: 200, headers: HEADERS });
  } finally {
    endOboRequest();
  }
}

// A fixed summary of how far the worker got (the same classes as the Stage B diagnostic). It describes what happened,
// not why: a read that failed with 401 or 403 is reported as such, and its cause is left to the review.
function adminReadsOutcome(worker: ReturnType<typeof sanitizeSharePointResult>) {
  if (worker.workerError) return "worker-error";
  if (worker.stage === "identity-mismatch" || worker.stage === "identity-unverified") return "stopped-at-identity";
  if (worker.stage !== "complete" || worker.serviceUser !== "matched") return "stopped-before-reads";
  const statuses = Object.values(worker.reads).map(read => read.status);
  const returned = statuses.filter(status => status === "succeeded" || status === "empty").length;
  return returned === statuses.length ? "all-reads-returned" : returned === 0 ? "no-reads-returned" : "some-reads-returned";
}
