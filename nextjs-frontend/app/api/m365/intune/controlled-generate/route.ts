import { getToken } from "next-auth/jwt";
import { NextRequest } from "next/server";
import { collectIntune, INTUNE_CATEGORIES } from "./collector";

export const runtime = "nodejs";
const GUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
const AUDIENCES = new Set(["https://graph.microsoft.com", "https://graph.microsoft.com/",
  "00000003-0000-0000-c000-000000000000"]);
const SCOPES = ["DeviceManagementConfiguration.Read.All", "DeviceManagementApps.Read.All"];
const inFlight = new Map<string, number>();
const headers = { "Cache-Control": "no-store" };
function fail(status: number, detail: string) { return Response.json({ detail }, { status, headers }); }
function claims(token: string): Record<string, unknown> | null {
  const parts = token.split(".");
  if (parts.length !== 3 || parts.some(part => !/^[A-Za-z0-9_-]+$/.test(part))) return null;
  try {
    const value: unknown = JSON.parse(Buffer.from(parts[1], "base64url").toString("utf8"));
    return value && typeof value === "object" && !Array.isArray(value) ? value as Record<string, unknown> : null;
  } catch { return null; }
}
// The Change Record author: the display name in the verified Document Generator session, never a value from the
// request. Same rule as the normal Generate route (entra/generate/route.ts); a route file can export only its
// handlers, so the check is repeated here. A missing or malformed name is left out, and the document shows Not recorded.
function changeRecordAuthor(session: { name?: unknown }) {
  if (typeof session.name !== "string") return null;
  const name = session.name.normalize("NFC").replace(/\s+/g, " ").trim();
  return name && name.length <= 256 && !/[\u0000-\u001f\u007f-\u009f\ud800-\udfff]/u.test(name) ? name : null;
}

export async function POST(request: NextRequest) {
  const origin = process.env.NEXTAUTH_URL;
  if (process.env.NODE_ENV !== "development" || process.platform !== "win32"
      || process.env.INTUNE_PHASE4_COLLECTION !== "1" || process.env.NEXT_PUBLIC_INTUNE_CONTROLLED_TEST !== "1"
      || origin !== "http://localhost:3000") return fail(404, "The controlled Intune test is disabled.");
  if (request.headers.get("host") !== "localhost:3000" || request.headers.get("origin") !== origin
      || request.headers.get("sec-fetch-site") !== "same-origin" || request.headers.has("authorization")) {
    return fail(403, "Use the signed-in local Document Generator.");
  }
  const secret = process.env.NEXTAUTH_SECRET;
  const rendererSecret = process.env.ENTRA_RENDER_SECRET;
  if (!secret || !rendererSecret || rendererSecret.length < 32) return fail(503, "Local generation is not configured.");
  const session = await getToken({ req: request, secret });
  if (!session?.sub) return fail(401, "Sign in to Document Generator first.");
  if (!request.headers.get("content-type")?.startsWith("application/json")
      || Number(request.headers.get("content-length")) > 16000) return fail(400, "Invalid controlled Intune request.");
  const raw = await request.text();
  if (raw.length > 16000) return fail(400, "Invalid controlled Intune request.");
  let body: unknown;
  try { body = JSON.parse(raw); } catch { return fail(400, "Invalid controlled Intune request."); }
  if (!body || typeof body !== "object" || Array.isArray(body)
      || Object.keys(body).sort().join(",") !== "clientName,projectTitle,tenant,token") {
    return fail(400, "Invalid controlled Intune request.");
  }
  const { clientName, projectTitle, tenant, token } = body as Record<string, unknown>;
  const approvedTenant = process.env.EXCHANGE_PROBE_TENANT_ID?.trim();
  const approvedOperator = process.env.EXCHANGE_PROBE_OPERATOR_ID?.trim();
  const client = process.env.NEXT_PUBLIC_AZURE_CLIENT_ID?.trim();
  if (typeof tenant !== "string" || !GUID.test(tenant) || !approvedTenant || !GUID.test(approvedTenant)
      || !approvedOperator || !GUID.test(approvedOperator) || !client || !GUID.test(client)
      || tenant.toLowerCase() !== approvedTenant.toLowerCase()
      || request.headers.get("x-intune-selected-tenant")?.toLowerCase() !== approvedTenant.toLowerCase()
      || request.headers.get("x-intune-selected-operator")?.toLowerCase() !== approvedOperator.toLowerCase()
      || typeof token !== "string" || token.length > 16000
      || typeof projectTitle !== "string" || !projectTitle.trim() || projectTitle.length > 200
      || typeof clientName !== "string" || !clientName.trim() || clientName.length > 200) {
    return fail(403, "The selected Intune identity or request is not approved.");
  }
  const c = claims(token);
  const scopes = typeof c?.scp === "string" ? c.scp.split(/\s+/) : [];
  if (!c || !AUDIENCES.has(String(c.aud)) || !SCOPES.every(scope => scopes.includes(scope))
      || String(c.tid).toLowerCase() !== approvedTenant.toLowerCase()
      || String(c.oid).toLowerCase() !== approvedOperator.toLowerCase()
      || String(c.azp ?? c.appid).toLowerCase() !== client.toLowerCase()
      || !Number.isSafeInteger(c.exp) || Number(c.exp) <= Date.now() / 1000
      || (c.idtyp !== undefined && c.idtyp !== "user")) {
    return fail(403, "The delegated Graph token did not match the selected account.");
  }
  const key = approvedTenant.toLowerCase() + ":" + approvedOperator.toLowerCase();
  if ((inFlight.get(key) || 0) > Date.now()) return fail(409, "A controlled Intune test is already in progress or was already started.");
  inFlight.set(key, Date.now() + 30 * 60 * 1000);
  try {
    const collected = await collectIntune(token, INTUNE_CATEGORIES);
    const form = new FormData();
    form.set("projectTitle", projectTitle);
    form.set("clientName", clientName);
    form.set("selected", JSON.stringify(INTUNE_CATEGORIES));
    form.set("snapshot", JSON.stringify({ tenant, captured: collected.capturedAt, rows: [] }));
    form.set("intuneReads", JSON.stringify({ verifiedTenantId: approvedTenant, verifiedOperatorId: approvedOperator,
      capturedAt: collected.capturedAt, responses: collected.responses }));
    const api = process.env.NEXT_PUBLIC_API_URL || "http://localhost:8000";
    const author = changeRecordAuthor(session);
    const response = await fetch(api + "/api/m365/entra/generate", { method: "POST", body: form,
      headers: { Authorization: "Bearer " + rendererSecret, "X-Entra-Owner": encodeURIComponent(session.sub),
        "X-M365-Verified-Intune": "1", ...(author ? { "X-Entra-Author": encodeURIComponent(author) } : {}) },
      cache: "no-store", redirect: "error",
      signal: AbortSignal.timeout(90000) });
    if (!response.ok) return fail(response.status === 400 || response.status === 413 || response.status === 503
      ? response.status : 502, "The controlled Intune report could not be prepared.");
    const task: unknown = await response.json();
    if (!task || typeof task !== "object" || !/^entra-[a-f0-9]{32}$/.test(String((task as {task_id?: unknown}).task_id))) {
      return fail(502, "The controlled Intune renderer returned an invalid task.");
    }
    return Response.json({ task_id: (task as {task_id: string}).task_id }, { status: 202, headers });
  } catch {
    return fail(502, "The controlled Intune collection could not be completed.");
  }
}
