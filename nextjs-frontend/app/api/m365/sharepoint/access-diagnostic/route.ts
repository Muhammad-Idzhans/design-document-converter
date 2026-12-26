import { getToken } from "next-auth/jwt";
import { NextRequest } from "next/server";
import { runSharePointAccessDiagnostic, sharePointDiagnosticEnabled, verifySharePointToken } from "../diagnostic";

export const runtime = "nodejs";
const HEADERS = { "Cache-Control": "no-store" };
const MAX_BODY = 20_000;

function fail(status: number, detail: string) {
  return Response.json({ detail }, { status, headers: HEADERS });
}

// One-shot SharePoint AllSites.Read feasibility diagnostic (2026-12-14): manually initiated from the browser console,
// never from the UI. Server-only, default-off switch. It returns and logs sanitized results only, and generates nothing.
export async function POST(request: NextRequest) {
  if (!sharePointDiagnosticEnabled()) return fail(404, "Not found.");
  const fetchSite = request.headers.get("sec-fetch-site");
  const origin = request.headers.get("origin");
  const appOrigin = new URL(process.env.NEXTAUTH_URL || request.url).origin;
  if (request.headers.has("authorization") || (fetchSite && fetchSite !== "same-origin")
      || (origin && origin !== appOrigin)) {
    return fail(403, "Use the signed-in Document Generator.");
  }
  const secret = process.env.NEXTAUTH_SECRET;
  if (!secret) return fail(503, "The diagnostic is not configured.");
  const session = await getToken({ req: request, secret });
  if (!session?.sub) return fail(401, "Sign in to Document Generator.");
  if (!(request.headers.get("content-type") ?? "").startsWith("application/json")) return fail(400, "Submit a valid request.");
  const text = await request.text().catch(() => "");
  if (!text || text.length > MAX_BODY) return fail(400, "Submit a valid request.");
  let body: unknown;
  try { body = JSON.parse(text); } catch { return fail(400, "Submit a valid request."); }
  const fields = body && typeof body === "object" && !Array.isArray(body) ? body as Record<string, unknown> : null;
  if (!fields || Object.keys(fields).sort().join(",") !== "adminHost,token" || typeof fields.token !== "string"
      || typeof fields.adminHost !== "string") {
    return fail(400, "Submit a valid request.");
  }
  const { diagnostics, identity } = verifySharePointToken(fields.token, fields.adminHost,
    request.headers.get("x-sharepoint-selected-tenant"), request.headers.get("x-sharepoint-selected-operator"));
  // Sanitized: stage names, Boolean checks, token-version and audience-form enums and permission names only.
  const auth = { outcome: identity ? "verified" : "rejected", stage: diagnostics.stage, powerShellReached: false,
    checks: diagnostics.checks, claims: diagnostics.claims };
  console.warn(`[sharepoint-auth] ${JSON.stringify(auth)}`);
  if (!identity) return Response.json({ auth }, { status: 403, headers: HEADERS });
  const worker = await runSharePointAccessDiagnostic(identity, fields.token, undefined, request.signal);
  return Response.json({ auth: { ...auth, powerShellReached: true }, worker }, { status: 200, headers: HEADERS });
}
