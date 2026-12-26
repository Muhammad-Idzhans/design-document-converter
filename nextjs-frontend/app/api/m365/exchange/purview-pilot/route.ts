import { getToken } from "next-auth/jwt";
import { NextRequest } from "next/server";
import { ExchangeCollectionError, PurviewDiagnosticError, readPurviewImportPilot, requireLocalExchange } from "../mail-flow";

export const runtime = "nodejs";
const HEADERS = { "Cache-Control": "no-store" };
const MODES = ["standard", "targeted", "property_diagnostic"];

// Every failure carries a sanitized { stage, reason } so the panel can show and copy it; no exception text is returned.
function failure(status: number, detail: string, reason: string, stage = "route") {
  return Response.json({ detail, diagnostic: { stage, reason } }, { status, headers: HEADERS });
}

export async function POST(request: NextRequest) {
  try {
    try {
      requireLocalExchange(request);
    } catch (error) {
      if (error instanceof ExchangeCollectionError) return failure(error.status, error.message, "local_runtime_check_failed");
      throw error;
    }
    if (process.env.NEXT_PUBLIC_PURVIEW_PILOT !== "1" && process.env.NEXT_PUBLIC_PURVIEW_READ_PILOT !== "1") {
      return failure(404, "The local Purview pilot is disabled.", "pilot_flag_disabled");
    }
    const secret = process.env.NEXTAUTH_SECRET;
    if (!secret) return failure(503, "Application authentication is unavailable.", "application_auth_unavailable");
    const session = await getToken({ req: request, secret });
    if (!session?.sub) return failure(401, "Sign in to Document Generator first.", "application_session_missing");
    if (!request.headers.get("content-type")?.startsWith("application/json")
        || Number(request.headers.get("content-length")) > 20_000) {
      return failure(400, "Invalid pilot request.", "invalid_request");
    }
    const text = await request.text();
    if (text.length > 20_000) return failure(400, "Invalid pilot request.", "invalid_request");
    let body: unknown;
    try {
      body = JSON.parse(text);
    } catch {
      return failure(400, "Invalid pilot request.", "invalid_request_json");
    }
    if (!body || typeof body !== "object" || Array.isArray(body)
        || Object.keys(body).length !== 3 || typeof (body as Record<string, unknown>).tenant !== "string"
        || typeof (body as Record<string, unknown>).token !== "string"
        || !MODES.includes(String((body as Record<string, unknown>).mode))) {
      return failure(400, "Invalid pilot request.", "invalid_request");
    }
    const { tenant, token, mode } = body as { tenant: string; token: string;
      mode: "standard" | "targeted" | "property_diagnostic" };
    return Response.json(await readPurviewImportPilot(request, token, tenant, mode), { headers: HEADERS });
  } catch (error) {
    if (error instanceof PurviewDiagnosticError) {
      return Response.json({ detail: error.message, diagnostic: error.diagnostic }, { status: error.status, headers: HEADERS });
    }
    if (error instanceof ExchangeCollectionError) return failure(error.status, error.message, `http_${error.status}`);
    return failure(502, "The local Purview import pilot failed.", "unexpected_server_error");
  }
}
