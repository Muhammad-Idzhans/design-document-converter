import { getToken } from "next-auth/jwt";
import { NextRequest } from "next/server";
import { ExchangeCollectionError, readDefenderStructurePilot, requireLocalExchange } from "../mail-flow";

export const runtime = "nodejs";
const HEADERS = { "Cache-Control": "no-store" };

export async function POST(request: NextRequest) {
  try {
    requireLocalExchange(request);
    if (process.env.NEXT_PUBLIC_DEFENDER_PILOT !== "1") {
      return Response.json({ detail: "The local Defender authorization pilot is disabled." }, { status: 404, headers: HEADERS });
    }
    const secret = process.env.NEXTAUTH_SECRET;
    if (!secret) return Response.json({ detail: "Application authentication is unavailable." }, { status: 503, headers: HEADERS });
    const session = await getToken({ req: request, secret });
    if (!session?.sub) return Response.json({ detail: "Sign in to Document Generator first." }, { status: 401, headers: HEADERS });
    if (!request.headers.get("content-type")?.startsWith("application/json")
        || Number(request.headers.get("content-length")) > 20_000) {
      return Response.json({ detail: "Invalid pilot request." }, { status: 400, headers: HEADERS });
    }
    const text = await request.text();
    if (text.length > 20_000) return Response.json({ detail: "Invalid pilot request." }, { status: 400, headers: HEADERS });
    const body: unknown = JSON.parse(text);
    if (!body || typeof body !== "object" || Array.isArray(body)
        || Object.keys(body).length !== 2 || typeof (body as Record<string, unknown>).tenant !== "string"
        || typeof (body as Record<string, unknown>).token !== "string") {
      return Response.json({ detail: "Invalid pilot request." }, { status: 400, headers: HEADERS });
    }
    const { tenant, token } = body as { tenant: string; token: string };
    const coverage = await readDefenderStructurePilot(request, token, tenant);
    return Response.json(coverage, { headers: HEADERS });
  } catch (error) {
    if (error instanceof ExchangeCollectionError) {
      return Response.json({ detail: error.message }, { status: error.status, headers: HEADERS });
    }
    return Response.json({ detail: "The local Defender authorization pilot failed." }, { status: 502, headers: HEADERS });
  }
}
