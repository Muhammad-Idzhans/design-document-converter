import type { NextRequest } from "next/server";
import { sessionRefusal } from "@/lib/api-auth";

export const dynamic = "force-dynamic";
const headers = { "Cache-Control": "no-store" };

/** The models and prices the backend really uses, for the Settings page. Read-only. */
export async function GET(request: NextRequest) {
  const refusal = await sessionRefusal(request);
  if (refusal) return refusal;
  const secret = process.env.ENTRA_RENDER_SECRET;
  if (secret && secret.length >= 32) {
    try {
      const upstream = await fetch((process.env.NEXT_PUBLIC_API_URL || "http://localhost:8000") + "/api/model-configuration", {
        headers: { Authorization: "Bearer " + secret }, cache: "no-store", redirect: "error",
        signal: AbortSignal.any([request.signal, AbortSignal.timeout(20000)]),
      });
      if (upstream.ok) return Response.json(await upstream.json(), { headers });
    } catch {
      // Reported below: the page then says that the configuration could not be read.
    }
  }
  return Response.json({ error: "The backend model configuration could not be read." }, { status: 503, headers });
}
