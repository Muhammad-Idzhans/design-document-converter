import { getToken } from "next-auth/jwt";
import type { NextRequest } from "next/server";
import { m365Runtime } from "../../runtime";
import { stageCRequested, STAGE_C_BINDING_HEADER, verifyStageCBinding } from "../stage-c";

const headers = { "Cache-Control": "no-store" };

export async function GET(request: NextRequest) {
  const origin = request.headers.get("origin");
  const fetchSite = request.headers.get("sec-fetch-site");
  if (request.headers.has("authorization") || (fetchSite && fetchSite !== "same-origin")
      || (origin && origin !== new URL(process.env.NEXTAUTH_URL || request.url).origin)) {
    return Response.json({ error: "Use the signed-in Document Generator to access history." }, { status: 403, headers });
  }
  const secret = process.env.NEXTAUTH_SECRET;
  const rendererSecret = process.env.ENTRA_RENDER_SECRET;
  if (!secret || !rendererSecret || rendererSecret.length < 32) {
    return Response.json({ error: "Microsoft 365 history is not configured." }, { status: 503, headers });
  }
  const session = await getToken({ req: request, secret });
  if (!session?.sub) return Response.json({ error: "Sign in to access history." }, { status: 401, headers });

  try {
    const trusted: Record<string, string> = {
      Authorization: "Bearer " + rendererSecret, "X-Entra-Owner": encodeURIComponent(session.sub),
    };
    let signal = request.signal;
    const api = process.env.NEXT_PUBLIC_API_URL || "http://localhost:8000";
    const list = (extra: Record<string, string> = {}) => fetch(api + "/api/m365/entra/tasks", {
      headers: { ...trusted, ...extra },
      cache: "no-store",
      redirect: "error",
      signal: AbortSignal.any([signal, AbortSignal.timeout(30000)]),
    });
    if (stageCRequested()) {
      const access = await verifyStageCBinding(request, session);
      if (m365Runtime() === "hosted") {
        // The hosted site also has documents from before connections were verified. The renderer lists each kind only under
        // its own rule: those by owner, the others by owner and verified connection.
        const bound = access.status === "verified" ? { [STAGE_C_BINDING_HEADER]: JSON.stringify(access.binding) } : null;
        if (access.status === "verified") signal = AbortSignal.any([signal, access.signal]);
        const results = await Promise.all([list(), ...(bound ? [list(bound)] : [])]);
        if (results.some(result => !result.ok)) throw new Error("history");
        const data = await Promise.all(results.map(result => result.json()));
        return Response.json({ data: data.flatMap(item => item.data) }, { headers });
      }
      if (access.status !== "verified") {
        return Response.json({ error: access.status === "reconnect" ? "Reconnect your Client Tenant Connection."
          : "Unable to verify access." }, { status: access.status === "reconnect" ? 401 : 403, headers });
      }
      signal = AbortSignal.any([signal, access.signal]);
      trusted[STAGE_C_BINDING_HEADER] = JSON.stringify(access.binding);
    }
    const upstream = await list();
    if (upstream.ok && upstream.headers.get("content-type") === "application/json") {
      return new Response(upstream.body, { headers: { ...headers, "Content-Type": "application/json" } });
    }
  } catch {
    // This listing is independent of the legacy Azure history API.
  }
  return Response.json({ error: "Microsoft 365 history is unavailable." }, { status: 503, headers });
}
