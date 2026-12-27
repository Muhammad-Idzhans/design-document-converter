import { getToken } from "next-auth/jwt";
import type { NextRequest } from "next/server";
import { m365Runtime } from "../../../runtime";
import { stageCRequested, STAGE_C_BINDING_HEADER, verifyStageCBinding } from "../../stage-c";

const DOCX = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
const NO_CACHE = { "Cache-Control": "no-store" };

function error(status: number, detail: string) {
  return Response.json({ detail }, { status, headers: NO_CACHE });
}

type Context = { params: Promise<{ taskId: string }> };

async function forwardTask(request: NextRequest, { params }: Context) {
  const origin = request.headers.get("origin");
  const fetchSite = request.headers.get("sec-fetch-site");
  const appOrigin = new URL(process.env.NEXTAUTH_URL || request.url).origin;
  if (request.headers.has("authorization") || (fetchSite && fetchSite !== "same-origin")
      || (origin && origin !== appOrigin)) {
    return error(403, "Use the signed-in Document Generator to access this document.");
  }
  const secret = process.env.NEXTAUTH_SECRET;
  const rendererSecret = process.env.ENTRA_RENDER_SECRET;
  if (!secret || !rendererSecret || rendererSecret.length < 32) {
    return error(503, "The Entra export service is not configured.");
  }
  // History is shared: everyone may read or delete a saved document. Saving one again needs its signed-in creator.
  const shared = request.method === "GET" || request.method === "DELETE";
  const session = await getToken({ req: request, secret });
  if (!session?.sub && !shared) return error(401, "Sign in to Document Generator to access this document.");

  const { taskId } = await params;
  if (!/^entra-[a-f0-9]{32}$/.test(taskId)) return error(404, "This Entra task is unavailable.");
  const method = request.method;
  const download = method === "GET" && request.nextUrl.searchParams.get("document") === "true";
  const query = new URLSearchParams();
  if (download) {
    query.set("document", "true");
    query.set("filename", (request.nextUrl.searchParams.get("filename") || "Entra_Final_Configuration").slice(0, 160));
  }

  try {
    const trusted: Record<string, string> = {
      Authorization: "Bearer " + rendererSecret, "X-Entra-Owner": encodeURIComponent(session?.sub || "visitor"),
      ...(shared && { "X-Shared-History": "1" }),
    };
    let signal = request.signal;
    if (stageCRequested() && session?.sub) {
      const access = await verifyStageCBinding(request, session);
      if (access.status !== "verified" && m365Runtime() !== "hosted") return access.status === "reconnect"
        ? error(401, "Reconnect your Client Tenant Connection.") : error(403, "Unable to verify access.");
      if (access.status === "verified") {
        signal = AbortSignal.any([signal, access.signal]);
        trusted[STAGE_C_BINDING_HEADER] = JSON.stringify(access.binding);
      }
    }
    const api = process.env.NEXT_PUBLIC_API_URL || "http://localhost:8000";
    const forward = () => fetch(`${api}/api/m365/entra/tasks/${taskId}?${query}`, {
      method,
      headers: trusted,
      cache: "no-store",
      redirect: "error",
      signal: AbortSignal.any([signal, AbortSignal.timeout(30000)]),
    });
    let upstream = await forward();
    if (upstream.status === 404 && m365Runtime() === "hosted" && trusted[STAGE_C_BINDING_HEADER]) {
      // A document from before connections were verified: the renderer finds it only without a connection, by its owner.
      delete trusted[STAGE_C_BINDING_HEADER];
      upstream = await forward();
    }
    if (upstream.status === 404) return error(404, "This Entra document is unavailable.");
    if (upstream.status === 409 || upstream.status === 503) {
      const body = await upstream.json().catch(() => null);
      return error(upstream.status, typeof body?.detail === "string" ? body.detail : "The Entra request could not be completed.");
    }
    const contentType = download ? DOCX : "application/json";
    if (!upstream.ok || upstream.headers.get("content-type") !== contentType) {
      return error(502, "The Entra task service could not serve this request.");
    }
    const headers = new Headers({ ...NO_CACHE, "Content-Type": contentType });
    const filename = upstream.headers.get("content-disposition");
    if (download && filename) headers.set("Content-Disposition", filename);
    return new Response(upstream.body, { headers });
  } catch {
    return error(502, "The Entra task service could not be reached.");
  }
}

export const GET = forwardTask;
export const POST = forwardTask;
export const DELETE = forwardTask;
