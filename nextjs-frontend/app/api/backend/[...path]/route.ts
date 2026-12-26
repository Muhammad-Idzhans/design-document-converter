import type { NextRequest } from "next/server";
import { changeRefusal, sessionIsMember, sessionOwner, sessionReadsLegacyDocuments } from "@/lib/api-auth";

export const dynamic = "force-dynamic";

const TASK = "(?:[a-z]{1,8}-)?(?:[0-9a-f]{12}|[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12})";
const SUBSCRIPTION = "[0-9a-fA-F]{8}(?:-[0-9a-fA-F]{4}){3}-[0-9a-fA-F]{12}";
/** The only backend requests a page can make here. Deleting a task has its own route (/api/tasks). */
const ALLOWED: Record<string, RegExp[]> = {
  GET: [
    new RegExp(`^(?:status|download)/${TASK}$`),
    new RegExp(`^thumbnails/${TASK}/slide_\\d{1,5}\\.jpg$`),
    new RegExp(`^azure/subscriptions(?:/${SUBSCRIPTION}/resourcegroups(?:/(?!\\.{1,2}/)[^/?#\\\\%]{1,90}/resources)?)?$`),
  ],
  POST: [/^upload$/, /^final-config\/generate$/, new RegExp(`^process/${TASK}$`)],
};

function refuse(status: number, detail: string) {
  return Response.json({ detail }, { status, headers: { "Cache-Control": "no-store" } });
}

/** Passes one allowed request of a signed-in user to the backend, with the shared secret and the user's identity. */
async function forward(request: NextRequest) {
  const refusal = await changeRefusal(request);
  if (refusal) return refusal;
  const owner = await sessionOwner(request);
  const secret = process.env.ENTRA_RENDER_SECRET;
  if (!owner || !secret || secret.length < 32) return refuse(503, "The Document Generator backend is not configured.");

  let path: string;
  try {
    path = decodeURIComponent(request.nextUrl.pathname.slice("/api/backend/".length));
  } catch {
    return refuse(404, "Not found");
  }
  if (!ALLOWED[request.method]?.some((pattern) => pattern.test(path))) return refuse(404, "Not found");

  const headers: Record<string, string> = { Authorization: "Bearer " + secret, "X-Entra-Owner": encodeURIComponent(owner) };
  if (await sessionIsMember(request)) headers["X-Shared-History"] = "1";
  if (await sessionReadsLegacyDocuments(request)) headers["X-Legacy-Documents"] = "1";
  const contentType = request.headers.get("content-type");
  if (contentType) headers["Content-Type"] = contentType;
  // The user's own Azure token, only where it is used. It is passed on and never stored or logged.
  const azure = request.headers.get("x-azure-authorization");
  if (azure && path.startsWith("azure/")) headers["X-Azure-Authorization"] = azure;

  const api = process.env.NEXT_PUBLIC_API_URL || "http://localhost:8000";
  const url = `${api}/api/${path.split("/").map(encodeURIComponent).join("/")}${path.startsWith("download/") ? request.nextUrl.search : ""}`;
  try {
    const upstream = await fetch(url, {
      method: request.method, headers, cache: "no-store", redirect: "error",
      signal: AbortSignal.any([request.signal, AbortSignal.timeout(200000)]),
      ...(request.method === "POST" && request.body && { body: request.body, duplex: "half" }),
    } as RequestInit);
    const answer = new Headers({ "Cache-Control": "private, no-store", "X-Content-Type-Options": "nosniff" });
    for (const name of ["content-type", "content-disposition"]) {
      const value = upstream.headers.get(name);
      if (value) answer.set(name, value);
    }
    return new Response(upstream.body, { status: upstream.status, headers: answer });
  } catch {
    return refuse(502, "The Document Generator backend could not be reached.");
  }
}

export const GET = forward;
export const POST = forward;
