import { getToken } from "next-auth/jwt";
import type { NextRequest } from "next/server";

/**
 * Checks for the History, Settings and document-delete API routes, following the Microsoft 365 routes.
 * They read the NextAuth session cookie only: the DISABLE_AUTH switches change pages, never these routes.
 */
function refuse(status: number, error: string) {
  return Response.json({ error }, { status, headers: { "Cache-Control": "no-store" } });
}

const foreignCaller = () => refuse(403, "Use the signed-in Document Generator to make this request.");

/** Null for a signed-in user; otherwise the refusal to return (401, or 503 when sign-in is not configured). */
export async function sessionRefusal(request: NextRequest): Promise<Response | null> {
  // getToken would otherwise accept a session token sent as a bearer.
  if (request.headers.has("authorization")) return foreignCaller();
  const secret = process.env.NEXTAUTH_SECRET;
  if (!secret) return refuse(503, "Sign-in is not configured.");
  const session = await getToken({ req: request, secret });
  return session?.sub ? null : refuse(401, "Sign in to Document Generator to continue.");
}

/** The signed-in user a backend request is made for. Call it only after sessionRefusal or changeRefusal allowed the request. */
export async function sessionOwner(request: NextRequest): Promise<string | null> {
  return (await getToken({ req: request, secret: process.env.NEXTAUTH_SECRET }))?.sub ?? null;
}

/**
 * Whether the user may see documents that others created. Guests see only their own, and so does a session from before this
 * was recorded, until the user signs in again.
 */
export async function sessionIsMember(request: NextRequest): Promise<boolean> {
  return (await getToken({ req: request, secret: process.env.NEXTAUTH_SECRET }))?.member === true;
}

/**
 * Whether the user may open documents from before creators were recorded: a member whose directory object id an administrator
 * put in LEGACY_DOCUMENT_READERS (ids separated by commas). Nobody by default; there is no value for everyone.
 */
export async function sessionReadsLegacyDocuments(request: NextRequest): Promise<boolean> {
  const session = await getToken({ req: request, secret: process.env.NEXTAUTH_SECRET });
  if (session?.member !== true || typeof session.oid !== "string" || !session.oid) return false;
  const readers = (process.env.LEGACY_DOCUMENT_READERS ?? "").split(",").map((id) => id.trim().toLowerCase());
  return readers.includes(session.oid.toLowerCase());
}

/** For requests that change data: they must also come from this application's own pages. */
export async function changeRefusal(request: NextRequest): Promise<Response | null> {
  const origin = request.headers.get("origin");
  const fetchSite = request.headers.get("sec-fetch-site");
  if ((fetchSite && fetchSite !== "same-origin")
      || (origin && origin !== new URL(process.env.NEXTAUTH_URL || request.url).origin)) {
    return foreignCaller();
  }
  return sessionRefusal(request);
}
