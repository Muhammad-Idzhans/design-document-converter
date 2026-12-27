import { randomUUID } from "node:crypto";
import { getToken } from "next-auth/jwt";
import type { NextRequest } from "next/server";

/**
 * Checks for the History, Settings, Design Document and Azure Resources API routes. The shared pages and the Design Document
 * need no sign-in; Azure Resources, saving Settings and Microsoft 365, except reading and deleting a saved document, do. The routes read the NextAuth session
 * cookie only: the DISABLE_AUTH switches change pages, never these routes.
 */
function refuse(status: number, error: string) {
  return Response.json({ error }, { status, headers: { "Cache-Control": "no-store" } });
}

/** For requests that need no sign-in: null when the request comes from this application's own pages, otherwise the refusal. */
export function pageRefusal(request: NextRequest): Response | null {
  const origin = request.headers.get("origin");
  const fetchSite = request.headers.get("sec-fetch-site");
  // getToken would otherwise accept a session token sent as a bearer.
  if (request.headers.has("authorization") || (fetchSite && fetchSite !== "same-origin")
      || (origin && origin !== new URL(process.env.NEXTAUTH_URL || request.url).origin)) {
    return refuse(403, "Use the Document Generator pages to make this request.");
  }
  return process.env.NEXTAUTH_SECRET ? null : refuse(503, "Sign-in is not configured.");
}

/** For requests that need a signed-in user: null, or the refusal to return (401, 403, or 503 when sign-in is not configured). */
export async function signInRefusal(request: NextRequest): Promise<Response | null> {
  const refusal = pageRefusal(request);
  if (refusal) return refusal;
  const session = await getToken({ req: request, secret: process.env.NEXTAUTH_SECRET });
  return session?.sub ? null : refuse(401, "Sign in to Document Generator to continue.");
}

const VISITOR_COOKIE = "document-visitor";
const VISITOR_ID = /^[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/;

/**
 * Who a request is made for: the signed-in user, or the browser of a visitor who did not sign in. A visitor's own unfinished
 * document opens only in that browser, by a random id in a cookie that pages cannot read. It names no person. The prefix keeps
 * a made-up cookie from ever matching a signed-in user. Call it only after one of the checks above allowed the request.
 */
export async function requestOwner(request: NextRequest): Promise<{ owner: string; signedIn: boolean }> {
  const session = await getToken({ req: request, secret: process.env.NEXTAUTH_SECRET });
  if (session?.sub) return { owner: session.sub, signedIn: true };
  const id = request.cookies.get(VISITOR_COOKIE)?.value ?? "";
  return { owner: "visitor-" + (VISITOR_ID.test(id) ? id : randomUUID()), signedIn: false };
}

/** The Set-Cookie value that lets a visitor's browser follow the document it just started. It ends with the browser session. */
export function visitorCookie(owner: string): string {
  return `${VISITOR_COOKIE}=${owner.slice("visitor-".length)}; Path=/; HttpOnly; SameSite=Lax`
    + (process.env.NEXTAUTH_URL?.startsWith("https://") ? "; Secure" : "");
}
