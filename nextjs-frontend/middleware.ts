import { withAuth } from "next-auth/middleware";
import { NextResponse } from "next/server";
import type { NextRequest, NextFetchEvent } from "next/server";

const isAuthDisabled =
  process.env.NEXT_PUBLIC_DISABLE_AUTH === "true" ||
  process.env.DISABLE_AUTH === "true";

const authMiddleware = withAuth({
  pages: {
    signIn: "/",
  },
});

export default function middleware(req: NextRequest, event: NextFetchEvent) {
  if (isAuthDisabled) {
    if (req.nextUrl.pathname === "/") {
      return NextResponse.redirect(new URL("/generate/design-document", req.url));
    }
    return NextResponse.next();
  }
  if (req.nextUrl.pathname === "/") {
    // "/" is only the sign-in page: NextAuth sends people here with one of these. Everyone else starts at the Design Document.
    const { searchParams } = req.nextUrl;
    return searchParams.has("callbackUrl") || searchParams.has("error")
      ? NextResponse.next() : NextResponse.redirect(new URL("/generate/design-document", req.url));
  }
  return (authMiddleware as any)(req, event);
}

export const config = {
  // The start page, and the only pages that need a sign-in: generating Azure and Microsoft 365 documents. The other pages are
  // open to everyone. The API routes check for themselves.
  matcher: [
    "/",
    "/generate/final-config/:path*",
  ],
};

