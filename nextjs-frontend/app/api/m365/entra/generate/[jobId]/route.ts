import type { NextRequest } from "next/server";
import { getToken } from "next-auth/jwt";
import { cancelGeneration, readGeneration } from "../../jobs";

type Context = { params: Promise<{ jobId: string }> };

async function handle(request: NextRequest, { params }: Context) {
  const session = await getToken({ req: request, secret: process.env.NEXTAUTH_SECRET });
  if (!session?.sub) return Response.json({ detail: "Sign in to Document Generator." }, { status: 401 });
  return (request.method === "DELETE" ? cancelGeneration : readGeneration)(request, session, (await params).jobId);
}

export { handle as GET, handle as DELETE };
