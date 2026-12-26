import { getToken } from "next-auth/jwt";
import type { NextRequest } from "next/server";
import { beginStageCConnection, finishStageCConnection, readBoundedJson, revokeStageCConnection,
  stageCRequestAllowed, stageCSessionIssue } from "../stage-c";

const headers = { "Cache-Control": "no-store" };

async function connection(request: NextRequest) {
  const secret = process.env.NEXTAUTH_SECRET;
  if (!secret || !stageCRequestAllowed(request) || request.headers.get("origin") !== process.env.NEXTAUTH_URL) {
    return Response.json({}, { status: 404, headers });
  }
  const session = await getToken({ req: request, secret });
  const issue = stageCSessionIssue(session);
  if (issue || !session) {
    console.warn("[stage-c] connection application session:", issue);
    return Response.json({ code: issue }, { status: 401, headers });
  }
  if (request.method === "DELETE") {
    revokeStageCConnection(session);
    return new Response(null, { status: 204, headers });
  }
  if (request.method === "POST") {
    const challenge = beginStageCConnection(session);
    return challenge ? Response.json(challenge, { headers }) : Response.json({}, { status: 503, headers });
  }
  if (request.headers.get("content-type") !== "application/json") return Response.json({}, { status: 400, headers });
  const proof = await readBoundedJson(request, 20 * 1024).catch(() => null);
  if (typeof proof?.idToken !== "string" || !proof.idToken || proof.idToken.length > 16000 || Object.keys(proof).length !== 1) {
    return Response.json({}, { status: 400, headers });
  }
  const verified = await finishStageCConnection(request, session, proof.idToken);
  if (!verified) console.warn("[stage-c] connection Microsoft identity proof rejected");
  return verified ? new Response(null, { status: 204, headers }) : Response.json({}, { status: 403, headers });
}

export const POST = connection;
export const PUT = connection;
export const DELETE = connection;
