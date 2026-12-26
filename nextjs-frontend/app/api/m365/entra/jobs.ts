/**
 * Background generation for the hosted site, where App Service ends any request after about four minutes. The unchanged
 * generation runs inside this process; the page asks for its result. Jobs, and the tokens in their requests, exist only in
 * memory: a restart loses them, and a job whose page stops asking is cancelled. A job belongs to the verified Client Tenant
 * Connection that started it, so to one user, tenant and operator: disconnecting or connecting to another tenant cancels it,
 * and no other connection can read its result.
 */
import { randomUUID } from "node:crypto";
import { getToken, type JWT } from "next-auth/jwt";
import { NextRequest } from "next/server";
import { m365RequestAllowed, m365Runtime } from "../runtime";
import { stageCConnectionSignal } from "./stage-c";

const MAX_BODY = 13 * 1024 * 1024;
const MAX_RUNNING = 3;
const ABANDONED_MS = 2 * 60 * 1000;
const NO_CACHE = { "Cache-Control": "no-store" };

type Job = { owner: string; connection: AbortSignal; controller: AbortController; seen: number; result?: { status: number; body: unknown } };
const STATE = Symbol.for("document-generator.m365-jobs");
const processWide = globalThis as unknown as Record<symbol, Map<string, Job> | undefined>;
const jobs = processWide[STATE] ??= new Map<string, Job>();

const refuse = (status: number, detail: string) => Response.json({ detail }, { status, headers: NO_CACHE });

function sweep() {
  for (const [id, job] of jobs) {
    if (Date.now() - job.seen < ABANDONED_MS) continue;
    job.controller.abort();
    jobs.delete(id);
  }
}

const FOREIGN = "Use the signed-in Document Generator to export configurations.";
const allowed = (request: Request) => m365Runtime() === "hosted" && m365RequestAllowed(request);

export async function startGeneration(request: NextRequest, generate: (request: NextRequest) => Promise<Response>) {
  if (!allowed(request)) return refuse(403, FOREIGN);
  const session = await getToken({ req: request, secret: process.env.NEXTAUTH_SECRET });
  const user = session?.sub;
  if (!user) return refuse(401, "Sign in to Document Generator to export configurations.");
  const connection = stageCConnectionSignal(session);
  if (!connection) return refuse(401, "Reconnect your Client Tenant Connection.");
  sweep();
  const length = Number(request.headers.get("content-length"));
  if (!length || length > MAX_BODY) return refuse(413, "Select a smaller export scope.");
  const running = [...jobs.values()].filter(job => !job.result);
  // A job whose connection has ended may still wait for its worker's turn. It counts for the server, not against its user.
  if (running.some(job => job.owner === user && !job.connection.aborted)) {
    return refuse(409, "Another Microsoft 365 document is still being collected for you. Wait for it to finish, then try again.");
  }
  if (running.length >= MAX_RUNNING) return refuse(429, "The server is busy with other Microsoft 365 documents. Try again later.");
  const id = randomUUID();
  const job: Job = { owner: user, connection, controller: new AbortController(), seen: Date.now() };
  jobs.set(id, job);
  let body: ArrayBuffer;
  try {
    body = await request.arrayBuffer();
  } catch {
    jobs.delete(id);
    return refuse(400, "The Entra export request was interrupted.");
  }
  const watch = setInterval(sweep, 15_000);
  watch.unref();
  void (async () => {
    try {
      const response = await generate(new NextRequest(request.url, { method: "POST", headers: request.headers, body,
        signal: AbortSignal.any([job.controller.signal, connection]) }));
      job.result = { status: response.status, body: await response.json().catch(() => null) };
    } catch {
      job.result = { status: 502, body: { detail: "The M365 collection could not be prepared for rendering." } };
    } finally {
      clearInterval(watch);
      job.seen = Date.now();
    }
  })();
  return Response.json({ job_id: id }, { status: 202, headers: NO_CACHE });
}

function ownJob(session: JWT, id: string) {
  const job = jobs.get(id);
  return job && job.owner === session.sub && !job.connection.aborted && job.connection === stageCConnectionSignal(session)
    ? job : undefined;
}

/** The state of the caller's own job, for the connection that started it. A finished result is handed over once. */
export async function readGeneration(request: Request, session: JWT, id: string) {
  if (!allowed(request)) return refuse(403, FOREIGN);
  const job = ownJob(session, id);
  if (!job) return refuse(404, "The generation was not found.");
  job.seen = Date.now();
  if (!job.result) return Response.json({ state: "running" }, { headers: NO_CACHE });
  jobs.delete(id);
  return Response.json({ state: "done", ...job.result }, { headers: NO_CACHE });
}

export async function cancelGeneration(request: Request, session: JWT, id: string) {
  if (!allowed(request)) return refuse(403, FOREIGN);
  const job = jobs.get(id);
  if (job && job.owner === session.sub) {
    job.controller.abort();
    jobs.delete(id);
  }
  return new Response(null, { status: 204, headers: NO_CACHE });
}
