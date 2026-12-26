// Shared parts of the hosted (Azure Test) Microsoft 365 collection. Everything is synthetic; nothing leaves this process.
import "./offline.mjs";
import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import vm from "node:vm";
import ts from "typescript";
import { randomUUID } from "node:crypto";
import { NextRequest } from "next/server.js";
import { runtimeModule } from "./m365-runtime.mjs";

const HOST = "test.example.invalid";
const SITE = "https://" + HOST;
const tenant = "11111111-1111-4111-8111-111111111111";
const operator = "22222222-2222-4222-8222-222222222222";
const client = "33333333-3333-4333-8333-333333333333";
const HOSTED = { NODE_ENV: "production", M365_HOSTED_COLLECTION: "1", M365_STAGE_C: "1", WEBSITE_HOSTNAME: HOST, NEXTAUTH_URL: SITE,
  NEXTAUTH_SECRET: "synthetic", ENTRA_RENDER_SECRET: "x".repeat(32), M365_ALLOWED_TENANTS: tenant, EXCHANGE_PROBE_TENANT_ID: tenant,
  EXCHANGE_PROBE_OPERATOR_ID: operator, NEXT_PUBLIC_AZURE_CLIENT_ID: client };
const hosted = (env = {}, platform = "linux") => ({ platform, env: { ...HOSTED, ...env } });

function load(path, context, modules = () => ({})) {
  const code = ts.transpileModule(fs.readFileSync(new URL("../" + path, import.meta.url), "utf8"),
    { compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022 } }).outputText;
  const scope = { exports: {}, Response, Request, Headers, URL, URLSearchParams, AbortSignal, AbortController, Buffer,
    setTimeout, clearTimeout, console: { warn() {}, error() {}, log() {} }, require: modules, ...context };
  vm.runInNewContext(code, scope);
  return scope.exports;
}
// The server's own address is not the public one, as behind App Service.
const incoming = (path, { method = "GET", headers = {}, body, signal } = {}) => new NextRequest("http://0.0.0.0:8080" + path,
  { method, body, signal, headers: { host: HOST, "sec-fetch-site": "same-origin", ...headers } });
const plain = value => JSON.parse(JSON.stringify(value));
const settle = () => new Promise(resolve => setTimeout(resolve, 5));

test("collection runs only on local Windows development or on the opted-in site with sign-in", () => {
  const runtime = (process) => runtimeModule(process).m365Runtime();
  const local = { platform: "win32", env: { NODE_ENV: "development", NEXTAUTH_URL: "http://localhost:3000" } };
  assert.equal(runtime(local), "local");
  assert.equal(runtime({ ...local, platform: "linux" }), null);
  assert.equal(runtime({ ...local, env: { ...local.env, NEXTAUTH_URL: SITE } }), null);
  assert.equal(runtime(hosted()), "hosted");
  assert.equal(runtime(hosted({}, "win32")), null);
  for (const change of [{ M365_HOSTED_COLLECTION: undefined }, { M365_HOSTED_COLLECTION: "true" }, { M365_STAGE_C: undefined },
    { WEBSITE_HOSTNAME: undefined }, { WEBSITE_HOSTNAME: "other.example.invalid" }, { NEXTAUTH_URL: "http://" + HOST },
    { NEXTAUTH_URL: SITE + "/" }, { NODE_ENV: "test" }, { NODE_ENV: "development" }, { DISABLE_AUTH: "true" },
    { NEXT_PUBLIC_DISABLE_AUTH: "true" }]) {
    assert.equal(runtime(hosted(change)), null, JSON.stringify(change));
  }
});

test("hosted requests must come from the site's own pages, at its public address", () => {
  const { m365RequestAllowed } = runtimeModule(hosted());
  const allowed = headers => m365RequestAllowed(incoming("/x", { headers }));
  assert.equal(allowed({}), true);
  assert.equal(allowed({ origin: SITE }), true);
  for (const headers of [{ host: "other.example.invalid" }, { host: "0.0.0.0:8080" }, { origin: "https://other.example.invalid" },
    { "sec-fetch-site": "cross-site" }, { "sec-fetch-site": "same-site" }, { authorization: "Bearer x" }]) {
    assert.equal(allowed(headers), false, JSON.stringify(headers));
  }
  assert.equal(m365RequestAllowed(new Request(SITE + "/x", { headers: { host: HOST } })), false);
  assert.equal(runtimeModule(hosted({ M365_HOSTED_COLLECTION: "0" })).m365RequestAllowed(incoming("/x")), false);
});

test("hosted Intune needs its own switch and the verified connection, never the local operator setting", () => {
  const token = ["e30", Buffer.from(JSON.stringify({ aud: "https://graph.microsoft.com", tid: tenant, oid: operator, appid: client,
    azp: client, scp: "DeviceManagementConfiguration.Read.All DeviceManagementApps.Read.All", idtyp: "user",
    exp: Math.floor(Date.now() / 1000) + 3600, nbf: 0 })).toString("base64url"), "sig"].join(".");
  const check = (process, verified) => {
    const module = load("app/api/m365/intune/controlled-generate/delegation.ts", { process }, () => runtimeModule(process));
    return [module.intuneCollectionEnabled(), module.verifyIntuneDelegation(token, tenant, tenant, operator, verified)];
  };
  const verified = { operator, tenant };
  assert.deepEqual(check(hosted({ INTUNE_COLLECTION_ENABLED: "1" }), verified), [true, true]);
  assert.deepEqual(check(hosted({ INTUNE_COLLECTION_ENABLED: "1" })), [true, false]);
  assert.deepEqual(check(hosted(), verified), [false, false]);
  assert.deepEqual(check(hosted({ INTUNE_COLLECTION_ENABLED: "1", M365_HOSTED_COLLECTION: "" }), verified), [true, false]);
  const local = { platform: "win32", env: { ...HOSTED, NODE_ENV: "development", NEXTAUTH_URL: "http://localhost:3000" } };
  assert.deepEqual(check(local), [true, true]);
});

function jobs(process = hosted()) {
  let user = "owner-a";
  const connections = {};
  const connection = session => (connections[session.sub] ??= new AbortController()).signal;
  const timers = [];
  const clock = { now: 1_000_000 };
  const module = load("app/api/m365/entra/jobs.ts", { process, Date: { now: () => clock.now },
    setInterval: run => { timers.push(run); return { unref() {} }; }, clearInterval() {} }, name => {
    if (name === "node:crypto") return { randomUUID };
    if (name === "next-auth/jwt") return { getToken: async () => user && { sub: user } };
    if (name === "next/server") return { NextRequest };
    if (name === "./stage-c") return { stageCConnectionSignal: connection };
    assert.equal(name, "../runtime");
    return runtimeModule(process);
  });
  const post = (generate, headers = {}, as = "owner-a") => {
    user = as;
    return module.startGeneration(incoming("/api/m365/entra/generate", { method: "POST", body: "data",
      headers: { "content-length": "4", "x-m365-graph-token": "synthetic", ...headers } }), generate);
  };
  const ask = (id, as = "owner-a") => module.readGeneration(incoming("/j"), { sub: as }, id);
  const cancel = (id, as = "owner-a") => module.cancelGeneration(incoming("/j", { method: "DELETE" }), { sub: as }, id);
  return { post, ask, cancel, clock, tick: () => timers.forEach(run => run()) };
}

test("a background generation belongs to its owner and hands its result over once", async () => {
  const run = jobs();
  let finish;
  let seen;
  const started = await run.post(async request => {
    seen = { body: await request.text(), token: request.headers.get("x-m365-graph-token"), host: request.headers.get("host") };
    return new Promise(resolve => { finish = resolve; });
  });
  assert.equal(started.status, 202);
  assert.equal(started.headers.get("cache-control"), "no-store");
  const { job_id: id } = await started.json();
  await settle();
  assert.deepEqual(seen, { body: "data", token: "synthetic", host: HOST });
  assert.deepEqual(await (await run.ask(id)).json(), { state: "running" });
  assert.equal((await run.ask(id, "owner-b")).status, 404);
  assert.equal((await run.post(async () => assert.fail())).status, 409);
  finish(Response.json({ task_id: "entra-1" }, { status: 202 }));
  await settle();
  assert.equal((await run.ask(id, "owner-b")).status, 404);
  assert.deepEqual(await (await run.ask(id)).json(), { state: "done", status: 202, body: { task_id: "entra-1" } });
  assert.equal((await run.ask(id)).status, 404);

  const failed = await (await run.post(async () => { throw new Error("private detail"); })).json();
  await settle();
  const result = await (await run.ask(failed.job_id)).json();
  assert.equal(result.status, 502);
  assert.doesNotMatch(JSON.stringify(result), /private detail/);
});

test("leaving the page, or no longer asking, cancels the collection", async () => {
  const run = jobs();
  const signals = [];
  const wait = request => { signals.push(request.signal); return new Promise(() => {}); };
  const first = await (await run.post(wait)).json();
  await run.cancel(first.job_id, "owner-b");
  assert.equal(signals[0].aborted, false);
  assert.equal((await run.cancel(first.job_id)).status, 204);
  assert.equal(signals[0].aborted, true);
  const second = await (await run.post(wait)).json();
  run.clock.now += 100_000;
  await run.ask(second.job_id);
  run.clock.now += 100_000;
  run.tick();
  assert.equal(signals[1].aborted, false);
  run.clock.now += 30_000;
  run.tick();
  assert.equal(signals[1].aborted, true);
  assert.equal((await run.ask(second.job_id)).status, 404);
});

test("background generation refuses other runtimes, sign-out, other sites, oversized bodies and too many at once", async () => {
  const never = async () => assert.fail("must not run");
  const local = { platform: "win32", env: { ...HOSTED, NODE_ENV: "development", NEXTAUTH_URL: "http://localhost:3000" } };
  assert.equal((await jobs(local).post(never)).status, 403);
  assert.equal((await jobs(hosted({ M365_HOSTED_COLLECTION: "" })).post(never)).status, 403);
  const run = jobs();
  assert.equal((await run.post(never, {}, null)).status, 401);
  assert.equal((await run.post(never, { "sec-fetch-site": "cross-site" })).status, 403);
  assert.equal((await run.post(never, { "content-length": String(14 * 1024 * 1024) })).status, 413);
  for (const owner of ["a", "b", "c"]) assert.equal((await run.post(() => new Promise(() => {}), {}, owner)).status, 202);
  assert.equal((await run.post(never, {}, "d")).status, 429);
});

test("the job route checks the session itself", async () => {
  let session = null;
  const calls = [];
  const route = load("app/api/m365/entra/generate/[jobId]/route.ts", { process: hosted() }, name => name === "next-auth/jwt"
    ? { getToken: async () => session }
    : { readGeneration: async (_request, { sub }, id) => (calls.push(["read", sub, id]), Response.json({})),
      cancelGeneration: async (_request, { sub }, id) => (calls.push(["cancel", sub, id]), Response.json({})) });
  const context = { params: Promise.resolve({ jobId: "job" }) };
  assert.equal((await route.GET(incoming("/j"), context)).status, 401);
  session = { sub: "owner-a" };
  await route.GET(incoming("/j"), context);
  await route.DELETE(incoming("/j", { method: "DELETE" }), context);
  assert.deepEqual(calls, [["read", "owner-a", "job"], ["cancel", "owner-a", "job"]]);
});

function browser(answers, env = { NODE_ENV: "production", NEXT_PUBLIC_M365_HOSTED: "1" }, { account = null } = {}) {
  const sent = [];
  const module = load("lib/m365-stage-c.ts", { process: { env }, window: { location: { origin: SITE } }, FormData, encodeURIComponent,
    setTimeout: (run, ms) => { assert.equal(ms, 3000); return setTimeout(run, 0); },
    fetch: async (url, init) => {
      sent.push({ url: String(url), init });
      const answer = answers[Math.min(sent.length, answers.length) - 1];
      if (answer instanceof Error) throw answer;
      return typeof answer === "function" ? answer(init) : Response.json(answer.body, { status: answer.status ?? 200 });
    } }, name => name.includes("msal") ? { ensureMsalInitialized: async () => {}, msalInstance: { getActiveAccount: () => account,
      getAllAccounts: () => [], acquireTokenSilent: async () => { throw new Error("no token"); } } } : { SECTIONS: [], ENTRA_GRAPH_SCOPES: [] });
  return { module, sent };
}

test("without a connection the hosted page still opens earlier documents, and nothing else", async () => {
  const run = browser([{ body: { data: [] } }]);
  assert.equal((await run.module.fetchM365Task("/api/m365/entra/tasks")).status, 200);
  assert.equal(run.sent.length, 1);
  assert.equal((await run.module.fetchM365Task("/api/m365/entra/generate", { method: "POST" })).status, 401);
  assert.equal(run.sent.length, 1);
  const local = browser([{ body: {} }], { NODE_ENV: "development", NEXT_PUBLIC_M365_STAGE_C: "1" });
  assert.equal((await local.module.fetchM365Task("/api/m365/entra/tasks")).status, 401);
  assert.equal(local.sent.length, 0);
});

test("the hosted switch enables Stage C only in a hosted build", () => {
  const enabled = env => browser([], env).module.stageCEnabled();
  assert.equal(enabled({ NODE_ENV: "production", NEXT_PUBLIC_M365_HOSTED: "1" }), true);
  assert.equal(enabled({ NODE_ENV: "production", NEXT_PUBLIC_M365_HOSTED: "" }), false);
  assert.equal(enabled({ NODE_ENV: "production", NEXT_PUBLIC_M365_STAGE_C: "1" }), false);
  assert.equal(enabled({ NODE_ENV: "development", NEXT_PUBLIC_M365_HOSTED: "1" }), false);
});

test("History shows earlier documents by owner and connected ones only with their connection", async () => {
  const bound = JSON.stringify({ tenant, operator });
  const tasks = (path, access, answer, env) => {
    const sent = [];
    const process = hosted(env);
    const module = load(path, { process, fetch: async (url, init) => { sent.push(init); return answer(init.headers["X-Bound"]); } }, name => {
      if (name === "next-auth/jwt") return { getToken: async () => ({ sub: "owner-a" }) };
      if (name.endsWith("/runtime")) return runtimeModule(process);
      return { stageCRequested: () => true, STAGE_C_BINDING_HEADER: "X-Bound", verifyStageCBinding: async () => access };
    });
    return { module, sent };
  };
  const verified = { status: "verified", binding: { tenant, operator }, signal: new AbortController().signal };
  const reconnect = { status: "reconnect" };
  const lists = binding => Response.json({ data: [{ id: binding ? "connected" : "earlier" }] });
  const list = async (access, env) => {
    const run = tasks("app/api/m365/entra/tasks/route.ts", access, lists, env);
    const response = await run.module.GET(incoming("/api/m365/entra/tasks"));
    return [response.status, run.sent.map(init => init.headers["X-Bound"]), response.ok && (await response.json()).data.map(item => item.id)];
  };
  assert.deepEqual(plain(await list(verified)), [200, [null, bound], ["earlier", "connected"]]);
  assert.deepEqual(plain(await list(reconnect)), [200, [null], ["earlier"]]);
  assert.deepEqual((await list(reconnect, { M365_HOSTED_COLLECTION: "" })).slice(0, 1), [401]);

  const id = "entra-" + "a".repeat(32);
  const open = async (access, method, owned, env) => {
    const run = tasks("app/api/m365/entra/tasks/[taskId]/route.ts", access,
      binding => Boolean(binding) === owned ? Response.json({ ok: true }) : Response.json({}, { status: 404 }), env);
    const request = incoming("/api/m365/entra/tasks/" + id, { method, headers: { origin: SITE } });
    const response = await run.module[method](request, { params: Promise.resolve({ taskId: id }) });
    assert.ok(run.sent.every(init => init.method === method && init.headers["X-Entra-Owner"] === "owner-a"));
    return [response.status, run.sent.length];
  };
  for (const method of ["GET", "DELETE"]) {
    assert.deepEqual(await open(verified, method, true), [200, 1]);
    assert.deepEqual(await open(verified, method, false), [200, 2]);
    assert.deepEqual(await open(reconnect, method, false), [200, 1]);
    assert.deepEqual(await open(reconnect, method, true), [404, 1]);
    assert.deepEqual(await open(reconnect, method, false, { M365_HOSTED_COLLECTION: "" }), [401, 0]);
  }
});

test("the hosted page asks the server which services it offers, except SharePoint and Teams without their client id", () => {
  const functions = (env, origin) => {
    const module = load("lib/entra-final-config.ts", { process: { env }, window: { location: { origin } } });
    return Object.fromEntries(Object.entries(module).filter(([name]) => /^local\w+Enabled$/.test(name)).map(([name, run]) => [name, run()]));
  };
  const on = result => Object.keys(result).filter(name => result[name]).sort();
  const build = { NODE_ENV: "production", NEXT_PUBLIC_M365_HOSTED: "1", NEXT_PUBLIC_AZURE_CLIENT_ID: client };
  const ids = { NEXT_PUBLIC_TEAMS_CLIENT_ID: client, NEXT_PUBLIC_SHAREPOINT_CLIENT_ID: client };
  assert.deepEqual(on(functions(build, SITE)),
    ["localAlertPolicyCollectionEnabled", "localDefenderEnabled", "localExchangeEnabled", "localPurviewCollectionEnabled"]);
  assert.deepEqual(on(functions({ ...build, ...ids, NEXT_PUBLIC_TEAMS_INTERACTIVE_SIGNIN: "1" }, SITE)),
    ["localAlertPolicyCollectionEnabled", "localDefenderEnabled", "localExchangeEnabled", "localPurviewCollectionEnabled",
      "localSharePointEnabled", "localTeamsEnabled"]);
  assert.deepEqual(on(functions({ ...build, ...ids, NEXT_PUBLIC_M365_HOSTED: "" }, SITE)), []);
});
