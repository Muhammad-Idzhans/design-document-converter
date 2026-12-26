// Two synthetic client tenants on the hosted site: the real connection, job and Intune code with stand-in Microsoft keys and
// Graph. Nothing leaves this process.
import "./offline.mjs";
import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import vm from "node:vm";
import ts from "typescript";
import { randomUUID } from "node:crypto";
import { NextRequest } from "next/server.js";
import { createLocalJWKSet, decodeJwt, exportJWK, generateKeyPair, jwtVerify, SignJWT } from "jose";
import { runtimeModule } from "./m365-runtime.mjs";

const HOST = "test.example.invalid";
const client = "33333333-3333-4333-8333-333333333333";
const party = async (digit, upn) => {
  const id = `${digit.repeat(8)}-${digit.repeat(4)}-4${digit.repeat(3)}-8${digit.repeat(3)}-`;
  const keys = await generateKeyPair("RS256");
  return { tenant: id + digit.repeat(12), operator: id + "0".repeat(11) + "1", upn, keys,
    jwks: createLocalJWKSet({ keys: [await exportJWK(keys.publicKey)] }) };
};
const A = await party("a", "operator@a.example.invalid");
const B = await party("b", "operator_enfrasys.invalid#EXT#@b.example.invalid");
const encode = value => Buffer.from(JSON.stringify(value)).toString("base64url");
const now = () => Math.floor(Date.now() / 1000);
const graphToken = (who, claims = {}) => [encode({ alg: "RS256" }), encode({ ver: "1.0", iss: `https://sts.windows.net/${who.tenant}/`,
  aud: "https://graph.microsoft.com", tid: who.tenant, oid: who.operator, appid: client, exp: now() + 600, idtyp: "user",
  scp: "User.Read DeviceManagementConfiguration.Read.All DeviceManagementApps.Read.All", ...claims }), "synthetic"].join(".");
const idToken = (who, nonce, { claims = {}, issuer = who.tenant, key = who.keys.privateKey, audience = client } = {}) =>
  new SignJWT({ nonce, oid: who.operator, tid: who.tenant, ...claims }).setProtectedHeader({ alg: "RS256" })
    .setIssuer(`https://login.microsoftonline.com/${issuer}/v2.0`).setAudience(audience).setSubject("subject").setIssuedAt()
    .setExpirationTime("5m").sign(key);
const user = name => ({ sub: name, clientConnectionSession: randomUUID() });
const incoming = (headers = {}, init = {}) => new NextRequest("http://0.0.0.0:8080/api/m365/entra/generate",
  { ...init, headers: { host: HOST, "sec-fetch-site": "same-origin", ...headers } });
const settle = () => new Promise(resolve => setTimeout(resolve, 5));

function site(allowed = "*") {
  const env = { NODE_ENV: "production", M365_HOSTED_COLLECTION: "1", M365_STAGE_C: "1", WEBSITE_HOSTNAME: HOST,
    NEXTAUTH_URL: "https://" + HOST, NEXTAUTH_SECRET: "synthetic", NEXT_PUBLIC_AZURE_CLIENT_ID: client,
    INTUNE_COLLECTION_ENABLED: "1", ...(allowed === null ? {} : { M365_ALLOWED_TENANTS: allowed }) };
  const process = { platform: "linux", env };
  const seen = { graph: [], keys: [], unapproved: null };
  let session;
  const context = vm.createContext({ process, Response, Request, Headers, URL, URLSearchParams, AbortSignal, AbortController,
    Buffer, setTimeout, clearTimeout, setInterval, clearInterval, console: { warn() {} },
    fetch: async (url, init) => {
      const { hostname, pathname } = new URL(url);
      assert.equal(hostname, "graph.microsoft.com");
      const claims = decodeJwt(init.headers.Authorization.slice(7));
      seen.graph.push([claims.tid, pathname]);
      if (claims.tid === seen.unapproved) return Response.json({ error: { code: "Authorization_RequestDenied" } }, { status: 403 });
      const who = [A, B].find(item => item.tenant === claims.tid);
      return Response.json(pathname === "/v1.0/me" ? { id: who.operator, userPrincipalName: who.upn } : { value: [{ id: who.tenant }] });
    } });
  const load = (path, modules) => {
    const code = ts.transpileModule(fs.readFileSync(new URL("../app/api/m365/" + path, import.meta.url), "utf8"),
      { compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022 } }).outputText;
    const exports = {};
    vm.runInContext(`(function (exports, require) {${code}\n})`, context)(exports, name => {
      assert.ok(Object.hasOwn(modules, name), name);
      return modules[name];
    });
    return exports;
  };
  const runtime = runtimeModule(process);
  const stageC = load("entra/stage-c.ts", { "node:crypto": { randomUUID }, "../runtime": runtime,
    jose: { decodeJwt, jwtVerify, createRemoteJWKSet: url => {
      const tenant = url.pathname.split("/")[1];
      assert.equal(url.href, `https://login.microsoftonline.com/${tenant}/discovery/v2.0/keys`);
      seen.keys.push(tenant);
      return [A, B].find(item => item.tenant === tenant)?.jwks;
    } } });
  const jobs = load("entra/jobs.ts", { "node:crypto": { randomUUID }, "next/server": { NextRequest }, "../runtime": runtime,
    "./stage-c": stageC, "next-auth/jwt": { getToken: async () => session } });
  const intune = load("intune/controlled-generate/delegation.ts", { "../../runtime": runtime });
  const connect = async (as, who, { proof, bearer = graphToken(who) } = {}) => {
    const { nonce } = stageC.beginStageCConnection(as);
    return stageC.finishStageCConnection(incoming({ "x-m365-graph-token": bearer }), as, await (proof ?? (value => idToken(who, value)))(nonce));
  };
  const verify = (as, bearer) => stageC.verifyStageCBinding(incoming({ "x-m365-graph-token": bearer }), as);
  const generate = async (as, run) => {
    session = as;
    const response = await jobs.startGeneration(incoming({ "content-length": "4" }, { method: "POST", body: "data" }), run);
    return [response.status, (await response.json()).job_id];
  };
  const read = async (as, id) => {
    const response = await jobs.readGeneration(incoming(), as, id);
    return [response.status, await response.json()];
  };
  return { env, seen, stageC, runtime, intune, connect, verify, generate, read };
}

test("two users connect to two client tenants at the same time and stay apart", async () => {
  const run = site();
  const [first, second] = [user("one"), user("two")];
  assert.deepEqual(await Promise.all([run.connect(first, A), run.connect(second, B)]), [true, true]);
  assert.deepEqual(run.seen.keys.sort(), [A.tenant, B.tenant]);
  const [a, b] = await Promise.all([run.verify(first, graphToken(A)), run.verify(second, graphToken(B))]);
  for (const [access, who] of [[a, A], [b, B]]) {
    assert.equal(access.status, "verified");
    assert.deepEqual({ ...access.operator }, { tenant: who.tenant, operator: who.operator, upn: who.upn });
    assert.equal(run.runtime.m365Tenant(access.operator), who.tenant);
  }
  const reads = run.seen.graph.length;
  assert.equal((await run.verify(first, graphToken(B))).status, "unverified");
  assert.equal((await run.verify(second, graphToken(A))).status, "unverified");
  // Tenant B's token relabelled as another operator or client is refused too, all before Microsoft is asked.
  for (const claims of [{ oid: A.operator }, { appid: A.operator }, { iss: `https://sts.windows.net/${A.tenant}/` }, { exp: now() - 5 },
    { aud: "https://management.azure.com" }, { idtyp: "app" }]) {
    assert.notEqual((await run.verify(second, graphToken(B, claims))).status, "verified", JSON.stringify(claims));
  }
  assert.equal(run.seen.graph.length, reads);
});

test("a connection's tenant is the one Microsoft signed, whatever the browser sends", async () => {
  const run = site();
  const refused = [
    ["signed by tenant A, naming tenant B", B, { proof: nonce => idToken(B, nonce, { key: A.keys.privateKey }) }],
    ["issued by tenant A, naming tenant B", B, { proof: nonce => idToken(A, nonce, { claims: { tid: B.tenant } }) }],
    ["ID token of tenant A with a Graph token of tenant B", A, { bearer: graphToken(B) }],
    ["another nonce", A, { proof: () => idToken(A, randomUUID()) }],
    ["no tenant", A, { proof: nonce => idToken(A, nonce, { claims: { tid: undefined } }) }],
  ];
  for (const [name, who, options] of refused) {
    const as = user("one");
    assert.equal(await run.connect(as, who, options), false, name);
    assert.equal((await run.verify(as, graphToken(who))).status, "reconnect", name);
  }
});

test("only allowed client tenants connect, and removing one ends its access", async () => {
  const both = `${A.tenant.toUpperCase()}, ${B.tenant}`;
  for (const [allowed, a, b] of [["*", true, true], [both, true, true], [A.tenant, true, false], ["", false, false],
    [null, false, false], ["all", false, false], [A.tenant + " " + B.tenant, false, false], ["*," + B.tenant, false, true]]) {
    const run = site(allowed);
    assert.deepEqual([await run.connect(user("one"), A), await run.connect(user("two"), B)], [a, b], String(allowed));
  }
  const run = site(both);
  // The pilot's single-tenant setting has no effect on the hosted site.
  run.env.EXCHANGE_PROBE_TENANT_ID = A.tenant;
  assert.equal(run.runtime.m365Tenant(), undefined);
  const as = user("one");
  assert.equal(await run.connect(as, B), true);
  run.env.M365_ALLOWED_TENANTS = A.tenant;
  assert.equal((await run.verify(as, graphToken(B))).status, "unverified");
  assert.equal(run.runtime.m365Tenant({ tenant: B.tenant }), undefined);
});

test("the wildcard skips no check: Microsoft's proof and the client tenant's own approval are still needed", async () => {
  const run = site("*");
  // Only a real tenant id is a tenant; the sign-in names that stand for any tenant are not.
  for (const tid of ["common", "organizations", "consumers", "*", "", A.tenant + "/", A.tenant + "," + B.tenant]) {
    assert.equal(await run.connect(user("one"), A, { proof: nonce => idToken(A, nonce, { claims: { tid } }) }), false, tid);
    assert.equal(run.runtime.m365Tenant({ tenant: tid }), undefined, tid);
  }
  assert.deepEqual([run.seen.keys, run.seen.graph], [[], []]);
  assert.equal(await run.connect(user("one"), A, { proof: nonce => idToken(A, nonce, { audience: A.operator }) }), false, "another application");
  assert.equal(await run.connect(user("one"), A, { bearer: graphToken(A, { scp: "Policy.Read.All" }) }), false, "missing permission");
  assert.equal(run.seen.graph.length, 0);

  // A tenant whose administrator has not approved the application, or has withdrawn the approval.
  const as = user("one");
  run.seen.unapproved = B.tenant;
  assert.equal(await run.connect(as, B), false);
  assert.equal((await run.verify(as, graphToken(B))).status, "reconnect");
  assert.equal((await run.generate(as, () => assert.fail("must not run")))[0], 401);
  run.seen.unapproved = null;
  assert.equal(await run.connect(as, B), true);
  run.seen.unapproved = B.tenant;
  assert.equal((await run.verify(as, graphToken(B))).status, "unverified");

  // It decides nothing on its own: no connection means no tenant, also with the pilot's setting present.
  run.env.EXCHANGE_PROBE_TENANT_ID = A.tenant;
  assert.equal(run.runtime.m365Tenant(), undefined);
  assert.equal((await run.verify(user("two"), graphToken(A))).status, "reconnect");
  for (const [name, value] of [["M365_STAGE_C", "0"], ["DISABLE_AUTH", "true"], ["M365_HOSTED_COLLECTION", undefined], ["NEXTAUTH_URL", "https://other.example.invalid"]]) {
    const other = site("*");
    if (value === undefined) delete other.env[name]; else other.env[name] = value;
    assert.equal(other.runtime.m365TenantAllowed(A.tenant), false, name);
  }
});

test("switching client tenant ends everything of the previous one", async () => {
  const run = site();
  const as = user("one");
  await run.connect(as, A);
  const first = await run.verify(as, graphToken(A));
  run.stageC.recordAccessDenials(as, first.signal, ["users"], ["users"]);
  assert.equal(Object.keys(run.stageC.recordedDenialStatuses(as, first.signal)).length, 1);
  let working;
  const [, id] = await run.generate(as, request => { working = request.signal; return new Promise(resolve => {
    request.signal.addEventListener("abort", () => resolve(Response.json({ task_id: "of-tenant-a" }))); }); });
  await settle();
  assert.deepEqual(await run.read(as, id), [200, { state: "running" }]);

  assert.equal(await run.connect(as, B), true);
  assert.equal(first.signal.aborted, true);
  assert.equal(working.aborted, true);
  await settle();
  assert.equal((await run.read(as, id))[0], 404);
  assert.equal((await run.verify(as, graphToken(A))).status, "unverified");
  const second = await run.verify(as, graphToken(B));
  assert.equal(second.operator.tenant, B.tenant);
  assert.deepEqual(Object.keys(run.stageC.recordedDenialStatuses(as, second.signal)), []);
  // A result of tenant A that arrives late is not written to the new connection either.
  run.stageC.recordAccessDenials(as, first.signal, ["users"], ["users"]);
  assert.deepEqual(Object.keys(run.stageC.recordedDenialStatuses(as, second.signal)), []);
});

test("a finished document of tenant A is not handed to a connection to tenant B", async () => {
  const run = site();
  const as = user("one");
  await run.connect(as, A);
  const [, id] = await run.generate(as, async () => Response.json({ task_id: "of-tenant-a" }, { status: 202 }));
  await settle();
  await run.connect(as, B);
  assert.equal((await run.read(as, id))[0], 404);
  await run.connect(as, A);
  assert.equal((await run.read(as, id))[0], 404);
});

test("a collection of an ended connection does not block its user, but still counts for the server", async () => {
  const run = site();
  const as = user("one");
  const turns = [];
  // As in the worker queue: a cancelled collection ends only when its turn comes.
  const waiting = request => new Promise(resolve => { turns.push(resolve); }).then(() => {
    request.signal.throwIfAborted();
    return Response.json({ task_id: "x" });
  });
  await run.connect(as, A);
  const [, first] = await run.generate(as, waiting);
  assert.equal((await run.generate(as, () => assert.fail("must not run")))[0], 409);
  await run.connect(as, B);
  const [status, second] = await run.generate(as, waiting);
  assert.equal(status, 202);
  assert.equal((await run.generate(as, () => assert.fail("must not run")))[0], 409);
  assert.equal((await run.read(as, first))[0], 404);
  assert.deepEqual(await run.read(as, second), [200, { state: "running" }]);

  // Two waiting collections, one of them ended, and a third reach the server's limit of three.
  const [other, late] = [user("two"), user("three")];
  await Promise.all([run.connect(other, A), run.connect(late, B)]);
  assert.equal((await run.generate(other, waiting))[0], 202);
  assert.equal((await run.generate(late, () => assert.fail("must not run")))[0], 429);
  turns[0]();
  await settle();
  assert.equal((await run.read(as, first))[0], 404);
  assert.equal((await run.generate(late, async () => Response.json({})))[0], 202);
  turns.slice(1).forEach(turn => turn());
  await settle();
  assert.deepEqual(await run.read(as, second), [200, { state: "done", status: 200, body: { task_id: "x" } }]);
});

test("background documents of two tenants run side by side; one user's other sign-in cannot read them", async () => {
  const run = site();
  const [first, second, elsewhere] = [user("one"), user("two"), user("one")];
  await Promise.all([run.connect(first, A), run.connect(second, B), run.connect(elsewhere, B)]);
  const work = (as, who) => run.generate(as, async () => {
    await settle();
    const access = await run.verify(as, graphToken(who));
    return Response.json({ tenant: access.operator.tenant });
  });
  const [[, a], [, b]] = [await work(first, A), await work(second, B)];
  for (const [as, id] of [[second, a], [first, b], [elsewhere, a], [user("one"), a]]) assert.equal((await run.read(as, id))[0], 404);
  await new Promise(resolve => setTimeout(resolve, 40));
  assert.deepEqual(await run.read(first, a), [200, { state: "done", status: 200, body: { tenant: A.tenant } }]);
  assert.deepEqual(await run.read(second, b), [200, { state: "done", status: 200, body: { tenant: B.tenant } }]);
  assert.equal((await run.generate(user("three"), () => assert.fail("must not run")))[0], 401);
});

test("Intune tokens are accepted only for the verified tenant and operator", () => {
  const run = site();
  const check = (token, who, { tenant = who.tenant, selected = who.tenant, operator = who.operator, verified = who } = {}) =>
    run.intune.verifyIntuneDelegation(token, tenant, selected, operator, verified);
  for (const [who, other] of [[A, B], [B, A]]) {
    assert.equal(check(graphToken(who), who), true);
    assert.equal(check(graphToken(other), who), false);
    assert.equal(check(graphToken(who), who, { verified: other }), false);
    assert.equal(check(graphToken(who), who, { tenant: other.tenant }), false);
    assert.equal(check(graphToken(who), who, { selected: other.tenant }), false);
    assert.equal(check(graphToken(who), who, { operator: other.operator }), false);
    assert.equal(check(graphToken(who), who, { verified: null }), false);
    assert.equal(check(graphToken(who, { oid: other.operator }), who), false);
  }
});
