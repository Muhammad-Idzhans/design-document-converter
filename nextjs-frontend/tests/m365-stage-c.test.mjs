import "./offline.mjs";
import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import vm from "node:vm";
import ts from "typescript";
import { randomUUID } from "node:crypto";
import { createRequire } from "node:module";
import { NextRequest } from "next/server.js";
import { encode as encodeAppSession, getToken } from "next-auth/jwt";
import { runtimeModule } from "./m365-runtime.mjs";

const require = createRequire(import.meta.url);
const { AuthHandler } = require("../node_modules/next-auth/core");
import { createLocalJWKSet, decodeJwt, exportJWK, generateKeyPair, jwtVerify, SignJWT } from "jose";

const tenant = "11111111-1111-1111-1111-111111111111";
const operator = "22222222-2222-2222-2222-222222222222";
const client = "33333333-3333-3333-3333-333333333333";
const other = "44444444-4444-4444-4444-444444444444";
const task = "entra-aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa";
const sessionId = "55555555-5555-5555-5555-555555555555";
const issuer = "https://login.microsoftonline.com/" + tenant + "/v2.0";
const keys = await generateKeyPair("RS256");
const otherKeys = await generateKeyPair("RS256");
const jwks = createLocalJWKSet({ keys: [await exportJWK(keys.publicKey)] });
const signedProof = (nonce, oid, { proofIssuer = issuer, audience = client, privateKey = keys.privateKey,
  claims = {}, expired = false } = {}) => new SignJWT({ nonce, oid, tid: tenant, ...claims })
  .setProtectedHeader({ alg: "RS256" }).setIssuer(proofIssuer).setAudience(audience)
  .setSubject("different-client-subject").setIssuedAt().setExpirationTime(expired ? Math.floor(Date.now() / 1000) - 60 : "5m")
  .sign(privateKey);
const base = "http://localhost:3000/api/m365/entra/";
// The Policy.Read.All connection-time probes, one bounded read per category.
const POLICY_PROBES = ["/v1.0/policies/identitySecurityDefaultsEnforcementPolicy", "/v1.0/policies/authenticationMethodsPolicy",
  "/v1.0/identity/conditionalAccess/policies", "/v1.0/identity/conditionalAccess/namedLocations"];
const POLICY_CATEGORIES = ["defaults", "methods", "policies", "locations"];
const json = value => JSON.parse(JSON.stringify(value));
const encode = value => Buffer.from(JSON.stringify(value)).toString("base64url");
const token = (overrides = {}) => [encode({ alg: "RS256" }), encode({
  ver: "1.0", iss: "https://sts.windows.net/" + tenant + "/", aud: "https://graph.microsoft.com",
  tid: tenant, oid: operator, appid: client, exp: Math.floor(Date.now() / 1000) + 600,
  scp: "User.Read Policy.Read.All", ...overrides,
}), "synthetic"].join(".");

function load(file, context, require) {
  const source = fs.readFileSync(new URL("../" + file, import.meta.url), "utf8");
  const sandbox = { ...context, exports: {}, require };
  vm.runInNewContext(ts.transpileModule(source, { compilerOptions: {
    module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022,
  } }).outputText, sandbox);
  return sandbox.exports;
}

function fixture({ owner = "app-user", operatorId = operator, organization = tenant, active = true,
  policyStatus = 200, policyError = "Authorization_RequestDenied", challenge = false, readSession, deviceStatus = () => 200 } = {}) {
  const graph = [];
  const forwarded = [];
  const diagnostics = [];
  const session = owner ? { sub: owner, clientConnectionSession: sessionId } : null;
  const env = { NODE_ENV: "development", M365_STAGE_C: active ? "1" : "0", NEXTAUTH_URL: "http://localhost:3000",
    NEXTAUTH_SECRET: "app-test", ENTRA_RENDER_SECRET: "x".repeat(32), EXCHANGE_PROBE_TENANT_ID: tenant,
    EXCHANGE_PROBE_OPERATOR_ID: operator, EXCHANGE_COLLECTION_ENABLED: "1", NEXT_PUBLIC_AZURE_CLIENT_ID: client };
  const context = { Response, URL, URLSearchParams, AbortSignal, AbortController, Headers, Buffer,
    console: { warn: (...args) => diagnostics.push(args.join(" ")) }, process: { platform: "win32", env },
    fetch: async (url, options) => {
      const path = new URL(url);
      if (path.hostname === "localhost") {
        forwarded.push({ path: path.pathname, query: path.search, ...options });
        return path.searchParams.has("document")
          ? new Response("saved document", { headers: { "Content-Type": "application/vnd.openxmlformats-officedocument.wordprocessingml.document" } })
          : Response.json({ data: [] });
      }
      assert.equal(path.hostname, "graph.microsoft.com");
      assert.equal(options.redirect, "error");
      graph.push(path.pathname);
      if (path.pathname === "/v1.0/me") return Response.json({ id: operatorId, userPrincipalName: "guest_example.invalid#EXT#@client.invalid" });
      if (path.pathname === "/v1.0/organization") return Response.json({ value: [{ id: organization }] });
      if (/^\/v1\.0\/device(App)?Management\//.test(path.pathname)) {
        const status = deviceStatus(path.pathname);
        return Response.json(status === 200 ? { value: [] } : { error: { code: "Forbidden" } }, { status });
      }
      assert.ok(POLICY_PROBES.includes(path.pathname), path.pathname);
      return Response.json(policyStatus === 200 ? { id: other, isEnabled: false } : { error: { code: policyError } },
        { status: policyStatus, headers: challenge ? { "www-authenticate": "Bearer error=insufficient_claims" } : {} });
    } };
  const stageC = load("app/api/m365/entra/stage-c.ts", context, name => {
    if (name === "node:crypto") return { randomUUID };
    if (name === "../runtime") return runtimeModule(context.process);
    assert.equal(name, "jose");
    return { decodeJwt, jwtVerify, createRemoteJWKSet: url => {
      assert.equal(url.href, "https://login.microsoftonline.com/" + tenant + "/discovery/v2.0/keys");
      return jwks;
    } };
  });
  const route = (path, modules = {}) => load("app/api/m365/entra/" + path, context, name => {
    if (name === "next-auth/jwt") return { getToken: readSession ?? (async () => session) };
    if (modules[name]) return modules[name];
    if (/^(\.\.\/)+runtime$/.test(name)) return runtimeModule(context.process);
    if (name.endsWith("intune/controlled-generate/delegation")) {
      return load("app/api/m365/intune/controlled-generate/delegation.ts", context, () => runtimeModule(context.process));
    }
    assert.match(name, /stage-c$/);
    return stageC;
  });
  const connection = route("connection/route.ts");
  async function enroll({ claims = {}, proofOptions = {}, bearer = token({ oid: operatorId }) } = {}) {
    const challenge = await connection.POST(connectionRequest("POST"));
    assert.equal(challenge.status, 200);
    const { nonce } = await challenge.json();
    const idToken = await signedProof(nonce, operatorId, { claims, ...proofOptions });
    const result = await connection.PUT(connectionRequest("PUT", { idToken, bearer }));
    return { result, idToken };
  }
  return { stageC, route, graph, forwarded, session, connection, enroll, diagnostics };

}

function request(path = "access", { method = "GET", bearer = token(), site = "same-origin", extra = {} } = {}) {
  const req = new Request(base + path, { method, headers: { "sec-fetch-site": site,
    ...(bearer ? { "X-M365-Graph-Token": bearer } : {}), ...extra } });
  req.nextUrl = new URL(req.url);
  return req;
}

function connectionRequest(method, { idToken, bearer, site = "same-origin" } = {}) {
  return new Request(base + "connection", { method, headers: {
    origin: "http://localhost:3000", "sec-fetch-site": site,
    ...(bearer ? { "X-M365-Graph-Token": bearer } : {}), ...(idToken ? { "Content-Type": "application/json" } : {}),
  }, ...(idToken ? { body: JSON.stringify({ idToken }) } : {}) });
}

test("a valid pre-Stage-C cookie refreshes its private binding before challenge, access and disconnect", async () => {
  const secret = "app-test";
  const name = "next-auth.session-token";
  const owner = "existing-app-owner";
  let options;
  load("app/api/auth/[...nextauth]/route.ts", { process: { env: { M365_STAGE_C: "1" } } }, module => {
    if (module === "node:crypto") return { randomUUID };
    if (module === "next-auth") return { default: config => { options = { ...config, secret }; } };
    assert.equal(module, "next-auth/providers/azure-ad");
    return {};
  });
  const run = fixture({ readSession: args => getToken({ ...args, secureCookie: false }) });
  let cookie = await encodeAppSession({ token: { sub: owner, email: "private@example.invalid" }, secret });
  const originalCookie = cookie;
  const wire = req => {
    const headers = new Headers(req.headers);
    if (cookie) headers.set("cookie", name + "=" + cookie);
    return new NextRequest(req, { headers });
  };
  const stageAccess = () => run.route("access/route.ts").GET(wire(request()));
  for (const method of ["POST", "DELETE"]) {
    const response = await run.connection[method](wire(connectionRequest(method)));
    assert.equal(response.status, 401);
    assert.deepEqual(await response.json(), { code: "session-refresh-required" });
  }
  assert.equal((await stageAccess()).status, 401);
  assert.equal(run.graph.length, 0);

  // The real installed NextAuth session handler decrypts and reissues the cookie.
  const refresh = value => AuthHandler({ options, req: { action: "session", method: "GET",
    cookies: { [name]: value }, headers: { host: "localhost:3000" } } });
  const [first, concurrent] = await Promise.all([refresh(originalCookie), refresh(originalCookie)]);
  assert.ok(first.body.user);
  assert.equal(first.body.clientConnectionSession, undefined);
  cookie = first.cookies.find(item => item.name === name).value;
  const refreshed = await getToken({ req: wire(request()), secret, secureCookie: false });
  assert.equal(refreshed.sub, owner);
  assert.match(refreshed.clientConnectionSession, /^[a-f0-9-]{36}$/);
  cookie = concurrent.cookies.find(item => item.name === name).value;
  assert.equal((await getToken({ req: wire(request()), secret, secureCookie: false })).clientConnectionSession,
    refreshed.clientConnectionSession);
  cookie = (await refresh(cookie)).cookies.find(item => item.name === name).value;

  const challenge = await run.connection.POST(wire(connectionRequest("POST")));
  assert.equal(challenge.status, 200);
  const { nonce } = await challenge.json();
  const idToken = await signedProof(nonce, operator);
  assert.equal((await run.connection.PUT(wire(connectionRequest("PUT", { idToken, bearer: token() })))).status, 204);
  assert.equal((await stageAccess()).status, 200);
  assert.equal((await run.connection.DELETE(wire(connectionRequest("DELETE")))).status, 204);
  assert.equal((await stageAccess()).status, 401);

  cookie = "";
  const noSession = await run.connection.POST(wire(connectionRequest("POST")));
  assert.equal(noSession.status, 401);
  assert.deepEqual(await noSession.json(), { code: "session-missing" });
  cookie = await encodeAppSession({ token: { name: "Unbound account" }, secret });
  const noSubject = await run.connection.POST(wire(connectionRequest("POST")));
  assert.deepEqual(await noSubject.json(), { code: "owner-missing" });
  assert.ok(run.diagnostics.every(line => /^\[stage-c\] (?:connection|access) application session: (?:session-refresh-required|session-missing|owner-missing)$/.test(line)));
});

test("connection refresh retries only the known legacy-session response", async () => {
  for (const code of ["session-refresh-required", "session-missing"]) {
    let requests = 0;
    let refreshes = 0;
    const browser = load("lib/m365-stage-c.ts", {
      fetch: async () => ++requests === 1 ? Response.json({ code }, { status: 401 }) : Response.json({ nonce: "test", tenant }),
    }, module => module === "next-auth/react" ? { getSession: async () => { refreshes++; } } : {});
    if (code === "session-refresh-required") {
      assert.deepEqual(await browser.beginStageCConnection(), { nonce: "test", tenant });
      assert.equal(requests, 2);
      assert.equal(refreshes, 1);
    } else {
      await assert.rejects(browser.beginStageCConnection(), /sign in again/i);
      assert.equal(requests, 1);
      assert.equal(refreshes, 0);
    }
  }
});

test("connection accepts a signed guest identity, with no mapping or app-owner OID equivalence", async () => {
  const run = fixture({ owner: "colleague", operatorId: other });
  const bearer = token({ oid: other });
  assert.equal((await run.stageC.verifyStageCBinding(request("access", { bearer }), run.session)).status, "reconnect");
  const { result, idToken } = await run.enroll();
  assert.equal(result.status, 204);
  assert.equal(await result.text(), "");
  assert.equal((await run.connection.PUT(connectionRequest("PUT", { idToken, bearer }))).status, 403);
  const verified = await run.stageC.verifyStageCBinding(request("access", { bearer }), run.session);
  assert.equal(verified.status, "verified");
  assert.deepEqual(json(verified.binding), { tenant, operator: other });
  assert.equal(verified.operator.upn, "guest_example.invalid#EXT#@client.invalid");
  for (const session of [{ sub: "different-owner", clientConnectionSession: sessionId },
    { ...run.session, clientConnectionSession: randomUUID() }, { sub: run.session.sub }]) {
    assert.equal((await run.stageC.verifyStageCBinding(request("access", { bearer }), session)).status, "reconnect");
  }
  assert.equal((await run.connection.DELETE(connectionRequest("DELETE"))).status, 204);
  assert.ok(verified.signal.aborted);
  assert.equal((await run.stageC.verifyStageCBinding(request("access", { bearer }), run.session)).status, "reconnect");
});

test("connection proof rejects substitution, forged tokens, replay and another session's challenge", async () => {
  const run = fixture();
  const older = await run.stageC.beginStageCConnection(run.session);
  const otherSession = { ...run.session, clientConnectionSession: randomUUID() };
  run.stageC.beginStageCConnection(otherSession);
  const oldProof = await signedProof(older.nonce, operator);
  assert.equal(await run.stageC.finishStageCConnection(connectionRequest("PUT", { bearer: token() }), otherSession, oldProof), false);
  const newer = await run.stageC.beginStageCConnection(run.session);
  assert.notEqual(older.nonce, newer.nonce);
  assert.equal((await run.connection.PUT(connectionRequest("PUT", { idToken: oldProof, bearer: token() }))).status, 403);
  const newProof = await signedProof(newer.nonce, operator);
  assert.equal((await run.connection.PUT(connectionRequest("PUT", { idToken: newProof, bearer: token() }))).status, 403);
  for (const options of [
    { proofOptions: { privateKey: otherKeys.privateKey } }, { proofOptions: { proofIssuer: "https://example.invalid" } },
    { proofOptions: { audience: other } }, { proofOptions: { expired: true } }, { claims: { tid: other } },
    { bearer: token({ oid: other }) },
  ]) {
    assert.equal((await run.enroll(options)).result.status, 403);
  }
  assert.equal(run.graph.length, 0);
});

test("connection route keeps default-off, same-origin, signed app session and Microsoft identity checks", async () => {
  assert.equal((await fixture({ active: false }).connection.POST(connectionRequest("POST"))).status, 404);
  assert.equal((await fixture().connection.POST(connectionRequest("POST", { site: "cross-site" }))).status, 404);
  assert.equal((await fixture({ owner: "" }).connection.POST(connectionRequest("POST"))).status, 401);
  const mismatch = fixture({ organization: other });
  assert.equal((await mismatch.enroll()).result.status, 403);
  const run = fixture();
  assert.equal((await run.enroll()).result.status, 204);
  run.graph.length = 0;
  for (const wire of [
    { bearer: token({ tid: other }) }, { bearer: token({ aud: "outlook" }) },
    { bearer: token({ scp: "Policy.Read.All" }) }, { bearer: token({ oid: other }) },
    { bearer: token({ appid: other }) }, { bearer: token({ idtyp: "app" }) },
    { site: "cross-site" }, { extra: { authorization: "Bearer outside" } },
  ]) {
    assert.equal((await run.stageC.verifyStageCBinding(request("access", wire), run.session)).status, "unverified");
  }
  assert.equal(run.graph.length, 0);
  assert.equal(run.forwarded.length, 0);
});

test("selector preflight reports narrow confirmed denial and leaves inconclusive categories eligible for a delegated attempt", async () => {
  for (const [config, expected] of [
    [{}, "unknown"], [{ policyStatus: 403 }, "denied"], [{ policyStatus: 403, challenge: true }, "unknown"],
    [{ policyStatus: 403, policyError: "unrecognized" }, "unknown"], [{ policyStatus: 503 }, "unknown"],
  ]) {
    const run = fixture(config);
    assert.equal((await run.enroll()).result.status, 204);
    run.graph.length = 0;
    const response = await run.route("access/route.ts").GET(request());
    assert.equal(response.status, 200);
    const result = await response.json();
    // Only a confirmed refusal is reported; every other outcome is absent, so the category stays eligible.
    assert.deepEqual(result.statuses, expected === "denied" ? Object.fromEntries(POLICY_CATEGORIES.map(id => [id, "denied"])) : {});
    assert.ok(result.unavailable.includes("sharepoint"));
    // Verification of the connection, then one bounded read per Policy.Read.All category; nothing is read for Users,
    // Deleted Users or Domains because the token does not carry those scopes.
    assert.deepEqual(run.graph.slice(0, 2), ["/v1.0/me", "/v1.0/organization"]);
    assert.deepEqual(run.graph.slice(2).sort(), [...POLICY_PROBES].sort());
  }
  const colleague = fixture({ owner: "colleague", operatorId: other });
  assert.equal((await colleague.enroll()).result.status, 204);
  const response = await colleague.route("access/route.ts").GET(request("access", { bearer: token({ oid: other }) }));
  assert.equal(response.status, 200); // No Global Reader or owner-only app restriction.
  assert.ok(!(await response.json()).unavailable.includes("exchange"));
});

test("SharePoint confirmed denials are visible on access only within the same verified connection", async () => {
  const run = fixture();
  const category = "sharepoint:active-sites";
  assert.equal((await run.enroll()).result.status, 204);
  const { signal } = await run.stageC.verifyStageCBinding(request(), run.session);
  run.stageC.recordAccessDenials(run.session, new AbortController().signal, [category], [category]);
  const access = () => run.route("access/route.ts").GET(request()).then(response => response.json());
  assert.equal((await access()).statuses[category], undefined);
  run.stageC.recordAccessDenials(run.session, signal, [category], [category]);
  assert.equal((await access()).statuses[category], "denied");
  run.stageC.recordAccessDenials(run.session, signal, [category], []);
  assert.equal((await access()).statuses[category], undefined);
  run.stageC.recordAccessDenials(run.session, signal, [category], [category]);
  assert.equal((await run.enroll()).result.status, 204);
  assert.equal((await access()).statuses[category], undefined);
});

test("Microsoft refusals seen while collecting follow the verified connection and are never inherited", async () => {
  const run = fixture();
  const refused = ["overview", "exchange:alert-policies", "defender:anti-spam", "purview:dlp-policies", "intune:device-configuration"];
  const readable = ["exchange:mailboxes", "defender:dkim"];
  const access = () => run.route("access/route.ts").GET(request()).then(response => response.json());
  const remembered = async () => Object.entries((await access()).statuses).filter(([, state]) => state === "denied").map(([key]) => key).sort();
  assert.equal((await run.enroll()).result.status, 204);
  const first = (await run.stageC.verifyStageCBinding(request(), run.session)).signal;
  // Collection results arrive on the connection's own signal: a category is remembered only when it was refused.
  run.stageC.recordAccessDenials(run.session, first, [...refused, ...readable], refused);
  assert.deepEqual(await remembered(), [...refused].sort());
  assert.deepEqual(json(run.stageC.recordedDenialStatuses({ ...run.session, sub: "another-app-user" }, first)), {}); // Another account.
  // A later request that reads a category normally replaces the memory of it.
  run.stageC.recordAccessDenials(run.session, first, ["exchange:alert-policies"], []);
  assert.ok(!(await remembered()).includes("exchange:alert-policies"));
  // Reconnecting (also switching account or tenant, which always reconnects) starts empty.
  assert.equal((await run.enroll()).result.status, 204);
  assert.deepEqual(await remembered(), []);
  // A response that was still in flight for the previous connection cannot write into the new one.
  run.stageC.recordAccessDenials(run.session, first, refused, refused);
  assert.deepEqual(await remembered(), []);
  // Disconnecting discards it, and the stale signal still cannot revive it.
  const second = (await run.stageC.verifyStageCBinding(request(), run.session)).signal;
  run.stageC.recordAccessDenials(run.session, second, refused, refused);
  assert.equal((await remembered()).length, refused.length);
  assert.equal((await run.connection.DELETE(connectionRequest("DELETE"))).status, 204);
  run.stageC.recordAccessDenials(run.session, second, refused, refused);
  assert.deepEqual(json(run.stageC.recordedDenialStatuses(run.session, second)), {});
  assert.equal((await run.route("access/route.ts").GET(request())).status, 401);
});

test("Intune connection checks run only with a verified token and deny a category only when every root is refused", async () => {
  const header = scp => ({ extra: { "X-M365-Intune-Token": token({ scp }) } });
  const scopes = "User.Read DeviceManagementConfiguration.Read.All DeviceManagementApps.Read.All";
  for (const [refused, expected] of [
    [() => 200, []],
    [path => /deviceConfigurations|deviceCompliancePolicies/.test(path) ? 403 : 200, ["intune:device-configuration", "intune:device-compliance"]],
    [() => 401, []], // Only Microsoft's HTTP 403 is a denial; a 401 is not predicted from at connection time.
    [path => /android/.test(path) ? 401 : /ios/.test(path) ? 403 : 200, []], // Mixed refusals are unknown.
    [path => /android/.test(path) ? 403 : 200, []], // One of two roots still readable: not a denial.
    [path => /ManagedAppProtections/.test(path) ? 403 : 200, ["intune:app-protection"]],
    [() => 503, []], // Temporary failure is unknown.
  ]) {
    const run = fixture({ deviceStatus: refused });
    assert.equal((await run.enroll()).result.status, 204);
    const { statuses } = await run.route("access/route.ts").GET(request("access", header(scopes))).then(response => response.json());
    assert.deepEqual(Object.keys(statuses).filter(key => key.startsWith("intune:")).sort(), [...expected].sort());
    for (const key of expected) assert.equal(statuses[key], "denied");
  }
  // A token without the Intune scopes is verified but probes nothing; a token for another identity is never used.
  const run = fixture({ deviceStatus: () => 403 });
  assert.equal((await run.enroll()).result.status, 204);
  run.graph.length = 0;
  const bare = await run.route("access/route.ts").GET(request("access", header("User.Read"))).then(response => response.json());
  assert.ok(!Object.keys(bare.statuses).some(key => key.startsWith("intune:")));
  const forged = request("access", header(scopes));
  forged.headers.set("X-M365-Intune-Token", token({ scp: scopes, oid: other }));
  run.graph.length = 0;
  const foreign = await run.route("access/route.ts").GET(forged).then(response => response.json());
  assert.ok(!Object.keys(foreign.statuses).some(key => key.startsWith("intune:")));
  assert.ok(run.graph.every(path => !path.includes("device")));
});

test("the Teams connection check reports only the service's own refusal, verifies the identity first and clears with the connection", async () => {
  const TEAMS_CATEGORIES = ["teams:guest-access", "teams:external-access"];
  const calls = [];
  const modules = ({ verdict = "denied", identity, enabled = true, interactive = false } = {}) => ({
    "../../teams/delegation": { teamsCollectionEnabled: () => enabled, teamsInteractiveSignInEnabled: () => interactive,
      authenticateTeamsDelegation: async (...args) => { calls.push(["authenticate", args[2], args[4], args[7]?.operator]);
        return identity === undefined ? { tenant, operator, upn: "user@client.invalid" } : identity; } },
    "../../teams/collector": { TEAMS_CATEGORIES, runTeamsWorker: () => {}, checkTeamsAccess: async (graph, teams) => {
      calls.push(["worker", graph, teams]);
      if (verdict instanceof Error) throw verdict;
      return verdict; } },
  });
  const teams = { extra: { "X-M365-Teams-Graph-Token": "graph-token", "X-M365-Teams-Token": "teams-token" } };
  const check = async (run, options, headers = teams) => run.route("access/route.ts", modules(options))
    .GET(request("access?workload=teams", headers)).then(response => response.json());
  const run = fixture();
  assert.equal((await run.enroll()).result.status, 204);
  assert.deepEqual((await check(run, { verdict: "denied" })).statuses,
    Object.fromEntries(TEAMS_CATEGORIES.map(category => [category, "denied"])));
  assert.deepEqual(calls[0], ["authenticate", tenant, operator, operator]);
  assert.deepEqual(calls[1], ["worker", "graph-token", "teams-token"]);
  // The denial is remembered for this verified connection only, and reaches the main access result.
  const main = await run.route("access/route.ts").GET(request()).then(response => response.json());
  for (const category of TEAMS_CATEGORIES) assert.equal(main.statuses[category], "denied");
  assert.equal((await run.enroll()).result.status, 204);
  assert.equal((await run.route("access/route.ts").GET(request()).then(response => response.json())).statuses[TEAMS_CATEGORIES[0]], undefined);
  // Anything other than a confirmed refusal leaves Teams unknown and eligible for the controlled attempt at Generate.
  for (const options of [{ verdict: "verified" }, { verdict: new Error("worker failed") }, { identity: null },
    { identity: { tenant, operator: other, upn: "user@client.invalid" } }, { enabled: false }, { interactive: true }]) {
    const unrelated = fixture();
    assert.equal((await unrelated.enroll()).result.status, 204);
    assert.deepEqual((await check(unrelated, options)).statuses, {}); // The stub would answer "denied" if it were reached.
  }
  const before = calls.length;
  const missing = fixture();
  assert.equal((await missing.enroll()).result.status, 204);
  assert.deepEqual((await check(missing, {}, { extra: {} })).statuses, {});
  assert.equal(calls.length, before); // Without both tokens nothing is verified or run.
});

test("Exchange-family discovery runs once per verified connection, fails closed on identity and never answers for a new one", async () => {
  class ExchangeCollectionError extends Error { constructor(status) { super("x"); this.status = status; } }
  const run = fixture();
  const calls = [];
  let answer = async () => ({ "defender:dkim": "denied" });
  let gate = () => ({ tenant, operator: "user@client.invalid" });
  const modules = { "../../exchange/mail-flow": { ExchangeCollectionError,
    approvedDiscoveryIdentity: (req, exchangeToken, reportTenant, verified) => gate(calls.push(["identity", exchangeToken, reportTenant, verified.operator])),
    discoverExchangeFamilyAccess: (exchangeToken, identity, signal) => { calls.push(["worker", exchangeToken, identity.tenant]); return answer(signal); },
    unverifiedExchangeFamilyAccess: () => ({ "defender:dkim": "unverified" }) } };
  const check = (path = "access?workload=exchange-family") => run.route("access/route.ts", modules)
    .POST(request(path, { method: "POST", extra: { "X-M365-Exchange-Token": "exchange-token" } }));
  const statuses = async () => json((await (await check()).json()).statuses);
  const workers = () => calls.filter(([kind]) => kind === "worker").length;
  assert.notEqual((await check()).status, 200); // no verified connection, no worker
  assert.equal(calls.length, 0);
  assert.equal((await run.enroll()).result.status, 204);
  assert.equal((await check("access")).status, 404);
  // Two pages asking at once, and a later visit, share one worker. Each request is verified first.
  assert.deepEqual(await Promise.all([statuses(), statuses()]), [{ "defender:dkim": "denied" }, { "defender:dkim": "denied" }]);
  assert.deepEqual(await statuses(), { "defender:dkim": "denied" });
  assert.equal(workers(), 1);
  assert.deepEqual(calls[0], ["identity", "exchange-token", tenant, operator]);
  // The selector prediction is not stored with the refusals Generate observed.
  const main = await run.route("access/route.ts").GET(request()).then(response => response.json());
  assert.equal(main.statuses["defender:dkim"], undefined);
  // A token for another account or tenant is a failed verification; collection switched off is nothing to check.
  gate = () => { throw new ExchangeCollectionError(403); };
  assert.deepEqual(await statuses(), { "defender:dkim": "unverified" });
  gate = () => { throw new ExchangeCollectionError(404); };
  assert.deepEqual(await statuses(), {});
  assert.equal(workers(), 1);
  gate = () => ({ tenant, operator: "user@client.invalid" });
  // Reconnecting always checks again. The old connection's worker is cancelled and its late answer is never returned.
  assert.equal((await run.enroll()).result.status, 204);
  let cancelled, started, finish;
  const running = new Promise(resolve => { started = resolve; });
  answer = signal => new Promise(resolve => { cancelled = signal; finish = resolve; started(); });
  const late = check();
  await running;
  assert.equal((await run.enroll()).result.status, 204);
  assert.equal(cancelled.aborted, true);
  answer = async () => ({ "defender:anti-spam": "denied" });
  assert.deepEqual(await statuses(), { "defender:anti-spam": "denied" });
  finish({ "defender:dkim": "denied" });
  assert.equal((await late).status, 401);
  assert.deepEqual(await statuses(), { "defender:anti-spam": "denied" });
  assert.equal(workers(), 3);
});

test("Generate never reads the discovery result", () => {
  const source = fs.readFileSync(new URL("../app/api/m365/entra/generate/route.ts", import.meta.url), "utf8");
  assert.doesNotMatch(source, /sharedAccessCheck|discoverExchangeFamilyAccess|recordedDenialStatuses|unverifiedExchangeFamilyAccess/);
});

test("the selector checks SharePoint and Teams at connection time: checking first, then greyed only on a confirmed denial", async () => {
  const source = fs.readFileSync(new URL("../components/tasks/EntraExplorer.tsx", import.meta.url), "utf8");
  const compiled = ts.transpileModule(source, { compilerOptions: {
    module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022, jsx: ts.JsxEmit.ReactJSX,
  } }).outputText;
  const flush = () => new Promise(resolve => setImmediate(resolve));
  const element = (type, props) => ({ type, props });
  const find = (node, type) => !node || typeof node !== "object" ? null : node.type === type ? node.props
    : [node.props?.children].flat(Infinity).map(child => find(child, type)).find(Boolean) ?? null;
  const reply = body => ({ ok: true, status: 200, json: async () => body });
  function mount({ sharePoint, teams, teamsStatuses = {}, mainStatuses = {}, exchange = null, exchangeReply }) {
    const slots = [];
    const effects = [];
    const selected = [];
    const requests = [];
    let cursor = 0;
    const react = {
      useState: initial => {
        const slot = cursor++;
        if (!(slot in slots)) slots[slot] = initial;
        return [slots[slot], value => { slots[slot] = typeof value === "function" ? value(slots[slot]) : value; }];
      },
      useEffect: callback => { effects.push(callback); }, useCallback: callback => callback, useSyncExternalStore: () => false,
    };
    const form = {
      ENTRA_CATEGORIES: [{ id: "defaults", label: "Security Defaults" }],
      EXCHANGE_CATEGORIES: { "exchange:mailboxes": "All Mailboxes", "exchange:groups": "Groups" },
      DEFENDER_CATEGORIES: { "defender:dkim": "DKIM", "defender:anti-spam": "Anti-Spam" },
      PURVIEW_CATEGORIES: { "purview:sensitivity-labels": "Sensitivity Labels", "purview:dlp-policies": "DLP Policies" },
      PURVIEW_GROUPS: { "purview:sensitivity-labels": [] }, PURVIEW_SHARED_GROUP_IDS: [], purviewSharedGroupKey: id => id,
      stageCSharePointAccess: () => sharePoint(), stageCIntuneAccessToken: async () => "intune-token", stageCTeamsAccess: async () => teams,
      stageCExchangeAccess: async () => exchange,
    };
    const modules = { react, "react/jsx-runtime": { jsx: element, jsxs: element }, "@/lib/entra-final-config": form,
      "@/lib/m365-stage-c": { stageCEnabled: () => true, fetchM365Task: async (path, options) => {
        requests.push({ path, method: options?.method, headers: options?.headers ?? {} });
        if (path.includes("workload=exchange-family")) return exchangeReply();
        return reply(path.includes("workload=teams") ? { statuses: teamsStatuses } : { statuses: mainStatuses, unavailable: [] });
      } } };
    const sandbox = { exports: {}, AbortController, require: name => modules[name] || new Proxy({}, {
      get: (_, key) => key === "Empty" ? { PRESENTED_IMAGE_SIMPLE: "" } : key,
    }) };
    vm.runInNewContext(compiled, sandbox);
    const render = () => {
      cursor = 0;
      effects.length = 0;
      return find(sandbox.exports.default({ tenant, selected: [], onSelect: value => selected.push(json(value)) }), "Tree");
    };
    let tree = render();
    const cleanups = effects.splice(0).map(callback => callback()); // The access effect runs once, as the unchanged tenant would.
    return { requests, selected, unmount: () => cleanups.forEach(cleanup => cleanup?.()), tree: () => tree = render(), first: tree };
  }
  const tip = (tree, node) => typeof tree.titleRender(node) === "string" ? null : tree.titleRender(node).props.title;
  let release;
  const held = new Promise(resolve => { release = resolve; });
  const view = mount({ sharePoint: () => held, teams: { graphToken: "g", teamsToken: "t" },
    teamsStatuses: { "teams:guest-access": "denied" } });
  // Before any result every category is checking and cannot be selected.
  assert.equal(tip(view.first, view.first.treeData[5]), "Checking access...");
  await flush();
  // SharePoint is still being checked; Teams finished with one confirmed category denial.
  let tree = view.tree();
  const [, , , , , sharePoint, teamsService] = tree.treeData;
  assert.equal(sharePoint.disableCheckbox, true);
  assert.equal(tip(tree, sharePoint), "Checking access...");
  assert.ok(sharePoint.children.every(category => category.disableCheckbox && tip(tree, category) === "Checking access..."));
  assert.equal(teamsService.disableCheckbox, false); // A partly accessible service stays selectable and expandable.
  const [guest, external] = teamsService.children;
  assert.equal(guest.disableCheckbox, true);
  assert.equal(tip(tree, guest), "You do not have access to this category.");
  assert.equal(external.disableCheckbox, false);
  assert.equal(tree.titleRender(external), "External Access");
  assert.equal(tree.treeData.length, 7);
  // The Teams check carried only that service's two tokens; the main check carried only the Intune token.
  assert.deepEqual(json(view.requests.find(item => item.path.includes("workload=teams")).headers),
    { "X-M365-Teams-Graph-Token": "g", "X-M365-Teams-Token": "t" });
  assert.deepEqual(json(view.requests.find(item => !item.path.includes("workload=")).headers), { "X-M365-Intune-Token": "intune-token" });
  // AADSTS50105 for SharePoint: every category is denied, so the service is greyed with the service message.
  release("denied");
  await flush();
  tree = view.tree();
  assert.equal(tree.treeData[5].disableCheckbox, true);
  assert.equal(tip(tree, tree.treeData[5]), "You do not have access to this service.");
  assert.ok(tree.treeData[5].children.every(category => category.disableCheckbox));
  assert.equal(tree.treeData[0].disableCheckbox, false);

  // Unknown outcomes (an unverified check, no Teams tokens) are never treated as denial.
  const unknown = mount({ sharePoint: async () => "unknown", teams: null });
  await flush();
  const open = unknown.tree();
  for (const service of open.treeData.slice(1)) {
    assert.equal(service.disableCheckbox, false);
    assert.ok(service.children.every(category => !category.disableCheckbox));
  }
  assert.ok(!unknown.requests.some(item => item.path.includes("workload=teams")));
  // Refusals Microsoft gave during an earlier Generate come back as ordinary denied statuses and use the same greying and
  // tooltips: a service only when every category is refused, a category otherwise, and nothing else is claimed.
  const earlier = mount({ sharePoint: async () => "unknown", teams: null, mainStatuses: {
    "exchange:mailboxes": "denied", "defender:dkim": "denied", "defender:anti-spam": "denied",
    "purview:sensitivity-labels": "denied", "purview:dlp-policies": "denied", "intune:device-configuration": "denied" } });
  await flush();
  const remembered = earlier.tree();
  const [, exchangeService, defenderService, purviewService, intuneService, sharePointService] = remembered.treeData;
  assert.equal(exchangeService.disableCheckbox, false);
  assert.deepEqual(json(exchangeService.children.map(category => [category.key, category.disableCheckbox])),
    [["exchange:mailboxes", true], ["exchange:groups", false]]);
  assert.equal(tip(remembered, exchangeService.children[0]), "You do not have access to this category.");
  for (const service of [defenderService, purviewService]) {
    assert.equal(service.disableCheckbox, true);
    assert.equal(tip(remembered, service), "You do not have access to this service.");
    assert.ok(service.children.every(category => category.disableCheckbox));
  }
  assert.equal(intuneService.disableCheckbox, false);
  assert.deepEqual(json(intuneService.children.map(category => category.disableCheckbox)), [true, false, false]);
  assert.equal(sharePointService.disableCheckbox, false); // Nothing is claimed for a service that was never refused.
  // A Teams denial found while acquiring the dedicated token (AADSTS50105) needs no worker run at all.
  const gated = mount({ sharePoint: async () => "unknown", teams: "denied" });
  await flush();
  const closed = gated.tree();
  assert.equal(tip(closed, closed.treeData[6]), "You do not have access to this service.");
  assert.ok(!gated.requests.some(item => item.path.includes("workload=teams")));
  // Exchange Online, Defender and Purview: checking until the command-list check answers, then greyed per category.
  let answer;
  const family = mount({ sharePoint: async () => "unknown", teams: null, exchange: { token: "e", headers: { "X-Exchange-Selected-Tenant": tenant } },
    exchangeReply: () => new Promise(resolve => { answer = resolve; }) });
  await flush();
  assert.equal(family.tree().treeData[0].disableCheckbox, false);
  for (const service of family.tree().treeData.slice(1, 4)) assert.equal(tip(family.tree(), service), "Checking access...");
  assert.deepEqual(json(family.requests.find(item => item.path.includes("workload=exchange-family"))),
    { path: "/api/m365/entra/access?workload=exchange-family", method: "POST", headers: { "X-Exchange-Selected-Tenant": tenant, "X-M365-Exchange-Token": "e" } });
  answer(reply({ statuses: { "defender:dkim": "denied", "purview:sensitivity-labels": "denied", "purview:dlp-policies": "denied" } }));
  await flush();
  const settled = family.tree();
  assert.deepEqual(json(settled.treeData.slice(1, 4).map(service => service.children.map(category => category.disableCheckbox))),
    [[false, false], [true, false], [true, true]]);
  assert.equal(tip(settled, settled.treeData[2].children[0]), "You do not have access to this category.");
  assert.equal(tip(settled, settled.treeData[3]), "You do not have access to this service.");
  // A failed verification is not a denial and not unknown access: not selectable, with the existing generic tooltip.
  for (const options of [{ exchange: "unverified" }, { exchange: { token: "e", headers: {} }, exchangeReply: async () => ({ ok: false, status: 401 }) },
    { exchange: { token: "e", headers: {} }, exchangeReply: async () => { throw new Error("network"); } }]) {
    const failed = mount({ sharePoint: async () => "unknown", teams: null, ...options });
    await flush();
    const shut = failed.tree();
    for (const category of shut.treeData.slice(1, 4).flatMap(service => service.children)) {
      assert.equal(category.disableCheckbox, true);
      assert.equal(tip(shut, category), "Unable to verify access.");
    }
    assert.equal(shut.treeData[4].disableCheckbox, false);
  }
  // An answer that arrives after the connection's view is gone changes nothing.
  const stale = mount({ sharePoint: async () => "unknown", teams: null, exchange: { token: "e", headers: {} },
    exchangeReply: () => new Promise(resolve => { answer = resolve; }) });
  await flush();
  stale.unmount();
  answer(reply({ statuses: { "defender:dkim": "denied" } }));
  await flush();
  assert.equal(tip(stale.tree(), stale.tree().treeData[2]), "Checking access...");
});

test("History, task status, download, retry and delete prove identity only and forward no delegated token", async () => {
  const run = fixture({ policyStatus: 403 });
  assert.equal((await run.enroll()).result.status, 204);
  run.graph.length = 0;
  const opts = { bearer: token({ scp: "User.Read" }) }; // Collection rights are irrelevant to the saved snapshot.
  assert.equal((await run.route("tasks/route.ts").GET(request("tasks", opts))).status, 200);
  const artifact = run.route("tasks/[taskId]/route.ts");
  for (const [method, query] of [["GET", ""], ["GET", "?document=true"], ["POST", ""], ["DELETE", ""]]) {
    const response = await artifact[method](request("tasks/" + task + query, { ...opts, method }),
      { params: Promise.resolve({ taskId: task }) });
    assert.equal(response.status, 200);
    if (query) assert.equal(await response.text(), "saved document");
  }
  assert.equal(run.graph.length, 10);
  assert.ok(run.graph.every(path => path === "/v1.0/me" || path === "/v1.0/organization"));
  for (const request of run.forwarded) {
    assert.deepEqual(JSON.parse(request.headers["X-M365-Verified-Binding"]), { tenant, operator });
    assert.equal(request.headers["X-Entra-Owner"], "app-user");
    assert.equal(request.headers["X-M365-Graph-Token"], undefined);
    assert.equal(request.body, undefined);
  }
});

test("saved routes stop before the renderer when the app grant, session or selected token is lost", async () => {
  for (const [config, wire, expected] of [
    [{ owner: "" }, {}, 401], [{ operatorId: other }, {}, 403],
    [{}, { bearer: "" }, 401], [{}, { bearer: token({ exp: 1 }) }, 401],
  ]) {
    const run = fixture(config);
    if (run.session) assert.equal((await run.enroll()).result.status, 204);
    assert.equal((await run.route("tasks/route.ts").GET(request("tasks", wire))).status, expected);
    assert.equal(run.forwarded.length, 0);
  }
});

test("the shared Entra collector keeps accepted full settings and optional data in the server snapshot", async () => {
  const paths = [];
  const { collectEntraSnapshot, entraGraphReader } = load("lib/entra-graph-collection.ts", {
    TextDecoder, TextEncoder, URL, AbortSignal, Response,
    fetch: async url => {
      paths.push(url.pathname);
      if (url.pathname.endsWith("/authenticationMethodsPolicy")) return Response.json({
        id: "authenticationMethodsPolicy", policyMigrationState: "migrationComplete",
        authenticationMethodConfigurations: [{ id: "Fido2", state: "enabled" }],
      });
      if (url.pathname.endsWith("/authorizationPolicy")) return Response.json({ allowedToUseSSPR: false });
      if (url.pathname.endsWith("/subscribedSkus")) return Response.json({ value: [{ skuPartNumber: "EXAMPLE" }] });
      return Response.json({ value: [{ id: tenant, displayName: "Example", verifiedDomains: [{ name: "example.invalid" }] }] });
    },
  });
  const rows = json(await collectEntraSnapshot(entraGraphReader("test-only"), tenant, "2026-12-18T00:00:00Z",
    ["methods", "sspr", "overview"]));
  assert.ok(rows.some(row => row.category === "methods" && row.result.data.authenticationMethodConfigurations[0].id === "Fido2"));
  assert.ok(rows.some(row => row.category === "sspr" && row.result.data["Administrators can use SSPR"] === false));
  assert.ok(rows.some(row => row.category === "overview" && row.result.data["License subscriptions"]?.length === 1));
  assert.ok(paths.includes("/v1.0/subscribedSkus"));
});

test("the selector keeps seven services visible, greys a confirmed denial and permits an unknown category", () => {
  const source = fs.readFileSync(new URL("../components/tasks/EntraExplorer.tsx", import.meta.url), "utf8");
  const compiled = ts.transpileModule(source, { compilerOptions: {
    module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022, jsx: ts.JsxEmit.ReactJSX,
  } }).outputText;
  const selected = [];
  let nullStates = 0;
  let snapshot = { status: "authorized", statuses: {
    defaults: "denied", "exchange:mail-flow": "denied", "exchange:groups": "denied",
  }, unavailable: ["teams"] };
  const react = { useState: initial => [initial === null && ++nullStates === 2 ? snapshot : initial, () => {}],
    useEffect: () => {}, useCallback: callback => callback, useSyncExternalStore: () => false };
  const element = (type, props) => ({ type, props });
  const form = {
    ENTRA_CATEGORIES: [{ id: "defaults", label: "Security Defaults" }, { id: "users", label: "Users" }],
    EXCHANGE_CATEGORIES: { "exchange:mail-flow": "Mail Flow Settings", "exchange:groups": "Groups" }, DEFENDER_CATEGORIES: {},
    PURVIEW_CATEGORIES: {}, PURVIEW_GROUPS: {}, PURVIEW_SHARED_GROUP_IDS: [], purviewSharedGroupKey: id => id,
  };
  const modules = {
    react, "react/jsx-runtime": { jsx: element, jsxs: element }, "@/lib/entra-final-config": form,
    "@/lib/m365-stage-c": { stageCEnabled: () => true },
  };
  const sandbox = { exports: {}, require: name => modules[name] || new Proxy({}, {
    get: (_, key) => key === "Empty" ? { PRESENTED_IMAGE_SIMPLE: "" } : key,
  }) };
  vm.runInNewContext(compiled, sandbox);
  const render = () => {
    nullStates = 0;
    return sandbox.exports.default({ tenant, selected: [], onSelect: value => selected.push(json(value)) });
  };
  function findElement(node, type) {
    if (!node || typeof node !== "object") return null;
    if (node.type === type) return node.props;
    return [node.props?.children].flat(Infinity).map(child => findElement(child, type)).find(Boolean) ?? null;
  }
  const contents = render();
  const tree = findElement(contents, "Tree");
  assert.equal(tree.treeData.length, 7);
  const [entra, exchange] = tree.treeData;
  const [defaults, users] = entra.children;
  assert.equal(defaults.disableCheckbox, true);
  assert.equal(tree.titleRender(defaults).props.title, "You do not have access to this category.");
  assert.equal(users.disableCheckbox, false);
  assert.equal(tree.titleRender(users), "Users");
  assert.equal(defaults.icon.props.style.color, "#bfbfbf");
  assert.equal(users.icon.props.style.color, "#faad14");
  assert.equal(tree.titleRender(defaults).props.children.props.className, "text-muted");
  assert.equal(entra.disableCheckbox, false);
  assert.equal(entra.icon.props.style.color, "#1677ff");
  assert.equal(exchange.disableCheckbox, true);
  assert.equal(exchange.icon.props.style.color, "#8c8c8c");
  assert.equal(tree.titleRender(exchange).props.title, "You do not have access to this service.");
  assert.equal(tree.titleRender(tree.treeData[6]).props.title, "Collection is unavailable for this connection or runtime.");
  assert.equal(exchange.children[0].disableCheckbox, true);
  tree.onCheck(undefined, { node: entra, checked: true });
  assert.deepEqual(selected, [["users"]]);
  const total = findElement(contents, "Tag").children[0];
  assert.ok(total > 0);
  snapshot = { status: "reconnect", statuses: {}, unavailable: [] };
  const disconnected = render();
  assert.equal(findElement(disconnected, "Tag").children[0], total);
  const reconnectTree = findElement(disconnected, "Tree");
  for (const service of reconnectTree.treeData) {
    assert.equal(service.disableCheckbox, true);
    assert.equal(reconnectTree.titleRender(service).props.title, "Reconnect your Client Tenant Connection.");
  }
});
