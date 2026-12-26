import "./offline.mjs";
import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import vm from "node:vm";
import ts from "typescript";

const tenant = "11111111-1111-1111-1111-111111111111";
const operator = "22222222-2222-2222-2222-222222222222";
const client = "33333333-3333-3333-3333-333333333333";
const policy = "44444444-4444-4444-4444-444444444444";
const taskId = "entra-aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa";
const scopes = "DeviceManagementConfiguration.Read.All DeviceManagementApps.Read.All";
const token = (scp = scopes, tid = tenant) => ["eyJhbGciOiJub25lIn0", Buffer.from(JSON.stringify({
  aud: "https://graph.microsoft.com", tid, oid: operator, azp: client, scp,
  exp: Math.floor(Date.now() / 1000) + 3600,
})).toString("base64url"), "signature"].join(".");
const compile = (path) => ts.transpileModule(fs.readFileSync(new URL(path, import.meta.url), "utf8"), {
  compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022 },
}).outputText;

function collector(pages) {
  const calls = [];
  const context = { exports: {}, Buffer, URL, AbortController, setTimeout, clearTimeout,
    fetch: async (url, options) => {
      calls.push({ url, method: options.method });
      const payload = pages[url] || { value: [] };
      return new Response(JSON.stringify(payload), { status: 200 });
    } };
  vm.runInNewContext(compile("../app/api/m365/intune/controlled-generate/collector.ts"), context);
  return { collect: context.exports.collectIntune, calls };
}

test("fixed Graph GET roots, bounded assignment IDs and raw values remain internal", async () => {
  const root = "https://graph.microsoft.com/v1.0/deviceManagement/deviceConfigurations";
  const next = root + "?$skiptoken=next";
  const detail = root + `/${policy}`;
  const assignment = root + `/${policy}/assignments?$top=100`;
  const c = collector({ [root + "?$top=100"]: { value: [{ id: policy,
    "@odata.type": "#microsoft.graph.windows10GeneralConfiguration", displayName: "SECRET POLICY" }],
    "@odata.nextLink": next }, [next]: { value: [] },
    [detail]: { id: policy, "@odata.type": "#microsoft.graph.windows10GeneralConfiguration",
      passwordRequired: false, omaSettings: "DO NOT FORWARD" },
    [assignment]: { value: [{ target: {
      "@odata.type": "#microsoft.graph.groupAssignmentTarget", groupId: policy } }] } });
  const result = await c.collect("synthetic-token", ["intune:device-configuration"]);
  assert.equal(result.responses["/deviceManagement/deviceConfigurations"].value[0].displayName, "SECRET POLICY");
  assert.equal(result.responses["/deviceManagement/deviceConfigurations"].value[0].passwordRequired, false);
  assert.equal(result.responses["/deviceManagement/deviceConfigurations"].value[0].omaSettings, undefined);
  assert.equal(result.responses[`/deviceManagement/deviceConfigurations/${policy}/assignments`].value.length, 1);
  assert.equal(c.calls.length, 4);
  assert.ok(c.calls.every(call => call.method === "GET" && call.url.startsWith(root)));
  await assert.rejects(() => c.collect("synthetic-token", ["intune:unapproved"]));
});

test("unapproved pagination origin fails closed", async () => {
  const root = "https://graph.microsoft.com/v1.0/deviceManagement/deviceConfigurations?$top=100";
  const c = collector({ [root]: { value: [], "@odata.nextLink": "https://evil.invalid/steal" } });
  await assert.rejects(() => c.collect("synthetic-token", ["intune:device-configuration"]));
  assert.equal(c.calls.length, 1);
});

test("repeated pagination fails and uppercase policy IDs retain assignment association", async () => {
  const upper = policy.toUpperCase();
  const root = "https://graph.microsoft.com/v1.0/deviceManagement/deviceConfigurations";
  const assignment = root + `/${upper}/assignments?$top=100`;
  const c = collector({ [root + "?$top=100"]: { value: [{ id: upper,
    "@odata.type": "#microsoft.graph.windows10GeneralConfiguration" }] },
    [assignment]: { value: [] } });
  const result = await c.collect("synthetic-token", ["intune:device-configuration"]);
  assert.ok(result.responses[`/deviceManagement/deviceConfigurations/${upper}/assignments`]);
  const loop = collector({ [root + "?$top=100"]: { value: [], "@odata.nextLink": root + "?$top=100" } });
  await assert.rejects(() => loop.collect("synthetic-token", ["intune:device-configuration"]));
});

test("page ceiling leaves an unresolved link for truthful partial coverage", async () => {
  const root = "https://graph.microsoft.com/v1.0/deviceManagement/deviceCompliancePolicies";
  const pages = {};
  for (let i = 0; i < 10; i++) {
    const current = i ? root + `?$skiptoken=${i}` : root + "?$top=100";
    pages[current] = { value: [], "@odata.nextLink": root + `?$skiptoken=${i + 1}` };
  }
  const c = collector(pages);
  const result = await c.collect("synthetic-token", ["intune:device-compliance"]);
  assert.equal(c.calls.length, 10);
  assert.equal(Object.keys(result.responses).length, 10);
  assert.ok(result.responses["/deviceManagement/deviceCompliancePolicies?$skiptoken=9"]["@odata.nextLink"]);
});

test("denied Graph source is retained as denied coverage", async () => {
  const source = compile("../app/api/m365/intune/controlled-generate/collector.ts");
  const context = { exports: {}, Buffer, URL, AbortController, setTimeout, clearTimeout,
    fetch: async () => new Response("", { status: 403 }) };
  vm.runInNewContext(source, context);
  const result = await context.exports.collectIntune("synthetic-token", ["intune:device-compliance"]);
  assert.equal(result.responses["/deviceManagement/deviceCompliancePolicies"].status, "permission_denied");
});

test("transient Graph failure retries once and then preserves failure status", async () => {
  let calls = 0;
  const context = { exports: {}, Buffer, URL, AbortController, setTimeout, clearTimeout,
    fetch: async () => { calls++; return new Response("", { status: 503 }); } };
  vm.runInNewContext(compile("../app/api/m365/intune/controlled-generate/collector.ts"), context);
  const result = await context.exports.collectIntune("synthetic-token", ["intune:device-compliance"]);
  assert.equal(calls, 2);
  assert.equal(result.responses["/deviceManagement/deviceCompliancePolicies"].status, "retrieval_failed");
});

function route({ enabled = true, scp = scopes, tid = tenant, session = {}, browser = {} } = {}) {
  const calls = [];
  const context = { exports: {}, Buffer, Response, FormData, AbortSignal, Date,
    process: { platform: "win32", env: { NODE_ENV: "development", INTUNE_PHASE4_COLLECTION: enabled ? "1" : "",
      NEXT_PUBLIC_INTUNE_CONTROLLED_TEST: "1", NEXTAUTH_URL: "http://localhost:3000",
      NEXTAUTH_SECRET: "synthetic-session", ENTRA_RENDER_SECRET: "x".repeat(32),
      EXCHANGE_PROBE_TENANT_ID: tenant, EXCHANGE_PROBE_OPERATOR_ID: operator,
      NEXT_PUBLIC_AZURE_CLIENT_ID: client, NEXT_PUBLIC_API_URL: "http://localhost:8000" } },
    require: (name) => name === "next-auth/jwt" ? { getToken: async () => ({ sub: "synthetic-owner", ...session }) }
      : name === "./collector" ? { collectIntune: async () => ({ capturedAt: "2026-12-07T00:00:00Z",
        responses: { "/deviceManagement/deviceConfigurations": { value: [] } } }),
        INTUNE_CATEGORIES: ["intune:device-configuration", "intune:device-compliance", "intune:app-protection"] }
      : (() => { throw new Error(name); })(),
    fetch: async (url, options) => {
      calls.push({ url, method: options.method, form: options.body, headers: options.headers });
      return Response.json({ task_id: taskId }, { status: 202 });
    } };
  vm.runInNewContext(compile("../app/api/m365/intune/controlled-generate/route.ts"), context);
  const request = { headers: new Headers({ ...browser, host: "localhost:3000", origin: "http://localhost:3000",
    "sec-fetch-site": "same-origin", "content-type": "application/json",
    "x-intune-selected-tenant": tenant, "x-intune-selected-operator": operator }),
    text: async () => JSON.stringify({ tenant, token: token(scp, tid),
      projectTitle: "Synthetic test", clientName: "Synthetic client" }) };
  return { post: () => context.exports.POST(request), calls };
}

test("default-off, identity mismatch and missing delegated scope stop before collection", async () => {
  for (const options of [{ enabled: false }, { tid: operator }, { scp: "DeviceManagementConfiguration.Read.All" }]) {
    const r = route(options);
    assert.ok([403, 404].includes((await r.post()).status));
    assert.equal(r.calls.length, 0);
  }
});

test("explicit local request forwards only verified fixed categories and blocks duplicate submission", async () => {
  const r = route();
  const response = await r.post();
  assert.equal(response.status, 202);
  assert.equal((await response.json()).task_id, taskId);
  assert.equal(r.calls.length, 1);
  assert.deepEqual(JSON.parse(r.calls[0].form.get("selected")),
    ["intune:device-configuration", "intune:device-compliance", "intune:app-protection"]);
  assert.equal(JSON.parse(r.calls[0].form.get("intuneReads")).verifiedTenantId, tenant);
  assert.equal((await r.post()).status, 409);
});

// The Change Record author follows the same rule as the normal Generate route (2026-12-16): the signed-in operator's
// verified session name only; a browser-supplied header is never forwarded.
test("the controlled report's Change Record author is the verified session name, set by the server only", async () => {
  const cases = [[{ name: "  Zo\u00eb   O'Brien " }, encodeURIComponent("Zo\u00eb O'Brien")], [{}, undefined],
    [{ name: "Ada\u0007" }, undefined], [{ name: "x".repeat(257) }, undefined], [{ name: 7 }, undefined]];
  for (const [session, expected] of cases) {
    const r = route({ session, browser: { "x-entra-author": "Browser%20Value" } });
    assert.equal((await r.post()).status, 202);
    assert.equal(r.calls[0].headers["X-Entra-Author"], expected, JSON.stringify(session));
    assert.equal(JSON.stringify(r.calls[0].headers).includes("Browser"), false);
    assert.equal(r.calls[0].headers["X-M365-Verified-Intune"], "1");
  }
});

// Sanitized diagnostics and failure classes for the real collector (offline, fetch stubbed).
function observed(statusFor, pages = {}, refusal = {}) {
  const calls = [];
  const logs = [];
  const context = { exports: {}, Buffer, URL, AbortController, setTimeout, clearTimeout, console: { warn: line => logs.push(String(line)) },
    fetch: async (url) => {
      calls.push(url);
      const status = statusFor(url);
      return new Response(status === 200 ? JSON.stringify(pages[url] || { value: [] })
        : refusal.body ?? '{"error":{"message":"SECRET BODY tenant data"}}', { status, headers: refusal.headers ?? {} });
    } };
  vm.runInNewContext(compile("../app/api/m365/intune/controlled-generate/collector.ts"), context);
  return { collect: context.exports.collectIntune, Error: context.exports.IntuneCollectionError,
    denied: context.exports.deniedIntuneCategories, calls, logs };
}

test("an HTTP 401 from Intune is a typed token refusal with a sanitized diagnostic, never a generic error or a leak", async () => {
  const run = observed(() => 401);
  await assert.rejects(() => run.collect("TOKEN-SECRET", ["intune:device-compliance"]), error =>
    error instanceof run.Error && error.reason === "token_rejected" && error.httpStatus === 401 && !/SECRET/.test(error.message));
  assert.equal(run.calls.length, 1);
  const log = run.logs.join("\n");
  assert.match(log, /\[intune-collect\] \{"category":"intune:device-compliance","source":"deviceCompliancePolicies","operation":"list","httpStatus":401,"outcome":"token_rejected"/);
  assert.doesNotMatch(log, /SECRET|tenant data/);
});

const jwt = (claims, secret = "signature-SECRET") => ["eyJhbGciOiJSUzI1NiJ9", Buffer.from(JSON.stringify(claims)).toString("base64url"), secret].join(".");
const intuneClaims = (extra = {}) => ({ aud: "https://graph.microsoft.com", exp: Math.floor(Date.now() / 1000) + 600,
  scp: "User.Read DeviceManagementConfiguration.Read.All DeviceManagementApps.Read.All", ...extra });

test("an HTTP 401 records Graph's error code and what the token carries, so a token problem is told from a service refusal", async () => {
  const body = '{"error":{"code":"InvalidAuthenticationToken","message":"SECRET BODY tenant data"}}';
  const headers = { "www-authenticate": 'Bearer realm="", authorization_uri="https://login.microsoftonline.com/common/oauth2/authorize", error="invalid_token", error_description="SECRET DESCRIPTION"' };
  const fields = async (claims, refusal) => {
    const run = observed(() => 401, {}, refusal);
    await assert.rejects(() => run.collect(jwt(claims), ["intune:device-configuration"]), error => error instanceof run.Error);
    assert.doesNotMatch(run.logs.join("\n"), /SECRET|tenant data|signature/);
    return JSON.parse(run.logs[0].slice("[intune-collect] ".length));
  };
  const valid = await fields(intuneClaims(), { body, headers });
  assert.equal(valid.errorCode, "InvalidAuthenticationToken");
  assert.equal(valid.challenge, "invalid_token");
  assert.deepEqual([valid.token.audience, valid.token.configurationScope, valid.token.appsScope], ["graph", true, true]);
  assert.ok(valid.token.expiresInSeconds > 500 && valid.token.expiresInSeconds <= 600);
  // The same facts say when the token itself is the cause.
  const missing = await fields(intuneClaims({ scp: "User.Read", aud: "https://outlook.office365.com", exp: Math.floor(Date.now() / 1000) - 60 }), { body, headers });
  assert.deepEqual([missing.token.audience, missing.token.configurationScope, missing.token.appsScope], ["other", false, false]);
  assert.ok(missing.token.expiresInSeconds < 0);
  // Only a short identifier is kept as an error code: free text and long values are never logged.
  const odd = await fields(intuneClaims(), { body: '{"error":{"code":"has spaces and SECRET text"}}' });
  assert.equal(odd.errorCode, undefined);
  const unreadable = observed(() => 401);
  await assert.rejects(() => unreadable.collect("TOKEN-SECRET", ["intune:device-configuration"]), error => error instanceof unreadable.Error);
  assert.equal(JSON.parse(unreadable.logs[0].slice("[intune-collect] ".length)).token, "unreadable");
});

test("a refusal records only a short Graph error code, and only a refusal of every root list is a remembered denial", async () => {
  const refused = observed(() => 403, {}, { body: '{"error":{"code":"Forbidden","message":"SECRET BODY tenant data"}}' });
  const all = ["intune:device-configuration", "intune:device-compliance", "intune:app-protection"];
  const result = JSON.parse(JSON.stringify(await refused.collect(jwt(intuneClaims()), all)));
  assert.match(refused.logs.join("\n"), /"httpStatus":403,"outcome":"permission_denied","errorCode":"Forbidden"/);
  assert.doesNotMatch(refused.logs.join("\n"), /SECRET|tenant data|signature/);
  assert.deepEqual(JSON.parse(JSON.stringify(refused.denied(result.responses, all))), { checked: all, denied: all });
  // One readable root keeps the category selectable; HTTP 401 and other failures are never denials.
  const mixed = observed(url => /iosManagedAppProtections/.test(url) ? 200 : /deviceConfigurations/.test(url) ? 403 : /deviceCompliancePolicies/.test(url) ? 503 : 403);
  const partial = JSON.parse(JSON.stringify(await mixed.collect(jwt(intuneClaims()), all)));
  assert.deepEqual(JSON.parse(JSON.stringify(mixed.denied(partial.responses, all))),
    { checked: all, denied: ["intune:device-configuration"] });
  assert.deepEqual(JSON.parse(JSON.stringify(mixed.denied({}, ["intune:device-compliance"]))), { checked: ["intune:device-compliance"], denied: [] });
});

test("refusals and failures are recorded per source with their status; the other categories are still read", async () => {
  const run = observed(url => /deviceConfigurations/.test(url) ? 403 : /androidManagedAppProtections/.test(url) ? 503 : 200);
  const result = JSON.parse(JSON.stringify(await run.collect("synthetic-token", ["intune:device-configuration", "intune:device-compliance", "intune:app-protection"])));
  assert.deepEqual(result.responses["/deviceManagement/deviceConfigurations"], { status: "permission_denied" });
  assert.deepEqual(result.responses["/deviceAppManagement/androidManagedAppProtections"], { status: "retrieval_failed" });
  assert.deepEqual(result.responses["/deviceManagement/deviceCompliancePolicies"], { value: [] });
  assert.deepEqual(result.responses["/deviceAppManagement/iosManagedAppProtections"], { value: [] });
  const log = run.logs.join("\n");
  assert.match(log, /"source":"deviceConfigurations","operation":"list","httpStatus":403,"outcome":"permission_denied"/);
  assert.match(log, /"source":"androidManagedAppProtections","operation":"list","httpStatus":503,"outcome":"http_error"/);
  assert.doesNotMatch(log, /SECRET|tenant data|synthetic-token/);
});

test("an unapproved continuation link is a typed integrity failure", async () => {
  const root = "https://graph.microsoft.com/v1.0/deviceManagement/deviceConfigurations?$top=100";
  const foreign = observed(() => 200, { [root]: { value: [], "@odata.nextLink": "https://evil.invalid/steal" } });
  await assert.rejects(() => foreign.collect("synthetic-token", ["intune:device-configuration"]), error =>
    error instanceof foreign.Error && error.reason === "pagination");
  assert.equal(foreign.calls.length, 1);
  assert.match(foreign.logs.join("\n"), /"operation":"list","httpStatus":null,"outcome":"pagination"/);
});
