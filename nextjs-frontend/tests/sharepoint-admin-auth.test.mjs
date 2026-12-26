import "./offline.mjs";
import { realModules } from "./offline.mjs";
import test from "node:test";
import assert from "node:assert/strict";
import crypto from "node:crypto";
import fs from "node:fs";
import http from "node:http";
import os from "node:os";
import path from "node:path";
import vm from "node:vm";
import ts from "typescript";
import { spawn, spawnSync } from "node:child_process";
import { createRequire } from "node:module";
import { runtimeModule } from "./m365-runtime.mjs";

const require = createRequire(import.meta.url);
const jose = require("jose"); // installed with next-auth; used here only to sign synthetic ID tokens

// Synthetic identifiers, a local stand-in for the tenant's Microsoft Entra token and key endpoints, in-memory test
// keys and stubbed PowerShell commands only. Nothing here contacts Microsoft or SharePoint, and no certificate store
// is read or written: the signer's store lookup is replaced by an in-memory test certificate.
const tenant = "11111111-1111-1111-1111-111111111111";
const operator = "22222222-2222-2222-2222-222222222222";
const armClient = "33333333-3333-3333-3333-333333333333";
const teamsClient = "44444444-4444-4444-4444-444444444444";
const spClient = "55555555-5555-5555-5555-555555555555";
const nextAuthClient = "66666666-6666-6666-6666-666666666666";
const host = "contoso-admin.sharepoint.com";
const upn = "operator@example.invalid";
const thumbprint = "AB".repeat(20);
const SHAREPOINT_APP_ID = "00000003-0000-0ff1-ce00-000000000000";
const FULL = "AllSites.FullControl";
const ROUTE_URL = "http://localhost:3000/api/m365/sharepoint/admin-diagnostic";
const env = { NODE_ENV: "development", NEXTAUTH_URL: "http://localhost:3000", NEXTAUTH_SECRET: "session",
  SHAREPOINT_ADMIN_DIAGNOSTIC: "1", EXCHANGE_PROBE_TENANT_ID: tenant, EXCHANGE_PROBE_OPERATOR_ID: operator,
  EXCHANGE_PROBE_OPERATOR_UPN: upn, SHAREPOINT_PROBE_ADMIN_HOST: host, SHAREPOINT_CLIENT_ID: spClient,
  SHAREPOINT_CLIENT_CERT_THUMBPRINT: thumbprint, NEXT_PUBLIC_AZURE_CLIENT_ID: armClient, TEAMS_CLIENT_ID: teamsClient,
  ENFRASYS_APPLICATION_CLIENT_ID: nextAuthClient };
const compile = file => ts.transpileModule(fs.readFileSync(new URL(file, import.meta.url), "utf8"),
  { compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022 } }).outputText;
const plain = value => JSON.parse(JSON.stringify(value));
const nowS = () => Math.floor(Date.now() / 1000);
const b64 = value => Buffer.from(JSON.stringify(value)).toString("base64url");

// Modules run in this realm (openid-client requires plain objects from its own realm) with injected require, process
// and console, so settings, PowerShell and logs stay stubbed.
function evaluateModule(file, resolve, globals) {
  const run = vm.compileFunction(compile(file), ["exports", "require", "process", "console"]);
  const exports = {};
  run(exports, resolve, globals.process, globals.console);
  return exports;
}

function load({ overrides = {}, platform = "win32", execFile, pwsh = "C:\\pwsh.exe" } = {}) {
  const logs = [];
  const globals = { process: { env: { ...env, ...overrides }, platform }, console: { warn: line => logs.push(String(line)) } };
  const child = { execFile: execFile ?? (() => { throw new Error("no PowerShell process expected"); }) };
  const collector = { teamsPowerShellPath: () => pwsh };
  const evaluate = (file, resolve) => evaluateModule(file, resolve, globals);
  const base = name => name === "node:child_process" ? child : name === "../teams/collector" ? collector
    : name === "../runtime" ? runtimeModule(globals.process) : require(name);
  const diagnostic = evaluate("../app/api/m365/sharepoint/diagnostic.ts", base);
  const admin = evaluate("../app/api/m365/sharepoint/admin-auth.ts", name => name === "./diagnostic" ? diagnostic : base(name));
  return { admin, diagnostic, logs, globals, evaluate };
}

const accessClaims = () => ({ aud: SHAREPOINT_APP_ID, iss: `https://sts.windows.net/${tenant}/`, ver: "1.0", tid: tenant,
  oid: operator, upn, appid: spClient, scp: FULL, nbf: nowS() - 60, exp: nowS() + 3600 });
const accessToken = (extra = {}) => `${b64({ alg: "RS256", typ: "JWT" })}.${b64({ ...accessClaims(), ...extra })}.c2lnbmF0dXJl`;

// A local stand-in for https://login.microsoftonline.com/{tenant}: the token endpoint and the published signing keys.
async function mockEntra() {
  const signing = crypto.generateKeyPairSync("rsa", { modulusLength: 2048 });
  const jwk = { ...signing.publicKey.export({ format: "jwk" }), kid: "test-key", use: "sig", alg: "RS256" };
  const state = { requests: [], respond: null };
  const server = http.createServer(async (req, res) => {
    let body = "";
    for await (const chunk of req) body += chunk;
    const send = (status, json) => { res.writeHead(status, { "content-type": "application/json" }); res.end(JSON.stringify(json)); };
    if (req.method === "GET" && req.url === `/${tenant}/discovery/v2.0/keys`) return send(200, { keys: [jwk] });
    if (req.method === "POST" && req.url === `/${tenant}/oauth2/v2.0/token`) {
      const form = new URLSearchParams(body);
      state.requests.push(form);
      const [status, json] = await state.respond(form);
      return send(status, json);
    }
    send(404, {});
  });
  await new Promise(resolve => server.listen(0, "127.0.0.1", resolve));
  const authority = `http://127.0.0.1:${server.address().port}`;
  const idToken = (claims, { key = signing.privateKey, alg = "RS256" } = {}) =>
    new jose.SignJWT(claims).setProtectedHeader({ alg, kid: "test-key" }).sign(key);
  return { authority, state, idToken, close: () => new Promise(resolve => server.close(resolve)) };
}

const fakeSigner = async () => ({ assertion: "eyJhbGciOiJQUzI1NiJ9.e30.c2ln", failure: null });

// Stage B (2026-12-15): both the popup and the reads switches. The one-attempt latch lives on the process-wide global
// object (so that the development server reloading the route cannot reset it); each Stage B test starts from a fresh
// "server start" by clearing it.
const STAGE_B_ENV = { SHAREPOINT_ADMIN_POPUP_DIAGNOSTIC: "1", SHAREPOINT_ADMIN_READS: "1" };
const STAGE_B_ATTEMPT = Symbol.for("document-generator.sharepoint-admin-reads.attempted");
const freshServerStart = () => { delete globalThis[STAGE_B_ATTEMPT]; };
const stageBFlow = (extra = {}) => ({ mode: "popup", destination: "document", purpose: "admin-reads",
  loaded: load({ overrides: STAGE_B_ENV }), ...extra });

async function flow(entra, { loaded = load(), id = {}, access = {}, response, session = "owner", binding, sign = fakeSigner,
  callbackForm, complete = true, now, mode, destination, purpose } = {}) {
  const { admin } = loaded;
  const started = admin.startAdminAuthentication(admin.adminConfiguration().config, "owner", { authority: entra.authority,
    ...(mode ? { mode } : {}), ...(purpose ? { purpose } : {}) });
  const params = Object.fromEntries(new URL(started.authorizationUrl).searchParams);
  entra.state.respond = response ?? (async () => [200, { token_type: "Bearer", expires_in: 3600, access_token: accessToken(access),
    id_token: await entra.idToken({ iss: `${entra.authority}/${tenant}/v2.0`, aud: spClient, sub: "pairwise-subject",
      tid: tenant, oid: operator, nonce: params.nonce, iat: nowS(), nbf: nowS(), exp: nowS() + 3600, ver: "2.0", ...id }) }]);
  const callback = admin.receiveAdminCallback(new URLSearchParams(callbackForm?.(params)
    ?? { code: "one-time-code", state: params.state, session_state: "session-state" }), { destination });
  const result = complete ? await admin.completeAdminAuthentication(started.requestId, session, binding ?? started.binding,
    { signAssertion: sign, ...(now ? { now } : {}) }) : null;
  return { loaded, admin, started, params, callback, result };
}

const SECRETS = ["one-time-code", "eyJhbGciOiJQUzI1NiJ9", upn, tenant, operator, host, spClient, "pairwise-subject"];
function assertNoSecrets(text, extra = []) {
  for (const value of [...SECRETS, ...extra]) assert.equal(String(text).includes(value), false, `leaked ${value}`);
}

test("configuration: default-off, local Windows only, never with the AllSites.Read diagnostic, dedicated client distinct", () => {
  const { admin } = load();
  const { checks, config } = admin.adminConfiguration();
  assert.equal(Object.values(checks).every(Boolean), true);
  assert.deepEqual(plain(config), { tenant, operator, upn, adminHost: host, clientId: spClient, thumbprint });
  const cases = [[{ SHAREPOINT_ADMIN_DIAGNOSTIC: undefined }, "diagnosticEnabled"], [{ NODE_ENV: "production" }, "diagnosticEnabled"],
    [{ NEXTAUTH_URL: "https://example.invalid" }, "diagnosticEnabled"], [{ SHAREPOINT_ACCESS_DIAGNOSTIC: "1" }, "readDiagnosticDisabled"],
    [{ SHAREPOINT_CLIENT_ID: armClient }, "dedicatedClientDistinct"], [{ SHAREPOINT_CLIENT_ID: teamsClient }, "dedicatedClientDistinct"],
    [{ SHAREPOINT_CLIENT_ID: nextAuthClient }, "dedicatedClientDistinct"], [{ NEXT_PUBLIC_TEAMS_CLIENT_ID: spClient }, "dedicatedClientDistinct"],
    [{ SHAREPOINT_CLIENT_ID: undefined }, "dedicatedClientConfigured"], [{ SHAREPOINT_CLIENT_CERT_THUMBPRINT: "AB12" }, "certificateThumbprintConfigured"],
    [{ SHAREPOINT_CLIENT_CERT_THUMBPRINT: undefined }, "certificateThumbprintConfigured"],
    [{ EXCHANGE_PROBE_OPERATOR_UPN: "not-a-upn" }, "approvedIdentityConfigured"], [{ EXCHANGE_PROBE_TENANT_ID: "x" }, "approvedIdentityConfigured"],
    [{ SHAREPOINT_PROBE_ADMIN_HOST: "contoso.sharepoint.com" }, "approvedAdminHostConfigured"]];
  for (const [overrides, check] of cases) {
    const result = load({ overrides }).admin.adminConfiguration();
    assert.deepEqual([result.checks[check], result.config], [false, null], JSON.stringify(overrides));
  }
  assert.equal(load({ platform: "linux" }).admin.adminConfiguration().checks.diagnosticEnabled, false);
  // Thumbprints are normalized (as copied from the portal or PowerShell); the key itself is never configured.
  const spaced = load({ overrides: { SHAREPOINT_CLIENT_CERT_THUMBPRINT: "ab:".repeat(19) + "ab" } }).admin.adminConfiguration();
  assert.equal(spaced.config.thumbprint, thumbprint);
  // Stage B needs its own switch on top of the diagnostic switch.
  assert.equal(load().admin.sharePointAdminReadsEnabled(), false);
  assert.equal(load({ overrides: { SHAREPOINT_ADMIN_READS: "1" } }).admin.sharePointAdminReadsEnabled(), true);
  assert.equal(load({ overrides: { SHAREPOINT_ADMIN_READS: "1", SHAREPOINT_ADMIN_DIAGNOSTIC: undefined } }).admin
    .sharePointAdminReadsEnabled(), false);
});

test("authorization request: tenant-specific endpoint, PKCE S256, prompt=none, form_post, fixed redirect, no offline_access", () => {
  const { admin } = load();
  const config = admin.adminConfiguration().config;
  const first = admin.startAdminAuthentication(config, "owner");
  const url = new URL(first.authorizationUrl);
  assert.equal(`${url.origin}${url.pathname}`, `https://login.microsoftonline.com/${tenant}/oauth2/v2.0/authorize`);
  const params = Object.fromEntries(url.searchParams);
  assert.deepEqual(Object.keys(params).sort(), ["client_id", "code_challenge", "code_challenge_method", "login_hint", "nonce",
    "prompt", "redirect_uri", "response_mode", "response_type", "scope", "state"]);
  assert.deepEqual([params.client_id, params.redirect_uri, params.response_type, params.response_mode, params.prompt,
    params.code_challenge_method, params.login_hint, params.scope], [spClient, ROUTE_URL, "code", "form_post", "none", "S256", upn,
    `openid profile https://${host}/${FULL}`]);
  assert.equal(params.scope.includes("offline_access"), false);
  for (const value of [params.state, params.nonce, params.code_challenge, first.binding]) assert.match(value, /^[A-Za-z0-9_-]{43}$/);
  assert.equal(first.authorizationUrl.includes(first.binding), false, "the browser binding never travels to Microsoft Entra");
  const second = admin.startAdminAuthentication(config, "owner");
  const other = Object.fromEntries(new URL(second.authorizationUrl).searchParams);
  for (const key of ["state", "nonce", "code_challenge"]) assert.notEqual(params[key], other[key], key);
  assert.notEqual(first.requestId, second.requestId);
  assert.notEqual(first.binding, second.binding);
  // At most two pending requests; each expires after two minutes.
  assert.equal(admin.startAdminAuthentication(config, "owner"), null);
  assert.equal(admin.startAdminAuthentication(config, ""), null);
  assert.equal(admin.pendingAdminRequestCount(), 2);
  assert.equal(admin.pendingAdminRequestCount(Date.now() + 121_000), 0);
});

test("callback: only a known, unexpired, unanswered request; replayed or malformed responses invalidate it", () => {
  const { admin } = load();
  const config = admin.adminConfiguration().config;
  const begin = (options) => {
    const started = admin.startAdminAuthentication(config, "owner", options);
    return { started, state: new URL(started.authorizationUrl).searchParams.get("state") };
  };
  const receive = fields => plain(admin.receiveAdminCallback(new URLSearchParams(fields)));
  assert.deepEqual([receive({ code: "c", state: "x".repeat(43) }).reason, receive({ code: "c", state: "bad state" }).reason,
    receive({ code: "c" }).reason], ["unknown-request", "invalid-response", "invalid-response"]);
  const valid = begin();
  assert.deepEqual(receive({ code: "one-time-code", state: valid.state }),
    { status: "received", requestId: valid.started.requestId, reason: null, error: null, aadsts: null });
  // A second response for the same request (code replay) is rejected and invalidates the request.
  assert.equal(receive({ code: "another-code", state: valid.state }).reason, "replayed");
  assert.equal(receive({ code: "one-time-code", state: valid.state }).reason, "unknown-request");
  for (const fields of [[["code", "a"], ["code", "b"]], [["code", "a"], ["error", "login_required"]], [["session_state", "s"]],
    [["code", "x".repeat(8193)]]]) {
    const { state } = begin();
    assert.equal(receive([...fields, ["state", state]]).reason, "invalid-response", JSON.stringify(fields));
    assert.equal(receive({ code: "c", state }).reason, "unknown-request");
  }
  const expired = begin({ now: Date.now() - 121_000 });
  assert.equal(receive({ code: "c", state: expired.state }).reason, "expired");
  // Authorization errors keep only an allowlisted error code and the AADSTS number, never the description.
  const denied = begin();
  const error = receive({ error: "login_required", state: denied.state,
    error_description: `AADSTS50058: A silent sign-in request was sent but no user is signed in. ${upn}` });
  assert.deepEqual([error.status, error.error, error.aadsts], ["error", "login_required", "AADSTS50058"]);
  assertNoSecrets(JSON.stringify(error));
  const odd = begin();
  assert.equal(receive({ error: "something_new", state: odd.state }).error, "other");
});

test("completion: session, browser binding, expiry and callback are checked before any token request; consumed once", async () => {
  const entra = await mockEntra();
  try {
    const cases = [
      [{ session: "someone-else" }, "sessionMatches"], [{ binding: "wrong-binding" }, "browserBindingMatches"],
      [{ binding: "" }, "browserBindingMatches"], [{ complete: true, now: () => Date.now() + 121_000 }, "requestUnexpired"]];
    for (const [options, check] of cases) {
      const run = await flow(entra, options);
      assert.deepEqual([run.result.auth.outcome, run.result.auth.stage, run.result.auth.checks[check], run.result.useToken],
        ["rejected", "request", false, null], check);
      const again = await run.admin.completeAdminAuthentication(run.started.requestId, "owner", run.started.binding);
      assert.equal(again.auth.checks.requestKnown, false, "the request is consumed even when rejected");
    }
    // A request that never received Microsoft Entra's response is refused (and consumed).
    const { admin: early } = load();
    const fresh = early.startAdminAuthentication(early.adminConfiguration().config, "owner", { authority: entra.authority });
    const pending = await early.completeAdminAuthentication(fresh.requestId, "owner", fresh.binding, { signAssertion: fakeSigner });
    assert.deepEqual([pending.auth.checks.requestKnown, pending.auth.checks.callbackReceived, pending.useToken], [true, false, null]);
    assert.equal(early.pendingAdminRequestCount(), 0);
    const denied = await flow(entra, { callbackForm: p => ({ error: "interaction_required", state: p.state,
      error_description: `AADSTS50076: multi-factor authentication required for ${upn}` }) });
    assert.deepEqual([denied.result.auth.stage, plain(denied.result.auth.failure)],
      ["authorization", { class: "authorization", error: "interaction_required", aadsts: "AADSTS50076" }]);
    const unsigned = await flow(entra, { sign: async () => ({ assertion: null, failure: "certificate-expired" }) });
    assert.deepEqual([unsigned.result.auth.stage, unsigned.result.auth.failure.class], ["client-assertion", "certificate-expired"]);
    for (const requestId of [undefined, 42, "x".repeat(43), "short"]) {
      assert.equal((await load().admin.completeAdminAuthentication(requestId, "owner", "b")).auth.checks.requestKnown, false);
    }
    assert.equal(entra.state.requests.length, 0, "no request above reached the token endpoint");
  } finally { await entra.close(); }
});

test("success: certificate assertion, PKCE verifier and code are sent once; exactly AllSites.FullControl; only Stage B uses it, once",
  async () => {
  const entra = await mockEntra();
  try {
    const run = await flow(entra);
    const { auth, useToken } = run.result;
    assert.deepEqual([auth.outcome, auth.stage, auth.tokenClass, auth.failure], ["verified", "verified", "privileged-full-control", null]);
    // Stage A through the hidden frame: verified, then discarded. The frame no longer reaches the reads (2026-12-15).
    assert.deepEqual([auth.requestMode, auth.purpose, useToken], ["frame", "token-check", null]);
    assert.equal(Object.values(auth.checks).every(Boolean), true, JSON.stringify(auth.checks));
    assert.deepEqual(plain(auth.claims), { tokenClass: "privileged-full-control", tokenVersion: "1.0", audienceForm: "sharepoint-app-id",
      scopes: [FULL], unapprovedScopes: [], nonReadOnlyScopes: [FULL] });
    assert.equal(entra.state.requests.length, 1);
    const form = Object.fromEntries(entra.state.requests[0]);
    assert.deepEqual(Object.keys(form).sort(), ["client_assertion", "client_assertion_type", "client_id", "code", "code_verifier",
      "grant_type", "redirect_uri"]);
    assert.deepEqual([form.grant_type, form.code, form.redirect_uri, form.client_id, form.client_assertion_type, form.client_assertion],
      ["authorization_code", "one-time-code", ROUTE_URL, spClient, "urn:ietf:params:oauth:client-assertion-type:jwt-bearer",
        "eyJhbGciOiJQUzI1NiJ9.e30.c2ln"]);
    assert.equal(crypto.createHash("sha256").update(form.code_verifier).digest("base64url"), run.params.code_challenge);
    assertNoSecrets(JSON.stringify(auth), [run.params.state, run.params.nonce, form.code_verifier]);
    assert.equal(run.admin.pendingAdminRequestCount(), 0);
    const again = await run.admin.completeAdminAuthentication(run.started.requestId, "owner", run.started.binding);
    assert.equal(again.auth.checks.requestKnown, false);
    assert.equal(entra.state.requests.length, 1, "the code is never redeemed twice");
    // Stage B: the same checks, then the token is released once, to the caller that runs the fixed reads.
    freshServerStart();
    const b = await flow(entra, stageBFlow());
    assert.deepEqual([b.result.auth.outcome, b.result.auth.requestMode, b.result.auth.purpose], ["verified", "popup", "admin-reads"]);
    assert.equal(Object.values(b.result.auth.checks).every(Boolean), true, JSON.stringify(b.result.auth.checks));
    let seen = null;
    await b.result.useToken(async (token, identity) => { seen = { token, identity: plain(identity) }; });
    assert.deepEqual(seen.identity, { tenant, operator, upn, adminUrl: `https://${host}` });
    assert.equal(seen.token.split(".").length, 3);
    await assert.rejects(b.result.useToken(async () => {}), /already been used/);
    assertNoSecrets(JSON.stringify(b.result.auth), [seen.token, b.params.state, b.params.nonce]);
    assert.equal(entra.state.requests.length, 2);
    const hostAudience = await flow(entra, { access: { aud: `https://${host}` } });
    assert.deepEqual([hostAudience.result.auth.outcome, hostAudience.result.auth.claims.audienceForm], ["verified", "admin-host"]);
  } finally { await entra.close(); freshServerStart(); }
});

test("ID token: signature, issuer, audience, expiry, not-before, nonce, algorithm and identity are enforced", async () => {
  const entra = await mockEntra();
  try {
    const otherKey = crypto.generateKeyPairSync("rsa", { modulusLength: 2048 }).privateKey;
    const secret = new TextEncoder().encode("0123456789abcdef0123456789abcdef");
    const signedWith = (key, alg) => async () => [200, { token_type: "Bearer", expires_in: 3600, access_token: accessToken(),
      id_token: await entra.idToken({ iss: `${entra.authority}/${tenant}/v2.0`, aud: spClient, sub: "s", tid: tenant, oid: operator,
        nonce: "unused", iat: nowS(), exp: nowS() + 3600 }, { key, alg }) }];
    const cases = [
      [{ response: signedWith(otherKey, "RS256") }, "id-token-signature"],
      [{ response: signedWith(secret, "HS256") }, "id-token-algorithm"],
      [{ id: { iss: `https://login.microsoftonline.com/${tenant}/v2.0` } }, "id-token-issuer"],
      [{ id: { aud: armClient } }, "id-token-audience"],
      [{ id: { exp: nowS() - 300 } }, "id-token-expired"],
      [{ id: { nbf: nowS() + 900 } }, "id-token-not-yet-valid"],
      [{ id: { nonce: "replayed-nonce" } }, "id-token-nonce"],
      [{ id: { nonce: undefined } }, "id-token-nonce"],
      [{ response: async () => [200, { token_type: "Bearer", expires_in: 3600, access_token: accessToken() }] }, "id-token-missing"]];
    for (const [options, failure] of cases) {
      const { result } = await flow(entra, options);
      assert.deepEqual([result.auth.outcome, result.auth.stage, result.auth.failure?.class, result.useToken],
        ["rejected", "token-exchange", failure, null], failure);
      assertNoSecrets(JSON.stringify(result.auth));
    }
    for (const [id, check] of [[{ tid: "99999999-9999-9999-9999-999999999999" }, "idTokenTenantMatches"],
      [{ oid: "99999999-9999-9999-9999-999999999999" }, "idTokenOperatorMatches"], [{ oid: undefined }, "idTokenOperatorMatches"]]) {
      const { result } = await flow(entra, { id });
      assert.deepEqual([result.auth.outcome, result.auth.stage, result.auth.checks[check]], ["rejected", "id-token", false], check);
    }
  } finally { await entra.close(); }
});

test("token endpoint errors, refresh tokens and unreachable endpoints fail closed with fixed classes only", async () => {
  const entra = await mockEntra();
  try {
    const error = (status, code, description) => async () => [status, { error: code, error_description: description,
      error_codes: [54005], trace_id: "trace-drop-me" }];
    const redeemed = await flow(entra, { response: error(400, "invalid_grant",
      `AADSTS54005: OAuth2 Authorization code was already redeemed. ${upn} trace-drop-me`) });
    assert.deepEqual(plain(redeemed.result.auth.failure), { class: "token-endpoint", error: "invalid_grant", aadsts: "AADSTS54005" });
    assertNoSecrets(JSON.stringify(redeemed.result.auth), ["trace-drop-me", "already redeemed"]);
    const client = await flow(entra, { response: error(401, "invalid_client", "AADSTS700027: Client assertion failed signature validation.") });
    assert.deepEqual([client.result.auth.failure.error, client.result.auth.failure.aadsts], ["invalid_client", "AADSTS700027"]);
    // A refresh token in the response is refused and discarded (offline_access is never requested).
    const loaded = load();
    const started = loaded.admin.startAdminAuthentication(loaded.admin.adminConfiguration().config, "owner", { authority: entra.authority });
    const params = Object.fromEntries(new URL(started.authorizationUrl).searchParams);
    entra.state.respond = async () => [200, { token_type: "Bearer", expires_in: 3600, access_token: accessToken(),
      refresh_token: "refresh-drop-me", id_token: await entra.idToken({ iss: `${entra.authority}/${tenant}/v2.0`, aud: spClient,
        sub: "s", tid: tenant, oid: operator, nonce: params.nonce, iat: nowS(), exp: nowS() + 3600 }) }];
    loaded.admin.receiveAdminCallback(new URLSearchParams({ code: "one-time-code", state: params.state }));
    const refused = await loaded.admin.completeAdminAuthentication(started.requestId, "owner", started.binding, { signAssertion: fakeSigner });
    assert.deepEqual([refused.auth.outcome, refused.auth.stage, refused.auth.checks.noRefreshToken, refused.useToken],
      ["rejected", "id-token", false, null]);
    assertNoSecrets(JSON.stringify(refused.auth), ["refresh-drop-me"]);
  } finally { await entra.close(); }
  const closed = await mockEntra();
  await closed.close();
  const unreachable = await flow(closed, { response: async () => [500, {}] });
  assert.deepEqual([unreachable.result.auth.stage, unreachable.result.auth.failure.class], ["token-exchange", "network"]);
});

test("privileged gate: exact scope and client, delegated user token, approved identity, issuer, lifetime, SharePoint audience", () => {
  const { admin, diagnostic } = load({ overrides: { SHAREPOINT_ACCESS_DIAGNOSTIC: "1" } });
  const config = { tenant, operator, upn, adminHost: host, clientId: spClient, thumbprint };
  const id = { tid: tenant, oid: operator };
  const verify = (extra, idToken = id) => plain(admin.verifySharePointAdminToken(accessToken(extra), config, idToken));
  const ok = verify({});
  assert.equal(Object.values(ok.checks).every(Boolean), true);
  assert.equal("allScopesReadOnly" in ok.checks, false, "AllSites.FullControl is never classified as read-only");
  const graph = ["DeviceManagementApps.Read.All", "DeviceManagementConfiguration.Read.All", "Domain.Read.All", "Group.ReadBasic.All",
    "Organization.Read.All", "Policy.Read.All", "Sites.Read.All", "User.Read", "User.Read.All"];
  for (const scp of [`${FULL} AllSites.Read`, "AllSites.Read", "Exchange.Manage", `${FULL} Exchange.Manage`, [FULL, ...graph].join(" "),
    "AllSites.Write", "AllSites.Manage", "allsites.fullcontrol", `${FULL} ${FULL}`, "Sites.FullControl.All", ""]) {
    const result = verify({ scp });
    assert.equal(result.checks.scopeExact, false, scp);
  }
  assert.deepEqual(verify({ scp: `${FULL} Exchange.Manage` }).claims.unapprovedScopes, ["Exchange.Manage"]);
  assert.deepEqual(verify({}).claims.nonReadOnlyScopes, [FULL]);
  const failing = [[{ scp: undefined, roles: ["Sites.FullControl.All"] }, "delegatedUserToken"],
    [{ idtyp: "app" }, "delegatedUserToken"], [{ roles: ["Sites.FullControl.All"] }, "delegatedUserToken"],
    [{ appid: armClient }, "clientMatches"], [{ appid: teamsClient }, "clientMatches"], [{ appid: nextAuthClient }, "clientMatches"],
    [{ azp: armClient }, "clientMatches"], [{ appid: undefined }, "clientMatches"],
    [{ aud: "00000003-0000-0000-c000-000000000000" }, "audienceExact"], [{ aud: "https://contoso.sharepoint.com" }, "audienceExact"],
    [{ aud: "https://fabrikam-admin.sharepoint.com" }, "audienceExact"], [{ aud: spClient }, "audienceExact"],
    [{ iss: "https://sts.windows.net/99999999-9999-9999-9999-999999999999/" }, "issuerValid"],
    [{ ver: "2.0" }, "issuerValid"], [{ nbf: nowS() + 600 }, "notBeforeValid"], [{ exp: nowS() + 240 }, "unexpired"],
    [{ exp: undefined }, "unexpired"], [{ tid: "99999999-9999-9999-9999-999999999999" }, "tenantMatches"],
    [{ oid: "99999999-9999-9999-9999-999999999999" }, "operatorMatches"], [{ upn: "other@example.invalid" }, "upnMatches"],
    [{ upn: undefined }, "upnMatches"]];
  for (const [extra, check] of failing) assert.equal(verify(extra).checks[check], false, JSON.stringify(extra));
  assert.equal(verify({}, { tid: "99999999-9999-9999-9999-999999999999", oid: operator }).checks.tenantMatches, false);
  assert.equal(verify({}, { tid: tenant, oid: "99999999-9999-9999-9999-999999999999" }).checks.operatorMatches, false);
  assert.equal(verify({ ver: "2.0", iss: `https://login.microsoftonline.com/${tenant}/v2.0` }).checks.issuerValid, true);
  assert.equal(verify({ aud: `https://${host}` }).checks.audienceExact, true);
  for (const token of ["not-a-jwt", `${b64({ alg: "none" })}.${b64(accessClaims())}.`, null]) {
    assert.equal(admin.verifySharePointAdminToken(token, config, id).checks.accessTokenDecoded, false);
  }
  // The separate AllSites.Read gate is unchanged and still rejects this privileged token.
  const readGate = diagnostic.verifySharePointToken(accessToken(), host, tenant, operator);
  assert.deepEqual([readGate.diagnostics.stage, readGate.diagnostics.checks.readScopePresent,
    readGate.diagnostics.checks.scopesWithinApproved, readGate.identity], ["token-claims", false, false, null]);
});

const LOCAL_PWSH = [path.join(process.env.ProgramFiles || "C:\\Program Files", "PowerShell", "7", "pwsh.exe"),
  path.join(process.env.LOCALAPPDATA || "", "Microsoft", "WindowsApps", "pwsh.exe")]
  .find(file => fs.existsSync(file) || Boolean(fs.lstatSync(file, { throwIfNoEntry: false })));

// In-memory test certificates only. Get-Item is replaced, so the real certificate store is never opened.
const signerPrelude = String.raw`
$Scenario = $env:SP_SIGNER_SCENARIO
function New-TestCertificate([int]$Bits = 2048, [int]$FromDays = -1, [int]$ToDays = 30, [switch]$Ecdsa) {
    if ($Ecdsa) {
        $key = [System.Security.Cryptography.ECDsa]::Create()
        $request = [System.Security.Cryptography.X509Certificates.CertificateRequest]::new('CN=signer-test', $key, [System.Security.Cryptography.HashAlgorithmName]::SHA256)
    } else {
        $key = [System.Security.Cryptography.RSACng]::new($Bits)
        $request = [System.Security.Cryptography.X509Certificates.CertificateRequest]::new('CN=signer-test', $key, [System.Security.Cryptography.HashAlgorithmName]::SHA256, [System.Security.Cryptography.RSASignaturePadding]::Pss)
    }
    $request.CreateSelfSigned([DateTimeOffset]::Now.AddDays($FromDays), [DateTimeOffset]::Now.AddDays($ToDays))
}
$script:TestCertificate = switch ($Scenario) {
    'valid' { New-TestCertificate }
    'small-key' { New-TestCertificate -Bits 1024 }
    'too-long' { New-TestCertificate -ToDays 120 }
    'expired' { New-TestCertificate -FromDays -40 -ToDays -1 }
    'not-yet-valid' { New-TestCertificate -FromDays 2 -ToDays 30 }
    'ecdsa' { New-TestCertificate -Ecdsa }
    'no-private-key' { [System.Security.Cryptography.X509Certificates.X509Certificate2]::new((New-TestCertificate).RawData) }
    default { $null }
}
function Get-Item { param($LiteralPath, $ErrorAction)
    if ($LiteralPath -cne ('Cert:\CurrentUser\My\' + ('AB' * 20))) { throw 'unexpected certificate path' }
    if ($null -eq $script:TestCertificate) { throw [System.Management.Automation.ItemNotFoundException]::new('Cannot find path') }
    $script:TestCertificate }
`;

function runSigner(script, scenario, job) {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "sharepoint-signer-"));
  const file = path.join(dir, "signer.ps1");
  fs.writeFileSync(file, "\uFEFF" + signerPrelude + script, "utf8");
  try {
    const result = spawnSync(LOCAL_PWSH, ["-NoLogo", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", file], {
      input: JSON.stringify(job), env: { ...process.env, SP_SIGNER_SCENARIO: scenario }, encoding: "utf8", timeout: 120000 });
    assert.equal(/PRIVATE KEY|BEGIN /.test(result.stdout + result.stderr), false, "no key material is ever output");
    return JSON.parse(result.stdout.trim());
  } finally { fs.rmSync(dir, { recursive: true, force: true }); }
}

test("signer: Microsoft's PS256 assertion with x5t#S256 from the current user's store; certificate problems fail closed",
  { skip: !LOCAL_PWSH }, () => {
    const { admin } = load();
    const payload = admin.clientAssertionPayload(spClient, `https://login.microsoftonline.com/${tenant}/oauth2/v2.0/token`, nowS());
    const job = { thumbprint, payload };
    const out = runSigner(admin.SHAREPOINT_ASSERTION_SIGNER_SCRIPT, "valid", job);
    assert.deepEqual([out.status, out.failure, out.keyExportable], ["signed", null, true]);
    const der = Buffer.from(out.certificate, "base64");
    const certificate = new crypto.X509Certificate(der);
    const [header, body, signature] = out.assertion.split(".");
    assert.deepEqual(JSON.parse(Buffer.from(header, "base64url")),
      { alg: "PS256", typ: "JWT", "x5t#S256": crypto.createHash("sha256").update(der).digest("base64url") });
    assert.equal(body, payload);
    assert.equal(crypto.verify("sha256", Buffer.from(`${header}.${body}`), { key: certificate.publicKey,
      padding: crypto.constants.RSA_PKCS1_PSS_PADDING, saltLength: 32 }, Buffer.from(signature, "base64url")), true);
    const sha1 = crypto.createHash("sha1").update(der).digest("hex").toUpperCase();
    const accept = (output, expected = { thumbprint: sha1, payload }) => plain(admin.acceptSignedAssertion(output, expected, Date.now()));
    // A store key created with -KeyExportPolicy NonExportable reports false; in-memory test keys are exportable.
    assert.deepEqual(accept({ ...out, keyExportable: false }), { assertion: out.assertion, failure: null });
    assert.equal(accept(out).failure, "certificate-key-exportable");
    assert.equal(accept({ ...out, keyExportable: false }, { thumbprint, payload }).failure, "certificate-thumbprint-mismatch");
    const flipped = signature.slice(0, -2) + (signature.endsWith("AA") ? "BB" : "AA");
    for (const assertion of [`${header}.${body}.${flipped}`, `${b64({ alg: "RS256", typ: "JWT" })}.${body}.${signature}`,
      `${header}.${b64({ aud: "other" })}.${signature}`, `${header}.${body}`]) {
      assert.equal(accept({ ...out, keyExportable: false, assertion }).failure, "assertion-invalid");
    }
    for (const [scenario, failure] of [["not-found", "certificate-not-found"], ["no-private-key", "certificate-no-private-key"],
      ["ecdsa", "certificate-key-unsupported"], ["expired", "certificate-expired"], ["not-yet-valid", "certificate-not-yet-valid"]]) {
      const failed = runSigner(admin.SHAREPOINT_ASSERTION_SIGNER_SCRIPT, scenario, job);
      assert.deepEqual([failed.status, failed.failure, failed.assertion], ["failed", failure, null], scenario);
      assert.equal(accept(failed).failure, failure);
    }
    for (const [scenario, failure] of [["too-long", "certificate-validity-too-long"], ["small-key", "certificate-key-unsupported"]]) {
      const signed = runSigner(admin.SHAREPOINT_ASSERTION_SIGNER_SCRIPT, scenario, job);
      const thumb = crypto.createHash("sha1").update(Buffer.from(signed.certificate, "base64")).digest("hex").toUpperCase();
      assert.equal(accept({ ...signed, keyExportable: false }, { thumbprint: thumb, payload }).failure, failure, scenario);
    }
    assert.equal(runSigner(admin.SHAREPOINT_ASSERTION_SIGNER_SCRIPT, "valid", { thumbprint: "ab", payload }).failure, "invalid-request");
    for (const [output, failure] of [[{ signerError: "timeout" }, "signer-timeout"], [{ signerError: "runtime-unavailable" },
      "signer-unavailable"], [{ signerError: "exit" }, "signer-failed"], [{ status: "failed", failure: "made-up" }, "signer-failed"],
      [null, "signer-failed"]]) {
      assert.equal(accept(output).failure, failure);
    }
  });

test("signClientAssertion: Microsoft's payload claims, the fixed script, an isolated process, nothing on the command line", async () => {
  const calls = [];
  const execFile = (file, args, options, callback) => {
    const call = { file, args, options, stdin: "" };
    calls.push(call);
    return { stdin: { on() {}, end(data) {
      call.stdin = data;
      setImmediate(() => callback(null, JSON.stringify(LOCAL_PWSH ? runSigner(Buffer.from(args.at(-1), "base64").toString("utf16le"),
        "valid", JSON.parse(data)) : { status: "failed", failure: "certificate-not-found" })));
    } } };
  };
  const { admin } = load({ execFile });
  const audience = `https://login.microsoftonline.com/${tenant}/oauth2/v2.0/token`;
  const now = nowS();
  const result = plain(await admin.signClientAssertion(admin.adminConfiguration().config, audience, now));
  // The configured thumbprint (AB...) is not the in-memory test certificate's, so the binding check refuses it.
  assert.deepEqual(result, { assertion: null, failure: LOCAL_PWSH ? "certificate-thumbprint-mismatch" : "certificate-not-found" });
  const [call] = calls;
  assert.equal(call.file, "C:\\pwsh.exe");
  assert.equal(Buffer.from(call.args.at(-1), "base64").toString("utf16le"), admin.SHAREPOINT_ASSERTION_SIGNER_SCRIPT);
  const job = JSON.parse(call.stdin);
  assert.deepEqual(Object.keys(job).sort(), ["payload", "thumbprint"]);
  assert.equal(call.args.join(" ").includes(job.payload), false);
  assert.equal(call.args.join(" ").includes(thumbprint), false);
  assert.deepEqual([call.options.timeout, call.options.windowsHide], [30000, true]);
  for (const key of ["NEXTAUTH_SECRET", "SHAREPOINT_CLIENT_ID", "SHAREPOINT_CLIENT_CERT_THUMBPRINT", "EXCHANGE_PROBE_OPERATOR_UPN"]) {
    assert.equal(key in call.options.env, false, key);
  }
  const claims = JSON.parse(Buffer.from(job.payload, "base64url"));
  assert.deepEqual(Object.keys(claims).sort(), ["aud", "exp", "iat", "iss", "jti", "nbf", "sub"]);
  assert.deepEqual([claims.aud, claims.iss, claims.sub, claims.nbf, claims.iat, claims.exp], [audience, spClient, spClient, now, now, now + 300]);
  assert.match(claims.jti, /^[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/);
  assert.notEqual(JSON.parse(Buffer.from(admin.clientAssertionPayload(spClient, audience, now), "base64url")).jti, claims.jti);
  const missing = load({ pwsh: null });
  assert.equal((await missing.admin.signClientAssertion(missing.admin.adminConfiguration().config, audience, now)).failure,
    "signer-unavailable");
});

const workerOutput = { stage: "complete", runtime: "Core 7.7.1", moduleVersion: "3.5.0", commandAllowlist: "verified", connected: true,
  serviceUser: "matched", serviceUserFailure: null, deletedLimitParameter: "number", reads: {}, disconnected: true, failure: null,
  leak: `privileged-secret-token https://${host} ${upn}` };

function loadRoute({ loaded = load(), session = { current: { sub: "owner" } }, admin: replacements = {}, overrides,
  worker = () => workerOutput } = {}) {
  const base = overrides ? load({ overrides }) : loaded;
  const admin = { ...base.admin, ...replacements };
  const workerCalls = [];
  const diagnostic = { ...base.diagnostic, runSharePointWorker: async (job, signal) => { workerCalls.push(job);
    return worker(job, signal); } };
  const exports = evaluateModule("../app/api/m365/sharepoint/admin-diagnostic/route.ts", name => name === "next-auth/jwt"
    ? { getToken: async () => session.current } : name === "next/server" ? {} : name === "../admin-auth" ? admin
      : name === "../diagnostic" ? diagnostic : require(name), base.globals);
  return { post: exports.POST, logs: base.logs, workerCalls, session };
}
// The browser always sends the Host it reached the server by; the route accepts only localhost:3000.
const APP_HOST = { host: "localhost:3000" };
const jsonPost = (body, headers = {}) => new Request(ROUTE_URL, { method: "POST", body: JSON.stringify(body), headers: {
  ...APP_HOST, "content-type": "application/json", origin: "http://localhost:3000", "sec-fetch-site": "same-origin",
  "x-sharepoint-selected-tenant": tenant, "x-sharepoint-selected-operator": operator, ...headers } });
const formPost = (fields, headers = {}) => new Request(ROUTE_URL, { method: "POST", body: new URLSearchParams(fields).toString(),
  headers: { ...APP_HOST, "content-type": "application/x-www-form-urlencoded", origin: "https://login.microsoftonline.com",
    "sec-fetch-site": "cross-site", "sec-fetch-dest": "iframe", ...headers } });

test("route: off by default; start needs same-origin, a session, an exact body and the approved identity", async () => {
  assert.equal((await loadRoute({ overrides: { SHAREPOINT_ADMIN_DIAGNOSTIC: undefined } }).post(jsonPost({ action: "start", adminHost: host })))
    .status, 404);
  assert.equal((await loadRoute({ overrides: { SHAREPOINT_ADMIN_DIAGNOSTIC: undefined } }).post(formPost({ code: "c", state: "s" })))
    .status, 404);
  const start = { action: "start", adminHost: host };
  for (const [request, status] of [[jsonPost(start, { "sec-fetch-site": "cross-site" }), 403], [jsonPost(start, { authorization: "Bearer x" }), 403],
    [jsonPost(start, { origin: "https://evil.example" }), 403], [jsonPost({ ...start, extra: 1 }), 400], [jsonPost({ action: "other" }), 400],
    [jsonPost({ action: "start" }), 400], [new Request(ROUTE_URL, { method: "POST", body: "x", headers: { ...APP_HOST, "content-type": "text/plain" } }), 400]]) {
    assert.equal((await loadRoute().post(request)).status, status);
  }
  assert.equal((await loadRoute({ session: { current: null } }).post(jsonPost(start))).status, 401);
  assert.equal((await loadRoute({ overrides: { NEXTAUTH_SECRET: undefined } }).post(jsonPost(start))).status, 503);
  const combined = await loadRoute({ overrides: { SHAREPOINT_ACCESS_DIAGNOSTIC: "1" } }).post(jsonPost(start));
  assert.deepEqual([combined.status, (await combined.json()).checks.readDiagnosticDisabled], [503, false]);
  const sameClient = await loadRoute({ overrides: { SHAREPOINT_CLIENT_ID: armClient } }).post(jsonPost(start));
  assert.deepEqual([sameClient.status, (await sameClient.json()).checks.dedicatedClientDistinct], [503, false]);
  for (const [request, check] of [[jsonPost(start, { "x-sharepoint-selected-tenant": armClient }), "selectedTenantApproved"],
    [jsonPost(start, { "x-sharepoint-selected-operator": armClient }), "selectedOperatorApproved"],
    [jsonPost({ action: "start", adminHost: "fabrikam-admin.sharepoint.com" }), "adminHostApproved"]]) {
    const response = await loadRoute().post(request);
    assert.deepEqual([response.status, (await response.json()).checks[check]], [403, false], check);
  }
  const route = loadRoute();
  const response = await route.post(jsonPost(start));
  assert.equal(response.status, 200);
  const body = await response.json();
  assert.deepEqual(Object.keys(body).sort(), ["authorizationUrl", "expiresInSeconds", "requestId"]);
  assert.equal(new URL(body.authorizationUrl).origin, "https://login.microsoftonline.com");
  assert.match(response.headers.get("set-cookie"),
    /^sp-admin-binding=[A-Za-z0-9_-]{43}; Path=\/api\/m365\/sharepoint\/admin-diagnostic; HttpOnly; SameSite=Strict; Max-Age=120$/);
  assert.equal(response.headers.get("cache-control"), "no-store");
  await route.post(jsonPost(start));
  assert.equal((await route.post(jsonPost(start))).status, 429);
});

test("route: the cross-site form_post callback is framed by this app only, echoes nothing and redirects nowhere", async () => {
  const route = loadRoute();
  const started = await (await route.post(jsonPost({ action: "start", adminHost: host }))).json();
  const state = new URL(started.authorizationUrl).searchParams.get("state");
  for (const [headers, status] of [[{ origin: "https://evil.example" }, 403], [{ "sec-fetch-dest": "document" }, 403],
    [{ authorization: "Bearer x" }, 403]]) {
    const rejected = await route.post(formPost({ code: "one-time-code", state }, headers));
    assert.equal(rejected.status, status);
    assert.equal((await rejected.text()).includes('"status":"rejected"'), true);
  }
  assert.equal((await route.post(formPost({ code: "x".repeat(16001) }))).status, 400);
  const response = await route.post(formPost({ code: "one-time-code", state, session_state: "session-state" }));
  assert.equal(response.status, 200);
  const html = await response.text();
  assert.equal(response.headers.get("location"), null);
  assert.match(response.headers.get("content-type"), /^text\/html/);
  const csp = response.headers.get("content-security-policy");
  assert.match(csp, /frame-ancestors 'self'/);
  assert.match(csp, /script-src 'nonce-[A-Za-z0-9+/=]+'/);
  assert.match(csp, /default-src 'none'/);
  assert.equal(html.includes(`"requestId":"${started.requestId}"`) && html.includes('"status":"received"'), true);
  assert.equal(html.includes('"http://localhost:3000"'), true, "posted to this origin only");
  assertNoSecrets(html + route.logs.join("\n"), [state, "session-state"]);
  // A second response for the same request is refused; the parent frame learns which request to stop waiting for.
  const replay = await (await route.post(formPost({ code: "one-time-code", state }))).text();
  assert.equal(replay.includes(`{"type":"sharepoint-admin-callback","requestId":"${started.requestId}","status":"rejected"}`), true);
  const unknown = await (await route.post(formPost({ code: "one-time-code", state: "y".repeat(43) }))).text();
  assert.equal(unknown.includes('"requestId":null'), true);
  assert.equal(route.logs.some(line => line.includes('"reason":"replayed"')), true);
});

test("route: completion binds to the session and browser; Stage A never starts the collection worker; Stage B reads once", async () => {
  // Real request handling up to the token request (no network): wrong browser binding, wrong session, consumed once.
  const loaded = load();
  const session = { current: { sub: "owner" } };
  const route = loadRoute({ loaded, session });
  const begin = async () => {
    const response = await route.post(jsonPost({ action: "start", adminHost: host }));
    const body = await response.json();
    const binding = response.headers.get("set-cookie").split(";")[0].split("=")[1];
    await route.post(formPost({ code: "one-time-code", state: new URL(body.authorizationUrl).searchParams.get("state") }));
    return { requestId: body.requestId, binding };
  };
  const wrongCookie = await begin();
  const refused = await route.post(jsonPost({ action: "complete", requestId: wrongCookie.requestId }, { cookie: "sp-admin-binding=wrong" }));
  const refusedBody = await refused.json();
  assert.deepEqual([refused.status, refusedBody.auth.stage, refusedBody.auth.checks.browserBindingMatches, refusedBody.auth.powerShellReached],
    [403, "request", false, false]);
  assert.match(refused.headers.get("set-cookie"), /^sp-admin-binding=; .*Max-Age=0$/);
  const reused = await (await route.post(jsonPost({ action: "complete", requestId: wrongCookie.requestId },
    { cookie: `sp-admin-binding=${wrongCookie.binding}` }))).json();
  assert.equal(reused.auth.checks.requestKnown, false);
  const otherSession = await begin();
  session.current = { sub: "someone-else" };
  const crossed = await (await route.post(jsonPost({ action: "complete", requestId: otherSession.requestId },
    { cookie: `sp-admin-binding=${otherSession.binding}` }))).json();
  assert.equal(crossed.auth.checks.sessionMatches, false);
  assert.equal(route.workerCalls.length, 0);
  // Stage A and Stage B around a verified result (the token exchange itself is covered above).
  const calls = [];
  const verified = { outcome: "verified", stage: "verified", tokenClass: "privileged-full-control", requestMode: "frame",
    purpose: "token-check", checks: { scopeExact: true }, claims: { tokenClass: "privileged-full-control", scopes: [FULL],
      unapprovedScopes: [], nonReadOnlyScopes: [FULL] }, failure: null };
  const completeWith = auth => async (requestId, sessionId, binding) => {
    calls.push({ requestId, sessionId, binding });
    return { auth, useToken: async task => task("privileged-secret-token", { tenant, operator, upn, adminUrl: `https://${host}` }) };
  };
  const complete = completeWith(verified);
  const stageA = loadRoute({ admin: { completeAdminAuthentication: complete } });
  const a = await stageA.post(jsonPost({ action: "complete", requestId: "r".repeat(22) }, { cookie: "other=1; sp-admin-binding=bound-value" }));
  const aBody = await a.json();
  assert.deepEqual([a.status, aBody.stage, aBody.auth.readsEnabled, aBody.auth.powerShellReached, "worker" in aBody],
    [200, "token-validated", false, false, false]);
  assert.deepEqual(calls[0], { requestId: "r".repeat(22), sessionId: "owner", binding: "bound-value" });
  assert.equal(stageA.workerCalls.length, 0);
  assertNoSecrets(JSON.stringify(aBody) + stageA.logs.join("\n"), ["privileged-secret-token"]);
  // Stage B: a verified request recorded as admin-reads, answered in the popup, with both switches. The worker runs
  // once, with the strict service-identity requirement.
  const stageBAuth = { ...verified, requestMode: "popup", purpose: "admin-reads" };
  const stageB = loadRoute({ overrides: STAGE_B_ENV, admin: { completeAdminAuthentication: completeWith(stageBAuth) } });
  const b = await stageB.post(jsonPost({ action: "complete", requestId: "r".repeat(22) }, { cookie: "sp-admin-binding=bound-value" }));
  const bBody = await b.json();
  assert.deepEqual([b.status, bBody.stage, bBody.auth.readsEnabled, bBody.auth.powerShellReached, bBody.worker.stage,
    bBody.worker.commandAllowlist], [200, "admin-reads-finished", true, true, "complete", "verified"]);
  assert.deepEqual(plain(stageB.workerCalls), [{ token: "privileged-secret-token", adminUrl: `https://${host}`, upn,
    requireServiceUser: true }]);
  assertNoSecrets(JSON.stringify(bBody) + stageB.logs.join("\n"), ["privileged-secret-token", "leak"]);
  assert.equal(stageB.logs.filter(line => line.startsWith("[sharepoint-admin-auth] ")).length, 1);
  assert.equal(stageB.logs.filter(line => line.startsWith("[sharepoint-admin-worker] ")).length, 1);
  const rejectedRoute = loadRoute({ overrides: STAGE_B_ENV,
    admin: { completeAdminAuthentication: async () => ({ auth: { ...stageBAuth, outcome: "rejected" }, useToken: null }) } });
  assert.equal((await rejectedRoute.post(jsonPost({ action: "complete", requestId: "r".repeat(22) }))).status, 403);
  assert.equal(rejectedRoute.workerCalls.length, 0);
  // Everything else is Stage A only, even if a token were usable: the hidden frame (the earlier reads path, now
  // disabled), a token-check request, an unlabelled result, or a Stage B request without both switches.
  const popupOnly = { SHAREPOINT_ADMIN_POPUP_DIAGNOSTIC: "1" };
  for (const [auth, overrides] of [[verified, { SHAREPOINT_ADMIN_READS: "1" }], [verified, STAGE_B_ENV],
    [{ ...verified, purpose: "admin-reads" }, STAGE_B_ENV], [{ ...verified, requestMode: "popup" }, STAGE_B_ENV],
    [{ ...stageBAuth, purpose: undefined }, STAGE_B_ENV], [{ ...stageBAuth, purpose: null }, STAGE_B_ENV],
    [{ ...stageBAuth, requestMode: undefined }, STAGE_B_ENV], [{ ...stageBAuth, requestMode: null }, STAGE_B_ENV],
    [stageBAuth, { SHAREPOINT_ADMIN_READS: "1" }], [stageBAuth, popupOnly], [stageBAuth, {}],
    [stageBAuth, { ...STAGE_B_ENV, SHAREPOINT_ADMIN_READS: "true" }]]) {
    const other = loadRoute({ overrides, admin: { completeAdminAuthentication: completeWith(auth) } });
    const response = await other.post(jsonPost({ action: "complete", requestId: "r".repeat(22) }));
    const body = await response.json();
    const label = JSON.stringify([auth.requestMode, auth.purpose, overrides]);
    assert.deepEqual([response.status, body.stage, body.auth.powerShellReached, "worker" in body, other.workerCalls.length],
      [200, "token-validated", false, false, 0], label);
    assertNoSecrets(JSON.stringify(body) + other.logs.join("\n"), ["privileged-secret-token"]);
  }
});

test("route: every callback is logged as fixed classes, including refusals before matching; starts carry no identifiers",
  async () => {
    const route = loadRoute();
    const started = await (await route.post(jsonPost({ action: "start", adminHost: host }))).json();
    const state = new URL(started.authorizationUrl).searchParams.get("state");
    const entries = prefix => route.logs.filter(line => line.startsWith(`[${prefix}] `))
      .map(line => JSON.parse(line.slice(prefix.length + 3)));
    assert.deepEqual(entries("sharepoint-admin-auth"), [{ outcome: "started", stage: "authorization-request", mode: "frame",
      expiresInSeconds: 120 }]);
    const entraForm = { ...APP_HOST, "content-type": "application/x-www-form-urlencoded", origin: "https://login.microsoftonline.com",
      "sec-fetch-dest": "iframe", "sec-fetch-site": "cross-site" };
    await route.post(formPost({ code: "one-time-code", state }, { origin: "https://evil.example/path?x=1" }));
    await route.post(formPost({ code: "one-time-code", state }, { "sec-fetch-dest": "document", "sec-fetch-site": "weird-value" }));
    await route.post(formPost({ code: "one-time-code", state }, { authorization: "Bearer secret-header" }));
    await route.post(new Request(ROUTE_URL, { method: "POST", body: "", headers: entraForm }));
    await route.post(formPost({ code: "x".repeat(16001) }));
    await route.post(formPost({ code: "one-time-code", state }, { origin: "null" }));
    const callbacks = entries("sharepoint-admin-callback");
    assert.deepEqual(callbacks.map(entry => [entry.status, entry.reason]), [["rejected", "request-headers"],
      ["rejected", "request-headers"], ["rejected", "request-headers"], ["rejected", "empty-body"], ["rejected", "oversized-body"],
      ["received", null]]);
    const framed = { fetchDest: "iframe", fetchSite: "cross-site", authorizationHeader: false };
    assert.deepEqual(callbacks.map(entry => entry.request), [{ ...framed, origin: "other" },
      { origin: "entra", fetchDest: "document", fetchSite: "other", authorizationHeader: false },
      { ...framed, origin: "entra", authorizationHeader: true }, { ...framed, origin: "entra" }, { ...framed, origin: "entra" },
      { ...framed, origin: "opaque" }]);
    assertNoSecrets(route.logs.join("\n"), [state, started.requestId, "evil.example", "weird-value", "secret-header",
      "login.microsoftonline.com", "authorize"]);
  });

// The browser helper, with a stubbed window, document, frame, fetch and MSAL account. Only the kind of each frame
// document (this application's origin or another) is observed; nothing from Microsoft Entra is read.
function loadHelper(scenario) {
  const calls = [];
  const windowListeners = new Set();
  const loadListeners = new Set();
  let onTimeout = null;
  let frameOrigin = null;
  const frameWindow = { location: {} };
  Object.defineProperty(frameWindow.location, "origin", { get() {
    if (frameOrigin === "app") return "http://localhost:3000";
    throw new Error("SecurityError: cross-origin frame");
  } });
  const frame = { hidden: false, referrerPolicy: "", src: "", contentWindow: frameWindow, setAttribute() {},
    addEventListener: (type, listener) => type === "load" && loadListeners.add(listener),
    removeEventListener: (type, listener) => loadListeners.delete(listener), remove: () => calls.push("frame-removed") };
  const browser = {
    load(kind) { frameOrigin = kind; for (const listener of [...loadListeners]) listener(); },
    message(data, { origin = "http://localhost:3000", source = frameWindow } = {}) {
      for (const listener of [...windowListeners]) listener({ origin, source, data });
    },
    timeout() { onTimeout?.(); },
  };
  const window = { location: { origin: "http://localhost:3000" }, addEventListener: (type, listener) => windowListeners.add(listener),
    removeEventListener: (type, listener) => windowListeners.delete(listener),
    setTimeout: listener => { onTimeout = listener; return 1; }, clearTimeout: () => { onTimeout = null; } };
  const document = { createElement: () => frame,
    body: { appendChild: () => { calls.push("frame-appended"); setImmediate(() => scenario(browser)); } } };
  const authorizationUrl = `https://login.microsoftonline.com/${tenant}/oauth2/v2.0/authorize?state=state-value&nonce=nonce-value`;
  const fetch = async (url, init) => {
    const body = JSON.parse(init.body);
    calls.push(body.action);
    return body.action === "start"
      ? { ok: true, status: 200, json: async () => ({ requestId: "r".repeat(22), authorizationUrl, expiresInSeconds: 120 }) }
      : { ok: false, status: 403, json: async () => ({ auth: { outcome: "rejected", stage: "request" } }) };
  };
  const msal = { msalInstance: { getActiveAccount: () => ({ localAccountId: operator, username: upn,
    idTokenClaims: { oid: operator, tid: tenant } }) } };
  const run = vm.compileFunction(compile("../lib/entra-final-config.ts"),
    ["exports", "require", "process", "console", "window", "document", "fetch"]);
  const exports = {};
  run(exports, name => name === "./entra-graph-collection" ? {} : name === "@/lib/msal" ? msal : name === "@azure/msal-browser"
    ? { InteractionRequiredAuthError: class extends Error {}, LogLevel: { Error: 0 }, PublicClientApplication: class {} }
    : require(name), { env: { NODE_ENV: "development", NEXT_PUBLIC_SHAREPOINT_ADMIN_DIAGNOSTIC: "1" } }, console, window,
  document, fetch);
  return { helper: exports, calls, frame, isTimerCleared: () => onTimeout === null };
}

test("browser helper: sanitized frame observations distinguish where the hidden authorization stopped", async () => {
  const message = (browser, extra = {}) => browser.message({ type: "sharepoint-admin-callback", requestId: "r".repeat(22),
    status: "received", ...extra });
  const scenarios = [
    ["callback received", b => { b.load("other"); message(b); }, "received", ["other-origin"], "callback-received"],
    ["Microsoft error posted back", b => { b.load("other"); message(b, { status: "error" }); }, "error", ["other-origin"],
      "callback-received"],
    ["refused before matching", b => { b.load("other"); b.load("app");
      message(b, { requestId: null, status: "rejected" }); }, "rejected-unmatched", ["other-origin", "app-origin"],
    "callback-rejected-before-matching"],
    ["refused for this request", b => { b.load("other"); message(b, { status: "rejected" }); }, "rejected", ["other-origin"],
      "callback-rejected"],
    ["unknown status", b => { b.load("other"); message(b, { status: "weird" }); }, "rejected", ["other-origin"],
      "callback-rejected"],
    ["callback navigation blocked", b => { b.load("other"); b.load("other"); b.timeout(); }, "timeout",
      ["other-origin", "other-origin"], "left-microsoft-page-not-app"],
    ["Microsoft page only", b => { b.load("other"); b.timeout(); }, "timeout", ["other-origin"], "microsoft-page-only"],
    ["initial blank document, then Microsoft page only", b => { b.load("app"); b.load("other"); b.timeout(); }, "timeout",
      ["app-origin", "other-origin"], "microsoft-page-only"],
    ["nothing loaded", b => b.timeout(), "timeout", [], "microsoft-page-not-loaded"],
    ["app page without a message", b => { b.load("other"); b.load("app"); b.timeout(); }, "timeout",
      ["other-origin", "app-origin"], "app-page-without-callback-message"]];
  for (const [name, scenario, callback, loads, finding] of scenarios) {
    const { helper, calls, isTimerCleared } = loadHelper(scenario);
    const result = plain(await helper.runSharePointAdminDiagnostic(tenant, upn, host));
    assert.deepEqual([result.callback, result.frame.loads, result.frame.finding], [callback, loads, finding], name);
    assert.equal(typeof result.frame.elapsedSeconds, "number");
    assert.deepEqual(calls, ["start", "frame-appended", "frame-removed", "complete"], name);
    assert.equal(isTimerCleared(), true, name);
    assert.deepEqual([result.httpStatus, result.auth.outcome], [403, "rejected"]);
    assertNoSecrets(JSON.stringify(result), ["state-value", "nonce-value", "authorize", "login.microsoftonline.com"]);
  }
  // Messages from another origin or window, or naming another request, never finish the wait.
  const ignored = loadHelper(b => {
    b.load("other");
    b.message({ type: "sharepoint-admin-callback", requestId: "r".repeat(22), status: "received" }, { origin: "https://evil.example" });
    b.message({ type: "sharepoint-admin-callback", requestId: "r".repeat(22), status: "received" }, { source: {} });
    b.message({ type: "sharepoint-admin-callback", requestId: "s".repeat(22), status: "received" });
    b.message({ type: "sharepoint-admin-callback", requestId: null, status: "received" });
    b.message({ type: "other", requestId: "r".repeat(22), status: "received" });
    b.timeout();
  });
  const result = plain(await ignored.helper.runSharePointAdminDiagnostic(tenant, upn, host));
  assert.deepEqual([result.callback, result.frame.finding], ["timeout", "microsoft-page-only"]);
  assert.equal(ignored.helper.sharePointAdminFrameFinding("timeout", []), "microsoft-page-not-loaded");
});

// Temporary Stage A popup feasibility diagnostic (2026-12-15).
const POPUP_ENV = { SHAREPOINT_ADMIN_POPUP_DIAGNOSTIC: "1" };
const popupStart = { action: "start", adminHost: host, mode: "popup" };
const PARAM_KEYS = ["client_id", "code_challenge", "code_challenge_method", "login_hint", "nonce", "prompt", "redirect_uri",
  "response_mode", "response_type", "scope", "state"];

test("popup mode: its own switch, Stage A only, an exact start body, the same gates and the same authorization request",
  async () => {
    assert.equal(load().admin.sharePointAdminPopupDiagnosticEnabled(), false);
    assert.equal(load({ overrides: POPUP_ENV }).admin.sharePointAdminPopupDiagnosticEnabled(), true);
    assert.equal(load({ overrides: { ...POPUP_ENV, SHAREPOINT_ADMIN_DIAGNOSTIC: undefined } }).admin
      .sharePointAdminPopupDiagnosticEnabled(), false);
    assert.equal(load({ overrides: { ...POPUP_ENV, NODE_ENV: "production" } }).admin.sharePointAdminPopupDiagnosticEnabled(), false);
    const off = loadRoute();
    const offResponse = await off.post(jsonPost(popupStart));
    assert.deepEqual([offResponse.status, (await offResponse.json()).checks], [403, { popupDiagnosticEnabled: false, readsDisabled: true }]);
    const withReads = await loadRoute({ overrides: { ...POPUP_ENV, SHAREPOINT_ADMIN_READS: "1" } }).post(jsonPost(popupStart));
    assert.deepEqual([withReads.status, (await withReads.json()).checks], [403, { popupDiagnosticEnabled: true, readsDisabled: false }]);
    assert.equal(off.logs.some(line => line.includes('"stage":"popup-mode"')), true);
    for (const body of [{ ...popupStart, mode: "frame" }, { ...popupStart, mode: "POPUP" }, { ...popupStart, extra: 1 },
      { action: "start", mode: "popup" }, { ...popupStart, adminHost: 1 }, { ...popupStart, mode: true }]) {
      assert.equal((await loadRoute({ overrides: POPUP_ENV }).post(jsonPost(body))).status, 400, JSON.stringify(body));
    }
    // The frame mode's gates apply unchanged: same-origin, a session, the approved identity and admin host.
    for (const [request, status] of [[jsonPost(popupStart, { "sec-fetch-site": "cross-site" }), 403],
      [jsonPost(popupStart, { origin: "https://evil.example" }), 403], [jsonPost(popupStart, { authorization: "Bearer x" }), 403]]) {
      assert.equal((await loadRoute({ overrides: POPUP_ENV }).post(request)).status, status);
    }
    assert.equal((await loadRoute({ overrides: POPUP_ENV, session: { current: null } }).post(jsonPost(popupStart))).status, 401);
    for (const [request, check] of [[jsonPost(popupStart, { "x-sharepoint-selected-tenant": armClient }), "selectedTenantApproved"],
      [jsonPost(popupStart, { "x-sharepoint-selected-operator": armClient }), "selectedOperatorApproved"],
      [jsonPost({ ...popupStart, adminHost: "fabrikam-admin.sharepoint.com" }), "adminHostApproved"]]) {
      const response = await loadRoute({ overrides: POPUP_ENV }).post(request);
      assert.deepEqual([response.status, (await response.json()).checks[check]], [403, false], check);
    }
    const route = loadRoute({ overrides: POPUP_ENV });
    const response = await route.post(jsonPost(popupStart));
    const body = await response.json();
    assert.equal(response.status, 200);
    assert.deepEqual(Object.keys(body).sort(), ["authorizationUrl", "expiresInSeconds", "requestId"]);
    const url = new URL(body.authorizationUrl);
    const params = Object.fromEntries(url.searchParams);
    assert.equal(`${url.origin}${url.pathname}`, `https://login.microsoftonline.com/${tenant}/oauth2/v2.0/authorize`);
    assert.deepEqual(Object.keys(params).sort(), PARAM_KEYS);
    assert.deepEqual([params.client_id, params.redirect_uri, params.response_type, params.response_mode, params.prompt,
      params.code_challenge_method, params.login_hint, params.scope], [spClient, ROUTE_URL, "code", "form_post", "none", "S256", upn,
      `openid profile https://${host}/${FULL}`]);
    assert.match(response.headers.get("set-cookie"),
      /^sp-admin-binding=[A-Za-z0-9_-]{43}; Path=\/api\/m365\/sharepoint\/admin-diagnostic; HttpOnly; SameSite=Strict; Max-Age=120$/);
    assert.deepEqual(route.logs.map(line => JSON.parse(line.slice("[sharepoint-admin-auth] ".length))),
      [{ outcome: "started", stage: "authorization-request", mode: "popup", expiresInSeconds: 120 }]);
    assertNoSecrets(route.logs.join("\n"), [body.requestId, params.state, params.nonce]);
  });

test("popup mode: the response must arrive as a top-level document for a popup request; the page reports on this origin's channel",
  async () => {
    const route = loadRoute({ overrides: POPUP_ENV });
    const begin = async (body = popupStart) => {
      const started = await (await route.post(jsonPost(body))).json();
      return { ...started, state: new URL(started.authorizationUrl).searchParams.get("state") };
    };
    const asDocument = (fields, headers = {}) => formPost(fields, { "sec-fetch-dest": "document", ...headers });
    const popup = await begin();
    const ok = await route.post(asDocument({ code: "one-time-code", state: popup.state, session_state: "session-state" }));
    assert.equal(ok.status, 200);
    const html = await ok.text();
    assert.equal(html.includes('new BroadcastChannel("sharepoint-admin-callback")'), true);
    assert.equal(html.includes(`{"type":"sharepoint-admin-callback","requestId":"${popup.requestId}","status":"received"}`), true);
    assert.equal(html.includes("window.close()") && html.includes("this window can be closed"), true);
    assert.equal(html.includes("window.parent") || html.includes("opener"), false);
    assert.equal(ok.headers.get("location"), null);
    const csp = ok.headers.get("content-security-policy");
    for (const directive of [/default-src 'none'/, /script-src 'nonce-[A-Za-z0-9+/=]+'/, /frame-ancestors 'self'/, /form-action 'none'/]) {
      assert.match(csp, directive);
    }
    assert.equal(ok.headers.get("cross-origin-opener-policy"), null, "no opener policy that would sever the popup");
    assertNoSecrets(html, [popup.state, "session-state"]);
    // A popup request answered into a frame, or without Sec-Fetch-Dest, is refused and invalidated.
    const framed = await begin();
    const framedPage = await (await route.post(formPost({ code: "one-time-code", state: framed.state }))).text();
    assert.equal(framedPage.includes(`"requestId":"${framed.requestId}","status":"rejected"`), true);
    assert.equal(framedPage.includes("window.parent.postMessage"), true, "a frame response gets the frame page");
    const absent = await begin();
    await route.post(new Request(ROUTE_URL, { method: "POST", body: new URLSearchParams({ code: "one-time-code",
      state: absent.state }).toString(), headers: { ...APP_HOST, "content-type": "application/x-www-form-urlencoded",
      origin: "https://login.microsoftonline.com" } }));
    // A frame request answered as a top-level document is refused and invalidated too.
    const frameRequest = await begin({ action: "start", adminHost: host });
    await route.post(asDocument({ code: "one-time-code", state: frameRequest.state }));
    for (const request of [framed, absent, frameRequest]) {
      const retried = await (await route.post(asDocument({ code: "one-time-code", state: request.state }))).text();
      assert.equal(retried.includes('"requestId":null'), true, "the invalidated request is unknown afterwards");
    }
    // Other origins, an Authorization header and other destinations are refused before matching.
    for (const headers of [{ origin: "https://evil.example" }, { authorization: "Bearer x" }, { "sec-fetch-dest": "embed" }]) {
      const refused = await route.post(asDocument({ code: "one-time-code", state: popup.state }, headers));
      assert.equal(refused.status, 403);
    }
    const reasons = route.logs.filter(line => line.startsWith("[sharepoint-admin-callback] "))
      .map(line => JSON.parse(line.slice("[sharepoint-admin-callback] ".length)).reason);
    assert.deepEqual(reasons, [null, "mode-mismatch", "mode-mismatch", "mode-mismatch", "unknown-request", "unknown-request",
      "unknown-request", "request-headers", "request-headers", "request-headers"]);
    assertNoSecrets(route.logs.join("\n"), [popup.state, framed.state, popup.requestId, "evil.example"]);
  });

test("popup mode end to end: the code is redeemed on the server once, the token is checked and discarded, the browser gets a summary",
  async () => {
    const entra = await mockEntra();
    try {
      const loaded = load({ overrides: POPUP_ENV });
      const route = loadRoute({ loaded, admin: {
        startAdminAuthentication: (config, session, options) => loaded.admin.startAdminAuthentication(config, session,
          { ...options, authority: entra.authority }),
        completeAdminAuthentication: (requestId, session, binding) => loaded.admin.completeAdminAuthentication(requestId, session,
          binding, { signAssertion: fakeSigner }) } });
      const started = await route.post(jsonPost(popupStart));
      const startBody = await started.json();
      const binding = started.headers.get("set-cookie").split(";")[0].split("=")[1];
      const params = Object.fromEntries(new URL(startBody.authorizationUrl).searchParams);
      const token = accessToken();
      entra.state.respond = async () => [200, { token_type: "Bearer", expires_in: 3600, access_token: token,
        id_token: await entra.idToken({ iss: `${entra.authority}/${tenant}/v2.0`, aud: spClient, sub: "pairwise-subject", tid: tenant,
          oid: operator, nonce: params.nonce, iat: nowS(), nbf: nowS(), exp: nowS() + 3600, ver: "2.0" }) }];
      const page = await (await route.post(formPost({ code: "one-time-code", state: params.state }, { "sec-fetch-dest": "document" })))
        .text();
      assert.equal(page.includes('"status":"received"'), true);
      const done = await route.post(jsonPost({ action: "complete", requestId: startBody.requestId }, { cookie: `sp-admin-binding=${binding}` }));
      const body = await done.json();
      assert.deepEqual([done.status, body.stage, body.auth.outcome, body.auth.requestMode, body.auth.readsEnabled,
        body.auth.powerShellReached, "worker" in body], [200, "token-validated", "verified", "popup", false, false, false]);
      assert.equal(Object.values(body.auth.checks).every(Boolean), true, JSON.stringify(body.auth.checks));
      assert.equal(entra.state.requests.length, 1, "redeemed once, by the server");
      const form = Object.fromEntries(entra.state.requests[0]);
      assert.deepEqual([form.code, form.client_assertion_type, form.redirect_uri], ["one-time-code",
        "urn:ietf:params:oauth:client-assertion-type:jwt-bearer", ROUTE_URL]);
      assert.equal(crypto.createHash("sha256").update(form.code_verifier).digest("base64url"), params.code_challenge);
      assert.equal(route.workerCalls.length, 0);
      assert.match(done.headers.get("set-cookie"), /^sp-admin-binding=; .*Max-Age=0$/);
      assertNoSecrets(JSON.stringify(body) + route.logs.join("\n"), [token, token.split(".")[1], params.state, params.nonce,
        startBody.requestId, form.code_verifier]);
      // The callback page names only the request (already known to this browser from the start response).
      assertNoSecrets(page, [token, token.split(".")[1], params.state, params.nonce, form.code_verifier]);
      const again = await (await route.post(jsonPost({ action: "complete", requestId: startBody.requestId },
        { cookie: `sp-admin-binding=${binding}` }))).json();
      assert.equal(again.auth.checks.requestKnown, false);
      assert.equal(entra.state.requests.length, 1);
    } finally { await entra.close(); }
  });

test("popup mode: session and browser binding, expiry, replay, authorization errors, certificate and token failures fail closed",
  async () => {
    const entra = await mockEntra();
    try {
      const popup = { mode: "popup", destination: "document", loaded: undefined };
      const run = options => flow(entra, { ...popup, loaded: load({ overrides: POPUP_ENV }), ...options });
      const verified = await run({});
      assert.deepEqual([verified.callback.status, verified.result.auth.outcome, verified.result.auth.requestMode,
        verified.result.useToken], ["received", "verified", "popup", null], "verified, but never a usable token");
      for (const [options, check] of [[{ session: "someone-else" }, "sessionMatches"], [{ binding: "wrong-binding" }, "browserBindingMatches"],
        [{ binding: "" }, "browserBindingMatches"], [{ now: () => Date.now() + 121_000 }, "requestUnexpired"]]) {
        const { result, admin, started } = await run(options);
        assert.deepEqual([result.auth.outcome, result.auth.stage, result.auth.requestMode, result.auth.checks[check], result.useToken],
          ["rejected", "request", "popup", false, null], check);
        const again = await admin.completeAdminAuthentication(started.requestId, "owner", started.binding);
        assert.equal(again.auth.checks.requestKnown, false, "consumed even when rejected");
      }
      const requestsBefore = entra.state.requests.length;
      // An expired response, a replayed response and a response arriving into a frame invalidate the request.
      const late = await run({ complete: false });
      const expired = late.admin.startAdminAuthentication(late.admin.adminConfiguration().config, "owner",
        { authority: entra.authority, mode: "popup", now: Date.now() - 121_000 });
      const expiredState = new URL(expired.authorizationUrl).searchParams.get("state");
      assert.equal(late.admin.receiveAdminCallback(new URLSearchParams({ code: "c", state: expiredState }),
        { destination: "document" }).reason, "expired");
      const replay = late.admin.receiveAdminCallback(new URLSearchParams({ code: "one-time-code", state: late.params.state }),
        { destination: "document" });
      assert.equal(replay.reason, "replayed");
      assert.equal((await late.admin.completeAdminAuthentication(late.started.requestId, "owner", late.started.binding,
        { signAssertion: fakeSigner })).auth.checks.requestKnown, false);
      for (const destination of ["iframe", null, undefined, "embed"]) {
        const mismatch = await run({ destination });
        assert.deepEqual([mismatch.callback.reason, mismatch.result.auth.checks.requestKnown], ["mode-mismatch", false], String(destination));
      }
      assert.equal(entra.state.requests.length, requestsBefore, "none of the above reached the token endpoint");
      const denied = await run({ callbackForm: p => ({ error: "interaction_required", state: p.state,
        error_description: `AADSTS50076: multi-factor authentication required for ${upn}` }) });
      assert.deepEqual([denied.callback.status, denied.result.auth.stage, plain(denied.result.auth.failure)],
        ["error", "authorization", { class: "authorization", error: "interaction_required", aadsts: "AADSTS50076" }]);
      assertNoSecrets(JSON.stringify(denied.result.auth));
      for (const failure of ["certificate-not-found", "certificate-expired", "certificate-thumbprint-mismatch", "signer-timeout"]) {
        const { result } = await run({ sign: async () => ({ assertion: null, failure }) });
        assert.deepEqual([result.auth.stage, result.auth.failure.class, result.useToken], ["client-assertion", failure, null], failure);
      }
      const invalidClient = await run({ response: async () => [401, { error: "invalid_client",
        error_description: "AADSTS700027: Client assertion failed signature validation." }] });
      assert.deepEqual([invalidClient.result.auth.stage, invalidClient.result.auth.failure.error, invalidClient.result.auth.failure.aadsts],
        ["token-exchange", "invalid_client", "AADSTS700027"]);
      for (const [options, stage, check] of [[{ id: { nonce: "replayed-nonce" } }, "token-exchange", null],
        [{ id: { oid: "99999999-9999-9999-9999-999999999999" } }, "id-token", "idTokenOperatorMatches"],
        [{ access: { scp: "AllSites.Read" } }, "access-token", "scopeExact"],
        [{ access: { appid: armClient } }, "access-token", "clientMatches"],
        [{ access: { upn: "other@example.invalid" } }, "access-token", "upnMatches"]]) {
        const { result } = await run(options);
        assert.deepEqual([result.auth.outcome, result.auth.stage, result.useToken], ["rejected", stage, null], JSON.stringify(options));
        if (check) assert.equal(result.auth.checks[check], false, check);
        assertNoSecrets(JSON.stringify(result.auth));
      }
    } finally { await entra.close(); }
  });

// The popup helper, with a stubbed window, popup, broadcast channel, fetch and MSAL account. Only the kind of document
// the popup shows (this application's origin, another origin, or closed) is observed.
function loadPopupHelper(scenario, { blocked = false, env: extraEnv = {}, start, account, ready, complete } = {}) {
  const calls = [];
  const opened = [];
  const navigated = [];
  const requests = [];
  const channels = [];
  let onInterval = null;
  let onTimeout = null;
  let shown = "app";
  const location = { replace(url) {
    calls.push("popup-navigated");
    navigated.push(url);
    setImmediate(() => scenario(browser));
  } };
  Object.defineProperty(location, "origin", { get() {
    if (shown === "app") return "http://localhost:3000";
    throw new Error("SecurityError: cross-origin window");
  } });
  const popup = { closed: false, opener: "parent-window", location, close() { calls.push("popup-closed"); popup.closed = true; } };
  class BroadcastChannel {
    constructor(name) { this.name = name; this.onmessage = null; this.closed = false; channels.push(this); }
    postMessage() { throw new Error("the parent never posts on the channel"); }
    close() { this.closed = true; calls.push("channel-closed"); }
  }
  const browser = {
    show(kind) { shown = kind; },
    userCloses() { popup.closed = true; },
    message(data, { origin = "http://localhost:3000" } = {}) {
      for (const channel of channels) if (!channel.closed && channel.name === "sharepoint-admin-callback") channel.onmessage?.({ data, origin });
    },
    tick(count = 1) { for (let i = 0; i < count && onInterval; i += 1) onInterval(); },
    timeout() { onTimeout?.(); },
  };
  const window = { location: { origin: "http://localhost:3000" },
    open: (...args) => { calls.push("popup-opened"); opened.push(args); return blocked ? null : popup; },
    addEventListener: () => calls.push("window-listener"), removeEventListener: () => {},
    setTimeout: listener => { onTimeout = listener; return 1; }, clearTimeout: () => { onTimeout = null; },
    setInterval: listener => { onInterval = listener; return 2; }, clearInterval: () => { onInterval = null; } };
  const document = { createElement: () => { throw new Error("popup mode creates no frame"); } };
  const authorizationUrl = `https://login.microsoftonline.com/${tenant}/oauth2/v2.0/authorize?state=state-value&nonce=nonce-value`;
  const fetch = async (url, init) => {
    const body = JSON.parse(init.body);
    calls.push(body.action);
    requests.push({ url, body, headers: init.headers, credentials: init.credentials, redirect: init.redirect });
    if (body.action === "start") {
      return start ?? { ok: true, status: 200, json: async () => ({ requestId: "r".repeat(22), authorizationUrl, expiresInSeconds: 120 }) };
    }
    return { ok: true, status: 200, json: async () => (complete
      ?? { stage: "token-validated", auth: { outcome: "verified", requestMode: "popup" } }) };
  };
  const msal = { msalInstance: { getActiveAccount: () => account ?? ({ localAccountId: operator, username: upn,
    idTokenClaims: { oid: operator, tid: tenant } }) } };
  const run = vm.compileFunction(compile("../lib/entra-final-config.ts"),
    ["exports", "require", "process", "console", "window", "document", "fetch", "BroadcastChannel"]);
  const exports = {};
  run(exports, name => name === "./entra-graph-collection" ? {} : name === "@/lib/msal" ? msal : name === "@azure/msal-browser"
    ? { InteractionRequiredAuthError: class extends Error {}, LogLevel: { Error: 0 }, PublicClientApplication: class {} }
    : require(name), { env: { NODE_ENV: "development", NEXT_PUBLIC_SHAREPOINT_ADMIN_DIAGNOSTIC: "1",
    NEXT_PUBLIC_SHAREPOINT_ADMIN_POPUP_DIAGNOSTIC: "1", ...extraEnv } }, console, window, document, fetch, BroadcastChannel);
  const runDiagnostic = (adminHost = host) => exports.runSharePointAdminPopupDiagnostic(tenant, upn, adminHost,
    ready ?? (async () => { calls.push("ready"); }));
  const runReads = (adminHost = host) => exports.runSharePointAdminPopupReads(tenant, upn, adminHost,
    ready ?? (async () => { calls.push("ready"); }));
  return { helper: exports, runDiagnostic, runReads, calls, popup, opened, navigated, requests, channels, authorizationUrl,
    timersCleared: () => onTimeout === null && onInterval === null };
}

test("popup helper: opened before anything is awaited, opener cleared, only the tenant's authorize URL, validated channel messages",
  async () => {
    const r = "r".repeat(22);
    const say = (b, extra = {}) => b.message({ type: "sharepoint-admin-callback", requestId: r, status: "received", ...extra });
    const scenarios = [
      ["callback received", b => { b.show("other"); b.tick(); b.show("app"); b.tick(); say(b); }, "received",
        ["other-origin", "app-origin"], "callback-received", false],
      ["authorization error posted back", b => { b.show("other"); b.tick(); say(b, { status: "error" }); }, "error",
        ["other-origin"], "callback-received", false],
      ["refused for this request", b => say(b, { status: "rejected" }), "rejected", [], "callback-rejected", false],
      ["unknown status", b => say(b, { status: "weird" }), "rejected", [], "callback-rejected", false],
      ["refused before matching", b => say(b, { requestId: null, status: "rejected" }), "rejected-unmatched", [],
        "callback-rejected-before-matching", false],
      ["closed by the operator after the Microsoft page", b => { b.show("other"); b.tick(); b.userCloses(); b.tick(20); },
        "popup-closed", ["other-origin", "closed"], "closed-after-microsoft-page", true],
      ["closed before the Microsoft page", b => { b.tick(); b.userCloses(); b.tick(20); }, "popup-closed", ["app-origin", "closed"],
        "closed-before-microsoft-page", true],
      ["cut off from the opener, then the callback still reports", b => { b.show("other"); b.tick(); b.userCloses(); b.tick(5); say(b); },
        "received", ["other-origin", "closed"], "callback-received", true],
      ["stays on the Microsoft page", b => { b.tick(); b.show("other"); b.tick(); b.timeout(); }, "timeout",
        ["app-origin", "other-origin"], "microsoft-page-only", false],
      ["app page without a message", b => { b.show("other"); b.tick(); b.show("app"); b.tick(); b.timeout(); }, "timeout",
        ["other-origin", "app-origin"], "app-page-without-callback-message", false],
      ["never left the blank page", b => { b.tick(3); b.timeout(); }, "timeout", ["app-origin"], "microsoft-page-not-loaded", false]];
    for (const [name, scenario, callback, documents, finding, closedObserved] of scenarios) {
      const h = loadPopupHelper(scenario);
      const result = plain(await h.runDiagnostic());
      assert.deepEqual([result.mode, result.callback, result.popup.documents, result.popup.finding, result.popup.closedObserved],
        ["popup", callback, documents, finding, closedObserved], name);
      assert.deepEqual(plain(h.opened), [["about:blank", "_blank", "popup,width=480,height=640"]], name);
      assert.equal(h.popup.opener, null, "the popup cannot reach back into this page");
      assert.deepEqual(h.navigated, [h.authorizationUrl], name);
      const closedByHelper = closedObserved ? [] : ["popup-closed"];
      assert.deepEqual(h.calls, ["popup-opened", "ready", "start", "popup-navigated", "channel-closed", ...closedByHelper, "complete"], name);
      assert.equal(h.timersCleared(), true, name);
      assert.equal(h.channels.every(channel => channel.closed && channel.onmessage === null), true, name);
      assert.deepEqual(plain(h.requests.map(request => request.body)), [popupStart, { action: "complete", requestId: r }], name);
      assert.deepEqual(plain(h.requests[0].headers), { "Content-Type": "application/json", "X-SharePoint-Selected-Tenant": tenant,
        "X-SharePoint-Selected-Operator": operator });
      assert.deepEqual([h.requests[0].url, h.requests[0].credentials, h.requests[0].redirect],
        ["/api/m365/sharepoint/admin-diagnostic", "same-origin", "error"]);
      assert.deepEqual([result.httpStatus, result.stage, result.auth.requestMode], [200, "token-validated", "popup"]);
      assertNoSecrets(JSON.stringify(result), ["state-value", "nonce-value", "authorize", "login.microsoftonline.com"]);
    }
    // Messages from another origin, of another type, naming another request, or not objects never finish the wait.
    const ignored = loadPopupHelper(b => {
      b.message({ type: "sharepoint-admin-callback", requestId: r, status: "received" }, { origin: "https://evil.example" });
      b.message({ type: "sharepoint-admin-callback", requestId: "s".repeat(22), status: "received" });
      b.message({ type: "sharepoint-admin-callback", requestId: null, status: "received" });
      b.message({ type: "other", requestId: r, status: "received" });
      b.message("sharepoint-admin-callback");
      b.message(null);
      b.timeout();
    });
    assert.equal(plain(await ignored.runDiagnostic()).callback, "timeout");
    assert.equal(ignored.calls.includes("window-listener"), false, "popup mode listens only on the channel");
  });

test("popup helper: blocked window, disabled switch, unverified account, refused start and a foreign authorize URL fail safely",
  async () => {
    const blocked = loadPopupHelper(() => {}, { blocked: true });
    const blockedResult = plain(await blocked.runDiagnostic());
    assert.deepEqual([blockedResult.callback, blockedResult.popup.finding, blocked.calls], ["popup-blocked", "popup-blocked",
      ["popup-opened"]]);
    assert.equal(blocked.requests.length, 0, "nothing was requested");
    for (const [options, adminHost] of [[{ env: { NEXT_PUBLIC_SHAREPOINT_ADMIN_POPUP_DIAGNOSTIC: undefined } }, host],
      [{ env: { NEXT_PUBLIC_SHAREPOINT_ADMIN_DIAGNOSTIC: undefined } }, host], [{ env: { NODE_ENV: "production" } }, host],
      [{}, "contoso.sharepoint.com"], [{}, 42]]) {
      const h = loadPopupHelper(() => {}, options);
      const result = plain(await h.runDiagnostic(adminHost));
      assert.equal(typeof result.detail, "string");
      assert.deepEqual([h.calls, h.requests.length], [[], 0], JSON.stringify(options));
    }
    const otherAccount = loadPopupHelper(() => {}, { account: { localAccountId: operator, username: upn,
      idTokenClaims: { oid: operator, tid: "99999999-9999-9999-9999-999999999999" } } });
    const otherResult = plain(await otherAccount.runDiagnostic());
    assert.match(otherResult.detail, /could not be verified/);
    assert.deepEqual(otherAccount.calls, ["popup-opened", "ready", "popup-closed"]);
    const refused = loadPopupHelper(() => {}, { start: { ok: false, status: 403, json: async () => ({
      detail: "The SharePoint popup diagnostic is not enabled for Stage A.", checks: { popupDiagnosticEnabled: false, readsDisabled: true } }) } });
    const refusedResult = plain(await refused.runDiagnostic());
    assert.deepEqual([refusedResult.httpStatus, refusedResult.checks.popupDiagnosticEnabled, refused.calls],
      [403, false, ["popup-opened", "ready", "start", "popup-closed"]]);
    for (const url of ["https://evil.example/authorize", `https://login.microsoftonline.com/99999999-9999-9999-9999-999999999999/oauth2/v2.0/authorize`,
      `https://login.microsoftonline.com/${tenant}/oauth2/v2.0/logout`]) {
      const foreign = loadPopupHelper(() => {}, { start: { ok: true, status: 200, json: async () => ({ requestId: "r".repeat(22),
        authorizationUrl: url, expiresInSeconds: 120 }) } });
      const result = plain(await foreign.runDiagnostic());
      assert.match(result.detail, /not for the selected tenant/);
      assert.deepEqual([foreign.navigated, foreign.calls], [[], ["popup-opened", "ready", "start", "popup-closed", "complete"]], url);
    }
    // Closed by the operator while the request was being prepared: nothing is loaded, and the request is consumed.
    const early = loadPopupHelper(() => {}, { ready: async () => { early.popup.closed = true; } });
    const earlyResult = plain(await early.runDiagnostic());
    assert.match(earlyResult.detail, /closed before the request/);
    assert.deepEqual([early.navigated, early.calls], [[], ["popup-opened", "start", "complete"]]);
    assert.equal(blocked.helper.sharePointAdminPopupFinding("timeout", []), "microsoft-page-not-loaded");
  });

// The real PnP.PowerShell 3.5.0 under the hardened import, only in a container without a network (offline.mjs):
// Connect-PnPOnline is replaced, so no connection is attempted. Exactly the seven allowlisted cmdlets must be visible.
test("worker: the real PnP.PowerShell 3.5.0 exposes exactly the fixed command allowlist (offline)",
  { skip: !realModules }, () => {
    const { diagnostic } = load();
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), "sharepoint-pnp-"));
    const file = path.join(dir, "worker.ps1");
    fs.writeFileSync(file, "\uFEFFfunction Connect-PnPOnline { param($Url, $AccessToken, $ErrorAction) throw 'offline test: no connection' }\n"
      + diagnostic.SHAREPOINT_WORKER_SCRIPT, "utf8");
    try {
      const result = spawnSync(realModules.pwsh, ["-NoLogo", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", file], {
        input: JSON.stringify({ token: "sp-secret", adminUrl: `https://${host}`, upn }), encoding: "utf8", timeout: 180000,
        env: { ...process.env, PNPPOWERSHELL_UPDATECHECK: "Off", PNPPOWERSHELL_DISABLETELEMETRY: "true",
          OFFLINE_TEST_MODULES: realModules.modules } });
      assert.equal(result.stdout.includes("sp-secret"), false);
      const out = JSON.parse(result.stdout.trim());
      assert.deepEqual([out.moduleVersion, out.commandAllowlist, out.stage, out.connected, out.disconnected],
        ["3.5.0", "verified", "connect", false, false]);
      assert.match(out.runtime, /^Core 7\./);
    } finally { fs.rmSync(dir, { recursive: true, force: true }); }
  });

// ─── Stage B administrative feasibility diagnostic (offline implementation, 2026-12-15) ─────────────────────────────
// Test doubles only: the local Microsoft Entra stand-in, a fake certificate signer, a stubbed worker or, for the worker
// script itself, stubbed PnP commands under the real PowerShell 7. Nothing contacts Microsoft or SharePoint.
const stageBStart = { action: "start", adminHost: host, mode: "popup", stage: "admin-reads" };
const shape = (present = 1) => ({ present, null: 0, missing: 0, types: ["System.String"] });
const read = (count = 1, failure = null) => failure
  ? { status: "failed", count: 0, moreThanSample: false, properties: {}, failure }
  : { status: count === 0 ? "empty" : "succeeded", count, moreThanSample: false, failure: null,
    properties: { SharingCapability: shape(count), Url: shape(count), Enabled: shape(count), Secret: "drop-value" } };
const stageBWorkerOutput = (overrides = {}) => ({ stage: "complete", runtime: "Core 7.7.1", moduleVersion: "3.5.0",
  commandAllowlist: "verified", connected: true, serviceUser: "matched", serviceUserFailure: null, deletedLimitParameter: "number",
  reads: { tenant: read(), rootSite: read(), deletedSites: read(2), idleSignOut: read() }, disconnected: true, failure: null,
  leak: `privileged-secret-token https://${host} ${upn} drop-value`, ...overrides });
const stageBAuthSummary = { outcome: "verified", stage: "verified", tokenClass: "privileged-full-control", requestMode: "popup",
  purpose: "admin-reads", checks: { scopeExact: true }, claims: { tokenClass: "privileged-full-control", scopes: [FULL],
    unapprovedScopes: [], nonReadOnlyScopes: [FULL] }, failure: null };
const logEntries = (logs, prefix) => logs.filter(line => line.startsWith(`[${prefix}] `))
  .map(line => JSON.parse(line.slice(prefix.length + 3)));
const other = "99999999-9999-9999-9999-999999999999";

test("Stage B switches: default off; popup and reads switches together; a lone reads switch refuses everything; Stage A refused",
  async () => {
    freshServerStart();
    const enabled = (overrides, platform) => load({ overrides, platform }).admin.sharePointAdminStageBEnabled();
    assert.deepEqual([enabled({}), enabled(POPUP_ENV), enabled({ SHAREPOINT_ADMIN_READS: "1" }), enabled(STAGE_B_ENV),
      enabled({ ...STAGE_B_ENV, SHAREPOINT_ADMIN_READS: "true" }), enabled({ ...STAGE_B_ENV, NODE_ENV: "production" }),
      enabled({ ...STAGE_B_ENV, SHAREPOINT_ADMIN_DIAGNOSTIC: undefined }),
      enabled({ ...STAGE_B_ENV, NEXTAUTH_URL: "http://127.0.0.1:3000" }), enabled(STAGE_B_ENV, "linux")],
    [false, false, false, true, false, false, false, false, false]);
    const frameStart = { action: "start", adminHost: host };
    for (const [overrides, body, checks] of [
      [{}, stageBStart, { popupDiagnosticEnabled: false, readsEnabled: false }],
      [POPUP_ENV, stageBStart, { popupDiagnosticEnabled: true, readsEnabled: false }],
      [{ SHAREPOINT_ADMIN_READS: "1" }, stageBStart, { popupDiagnosticEnabled: false, readsEnabled: true }],
      [{ SHAREPOINT_ADMIN_READS: "1" }, frameStart, { readsDisabled: false }],
      [{ SHAREPOINT_ADMIN_READS: "1" }, popupStart, { popupDiagnosticEnabled: false, readsDisabled: false }],
      [STAGE_B_ENV, frameStart, { readsDisabled: false }],
      [STAGE_B_ENV, popupStart, { popupDiagnosticEnabled: true, readsDisabled: false }],
      [{ ...STAGE_B_ENV, SHAREPOINT_ADMIN_READS: "true" }, stageBStart, { popupDiagnosticEnabled: true, readsEnabled: false }]]) {
      const route = loadRoute({ overrides });
      const response = await route.post(jsonPost(body));
      assert.deepEqual([response.status, (await response.json()).checks], [403, checks], JSON.stringify([overrides, body]));
      assert.equal(route.logs.some(line => line.includes('"outcome":"started"')), false);
    }
    // Never alongside the AllSites.Read diagnostic; outside local development the route does not exist.
    const combined = await loadRoute({ overrides: { ...STAGE_B_ENV, SHAREPOINT_ACCESS_DIAGNOSTIC: "1" } }).post(jsonPost(stageBStart));
    assert.deepEqual([combined.status, (await combined.json()).checks.readDiagnosticDisabled], [503, false]);
    for (const overrides of [{ ...STAGE_B_ENV, SHAREPOINT_ADMIN_DIAGNOSTIC: undefined }, { ...STAGE_B_ENV, NODE_ENV: "production" },
      { ...STAGE_B_ENV, NEXTAUTH_URL: "http://127.0.0.1:3000" }]) {
      assert.equal((await loadRoute({ overrides }).post(jsonPost(stageBStart))).status, 404, JSON.stringify(overrides));
    }
    // Reached under any other Host (another name, address or port), every request is refused, Stage A included.
    for (const hostHeader of ["127.0.0.1:3000", "[::1]:3000", "localhost", "localhost:3001", "LOCALHOST:3000", "evil.example"]) {
      const route = loadRoute({ overrides: STAGE_B_ENV });
      assert.equal((await route.post(jsonPost(stageBStart, { host: hostHeader }))).status, 404, hostHeader);
      assert.equal((await route.post(formPost({ code: "c", state: "s".repeat(43) }, { host: hostHeader, "sec-fetch-dest": "document" })))
        .status, 404, hostHeader);
      assert.equal((await loadRoute().post(jsonPost(frameStart, { host: hostHeader }))).status, 404, hostHeader);
      assert.equal(route.logs.length, 0);
    }
    // Its own exact body; nothing else names Stage B.
    for (const body of [{ ...stageBStart, stage: "reads" }, { ...stageBStart, stage: "ADMIN-READS" }, { ...stageBStart, mode: "frame" },
      { action: "start", adminHost: host, stage: "admin-reads" }, { ...stageBStart, extra: 1 }, { ...stageBStart, stage: true },
      { ...stageBStart, purpose: "admin-reads" }, { ...stageBStart, adminHost: 1 }, { ...popupStart, purpose: "admin-reads" }]) {
      assert.equal((await loadRoute({ overrides: STAGE_B_ENV }).post(jsonPost(body))).status, 400, JSON.stringify(body));
    }
    // The same gates as Stage A. A refused request issues nothing, so it does not use the attempt.
    for (const [request, status] of [[jsonPost(stageBStart, { "sec-fetch-site": "cross-site" }), 403],
      [jsonPost(stageBStart, { origin: "https://evil.example" }), 403], [jsonPost(stageBStart, { authorization: "Bearer x" }), 403]]) {
      assert.equal((await loadRoute({ overrides: STAGE_B_ENV }).post(request)).status, status);
    }
    assert.equal((await loadRoute({ overrides: STAGE_B_ENV, session: { current: null } }).post(jsonPost(stageBStart))).status, 401);
    for (const [request, check] of [[jsonPost(stageBStart, { "x-sharepoint-selected-tenant": armClient }), "selectedTenantApproved"],
      [jsonPost(stageBStart, { "x-sharepoint-selected-operator": armClient }), "selectedOperatorApproved"],
      [jsonPost({ ...stageBStart, adminHost: "fabrikam-admin.sharepoint.com" }), "adminHostApproved"]]) {
      const response = await loadRoute({ overrides: STAGE_B_ENV }).post(request);
      assert.deepEqual([response.status, (await response.json()).checks[check]], [403, false], check);
    }
    assert.equal(load().admin.sharePointAdminReadsAttemptUsed(), false, "nothing above issued a Stage B request");
    const route = loadRoute({ overrides: STAGE_B_ENV });
    const response = await route.post(jsonPost(stageBStart));
    const body = await response.json();
    assert.equal(response.status, 200);
    assert.deepEqual(Object.keys(body).sort(), ["authorizationUrl", "expiresInSeconds", "requestId"]);
    const url = new URL(body.authorizationUrl);
    const params = Object.fromEntries(url.searchParams);
    assert.equal(`${url.origin}${url.pathname}`, `https://login.microsoftonline.com/${tenant}/oauth2/v2.0/authorize`);
    assert.deepEqual(Object.keys(params).sort(), PARAM_KEYS);
    assert.deepEqual([params.client_id, params.redirect_uri, params.response_mode, params.prompt, params.code_challenge_method,
      params.scope], [spClient, ROUTE_URL, "form_post", "none", "S256", `openid profile https://${host}/${FULL}`]);
    assert.deepEqual(logEntries(route.logs, "sharepoint-admin-auth"), [{ outcome: "started", stage: "authorization-request",
      mode: "popup", purpose: "admin-reads", expiresInSeconds: 120 }]);
    assertNoSecrets(route.logs.join("\n"), [body.requestId, params.state, params.nonce]);
    freshServerStart();
  });

test("Stage B end to end with test doubles: purpose fixed at start, redeemed on the server, strict worker job, summary only, one attempt",
  async () => {
    freshServerStart();
    const entra = await mockEntra();
    try {
      const loaded = load({ overrides: STAGE_B_ENV });
      const route = loadRoute({ loaded, worker: () => stageBWorkerOutput(), admin: {
        startAdminAuthentication: (config, session, options) => loaded.admin.startAdminAuthentication(config, session,
          { ...options, authority: entra.authority }),
        completeAdminAuthentication: (requestId, session, binding) => loaded.admin.completeAdminAuthentication(requestId, session,
          binding, { signAssertion: fakeSigner }) } });
      const started = await route.post(jsonPost(stageBStart));
      const startBody = await started.json();
      const binding = started.headers.get("set-cookie").split(";")[0].split("=")[1];
      const params = Object.fromEntries(new URL(startBody.authorizationUrl).searchParams);
      const token = accessToken();
      entra.state.respond = async () => [200, { token_type: "Bearer", expires_in: 3600, access_token: token,
        id_token: await entra.idToken({ iss: `${entra.authority}/${tenant}/v2.0`, aud: spClient, sub: "pairwise-subject", tid: tenant,
          oid: operator, nonce: params.nonce, iat: nowS(), nbf: nowS(), exp: nowS() + 3600, ver: "2.0" }) }];
      const page = await (await route.post(formPost({ code: "one-time-code", state: params.state }, { "sec-fetch-dest": "document" })))
        .text();
      assert.equal(page.includes('"status":"received"') && page.includes("BroadcastChannel"), true);
      const done = await route.post(jsonPost({ action: "complete", requestId: startBody.requestId }, { cookie: `sp-admin-binding=${binding}` }));
      const body = await done.json();
      assert.deepEqual([done.status, body.stage, body.readsOutcome, body.auth.outcome, body.auth.purpose, body.auth.requestMode,
        body.auth.readsEnabled, body.auth.powerShellReached], [200, "admin-reads-finished", "all-reads-returned", "verified",
        "admin-reads", "popup", true, true]);
      assert.equal(Object.values(body.auth.checks).every(Boolean), true, JSON.stringify(body.auth.checks));
      for (const check of ["tenantMatches", "operatorMatches", "upnMatches", "clientMatches", "issuerValid", "unexpired",
        "audienceExact", "scopeExact", "delegatedUserToken", "idTokenTenantMatches", "idTokenOperatorMatches", "noRefreshToken",
        "tokenExchangedAndIdTokenValidated", "clientAssertionSigned", "sessionMatches", "browserBindingMatches"]) {
        assert.equal(body.auth.checks[check], true, check);
      }
      // AllSites.FullControl stays classified as privileged and not read-only.
      assert.deepEqual([body.auth.tokenClass, body.auth.claims.scopes, body.auth.claims.nonReadOnlyScopes], ["privileged-full-control",
        [FULL], [FULL]]);
      assert.deepEqual(plain(route.workerCalls), [{ token, adminUrl: `https://${host}`, upn, requireServiceUser: true }]);
      assert.deepEqual([body.worker.serviceUser, body.worker.reads.tenant.status, body.worker.reads.deletedSites.count,
        Object.keys(body.worker.reads.tenant.properties)], ["matched", "succeeded", 2, ["SharingCapability"]]);
      const form = Object.fromEntries(entra.state.requests[0]);
      assert.equal(entra.state.requests.length, 1, "redeemed once, by the server");
      assert.match(done.headers.get("set-cookie"), /^sp-admin-binding=; .*Max-Age=0$/);
      assertNoSecrets(JSON.stringify(body) + route.logs.join("\n"), [token, token.split(".")[1], params.state, params.nonce,
        startBody.requestId, form.code_verifier, "privileged-secret-token", "drop-value", "leak"]);
      assert.deepEqual(logEntries(route.logs, "sharepoint-admin-worker").map(entry => entry.readsOutcome), ["all-reads-returned"]);
      assert.equal(logEntries(route.logs, "sharepoint-admin-auth").length, 2, "started, then the completion summary");
      // One attempt per server start: refused afterwards, also by a freshly loaded module (a development-server reload).
      const second = await route.post(jsonPost(stageBStart));
      assert.equal(second.status, 409);
      const reloaded = loadRoute({ overrides: STAGE_B_ENV });
      assert.equal((await reloaded.post(jsonPost(stageBStart))).status, 409);
      assert.deepEqual(logEntries(reloaded.logs, "sharepoint-admin-auth"), [{ outcome: "rejected", stage: "stage-b-attempt-limit" }]);
      const again = await (await route.post(jsonPost({ action: "complete", requestId: startBody.requestId },
        { cookie: `sp-admin-binding=${binding}` }))).json();
      assert.equal(again.auth.checks.requestKnown, false);
      assert.deepEqual([route.workerCalls.length, entra.state.requests.length], [1, 1]);
    } finally { await entra.close(); freshServerStart(); }
  });

test("Stage B attempts: concurrent and repeated starts refused, a failed attempt is not retried, only an issued request counts",
  async () => {
    freshServerStart();
    const route = loadRoute({ overrides: STAGE_B_ENV });
    const responses = await Promise.all([1, 2, 3].map(() => route.post(jsonPost(stageBStart))));
    assert.deepEqual(responses.map(response => response.status).sort(), [200, 409, 409]);
    const first = await responses.find(response => response.status === 200).json();
    await route.post(formPost({ code: "one-time-code", state: new URL(first.authorizationUrl).searchParams.get("state") },
      { "sec-fetch-dest": "document" }));
    // A failed attempt (here the wrong browser binding) is not retried and does not free the attempt.
    const failed = await route.post(jsonPost({ action: "complete", requestId: first.requestId }, { cookie: "sp-admin-binding=wrong" }));
    assert.deepEqual([failed.status, (await failed.json()).auth.checks.browserBindingMatches], [403, false]);
    assert.equal((await route.post(jsonPost(stageBStart))).status, 409);
    assert.equal(route.workerCalls.length, 0);
    // At the authentication layer: never through the frame, never without both switches, not while two requests are
    // pending; none of these uses the attempt. The first issued request does, and the next is refused.
    freshServerStart();
    const config = load().admin.adminConfiguration().config;
    const busy = load({ overrides: STAGE_B_ENV }).admin;
    busy.startAdminAuthentication(config, "owner");
    busy.startAdminAuthentication(config, "owner");
    assert.equal(busy.startAdminAuthentication(config, "owner", { mode: "popup", purpose: "admin-reads" }), null);
    const fresh = load({ overrides: STAGE_B_ENV }).admin;
    assert.equal(fresh.startAdminAuthentication(config, "owner", { purpose: "admin-reads" }), null, "the frame is the default mode");
    assert.equal(fresh.startAdminAuthentication(config, "owner", { mode: "frame", purpose: "admin-reads" }), null);
    for (const overrides of [POPUP_ENV, { SHAREPOINT_ADMIN_READS: "1" }, {}]) {
      assert.equal(load({ overrides }).admin.startAdminAuthentication(config, "owner", { mode: "popup", purpose: "admin-reads" }), null);
    }
    assert.equal(fresh.sharePointAdminReadsAttemptUsed(), false);
    assert.notEqual(fresh.startAdminAuthentication(config, "owner", { mode: "popup", purpose: "admin-reads" }), null);
    assert.equal(fresh.sharePointAdminReadsAttemptUsed(), true);
    assert.equal(fresh.startAdminAuthentication(config, "owner", { mode: "popup", purpose: "admin-reads" }), null);
    assert.equal(load({ overrides: STAGE_B_ENV }).admin.startAdminAuthentication(config, "owner",
      { mode: "popup", purpose: "admin-reads" }), null, "a reloaded module sees the same attempt");
    freshServerStart();
  });

test("Stage B: a Stage A request is never upgraded, by the browser or by switches changed after it started", async () => {
  freshServerStart();
  const entra = await mockEntra();
  try {
    // Started as a Stage A popup request; the reads switch is set before the response and completion arrive.
    const popupA = load({ overrides: POPUP_ENV });
    const a = await flow(entra, { loaded: popupA, mode: "popup", destination: "document", complete: false });
    popupA.globals.process.env.SHAREPOINT_ADMIN_READS = "1";
    const resultA = await popupA.admin.completeAdminAuthentication(a.started.requestId, "owner", a.started.binding,
      { signAssertion: fakeSigner });
    assert.deepEqual([resultA.auth.outcome, resultA.auth.purpose, resultA.auth.requestMode, resultA.useToken],
      ["verified", "token-check", "popup", null]);
    // Through the route: a hidden-frame request started before both switches were set reaches no worker.
    const loaded = load();
    const route = loadRoute({ loaded, admin: {
      startAdminAuthentication: (config, session, options) => loaded.admin.startAdminAuthentication(config, session,
        { ...options, authority: entra.authority }),
      completeAdminAuthentication: (requestId, session, binding) => loaded.admin.completeAdminAuthentication(requestId, session,
        binding, { signAssertion: fakeSigner }) } });
    const started = await route.post(jsonPost({ action: "start", adminHost: host }));
    const startBody = await started.json();
    const params = Object.fromEntries(new URL(startBody.authorizationUrl).searchParams);
    entra.state.respond = async () => [200, { token_type: "Bearer", expires_in: 3600, access_token: accessToken(),
      id_token: await entra.idToken({ iss: `${entra.authority}/${tenant}/v2.0`, aud: spClient, sub: "s", tid: tenant, oid: operator,
        nonce: params.nonce, iat: nowS(), exp: nowS() + 3600 }) }];
    await route.post(formPost({ code: "one-time-code", state: params.state }));
    Object.assign(loaded.globals.process.env, STAGE_B_ENV);
    // The browser cannot name a purpose at completion: an extra field is refused before anything is consumed.
    for (const extra of [{ stage: "admin-reads" }, { purpose: "admin-reads" }, { mode: "popup" }]) {
      assert.equal((await route.post(jsonPost({ action: "complete", requestId: startBody.requestId, ...extra }))).status, 400);
    }
    const done = await route.post(jsonPost({ action: "complete", requestId: startBody.requestId },
      { cookie: started.headers.get("set-cookie").split(";")[0] }));
    const body = await done.json();
    assert.deepEqual([done.status, body.stage, body.auth.outcome, body.auth.purpose, body.auth.requestMode, "worker" in body,
      route.workerCalls.length], [200, "token-validated", "verified", "token-check", "frame", false, 0]);
    // A Stage B request answered into a frame is refused and invalidated; its attempt stays used.
    freshServerStart();
    const framed = await flow(entra, stageBFlow({ destination: "iframe" }));
    assert.deepEqual([framed.callback.reason, framed.result.auth.checks.requestKnown, framed.result.useToken],
      ["mode-mismatch", false, null]);
    assert.equal(framed.admin.sharePointAdminReadsAttemptUsed(), true);
    // A Stage B request whose reads switch is removed before completion releases nothing.
    freshServerStart();
    const switchedOff = await flow(entra, stageBFlow({ complete: false }));
    delete switchedOff.loaded.globals.process.env.SHAREPOINT_ADMIN_READS;
    const off = await switchedOff.admin.completeAdminAuthentication(switchedOff.started.requestId, "owner",
      switchedOff.started.binding, { signAssertion: fakeSigner });
    assert.deepEqual([off.auth.outcome, off.auth.purpose, off.useToken], ["verified", "admin-reads", null]);
  } finally { await entra.close(); freshServerStart(); }
});

test("Stage B: expired, replayed or mismatched requests and the wrong tenant, operator, client, scope or audience release nothing",
  async () => {
    const entra = await mockEntra();
    try {
      const run = options => { freshServerStart(); return flow(entra, stageBFlow(options)); };
      for (const [options, check] of [[{ session: "someone-else" }, "sessionMatches"], [{ binding: "wrong-binding" },
        "browserBindingMatches"], [{ binding: "" }, "browserBindingMatches"], [{ now: () => Date.now() + 121_000 }, "requestUnexpired"]]) {
        const { result, admin, started } = await run(options);
        assert.deepEqual([result.auth.outcome, result.auth.stage, result.auth.purpose, result.auth.checks[check], result.useToken],
          ["rejected", "request", "admin-reads", false, null], check);
        assert.equal((await admin.completeAdminAuthentication(started.requestId, "owner", started.binding)).auth.checks.requestKnown,
          false, "consumed even when rejected");
      }
      freshServerStart();
      const late = load({ overrides: STAGE_B_ENV }).admin;
      const expired = late.startAdminAuthentication(late.adminConfiguration().config, "owner", { authority: entra.authority,
        mode: "popup", purpose: "admin-reads", now: Date.now() - 121_000 });
      assert.equal(late.receiveAdminCallback(new URLSearchParams({ code: "c",
        state: new URL(expired.authorizationUrl).searchParams.get("state") }), { destination: "document" }).reason, "expired");
      assert.equal((await late.completeAdminAuthentication(expired.requestId, "owner", expired.binding, { signAssertion: fakeSigner }))
        .auth.checks.requestKnown, false);
      const replayed = await run({ complete: false });
      assert.equal(replayed.admin.receiveAdminCallback(new URLSearchParams({ code: "one-time-code", state: replayed.params.state }),
        { destination: "document" }).reason, "replayed");
      assert.equal((await replayed.admin.completeAdminAuthentication(replayed.started.requestId, "owner", replayed.started.binding,
        { signAssertion: fakeSigner })).auth.checks.requestKnown, false);
      for (const requestId of [undefined, 42, "x".repeat(43), "short"]) {
        assert.equal((await late.completeAdminAuthentication(requestId, "owner", "b")).auth.checks.requestKnown, false);
      }
      assert.equal(entra.state.requests.length, 0, "none of the above reached the token endpoint");
      for (const [options, stage, check] of [
        [{ id: { tid: other } }, "id-token", "idTokenTenantMatches"], [{ id: { oid: other } }, "id-token", "idTokenOperatorMatches"],
        [{ id: { aud: armClient } }, "token-exchange", null], [{ id: { nonce: "replayed-nonce" } }, "token-exchange", null],
        [{ access: { tid: other } }, "access-token", "tenantMatches"], [{ access: { oid: other } }, "access-token", "operatorMatches"],
        [{ access: { upn: "other@example.invalid" } }, "access-token", "upnMatches"],
        [{ access: { appid: armClient } }, "access-token", "clientMatches"], [{ access: { azp: teamsClient } }, "access-token", "clientMatches"],
        [{ access: { scp: "AllSites.Read" } }, "access-token", "scopeExact"],
        [{ access: { scp: `${FULL} AllSites.Read` } }, "access-token", "scopeExact"],
        [{ access: { scp: "AllSites.Manage" } }, "access-token", "scopeExact"],
        [{ access: { aud: "https://contoso.sharepoint.com" } }, "access-token", "audienceExact"],
        [{ access: { aud: "00000003-0000-0000-c000-000000000000" } }, "access-token", "audienceExact"],
        [{ access: { iss: `https://sts.windows.net/${other}/` } }, "access-token", "issuerValid"],
        [{ access: { exp: nowS() + 120 } }, "access-token", "unexpired"],
        [{ access: { idtyp: "app" } }, "access-token", "delegatedUserToken"]]) {
        const { result } = await run(options);
        assert.deepEqual([result.auth.outcome, result.auth.stage, result.auth.purpose, result.useToken], ["rejected", stage,
          "admin-reads", null], JSON.stringify(options));
        if (check) assert.equal(result.auth.checks[check], false, check);
        assertNoSecrets(JSON.stringify(result.auth));
      }
    } finally { await entra.close(); freshServerStart(); }
  });

test("Stage B route: worker results summarized without values; identity stops, partial and denied reads and timeouts as found",
  async () => {
    const denied = { class: "access_denied", httpStatus: 403, types: ["Microsoft.SharePoint.Client.ServerUnauthorizedAccessException"] };
    const unauthorized = { class: "unauthorized", httpStatus: 401, types: ["System.Net.Http.HttpRequestException"] };
    const notAttempted = { status: "not_attempted", count: 0, moreThanSample: false, properties: {}, failure: null };
    const stopped = { reads: {}, connected: true, disconnected: true };
    const cases = [
      ["all reads", stageBWorkerOutput(), "all-reads-returned"],
      ["empty deleted sites", stageBWorkerOutput({ reads: { tenant: read(), rootSite: read(), deletedSites: read(0), idleSignOut: read() } }),
        "all-reads-returned"],
      ["partial", stageBWorkerOutput({ reads: { tenant: read(1, unauthorized), rootSite: read(1, denied), deletedSites: read(2),
        idleSignOut: read() } }), "some-reads-returned"],
      ["deleted sites not attempted", stageBWorkerOutput({ deletedLimitParameter: "absent", reads: { tenant: read(), rootSite: read(),
        deletedSites: notAttempted, idleSignOut: read() } }), "some-reads-returned"],
      ["all refused", stageBWorkerOutput({ reads: { tenant: read(1, denied), rootSite: read(1, denied), deletedSites: read(1, denied),
        idleSignOut: read(1, unauthorized) } }), "no-reads-returned"],
      ["identity mismatch", stageBWorkerOutput({ ...stopped, stage: "identity-mismatch", serviceUser: "mismatch" }), "stopped-at-identity"],
      ["identity unavailable", stageBWorkerOutput({ ...stopped, stage: "identity-unverified", serviceUser: "unavailable" }),
        "stopped-at-identity"],
      ["identity unreadable", stageBWorkerOutput({ ...stopped, stage: "identity-unverified", serviceUser: "invalid" }),
        "stopped-at-identity"],
      ["identity check failed", stageBWorkerOutput({ ...stopped, stage: "identity-unverified", serviceUser: "failed",
        serviceUserFailure: unauthorized }), "stopped-at-identity"],
      ["connect failed", stageBWorkerOutput({ stage: "connect", connected: false, serviceUser: "not_attempted", reads: {},
        disconnected: false, failure: unauthorized }), "stopped-before-reads"],
      ["unexpected commands", stageBWorkerOutput({ stage: "import", commandAllowlist: "mismatch", connected: false,
        serviceUser: "not_attempted", reads: {}, disconnected: false }), "stopped-before-reads"],
      ["complete without a matched identity", stageBWorkerOutput({ serviceUser: "unavailable" }), "stopped-before-reads"],
      ["unknown stage", stageBWorkerOutput({ stage: "made-up" }), "stopped-before-reads"],
      ["timeout", { workerError: "timeout", exitCode: null }, "worker-error"],
      ["exit", { workerError: "exit", exitCode: 1 }, "worker-error"],
      ["unparseable", { workerError: "unparseable-output", exitCode: null }, "worker-error"],
      ["no PowerShell 7", { workerError: "runtime-unavailable" }, "worker-error"]];
    for (const [name, output, outcome] of cases) {
      let signal = null;
      const route = loadRoute({ overrides: STAGE_B_ENV, worker: (job, received) => { signal = received;
        return { ...output, leak: "privileged-secret-token drop-value" }; },
      admin: { completeAdminAuthentication: async () => ({ auth: stageBAuthSummary, useToken: async task =>
        task("privileged-secret-token", { tenant, operator, upn, adminUrl: `https://${host}` }) }) } });
      const request = jsonPost({ action: "complete", requestId: "r".repeat(22) });
      const response = await route.post(request);
      const body = await response.json();
      assert.deepEqual([response.status, body.stage, body.readsOutcome, body.auth.powerShellReached], [200, "admin-reads-finished",
        outcome, true], name);
      assert.equal(signal, request.signal, "the worker is stopped if the request is abandoned");
      assert.deepEqual(logEntries(route.logs, "sharepoint-admin-worker").map(entry => entry.readsOutcome), [outcome], name);
      assertNoSecrets(JSON.stringify(body) + route.logs.join("\n"), ["privileged-secret-token", "drop-value", "leak"]);
      if (name === "partial") {
        assert.deepEqual(plain([body.worker.reads.tenant.failure, body.worker.reads.rootSite.failure]), [unauthorized, denied]);
        assert.deepEqual([body.worker.reads.deletedSites.status, body.worker.reads.idleSignOut.status], ["succeeded", "succeeded"]);
      }
      if (name === "timeout") assert.deepEqual([body.worker.workerError, body.worker.stage, body.worker.connected], ["timeout", null, false]);
      if (name === "identity check failed") assert.deepEqual(plain(body.worker.serviceUserFailure), unauthorized);
    }
  });

test("Stage B runner: token and strict flag on stdin only, PowerShell 7 time limit, abort signal; failures report only their kind",
  async () => {
    const calls = [];
    for (const [error, stdout, expected] of [
      [{ killed: true, code: null, signal: "SIGTERM" }, '{"stage":"read","partial":"sp-secret', { workerError: "timeout", exitCode: null }],
      [{ killed: false, code: 1 }, "", { workerError: "exit", exitCode: 1 }],
      [null, "not json sp-secret", { workerError: "unparseable-output", exitCode: null }]]) {
      const execFile = (file, args, options, callback) => {
        const call = { file, args, options, stdin: "" };
        calls.push(call);
        return { stdin: { on() {}, end(data) {
          call.stdin = data;
          setImmediate(() => callback(error ? Object.assign(new Error("worker failed sp-secret"), error) : null, stdout));
        } } };
      };
      const { diagnostic } = load({ execFile, overrides: STAGE_B_ENV });
      const controller = new AbortController();
      const job = { token: "sp-secret", adminUrl: `https://${host}`, upn, requireServiceUser: true };
      assert.deepEqual(plain(await diagnostic.runSharePointWorker(job, controller.signal)), expected);
      const call = calls.at(-1);
      assert.deepEqual(JSON.parse(call.stdin), job);
      assert.equal(call.file, "C:\\pwsh.exe");
      assert.equal(Buffer.from(call.args.at(-1), "base64").toString("utf16le"), diagnostic.SHAREPOINT_WORKER_SCRIPT);
      assert.equal(call.args.join(" ").includes("sp-secret"), false);
      assert.deepEqual([call.options.timeout, call.options.windowsHide, call.options.signal], [120000, true, controller.signal]);
      for (const key of ["NEXTAUTH_SECRET", "SHAREPOINT_CLIENT_ID", "SHAREPOINT_CLIENT_CERT_THUMBPRINT", "EXCHANGE_PROBE_OPERATOR_UPN",
        "SHAREPOINT_ADMIN_READS"]) {
        assert.equal(key in call.options.env, false, key);
      }
    }
  });

// The real worker script under PowerShell 7 with every PnP command stubbed in a dynamic module named PnP.PowerShell, so
// that the worker's visible-command allowlist check runs against the stubs. Run concurrently to keep the test short.
const stageBPrelude = String.raw`
$pnpStub = New-Module -Name PnP.PowerShell -ScriptBlock {
$Scenario = $env:SP_TEST_SCENARIO
$script:spConnected = $false
function Connect-PnPOnline { param($Url, $AccessToken, $ErrorAction)
    if ($Scenario -eq 'connect-fails') { throw [System.Net.Http.HttpRequestException]::new('Response status code does not indicate success: 401 (Unauthorized). sp-secret drop-me') }
    if ($AccessToken -cne 'sp-secret' -or $Url -cne 'https://contoso-admin.sharepoint.com') { throw 'stub expects the job token and admin URL' }
    $script:spConnected = $true }
function Disconnect-PnPOnline { param($ErrorAction) if (-not $script:spConnected) { throw 'not connected' } }
function Invoke-PnPSPRestMethod { param($Method, $Url, $ErrorAction)
    if ($Method -cne 'Get' -or $Url -cne '/_api/web/currentuser?$select=UserPrincipalName') { throw 'unexpected REST call' }
    switch ($Scenario) {
        'identity-denied' { throw [System.Net.Http.HttpRequestException]::new('Response status code does not indicate success: 403 (Forbidden). drop-me') }
        'identity-unauthorized' { throw [System.Net.Http.HttpRequestException]::new('Response status code does not indicate success: 401 (Unauthorized). drop-me') }
        'identity-null' { return }
        'identity-empty' { [pscustomobject]@{ UserPrincipalName = '' } }
        'identity-no-property' { [pscustomobject]@{ LoginName = 'i:0#.f|membership|drop-me' } }
        'identity-wrapped' { [pscustomobject]@{ d = [pscustomobject]@{ UserPrincipalName = 'Operator@Example.invalid' } } }
        'identity-array' { [pscustomobject]@{ UserPrincipalName = 'Operator@Example.invalid' }; [pscustomobject]@{ UserPrincipalName = 'Operator@Example.invalid' } }
        'identity-number' { [pscustomobject]@{ UserPrincipalName = 42 } }
        'identity-malformed' { [pscustomobject]@{ UserPrincipalName = 'drop-me not a upn' } }
        'mismatch' { [pscustomobject]@{ UserPrincipalName = 'other@example.invalid' } }
        default { [pscustomobject]@{ UserPrincipalName = 'Operator@Example.invalid' } }
    } }
function Get-PnPTenant { param($ErrorAction)
    if ($Scenario -eq 'partial') { throw [System.Net.Http.HttpRequestException]::new('Response status code does not indicate success: 401 (Unauthorized). drop-me') }
    [pscustomobject]@{ SharingCapability = [System.DayOfWeek]::Monday; IPAddressEnforcement = $false; Secret = 'drop-me' } }
function Get-PnPTenantSite { param($Identity, $Filter, $ErrorAction, [switch]$IncludeOneDriveSites)
    if ($null -eq $Identity -or $Identity -cne 'https://contoso.sharepoint.com' -or $null -ne $Filter -or $IncludeOneDriveSites) { throw 'unbounded or unexpected site read' }
    if ($Scenario -eq 'partial') { throw 'The remote server returned an error: (403) Forbidden. drop-me' }
    [pscustomobject]@{ Url = $Identity; Title = 'drop-me'; Template = 'SITEPAGEPUBLISHING#0' } }
function Get-PnPTenantDeletedSite { param([uint32]$Limit = 200, [switch]$IncludePersonalSite, [switch]$IncludeOnlyPersonalSite, $ErrorAction)
    if ($IncludePersonalSite -or $IncludeOnlyPersonalSite -or $Limit -ne 6) { throw 'unexpected deleted-site read' }
    1..6 | ForEach-Object { [pscustomobject]@{ Url = "https://contoso.sharepoint.com/sites/drop-me-$_"; DeletionTime = [datetime]::UtcNow } } }
function Get-PnPBrowserIdleSignout { param($ErrorAction) [pscustomobject]@{ Enabled = $true; WarnAfter = [timespan]::FromMinutes(5); SignOutAfter = [timespan]::FromMinutes(10) } }
Export-ModuleMember -Function '*-PnP*'
}
Microsoft.PowerShell.Core\Import-Module $pnpStub
function Import-Module { param($Name, $RequiredVersion, $Cmdlet, $ErrorAction)
    if ($Name -cne 'PnP.PowerShell' -or $RequiredVersion -cne '3.5.0') { throw 'expected the pinned PnP.PowerShell version' }
    $expected = 'Connect-PnPOnline,Disconnect-PnPOnline,Get-PnPBrowserIdleSignout,Get-PnPTenant,Get-PnPTenantDeletedSite,Get-PnPTenantSite,Invoke-PnPSPRestMethod'
    if (((@($Cmdlet) | Sort-Object) -join ',') -cne $expected) { throw 'expected the fixed PnP command allowlist' } }
function Get-Module { param([Parameter(ValueFromRemainingArguments)]$rest) [pscustomobject]@{ Version = [version]'3.5.0' } }
`;

function runStageBWorker(script, scenario, job) {
  return new Promise((resolve, reject) => {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), "sharepoint-stage-b-"));
    const file = path.join(dir, "worker.ps1");
    fs.writeFileSync(file, "\uFEFF" + stageBPrelude + script, "utf8");
    const child = spawn(LOCAL_PWSH, ["-NoLogo", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", file],
      { env: { ...process.env, SP_TEST_SCENARIO: scenario }, windowsHide: true });
    let stdout = "";
    child.stdout.on("data", chunk => { stdout += chunk; });
    child.stderr.resume();
    const timer = setTimeout(() => child.kill(), 120000);
    child.on("error", reject);
    child.on("close", () => {
      clearTimeout(timer);
      fs.rmSync(dir, { recursive: true, force: true });
      for (const leak of ["sp-secret", "drop-me", "contoso", "operator@", "Operator@", "other@"]) {
        if (stdout.includes(leak)) return reject(new Error(`${scenario}: worker output contains ${leak}`));
      }
      try { resolve(JSON.parse(stdout.trim())); } catch (error) { reject(error); }
    });
    child.stdin.end(JSON.stringify(job));
  });
}

test("Stage B worker: reads run only when SharePoint confirms the approved operator; unavailable identity is never verification",
  { skip: !LOCAL_PWSH }, async () => {
    const { diagnostic } = load();
    const strict = { token: "sp-secret", adminUrl: `https://${host}`, upn, requireServiceUser: true };
    const unverified = [["identity-denied", "failed", "access_denied", 403], ["identity-unauthorized", "failed", "unauthorized", 401],
      ["identity-null", "unavailable"], ["identity-empty", "unavailable"], ["identity-no-property", "unavailable"],
      ["identity-wrapped", "unavailable"], ["identity-array", "invalid"], ["identity-number", "invalid"], ["identity-malformed", "invalid"]];
    const invalidJobs = [{ ...strict, requireServiceUser: "true" }, { ...strict, requireServiceUser: 1 },
      { ...strict, requireServiceUser: false }, { ...strict, requireServiceUser: null }, { ...strict, upn: "not-a-upn" }];
    const runs = [["matched", strict], ["mismatch", strict], ["partial", strict], ["connect-fails", strict],
      ...unverified.map(([scenario]) => [scenario, strict]), ...invalidJobs.map(job => ["matched", job]),
      // The AllSites.Read diagnostic's job carries no flag: its behaviour is unchanged (it continues without confirmation).
      ["identity-null", { token: "sp-secret", adminUrl: `https://${host}`, upn }],
      ["identity-denied", { token: "sp-secret", adminUrl: `https://${host}`, upn }]];
    const outputs = await Promise.all(runs.map(([scenario, job]) => runStageBWorker(diagnostic.SHAREPOINT_WORKER_SCRIPT, scenario, job)));
    const [matched, mismatch, partial, connectFails] = outputs;
    assert.deepEqual([matched.stage, matched.serviceUser, matched.connected, matched.disconnected, matched.commandAllowlist,
      matched.moduleVersion], ["complete", "matched", true, true, "verified", "3.5.0"]);
    assert.deepEqual(Object.fromEntries(Object.entries(matched.reads).map(([name, value]) => [name, [value.status, value.count,
      value.moreThanSample]])), { tenant: ["succeeded", 1, false], rootSite: ["succeeded", 1, false], deletedSites: ["succeeded", 5, true],
      idleSignOut: ["succeeded", 1, false] });
    assert.equal("Secret" in matched.reads.tenant.properties, false);
    assert.deepEqual([mismatch.stage, mismatch.serviceUser, Object.keys(mismatch.reads).length, mismatch.disconnected],
      ["identity-mismatch", "mismatch", 0, true]);
    // A read refused with 401 or 403 is reported with its class and status; the other reads still run.
    assert.deepEqual([partial.stage, partial.reads.tenant.status, partial.reads.tenant.failure.class, partial.reads.tenant.failure.httpStatus,
      partial.reads.rootSite.status, partial.reads.rootSite.failure.class, partial.reads.rootSite.failure.httpStatus,
      partial.reads.deletedSites.status, partial.reads.idleSignOut.status, partial.disconnected],
    ["complete", "failed", "unauthorized", 401, "failed", "access_denied", 403, "succeeded", "succeeded", true]);
    assert.deepEqual([connectFails.stage, connectFails.connected, connectFails.serviceUser, connectFails.failure.class,
      Object.keys(connectFails.reads).length, connectFails.disconnected], ["connect", false, "not_attempted", "unauthorized", 0, false]);
    unverified.forEach(([scenario, serviceUser, failureClass, status], index) => {
      const out = outputs[4 + index];
      assert.deepEqual([out.stage, out.serviceUser, Object.keys(out.reads).length, out.connected, out.disconnected],
        ["identity-unverified", serviceUser, 0, true, true], scenario);
      if (failureClass) assert.deepEqual([out.serviceUserFailure.class, out.serviceUserFailure.httpStatus], [failureClass, status]);
      const summary = diagnostic.sanitizeSharePointResult(out);
      assert.deepEqual([summary.stage, summary.serviceUser], ["identity-unverified", serviceUser], scenario);
    });
    invalidJobs.forEach((job, index) => {
      const out = outputs[4 + unverified.length + index];
      assert.deepEqual([out.stage, out.connected, out.failure.class, Object.keys(out.reads).length], ["runtime", false, "failed", 0],
        JSON.stringify(job));
    });
    const [lenientNull, lenientDenied] = outputs.slice(-2);
    assert.deepEqual([lenientNull.serviceUser, lenientNull.stage, Object.keys(lenientNull.reads).length], ["unavailable", "complete", 4]);
    assert.deepEqual([lenientDenied.serviceUser, lenientDenied.stage], ["failed", "complete"]);
  });

test("Stage B popup helper: its own console function and switch, its own start request, the same popup safeguards, a summary only",
  async () => {
    const r = "r".repeat(22);
    const stageBEnv = { NEXT_PUBLIC_SHAREPOINT_ADMIN_READS: "1" };
    const summary = { stage: "admin-reads-finished", readsOutcome: "all-reads-returned", auth: { outcome: "verified",
      purpose: "admin-reads", requestMode: "popup" }, worker: { stage: "complete" } };
    const h = loadPopupHelper(b => { b.show("other"); b.tick(); b.show("app"); b.tick();
      b.message({ type: "sharepoint-admin-callback", requestId: r, status: "received" }); }, { env: stageBEnv, complete: summary });
    const result = plain(await h.runReads());
    assert.deepEqual([result.mode, result.callback, result.popup.finding, result.httpStatus, result.stage, result.readsOutcome],
      ["popup", "received", "callback-received", 200, "admin-reads-finished", "all-reads-returned"]);
    assert.deepEqual(plain(h.requests.map(request => request.body)), [stageBStart, { action: "complete", requestId: r }]);
    assert.deepEqual(plain(h.requests[0].headers), { "Content-Type": "application/json", "X-SharePoint-Selected-Tenant": tenant,
      "X-SharePoint-Selected-Operator": operator });
    assert.deepEqual(h.calls, ["popup-opened", "ready", "start", "popup-navigated", "channel-closed", "popup-closed", "complete"]);
    assert.deepEqual([h.popup.opener, h.navigated, h.timersCleared()], [null, [h.authorizationUrl], true]);
    assertNoSecrets(JSON.stringify(result), ["state-value", "nonce-value", "authorize", "login.microsoftonline.com"]);
    // Disabled unless the diagnostic, popup and reads client switches are all set: nothing is opened or requested.
    for (const env of [{}, { NEXT_PUBLIC_SHAREPOINT_ADMIN_READS: "true" },
      { ...stageBEnv, NEXT_PUBLIC_SHAREPOINT_ADMIN_POPUP_DIAGNOSTIC: undefined },
      { ...stageBEnv, NEXT_PUBLIC_SHAREPOINT_ADMIN_DIAGNOSTIC: undefined }, { ...stageBEnv, NODE_ENV: "production" }]) {
      const off = loadPopupHelper(() => {}, { env });
      assert.match(plain(await off.runReads()).detail, /disabled/, JSON.stringify(env));
      assert.deepEqual([off.calls, off.requests.length], [[], 0]);
    }
    // The Stage A function never asks for the reads, whatever the client switches say.
    const stageA = loadPopupHelper(b => b.timeout(), { env: stageBEnv });
    await stageA.runDiagnostic();
    assert.deepEqual(plain(stageA.requests[0].body), popupStart);
    // Refused by the server (for example, the attempt is used): the window closes and nothing else is requested.
    const refused = loadPopupHelper(() => {}, { env: stageBEnv, start: { ok: false, status: 409, json: async () => ({
      detail: "The single SharePoint Stage B attempt for this server start has already been used." }) } });
    const refusedResult = plain(await refused.runReads());
    assert.deepEqual([refusedResult.httpStatus, refused.calls], [409, ["popup-opened", "ready", "start", "popup-closed"]]);
    const blocked = loadPopupHelper(() => {}, { env: stageBEnv, blocked: true });
    assert.deepEqual([plain(await blocked.runReads()).callback, blocked.requests.length], ["popup-blocked", 0]);
    const badHost = loadPopupHelper(() => {}, { env: stageBEnv });
    assert.deepEqual([typeof plain(await badHost.runReads("contoso.sharepoint.com")).detail, badHost.calls], ["string", []]);
    const foreign = loadPopupHelper(() => {}, { env: stageBEnv, start: { ok: true, status: 200, json: async () => ({ requestId: r,
      authorizationUrl: "https://evil.example/authorize", expiresInSeconds: 120 }) } });
    assert.match(plain(await foreign.runReads()).detail, /not for the selected tenant/);
    assert.deepEqual([foreign.navigated, foreign.calls], [[], ["popup-opened", "ready", "start", "popup-closed", "complete"]]);
  });
