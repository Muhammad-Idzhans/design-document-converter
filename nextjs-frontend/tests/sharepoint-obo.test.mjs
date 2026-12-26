import "./offline.mjs";
import test from "node:test";
import assert from "node:assert/strict";
import crypto from "node:crypto";
import fs from "node:fs";
import http from "node:http";
import vm from "node:vm";
import ts from "typescript";
import { createRequire } from "node:module";
import { runtimeModule } from "./m365-runtime.mjs";

const require = createRequire(import.meta.url);
const jose = require("jose");

// SharePoint On-Behalf-Of path (2026-12-16). Synthetic identifiers, a local stand-in for the tenant's Microsoft Entra
// key and token endpoints, in-memory test keys, a fake certificate signer and a stubbed worker only. Nothing here
// contacts Microsoft or SharePoint, and no certificate store is read.
const tenant = "11111111-1111-1111-1111-111111111111";
const operator = "22222222-2222-2222-2222-222222222222";
const armClient = "33333333-3333-3333-3333-333333333333";
const teamsClient = "44444444-4444-4444-4444-444444444444";
const spClient = "55555555-5555-5555-5555-555555555555";
const nextAuthClient = "66666666-6666-6666-6666-666666666666";
const otherTenant = "77777777-7777-7777-7777-777777777777";
const otherUser = "88888888-8888-8888-8888-888888888888";
const host = "contoso-admin.sharepoint.com";
const upn = "operator@example.invalid";
const thumbprint = "AB".repeat(20);
const SCOPE = "SharePointConfiguration.Collect";
const FULL = "AllSites.FullControl";
const SHAREPOINT_APP_ID = "00000003-0000-0ff1-ce00-000000000000";
const ROUTE_URL = "http://localhost:3000/api/m365/sharepoint/obo-diagnostic";
const ASSERTION = "eyJhbGciOiJQUzI1NiJ9.e30.c2ln";
const OBO_STATE = Symbol.for("document-generator.sharepoint-obo.state");
const env = { NODE_ENV: "development", NEXTAUTH_URL: "http://localhost:3000", NEXTAUTH_SECRET: "session",
  SHAREPOINT_OBO_DIAGNOSTIC: "1", EXCHANGE_PROBE_TENANT_ID: tenant, EXCHANGE_PROBE_OPERATOR_ID: operator,
  EXCHANGE_PROBE_OPERATOR_UPN: upn, SHAREPOINT_PROBE_ADMIN_HOST: host, SHAREPOINT_CLIENT_ID: spClient,
  NEXT_PUBLIC_SHAREPOINT_CLIENT_ID: spClient, SHAREPOINT_CLIENT_CERT_THUMBPRINT: thumbprint,
  NEXT_PUBLIC_AZURE_CLIENT_ID: armClient, TEAMS_CLIENT_ID: teamsClient, ENFRASYS_APPLICATION_CLIENT_ID: nextAuthClient };
const compile = file => ts.transpileModule(fs.readFileSync(new URL(file, import.meta.url), "utf8"),
  { compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022 } }).outputText;
const plain = value => JSON.parse(JSON.stringify(value));
const nowS = () => Math.floor(Date.now() / 1000);
const b64 = value => Buffer.from(JSON.stringify(value)).toString("base64url");
// Each test starts from a fresh server start: the replay cache, the in-flight flag and the reads attempt are cleared.
const freshServerStart = () => { delete globalThis[OBO_STATE]; };

function evaluateModule(file, resolve, globals) {
  const run = vm.compileFunction(compile(file), ["exports", "require", "process", "console"]);
  const exports = {};
  run(exports, resolve, globals.process, globals.console);
  return exports;
}

function load({ overrides = {}, platform = "win32" } = {}) {
  const logs = [];
  const globals = { process: { env: { ...env, ...overrides }, platform }, console: { warn: line => logs.push(String(line)) } };
  const child = { execFile: () => { throw new Error("no PowerShell process expected"); } };
  const collector = { teamsPowerShellPath: () => "C:\\pwsh.exe" };
  const base = name => name === "node:child_process" ? child : name === "../teams/collector" ? collector
    : name === "../runtime" ? runtimeModule(globals.process) : require(name);
  const diagnostic = evaluateModule("../app/api/m365/sharepoint/diagnostic.ts", base, globals);
  const admin = evaluateModule("../app/api/m365/sharepoint/admin-auth.ts",
    name => name === "./diagnostic" ? diagnostic : base(name), globals);
  const obo = evaluateModule("../app/api/m365/sharepoint/obo-auth.ts",
    name => name === "./diagnostic" ? diagnostic : name === "./admin-auth" ? admin : base(name), globals);
  const siteList = evaluateModule("../app/api/m365/sharepoint/site-list-validation.ts",
    name => name === "./obo-auth" ? obo : name === "./diagnostic" ? diagnostic
      : name === "./collector" ? { MAX_SHAREPOINT_SITES: 2000 } : base(name), globals);
  return { admin, diagnostic, obo, siteList, logs, globals };
}

// A local stand-in for https://login.microsoftonline.com/{tenant}: the published signing keys and the token endpoint.
async function mockEntra({ keysStatus = 200 } = {}) {
  const signing = crypto.generateKeyPairSync("rsa", { modulusLength: 2048 });
  const jwk = { ...signing.publicKey.export({ format: "jwk" }), kid: "test-key", use: "sig", alg: "RS256" };
  const state = { requests: [], keyRequests: 0, respond: null };
  const server = http.createServer(async (req, res) => {
    let body = "";
    for await (const chunk of req) body += chunk;
    const send = (status, json) => { res.writeHead(status, { "content-type": "application/json" });
      res.end(typeof json === "string" ? json : JSON.stringify(json)); };
    if (req.method === "GET" && req.url === `/${tenant}/discovery/v2.0/keys`) {
      state.keyRequests += 1;
      return keysStatus === 200 ? send(200, { keys: [jwk] }) : send(keysStatus, "unavailable");
    }
    if (req.method === "POST" && req.url === `/${tenant}/oauth2/v2.0/token`) {
      const form = new URLSearchParams(body);
      state.requests.push({ form, contentType: req.headers["content-type"] });
      const answer = await state.respond(form);
      if (answer === "destroy") return req.socket.destroy();
      if (answer === "hang") return undefined;
      return send(answer[0], answer[1]);
    }
    send(404, {});
  });
  await new Promise(resolve => server.listen(0, "127.0.0.1", resolve));
  const authority = `http://127.0.0.1:${server.address().port}`;
  state.respond = async () => [200, oboResponse()];
  return { authority, state, key: signing.privateKey,
    close: () => new Promise(resolve => { server.closeAllConnections(); server.close(resolve); }) };
}

// The incoming API token: v2.0, issued by the approved tenant for the dedicated registration's own API, to the
// Client Tenant Connection (ARM Login) as a public client, with exactly the one exposed scope.
const apiClaims = (extra = {}) => ({ aud: spClient, iss: `https://login.microsoftonline.com/${tenant}/v2.0`, ver: "2.0",
  tid: tenant, oid: operator, azp: armClient, azpacr: "0", scp: SCOPE, uti: crypto.randomBytes(16).toString("base64url"),
  iat: nowS() - 300, nbf: nowS() - 300, exp: nowS() + 3600, sub: "pairwise-subject", preferred_username: upn,
  name: "Operator Name", ...extra });
const apiToken = (entra, extra = {}, { header = {}, key } = {}) => new jose.SignJWT(apiClaims(extra))
  .setProtectedHeader({ alg: "RS256", typ: "JWT", kid: "test-key", ...header }).sign(key ?? entra.key);

// The SharePoint token Microsoft Entra issues on behalf of the operator: v1.0, SharePoint application-ID audience, to
// the dedicated registration, exactly AllSites.FullControl. Unsigned here; the privileged gate checks its claims.
const spClaims = (extra = {}) => ({ aud: SHAREPOINT_APP_ID, iss: `https://sts.windows.net/${tenant}/`, ver: "1.0", tid: tenant,
  oid: operator, upn, appid: spClient, scp: FULL, nbf: nowS() - 60, exp: nowS() + 3600, ...extra });
const spToken = (extra = {}) => `${b64({ alg: "RS256", typ: "JWT" })}.${b64(spClaims(extra))}.c2lnbmF0dXJl`;
const oboResponse = (extra = {}) => ({ token_type: "Bearer", scope: `https://${host}/${FULL}`, expires_in: 3600,
  ext_expires_in: 3600, access_token: spToken(), ...extra });

const signer = calls => async (config, audience) => { calls.push({ audience, client: config.clientId });
  return { assertion: ASSERTION, failure: null }; };
const selected = { tenant, operator };
const SECRETS = [upn, tenant, operator, host, spClient, armClient, ASSERTION, "pairwise-subject", "Operator Name"];
function assertNoSecrets(text, extra = []) {
  for (const value of [...SECRETS, ...extra]) assert.equal(String(text).includes(value), false, `leaked ${value}`);
}
const failed = checks => Object.entries(checks).filter(([, value]) => !value).map(([name]) => name);

test("configuration: default off, local Windows only, one privileged path per server run, exact clients", () => {
  freshServerStart();
  const { obo } = load();
  const { checks, config } = obo.sharePointOboConfiguration();
  assert.deepEqual(failed(checks), []);
  assert.deepEqual(plain(config), { tenant, operator, upn, adminHost: host, clientId: spClient, thumbprint,
    connectionClientId: armClient });
  const cases = [[{ SHAREPOINT_OBO_DIAGNOSTIC: undefined }, "oboDiagnosticEnabled"],
    [{ SHAREPOINT_OBO_DIAGNOSTIC: "true" }, "oboDiagnosticEnabled"], [{ NODE_ENV: "production" }, "oboDiagnosticEnabled"],
    [{ NEXTAUTH_URL: "http://127.0.0.1:3000" }, "oboDiagnosticEnabled"],
    [{ SHAREPOINT_ACCESS_DIAGNOSTIC: "1" }, "readDiagnosticDisabled"], [{ SHAREPOINT_ADMIN_DIAGNOSTIC: "1" }, "adminDiagnosticDisabled"],
    [{ SHAREPOINT_CLIENT_ID: armClient, NEXT_PUBLIC_SHAREPOINT_CLIENT_ID: armClient }, "dedicatedClientDistinct"],
    [{ SHAREPOINT_CLIENT_ID: teamsClient, NEXT_PUBLIC_SHAREPOINT_CLIENT_ID: teamsClient }, "dedicatedClientDistinct"],
    [{ SHAREPOINT_CLIENT_ID: nextAuthClient, NEXT_PUBLIC_SHAREPOINT_CLIENT_ID: nextAuthClient }, "dedicatedClientDistinct"],
    [{ NEXT_PUBLIC_AZURE_CLIENT_ID: undefined }, "connectionClientConfigured"],
    [{ NEXT_PUBLIC_SHAREPOINT_CLIENT_ID: undefined }, "browserApiClientMatches"],
    [{ NEXT_PUBLIC_SHAREPOINT_CLIENT_ID: teamsClient }, "browserApiClientMatches"],
    [{ SHAREPOINT_CLIENT_CERT_THUMBPRINT: "AB12" }, "certificateThumbprintConfigured"],
    [{ EXCHANGE_PROBE_OPERATOR_UPN: "not-a-upn" }, "approvedIdentityConfigured"],
    [{ EXCHANGE_PROBE_TENANT_ID: "x" }, "approvedIdentityConfigured"],
    [{ SHAREPOINT_PROBE_ADMIN_HOST: "contoso.sharepoint.com" }, "approvedAdminHostConfigured"]];
  for (const [overrides, check] of cases) {
    const result = load({ overrides }).obo.sharePointOboConfiguration();
    assert.deepEqual([result.checks[check], result.config], [false, null], JSON.stringify(overrides));
  }
  assert.equal(load({ platform: "linux" }).obo.sharePointOboConfiguration().checks.oboDiagnosticEnabled, false);
  // The reads stage needs its own switch, exactly "1", on top of the diagnostic switch.
  assert.equal(load().obo.sharePointOboReadsEnabled(), false);
  assert.equal(load({ overrides: { SHAREPOINT_OBO_READS: "1" } }).obo.sharePointOboReadsEnabled(), true);
  assert.equal(load({ overrides: { SHAREPOINT_OBO_READS: "yes" } }).obo.sharePointOboReadsEnabled(), false);
  assert.equal(load({ overrides: { SHAREPOINT_OBO_READS: "1", SHAREPOINT_OBO_DIAGNOSTIC: undefined } }).obo
    .sharePointOboReadsEnabled(), false);
  assert.equal(obo.SHAREPOINT_API_SCOPE, SCOPE);
});

test("API token: a valid token passes every check once; its identifier is never accepted twice", async () => {
  freshServerStart();
  const entra = await mockEntra();
  try {
    const { obo } = load();
    const config = obo.sharePointOboConfiguration().config;
    const token = await apiToken(entra);
    const first = await obo.verifySharePointApiToken(token, config, selected, { authority: entra.authority });
    assert.equal(first.failure, null);
    assert.deepEqual(failed(first.checks), []);
    assert.deepEqual(plain(first.identity), { tenant, operator });
    assert.deepEqual(plain(first.claims), { tokenClass: "dedicated-api", audienceForm: "dedicated-api", tokenVersion: "2.0",
      scopes: [SCOPE], clientForm: "connection-client", clientAuthentication: "public" });
    assertNoSecrets(JSON.stringify([first.checks, first.claims]), [token]);
    const replay = await obo.verifySharePointApiToken(token, config, selected, { authority: entra.authority });
    assert.deepEqual([replay.failure, failed(replay.checks), replay.identity], ["api-token-claims", ["notReplayed"], null]);
    // Upper-case GUIDs in the selection are compared case-insensitively.
    const upper = await obo.verifySharePointApiToken(await apiToken(entra), config,
      { tenant: tenant.toUpperCase(), operator: operator.toUpperCase() }, { authority: entra.authority });
    assert.equal(upper.failure, null);
    assert.equal(entra.state.requests.length, 0, "validation alone never contacts the token endpoint");
  } finally { await entra.close(); }
});

test("API token: ARM, Graph, SharePoint and other tokens are refused before any key fetch or exchange", async () => {
  freshServerStart();
  const entra = await mockEntra();
  try {
    const { obo } = load();
    const config = obo.sharePointOboConfiguration().config;
    const verify = token => obo.verifySharePointApiToken(token, config, selected, { authority: entra.authority });
    const cases = [
      ["ARM", { aud: "https://management.azure.com/" }, {}, "api-token-audience", "azure-resource-manager"],
      ["ARM classic", { aud: "https://management.core.windows.net/" }, {}, "api-token-audience", "azure-resource-manager"],
      ["Graph", { aud: "00000003-0000-0000-c000-000000000000" }, { nonce: "graph-nonce" }, "api-token-audience", "microsoft-graph"],
      ["Graph URL", { aud: "https://graph.microsoft.com" }, {}, "api-token-audience", "microsoft-graph"],
      ["SharePoint", { aud: SHAREPOINT_APP_ID, scp: FULL }, {}, "api-token-audience", "sharepoint"],
      ["SharePoint host", { aud: `https://${host}` }, {}, "api-token-audience", "sharepoint"],
      ["v1.0 for this API", { aud: `api://${spClient}`, iss: `https://sts.windows.net/${tenant}/`, ver: "1.0" }, {},
        "api-token-version", "dedicated-api-v1"],
      ["another API", { aud: teamsClient }, {}, "api-token-audience", "other"],
      ["several audiences", { aud: [spClient, armClient] }, {}, "api-token-audience", "multiple"],
      ["no audience", { aud: undefined }, {}, "api-token-audience", "absent"],
    ];
    for (const [name, extra, header, failure, form] of cases) {
      const result = await verify(await apiToken(entra, extra, { header }));
      assert.deepEqual([result.failure, result.claims.audienceForm, result.identity], [failure, form, null], name);
    }
    for (const token of [undefined, 42, "", "not-a-token", "a.b", "a.b.c.d", `${b64({ alg: "none" })}.${b64(apiClaims())}.`,
      `x.${"a".repeat(16_001)}.y`]) {
      assert.equal((await verify(token)).failure, "api-token-malformed", String(token).slice(0, 20));
    }
    assert.deepEqual([entra.state.keyRequests, entra.state.requests.length], [0, 0]);
  } finally { await entra.close(); }
});

test("API token: header, signature, issuer and lifetime are verified against the tenant's published keys", async () => {
  freshServerStart();
  const entra = await mockEntra();
  try {
    const { obo } = load();
    const config = obo.sharePointOboConfiguration().config;
    const verify = token => obo.verifySharePointApiToken(token, config, selected, { authority: entra.authority });
    const otherKey = crypto.generateKeyPairSync("rsa", { modulusLength: 2048 }).privateKey;
    const hmac = new TextEncoder().encode("x".repeat(32));
    const cases = [
      ["HS256", new jose.SignJWT(apiClaims()).setProtectedHeader({ alg: "HS256", typ: "JWT", kid: "test-key" }).sign(hmac),
        "api-token-header"],
      ["typ", apiToken(entra, {}, { header: { typ: "at+jwt" } }), "api-token-header"],
      ["no kid", new jose.SignJWT(apiClaims()).setProtectedHeader({ alg: "RS256", typ: "JWT" }).sign(entra.key), "api-token-header"],
      ["nonce header", apiToken(entra, {}, { header: { nonce: "n" } }), "api-token-header"],
      ["other key, same kid", apiToken(entra, {}, { key: otherKey }), "api-token-signature"],
      ["unknown kid", apiToken(entra, {}, { header: { kid: "other-key" } }), "api-token-signing-key"],
      ["other tenant's issuer", apiToken(entra, { iss: `https://login.microsoftonline.com/${otherTenant}/v2.0` }),
        "api-token-claim-iss"],
      ["v1.0 issuer", apiToken(entra, { iss: `https://sts.windows.net/${tenant}/` }), "api-token-claim-iss"],
      ["expired", apiToken(entra, { exp: nowS() - 120 }), "api-token-expired"],
      ["not yet valid", apiToken(entra, { nbf: nowS() + 600 }), "api-token-claim-nbf"],
      ["too old", apiToken(entra, { iat: nowS() - 3600, nbf: nowS() - 3600, exp: nowS() + 600 }), "api-token-too-old"],
      ["no identifier", apiToken(entra, { uti: undefined }), "api-token-claim-uti"],
      ["no scope", apiToken(entra, { scp: undefined, roles: ["Collect"] }), "api-token-claim-scp"],
      ["no client", apiToken(entra, { azp: undefined }), "api-token-claim-azp"],
    ];
    for (const [name, token, failure] of cases) {
      const result = await verify(await token);
      assert.deepEqual([result.failure, result.identity], [failure, null], name);
    }
    const unavailable = await mockEntra({ keysStatus: 500 });
    try {
      const result = await obo.verifySharePointApiToken(await apiToken(unavailable), config, selected,
        { authority: unavailable.authority });
      assert.equal(result.failure, "signing-keys-unavailable");
    } finally { await unavailable.close(); }
    assert.equal(entra.state.requests.length, 0);
  } finally { await entra.close(); }
});

test("API token: exact tenant, operator, selection, scope, delegated type, client, public client and lifetime", async () => {
  freshServerStart();
  const entra = await mockEntra();
  try {
    const { obo } = load();
    const config = obo.sharePointOboConfiguration().config;
    const cases = [
      ["version", { ver: "1.0" }, selected, ["tokenVersion2"]],
      ["tenant", { tid: otherTenant }, selected, ["tenantMatches"]],
      ["operator", { oid: otherUser }, selected, ["operatorMatches"]],
      ["selected tenant", {}, { tenant: otherTenant, operator }, ["tenantMatches"]],
      ["selected operator", {}, { tenant, operator: otherUser }, ["operatorMatches"]],
      ["no selection", {}, { tenant: null, operator: null }, ["tenantMatches", "operatorMatches"]],
      ["extra scope", { scp: `${SCOPE} User.Read` }, selected, ["scopeExact"]],
      ["other scope", { scp: "User.Read" }, selected, ["scopeExact"]],
      ["application roles", { roles: ["SharePointConfiguration.Collect"] }, selected, ["delegatedUserToken"]],
      ["application token type", { idtyp: "app" }, selected, ["delegatedUserToken"]],
      ["Teams client", { azp: teamsClient }, selected, ["connectionClientMatches"]],
      ["the dedicated client itself", { azp: spClient }, selected, ["connectionClientMatches"]],
      ["appid claim", { appid: armClient }, selected, ["connectionClientMatches"]],
      ["client secret", { azpacr: "1" }, selected, ["publicClient"]],
      ["client certificate", { azpacr: "2" }, selected, ["publicClient"]],
      ["short remaining lifetime", { exp: nowS() + 60 }, selected, ["remainingLifetime"]],
      ["malformed identifier", { uti: "x" }, selected, ["tokenIdentifierPresent"]],
    ];
    for (const [name, extra, selection, checks] of cases) {
      const result = await obo.verifySharePointApiToken(await apiToken(entra, extra), config, selection,
        { authority: entra.authority });
      assert.deepEqual([result.failure, failed(result.checks), result.identity], ["api-token-claims", checks, null], name);
    }
    const reported = await obo.verifySharePointApiToken(await apiToken(entra, { azp: spClient, azpacr: "2" }), config, selected,
      { authority: entra.authority });
    assert.deepEqual([reported.claims.clientForm, reported.claims.clientAuthentication], ["dedicated-client", "certificate"]);
    // The replay cache is bounded and fails closed when full.
    const state = globalThis[OBO_STATE];
    for (let i = 0; state.seen.size < 256; i += 1) state.seen.set(`${tenant}|filler-${i}-identifier`, Date.now() + 600_000);
    const full = await obo.verifySharePointApiToken(await apiToken(entra), config, selected, { authority: entra.authority });
    assert.deepEqual([full.failure, failed(full.checks)], ["api-token-claims", ["replayCacheAvailable"]]);
    // Expired identifiers are purged.
    for (const key of state.seen.keys()) state.seen.set(key, Date.now() - 1);
    assert.equal((await obo.verifySharePointApiToken(await apiToken(entra), config, selected, { authority: entra.authority }))
      .failure, null);
    assert.equal(entra.state.requests.length, 0);
  } finally { await entra.close(); }
});

test("exchange: exact On-Behalf-Of request with the certificate assertion; the privileged gate; single release", async () => {
  freshServerStart();
  const entra = await mockEntra();
  try {
    const { obo } = load();
    const config = obo.sharePointOboConfiguration().config;
    const signerCalls = [];
    const token = await apiToken(entra);
    const sp = spToken();
    entra.state.respond = async () => [200, oboResponse({ access_token: sp })];
    const result = await obo.acquireSharePointTokenOnBehalfOf(token, config, selected, { release: true },
      { authority: entra.authority, signAssertion: signer(signerCalls) });
    assert.deepEqual([result.auth.outcome, result.auth.stage, result.auth.flow, result.auth.nextStep, result.auth.failure],
      ["verified", "verified", "on-behalf-of", "none", null]);
    for (const group of ["apiToken", "exchange", "sharePointToken"]) assert.deepEqual(failed(result.auth.checks[group]), [], group);
    assert.deepEqual(Object.keys(result.auth.checks.exchange).sort(), ["accessTokenReturned", "bearerToken",
      "clientAssertionSigned", "exchangeResponseValid", "exchangeSucceeded", "grantedScopeExact", "noIdToken",
      "refreshTokenFieldValid", "refreshTokenNotRetained"]);
    assert.deepEqual(plain(result.auth.claims.sharePointToken), { tokenClass: "privileged-full-control", tokenVersion: "1.0",
      audienceForm: "sharepoint-app-id", scopes: [FULL], unapprovedScopes: [], nonReadOnlyScopes: [FULL] });
    assert.deepEqual(plain(result.auth.claims.exchangeResponse), { refreshTokenField: "absent", noRefreshToken: true,
      refreshTokenDiscarded: false, idTokenField: "absent", grantedScopes: ["requested-scope"] });
    assert.deepEqual(signerCalls, [{ audience: `${entra.authority}/${tenant}/oauth2/v2.0/token`, client: spClient }]);
    assert.equal(entra.state.requests.length, 1);
    const { form, contentType } = entra.state.requests[0];
    assert.match(contentType, /^application\/x-www-form-urlencoded/);
    assert.deepEqual([...form.keys()].sort(), ["assertion", "client_assertion", "client_assertion_type", "client_id", "grant_type",
      "requested_token_use", "scope"]);
    assert.deepEqual(Object.fromEntries(form), { grant_type: "urn:ietf:params:oauth:grant-type:jwt-bearer", client_id: spClient,
      client_assertion_type: "urn:ietf:params:oauth:client-assertion-type:jwt-bearer", client_assertion: ASSERTION,
      assertion: token, scope: `https://${host}/${FULL}`, requested_token_use: "on_behalf_of" });
    const released = [];
    await result.useToken(async (value, identity) => released.push([value, plain(identity)]));
    assert.deepEqual(released, [[sp, { tenant, operator, upn, adminUrl: `https://${host}` }]]);
    await assert.rejects(result.useToken(async () => {}), /already been used/);
    assertNoSecrets(JSON.stringify(result.auth), [token, sp]);
    // Owner-approved discard policy (2026-12-16): Microsoft Entra returned a refresh token although offline_access is
    // never requested. It is dropped, reported truthfully (noRefreshToken false, refreshTokenDiscarded true), never
    // released, and the flow continues to the unchanged privileged gate with the access token only.
    const sp2 = spToken();
    entra.state.respond = async () => [200, oboResponse({ access_token: sp2, refresh_token: "refresh-secret" })];
    const token2 = await apiToken(entra);
    const kept = await obo.acquireSharePointTokenOnBehalfOf(token2, config, selected, { release: true },
      { authority: entra.authority, signAssertion: signer([]) });
    assert.deepEqual([kept.auth.outcome, kept.auth.failure, plain(kept.auth.claims.exchangeResponse)], ["verified", null,
      { refreshTokenField: "string", noRefreshToken: false, refreshTokenDiscarded: true, idTokenField: "absent",
        grantedScopes: ["requested-scope"] }]);
    for (const group of ["apiToken", "exchange", "sharePointToken"]) assert.deepEqual(failed(kept.auth.checks[group]), [], group);
    const keptForm = Object.fromEntries(entra.state.requests.at(-1).form);
    assert.deepEqual([keptForm.grant_type, keptForm.scope, keptForm.scope.includes("offline_access")],
      ["urn:ietf:params:oauth:grant-type:jwt-bearer", `https://${host}/${FULL}`, false]);
    const releasedOnce = [];
    await kept.useToken(async (...args) => releasedOnce.push(args));
    assert.deepEqual(releasedOnce.map(([value]) => value), [sp2]);
    assertNoSecrets(JSON.stringify(kept.auth), [token2, sp2, "refresh-secret"]);
    assert.equal(JSON.stringify(releasedOnce).includes("refresh-secret"), false);
    entra.state.respond = async () => [200, oboResponse({ access_token: sp })];
    // Without release the verified token is discarded here.
    const discarded = await obo.acquireSharePointTokenOnBehalfOf(await apiToken(entra), config, selected, { release: false },
      { authority: entra.authority, signAssertion: signer([]) });
    assert.deepEqual([discarded.auth.outcome, discarded.useToken], ["verified", null]);
    // A refused API token never reaches the signer or the token endpoint.
    const calls = [];
    const refused = await obo.acquireSharePointTokenOnBehalfOf(await apiToken(entra, { aud: "https://graph.microsoft.com" }),
      config, selected, { release: true }, { authority: entra.authority, signAssertion: signer(calls) });
    assert.deepEqual([refused.auth.stage, refused.auth.failure.class, refused.useToken, calls.length],
      ["api-token", "api-token-audience", null, 0]);
    const wrongUser = await obo.acquireSharePointTokenOnBehalfOf(await apiToken(entra, { oid: otherUser }), config, selected,
      { release: true }, { authority: entra.authority, signAssertion: signer(calls) });
    assert.deepEqual([wrongUser.auth.nextStep, calls.length], ["reconnect-client-tenant-connection", 0]);
    assert.equal(entra.state.requests.length, 3);
  } finally { await entra.close(); }
});

test("exchange: refusals, Conditional Access, malformed responses and the gate stop without a token", async () => {
  freshServerStart();
  const entra = await mockEntra();
  try {
    const { obo } = load();
    const config = obo.sharePointOboConfiguration().config;
    const description = `AADSTS50079: Due to a configuration change ${upn} must enroll. Trace ID: trace-value`;
    const cases = [
      ["Conditional Access", [400, { error: "interaction_required", error_description: description, claims: "{\"access_token\":{}}" }],
        { class: "token-endpoint", error: "interaction_required", aadsts: "AADSTS50079", claimsChallenge: true },
        "reconnect-client-tenant-connection", "on-behalf-of-exchange"],
      ["consent missing", [400, { error: "invalid_grant", error_description: `AADSTS65001: ${upn} has not consented` }],
        { class: "token-endpoint", error: "invalid_grant", aadsts: "AADSTS65001", claimsChallenge: false }, "review",
        "on-behalf-of-exchange"],
      ["assertion refused", [401, { error: "invalid_client", error_description: "AADSTS700027: Client assertion failed" }],
        { class: "token-endpoint", error: "invalid_client", aadsts: "AADSTS700027", claimsChallenge: false }, "review",
        "on-behalf-of-exchange"],
      ["unknown error", [400, { error: "weird_error" }],
        { class: "token-endpoint", error: "other", aadsts: null, claimsChallenge: false }, "review", "on-behalf-of-exchange"],
      ["error with 200", [200, { error: "invalid_grant" }],
        { class: "token-endpoint", error: "invalid_grant", aadsts: null, claimsChallenge: false }, "review", "on-behalf-of-exchange"],
      ["not JSON", [500, "<html>error</html>"],
        { class: "token-endpoint-invalid-response", error: null, aadsts: null, claimsChallenge: false }, "review",
        "on-behalf-of-exchange"],
      ["refresh token null", [200, oboResponse({ refresh_token: null })],
        { class: "token-response", error: null, aadsts: null, claimsChallenge: false }, "review", "on-behalf-of-exchange"],
      ["ID token with a refresh token", [200, oboResponse({ refresh_token: "refresh-secret", id_token: "id-secret" })],
        { class: "token-response", error: null, aadsts: null, claimsChallenge: false }, "review", "on-behalf-of-exchange"],
      ["offline_access granted", [200, oboResponse({ refresh_token: "refresh-secret", scope: `https://${host}/${FULL} offline_access` })],
        { class: "token-response", error: null, aadsts: null, claimsChallenge: false }, "review", "on-behalf-of-exchange"],
      ["ID token", [200, oboResponse({ id_token: "id-secret" })],
        { class: "token-response", error: null, aadsts: null, claimsChallenge: false }, "review", "on-behalf-of-exchange"],
      ["token type", [200, oboResponse({ token_type: "pop" })],
        { class: "token-response", error: null, aadsts: null, claimsChallenge: false }, "review", "on-behalf-of-exchange"],
      ["no access token", [200, oboResponse({ access_token: undefined })],
        { class: "token-response", error: null, aadsts: null, claimsChallenge: false }, "review", "on-behalf-of-exchange"],
      ["network", "destroy", { class: "network", error: null, aadsts: null, claimsChallenge: false }, "review",
        "on-behalf-of-exchange"],
      ["timeout", "hang", { class: "timeout", error: null, aadsts: null, claimsChallenge: false }, "review",
        "on-behalf-of-exchange"],
    ];
    for (const [name, answer, failure, nextStep, stage] of cases) {
      entra.state.respond = async () => answer;
      const result = await obo.acquireSharePointTokenOnBehalfOf(await apiToken(entra), config, selected, { release: true },
        { authority: entra.authority, signAssertion: signer([]), timeoutMs: 300 });
      assert.deepEqual([result.auth.outcome, result.auth.stage, plain(result.auth.failure), result.auth.nextStep,
        result.useToken], ["rejected", stage, failure, nextStep, null], name);
      assertNoSecrets(JSON.stringify(result.auth), ["trace-value", "refresh-secret", "id-secret", "must enroll"]);
    }
    // Refresh token shapes (owner-approved discard policy, 2026-12-16): a non-empty string is dropped and the flow
    // continues; null, empty or another type is a malformed response and refused. Only shapes are ever reported.
    for (const [value, shape, outcome] of [["refresh-secret", "string", "verified"], [null, "null", "rejected"],
      ["", "empty", "rejected"], [42, "other-type", "rejected"]]) {
      entra.state.respond = async () => [200, oboResponse({ refresh_token: value })];
      const result = await obo.acquireSharePointTokenOnBehalfOf(await apiToken(entra), config, selected, { release: false },
        { authority: entra.authority, signAssertion: signer([]) });
      assert.deepEqual([result.auth.outcome, result.auth.checks.exchange.refreshTokenFieldValid,
        result.auth.checks.exchange.refreshTokenNotRetained, plain(result.auth.claims.exchangeResponse)], [outcome,
        shape === "string", true, { refreshTokenField: shape, noRefreshToken: false, refreshTokenDiscarded: shape === "string",
          idTokenField: "absent", grantedScopes: ["requested-scope"] }], shape);
      if (outcome === "rejected") {
        assert.deepEqual([result.auth.stage, result.auth.failure.class], ["on-behalf-of-exchange", "token-response"], shape);
      }
      assertNoSecrets(JSON.stringify(result.auth), ["refresh-secret"]);
    }
    // The granted scope must be exactly the requested one (compared case-insensitively): offline_access, another
    // SharePoint scope, OpenID scopes, unknown values or a missing or empty scope field are refused, refresh token or not.
    for (const [scope, classes] of [[`https://${host}/${FULL} offline_access`, ["offline_access", "requested-scope"]],
      [`https://${host}/${FULL} https://fabrikam-admin.sharepoint.com/AllSites.Read`, ["other-sharepoint-scope", "requested-scope"]],
      [`https://${host}/AllSites.Read`, ["other-sharepoint-scope"]], [`https://${host}/${FULL} openid weird`,
        ["openid", "other", "requested-scope"]], [undefined, ["absent"]], ["", []], [null, ["null"]]]) {
      entra.state.respond = async () => [200, oboResponse({ refresh_token: "refresh-secret", scope })];
      const result = await obo.acquireSharePointTokenOnBehalfOf(await apiToken(entra), config, selected, { release: true },
        { authority: entra.authority, signAssertion: signer([]) });
      assert.deepEqual([result.auth.outcome, result.auth.failure.class, result.auth.checks.exchange.grantedScopeExact,
        result.auth.claims.exchangeResponse.grantedScopes, result.auth.claims.exchangeResponse.refreshTokenDiscarded,
        result.useToken], ["rejected", "token-response", false, classes, true, null], String(scope));
      assertNoSecrets(JSON.stringify(result.auth), ["refresh-secret", "fabrikam"]);
    }
    entra.state.respond = async () => [200, oboResponse({ scope: `https://CONTOSO-admin.sharepoint.com/${FULL}` })];
    const cased = await obo.acquireSharePointTokenOnBehalfOf(await apiToken(entra), config, selected, { release: false },
      { authority: entra.authority, signAssertion: signer([]) });
    assert.deepEqual([cased.auth.outcome, cased.auth.claims.exchangeResponse.grantedScopes], ["verified", ["requested-scope"]]);
    // An ID token is refused, and both tokens are dropped before the refusal; neither value is reported.
    entra.state.respond = async () => [200, oboResponse({ id_token: "id-secret", refresh_token: "refresh-secret" })];
    const withIdToken = await obo.acquireSharePointTokenOnBehalfOf(await apiToken(entra), config, selected, { release: true },
      { authority: entra.authority, signAssertion: signer([]) });
    assert.deepEqual([withIdToken.auth.failure.class, withIdToken.auth.checks.exchange.noIdToken,
      withIdToken.auth.checks.exchange.refreshTokenNotRetained, plain(withIdToken.auth.claims.exchangeResponse)],
    ["token-response", false, true, { refreshTokenField: "string", noRefreshToken: false, refreshTokenDiscarded: true,
      idTokenField: "string", grantedScopes: ["requested-scope"] }]);
    assertNoSecrets(JSON.stringify(withIdToken.auth), ["id-secret", "refresh-secret"]);
    // The certificate signer failing stops before the token endpoint.
    const before = entra.state.requests.length;
    const unsigned = await obo.acquireSharePointTokenOnBehalfOf(await apiToken(entra), config, selected, { release: true },
      { authority: entra.authority, signAssertion: async () => ({ assertion: null, failure: "certificate-not-found" }) });
    assert.deepEqual([unsigned.auth.stage, unsigned.auth.failure.class, unsigned.auth.checks.exchange.clientAssertionSigned,
      unsigned.useToken, entra.state.requests.length], ["client-assertion", "certificate-not-found", false, null, before]);
    // The existing privileged gate on the exchanged token: exact scope, client, tenant, operator, UPN, audience, lifetime.
    const gateCases = [
      ["read scope", { scp: "AllSites.Read" }, "scopeExact"], ["extra scope", { scp: `${FULL} Sites.Read.All` }, "scopeExact"],
      ["issued to ARM Login", { appid: armClient }, "clientMatches"], ["other tenant", { tid: otherTenant }, "tenantMatches"],
      ["other operator", { oid: otherUser }, "operatorMatches"], ["other UPN", { upn: "other@example.invalid" }, "upnMatches"],
      ["application roles", { roles: ["Sites.FullControl.All"] }, "delegatedUserToken"],
      ["Graph audience", { aud: "https://graph.microsoft.com" }, "audienceExact"],
      ["short lifetime", { exp: nowS() + 120 }, "unexpired"],
      ["other issuer", { iss: `https://sts.windows.net/${otherTenant}/` }, "issuerValid"],
    ];
    for (const [name, extra, check] of gateCases) {
      entra.state.respond = async () => [200, oboResponse({ access_token: spToken(extra) })];
      const result = await obo.acquireSharePointTokenOnBehalfOf(await apiToken(entra), config, selected, { release: true },
        { authority: entra.authority, signAssertion: signer([]) });
      assert.deepEqual([result.auth.outcome, result.auth.stage, result.auth.failure.class, result.useToken],
        ["rejected", "access-token", "access-token", null], name);
      assert.equal(result.auth.checks.sharePointToken[check], false, name);
    }
  } finally { await entra.close(); }
});

// The route, with the module's Entra endpoints pointed at the local stand-in and the fake signer.
const shape = (present = 1) => ({ present, null: 0, missing: 0, types: ["System.String"] });
const read = (count = 1, failure = null) => failure
  ? { status: "failed", count: 0, moreThanSample: false, properties: {}, failure }
  : { status: count === 0 ? "empty" : "succeeded", count, moreThanSample: false, failure: null,
    properties: { SharingCapability: shape(count), Url: shape(count), Enabled: shape(count), Secret: "drop-value" } };
const workerOutput = (overrides = {}) => ({ stage: "complete", runtime: "Core 7.7.1", moduleVersion: "3.5.0",
  commandAllowlist: "verified", connected: true, serviceUser: "matched", serviceUserFailure: null, deletedLimitParameter: "number",
  reads: { tenant: read(), rootSite: read(), deletedSites: read(2), idleSignOut: read() }, disconnected: true, failure: null,
  leak: `privileged-secret-token https://${host} ${upn} drop-value`, ...overrides });

// The hidden site list validation's worker output (synthetic): the values are markers that must never leave the server.
const siteListOutput = (overrides = {}) => ({ stage: "complete", runtime: "Core 7.7.1", moduleVersion: "3.5.0",
  commandAllowlist: "verified", connected: true, serviceUser: "matched", serviceUserFailure: null,
  schema: { status: "succeeded", fields: { SiteUrl: "Text", CreatedBy: "Text" }, failure: null },
  items: { status: "succeeded", reason: null, selected: ["SiteUrl", "CreatedBy"], filterApplied: true, returned: 1,
    nextLinkPresent: false, personalSitesExcluded: 0, outsideFilter: 0, withoutSiteUrl: 0, unexpected: [], failure: null,
    records: [{ SiteUrl: "https://fabrikam.sharepoint.com/sites/drop-site", CreatedBy: "Drop Person" }] },
  activeSites: { status: "succeeded", truncated: false, failure: null,
    records: [{ Url: "https://fabrikam.sharepoint.com/sites/drop-site", SiteId: null }] },
  disconnected: true, failure: null, ...overrides });

function loadRoute(entra, { overrides, session = { current: { sub: "owner" } }, worker = () => workerOutput(),
  signerCalls = [], siteListWorker = () => siteListOutput(), readReference = async () => ({ status: "not-configured" }) } = {}) {
  const base = load({ overrides });
  const workerCalls = [];
  const siteListCalls = [];
  const diagnostic = { ...base.diagnostic, runSharePointWorker: async (job, signal) => { workerCalls.push(job);
    return worker(job, signal); } };
  const siteList = { ...base.siteList, runSiteListValidation: (release, signal) => base.siteList.runSiteListValidation(release,
    signal, { worker: async (job, workerSignal) => { siteListCalls.push(job); return siteListWorker(job, workerSignal); },
      readReference }) };
  const obo = { ...base.obo, acquireSharePointTokenOnBehalfOf: (token, config, selection, options) =>
    base.obo.acquireSharePointTokenOnBehalfOf(token, config, selection, options,
      { authority: entra.authority, signAssertion: signer(signerCalls), timeoutMs: 2_000 }) };
  const exports = evaluateModule("../app/api/m365/sharepoint/obo-diagnostic/route.ts", name => name === "next-auth/jwt"
    ? { getToken: async () => session.current } : name === "next/server" ? {} : name === "../admin-auth" ? base.admin
      : name === "../diagnostic" ? diagnostic : name === "../obo-auth" ? obo : name === "../site-list-validation" ? siteList
        : require(name), base.globals);
  return { post: exports.POST, logs: base.logs, workerCalls, signerCalls, siteListCalls };
}
const APP_HOST = { host: "localhost:3000" };
const post = (body, headers = {}) => new Request(ROUTE_URL, { method: "POST", body: typeof body === "string" ? body
  : JSON.stringify(body), headers: { ...APP_HOST, "content-type": "application/json", origin: "http://localhost:3000",
  "sec-fetch-site": "same-origin", "x-sharepoint-selected-tenant": tenant, "x-sharepoint-selected-operator": operator, ...headers } });
const logEntries = (logs, prefix) => logs.filter(line => line.startsWith(`[${prefix}] `))
  .map(line => JSON.parse(line.slice(prefix.length + 3)));
const READS = { SHAREPOINT_OBO_READS: "1" };

test("route: off by default, localhost only, same-origin, signed in, exact body, switches, configuration, binding", async () => {
  freshServerStart();
  const entra = await mockEntra();
  try {
    const token = await apiToken(entra);
    const check = { adminHost: host, stage: "token-check", token };
    const reads = { ...check, stage: "admin-reads" };
    const status = async (request, options) => (await loadRoute(entra, options).post(request)).status;
    assert.equal(await status(post(check), { overrides: { SHAREPOINT_OBO_DIAGNOSTIC: undefined } }), 404);
    assert.equal(await status(post(check), { overrides: { NODE_ENV: "production" } }), 404);
    assert.equal(await status(post(check, { host: "127.0.0.1:3000" })), 404);
    assert.equal(await status(new Request(ROUTE_URL, { method: "POST", body: JSON.stringify(check),
      headers: { "content-type": "application/json" } })), 404);
    for (const [request, expected] of [[post(check, { "content-type": "text/plain" }), 400],
      [post(check, { "sec-fetch-site": "cross-site" }), 403], [post(check, { authorization: `Bearer ${token}` }), 403],
      [post(check, { origin: "https://evil.example" }), 403], [post({ ...check, extra: 1 }), 400],
      [post({ adminHost: host, stage: "token-check" }), 400], [post({ ...check, stage: "other" }), 400],
      [post({ ...check, adminHost: 1 }), 400], [post({ ...check, token: 1 }), 400], [post("not json"), 400],
      [post([check]), 400], [post({ ...check, token: "x".repeat(20_001) }), 400]]) {
      assert.equal(await status(request), expected);
    }
    assert.equal(await status(post(check), { session: { current: null } }), 401);
    assert.equal(await status(post(check), { overrides: { NEXTAUTH_SECRET: undefined } }), 503);
    // One stage per server run.
    const conflict = await loadRoute(entra, { overrides: READS }).post(post(check));
    assert.deepEqual([conflict.status, (await conflict.json()).checks], [403, { readsDisabled: false }]);
    const off = await loadRoute(entra).post(post(reads));
    assert.deepEqual([off.status, (await off.json()).checks], [403, { readsEnabled: false }]);
    for (const [overrides, name] of [[{ SHAREPOINT_ADMIN_DIAGNOSTIC: "1" }, "adminDiagnosticDisabled"],
      [{ SHAREPOINT_ACCESS_DIAGNOSTIC: "1" }, "readDiagnosticDisabled"],
      [{ NEXT_PUBLIC_SHAREPOINT_CLIENT_ID: teamsClient }, "browserApiClientMatches"]]) {
      const response = await loadRoute(entra, { overrides }).post(post(check));
      assert.deepEqual([response.status, (await response.json()).checks[name]], [503, false], name);
    }
    for (const [request, name] of [[post(check, { "x-sharepoint-selected-tenant": otherTenant }), "selectedTenantApproved"],
      [post(check, { "x-sharepoint-selected-operator": otherUser }), "selectedOperatorApproved"],
      [post({ ...check, adminHost: "fabrikam-admin.sharepoint.com" }), "adminHostApproved"]]) {
      const response = await loadRoute(entra).post(request);
      assert.deepEqual([response.status, (await response.json()).checks[name]], [403, false], name);
    }
    // None of these refusals used the reads attempt, fetched keys or contacted the token endpoint.
    assert.deepEqual([globalThis[OBO_STATE]?.readsAttempted ?? false, entra.state.keyRequests, entra.state.requests.length],
      [false, 0, 0]);
  } finally { await entra.close(); }
});

test("route: token check validates, exchanges and discards; refusals ask for a reconnect only when it can help", async () => {
  freshServerStart();
  const entra = await mockEntra();
  try {
    const route = loadRoute(entra);
    const token = await apiToken(entra);
    const response = await route.post(post({ adminHost: host, stage: "token-check", token }));
    const body = await response.json();
    assert.deepEqual([response.status, body.stage, body.auth.outcome, body.auth.stageRequested, body.auth.powerShellReached,
      body.auth.nextStep], [200, "obo-token-validated", "verified", "token-check", false, "none"]);
    assert.deepEqual([route.workerCalls.length, route.signerCalls.length, entra.state.requests.length], [0, 1, 1]);
    assert.equal(body.auth.claims.exchangeResponse.refreshTokenField, "absent");
    assert.deepEqual(logEntries(route.logs, "sharepoint-obo-auth").map(entry => entry.outcome), ["verified"]);
    assertNoSecrets(JSON.stringify(body) + route.logs.join("\n"), [token, ASSERTION]);
    // The same API token again: refused as a replay, never exchanged.
    const replay = await route.post(post({ adminHost: host, stage: "token-check", token }));
    const replayBody = await replay.json();
    assert.deepEqual([replay.status, replayBody.stage, replayBody.auth.failure.class, replayBody.auth.checks.apiToken.notReplayed,
      entra.state.requests.length], [403, "obo-rejected", "api-token-claims", false, 1]);
    // An ARM token is never exchanged.
    const arm = await route.post(post({ adminHost: host, stage: "token-check",
      token: await apiToken(entra, { aud: "https://management.azure.com/" }) }));
    const armBody = await arm.json();
    assert.deepEqual([arm.status, armBody.auth.failure.class, armBody.auth.claims.apiToken.audienceForm, armBody.detail,
      entra.state.requests.length], [403, "api-token-audience", "azure-resource-manager",
      "SharePoint authorization on behalf of the operator was refused. Nothing was read. Review the result.", 1]);
    // Conditional Access at the exchange: a reconnect, never a sign-in window.
    entra.state.respond = async () => [400, { error: "interaction_required", error_description: "AADSTS50076: x",
      claims: "{\"access_token\":{}}" }];
    const ca = await route.post(post({ adminHost: host, stage: "token-check", token: await apiToken(entra) }));
    const caBody = await ca.json();
    assert.deepEqual([ca.status, caBody.auth.nextStep, caBody.detail.includes("Reconnect the Client Tenant Connection")],
      [403, "reconnect-client-tenant-connection", true]);
    // A refresh token in the exchange response: discarded (owner-approved policy), reported truthfully by shape only,
    // never logged or returned; a malformed (null) field is still refused.
    entra.state.respond = async () => [200, oboResponse({ refresh_token: "refresh-secret" })];
    const refreshed = await route.post(post({ adminHost: host, stage: "token-check", token: await apiToken(entra) }));
    const refreshedBody = await refreshed.json();
    assert.deepEqual([refreshed.status, refreshedBody.stage, refreshedBody.auth.outcome,
      plain(refreshedBody.auth.claims.exchangeResponse)], [200, "obo-token-validated", "verified",
      { refreshTokenField: "string", noRefreshToken: false, refreshTokenDiscarded: true, idTokenField: "absent",
        grantedScopes: ["requested-scope"] }]);
    entra.state.respond = async () => [200, oboResponse({ refresh_token: null })];
    const malformed = await route.post(post({ adminHost: host, stage: "token-check", token: await apiToken(entra) }));
    const malformedBody = await malformed.json();
    assert.deepEqual([malformed.status, malformedBody.stage, malformedBody.auth.failure.class, malformedBody.auth.nextStep],
      [403, "obo-rejected", "token-response", "review"]);
    assertNoSecrets(JSON.stringify(refreshedBody) + route.logs.join("\n"), ["refresh-secret"]);
    assert.equal(route.workerCalls.length, 0);
  } finally { await entra.close(); }
});

test("route: reads stage once per server start, strict worker job, sanitized result; concurrency refused", async () => {
  freshServerStart();
  const entra = await mockEntra();
  try {
    // The exchange response as observed live (2026-12-16): with a refresh token, which is discarded before the gate.
    const sp = spToken();
    entra.state.respond = async () => [200, oboResponse({ access_token: sp, refresh_token: "refresh-secret" })];
    const route = loadRoute(entra, { overrides: READS });
    const token = await apiToken(entra);
    const response = await route.post(post({ adminHost: host, stage: "admin-reads", token }));
    const body = await response.json();
    assert.deepEqual([response.status, body.stage, body.readsOutcome, body.auth.outcome, body.auth.stageRequested,
      body.auth.powerShellReached], [200, "obo-reads-finished", "all-reads-returned", "verified", "admin-reads", true]);
    assert.deepEqual([body.auth.claims.exchangeResponse.noRefreshToken, body.auth.claims.exchangeResponse.refreshTokenDiscarded],
      [false, true]);
    for (const group of ["apiToken", "exchange", "sharePointToken"]) assert.deepEqual(failed(body.auth.checks[group]), [], group);
    assert.equal(JSON.stringify(route.workerCalls).includes("refresh-secret"), false);
    assertNoSecrets(JSON.stringify(body) + route.logs.join("\n"), ["refresh-secret"]);
    assert.deepEqual(route.workerCalls.map(job => ({ ...job })),
      [{ token: sp, adminUrl: `https://${host}`, upn, requireServiceUser: true }]);
    assert.deepEqual(Object.keys(body.worker.reads), ["tenant", "rootSite", "deletedSites", "idleSignOut"]);
    assert.deepEqual(logEntries(route.logs, "sharepoint-obo-worker").map(entry => entry.readsOutcome), ["all-reads-returned"]);
    assertNoSecrets(JSON.stringify(body) + route.logs.join("\n"), [token, sp, "privileged-secret-token", "drop-value"]);
    // A second attempt, even after the route module reloads, is refused before anything is validated or exchanged.
    for (const again of [route, loadRoute(entra, { overrides: READS })]) {
      const refused = await again.post(post({ adminHost: host, stage: "admin-reads", token: await apiToken(entra) }));
      assert.equal(refused.status, 409);
    }
    assert.deepEqual([entra.state.requests.length, route.workerCalls.length], [1, 1]);

    // A refused token also uses the attempt; nothing retries.
    freshServerStart();
    const failing = loadRoute(entra, { overrides: READS });
    const bad = await failing.post(post({ adminHost: host, stage: "admin-reads", token: await apiToken(entra, { scp: "User.Read" }) }));
    assert.deepEqual([bad.status, (await bad.json()).stage], [403, "obo-rejected"]);
    assert.equal((await failing.post(post({ adminHost: host, stage: "admin-reads", token: await apiToken(entra) }))).status, 409);
    assert.equal(failing.workerCalls.length, 0);
    // Any refusal at the exchange or at the privileged gate stops before PowerShell: the worker is never started.
    for (const [name, answer, failureClass] of [
      ["ID token", [200, oboResponse({ access_token: sp, refresh_token: "refresh-secret", id_token: "id-secret" })], "token-response"],
      ["offline_access granted", [200, oboResponse({ access_token: sp, refresh_token: "refresh-secret",
        scope: `https://${host}/${FULL} offline_access` })], "token-response"],
      ["malformed refresh token", [200, oboResponse({ access_token: sp, refresh_token: "" })], "token-response"],
      ["no access token", [200, oboResponse({ access_token: undefined, refresh_token: "refresh-secret" })], "token-response"],
      ["consent missing", [400, { error: "invalid_grant", error_description: "AADSTS65001: x" }], "token-endpoint"],
      ["gate: read scope", [200, oboResponse({ access_token: spToken({ scp: "AllSites.Read" }), refresh_token: "refresh-secret" })],
        "access-token"],
      ["gate: other operator", [200, oboResponse({ access_token: spToken({ oid: otherUser }), refresh_token: "refresh-secret" })],
        "access-token"],
    ]) {
      freshServerStart();
      entra.state.respond = async () => answer;
      const stopped = loadRoute(entra, { overrides: READS });
      const refusedReads = await stopped.post(post({ adminHost: host, stage: "admin-reads", token: await apiToken(entra) }));
      const refusedBody = await refusedReads.json();
      assert.deepEqual([refusedReads.status, refusedBody.stage, refusedBody.auth.failure.class, refusedBody.auth.powerShellReached,
        stopped.workerCalls.length, logEntries(stopped.logs, "sharepoint-obo-worker").length],
      [403, "obo-rejected", failureClass, false, 0, 0], name);
      assertNoSecrets(JSON.stringify(refusedBody) + stopped.logs.join("\n"), ["refresh-secret", "id-secret"]);
    }

    // Concurrent requests: one runs, the other is refused (429) without being queued; the flag is released afterwards.
    freshServerStart();
    let release;
    entra.state.respond = () => new Promise(resolve => { release = () => resolve([200, oboResponse()]); });
    const concurrent = loadRoute(entra);
    const first = concurrent.post(post({ adminHost: host, stage: "token-check", token: await apiToken(entra) }));
    while (!release) await new Promise(resolve => setTimeout(resolve, 5));
    const second = await concurrent.post(post({ adminHost: host, stage: "token-check", token: await apiToken(entra) }));
    release();
    assert.deepEqual([(await first).status, second.status], [200, 429]);
    entra.state.respond = async () => [200, oboResponse()];
    assert.equal((await concurrent.post(post({ adminHost: host, stage: "token-check", token: await apiToken(entra) }))).status, 200);
  } finally { await entra.close(); }
});

test("route: worker outcomes are summarized as findings, never causes", async () => {
  const entra = await mockEntra();
  try {
    const cases = [
      ["partial", workerOutput({ reads: { tenant: read(), rootSite: read(1, { class: "access_denied", httpStatus: 403 }),
        deletedSites: read(0), idleSignOut: read() } }), "some-reads-returned"],
      ["refused", workerOutput({ reads: { tenant: read(1, { class: "unauthorized", httpStatus: 401 }),
        rootSite: read(1, { class: "unauthorized", httpStatus: 401 }), deletedSites: read(1, { class: "unauthorized", httpStatus: 401 }),
        idleSignOut: read(1, { class: "unauthorized", httpStatus: 401 }) } }), "no-reads-returned"],
      ["identity unverified", workerOutput({ stage: "identity-unverified", serviceUser: "unavailable", reads: {} }),
        "stopped-at-identity"],
      ["identity mismatch", workerOutput({ stage: "identity-mismatch", serviceUser: "mismatch", reads: {} }), "stopped-at-identity"],
      ["connect failed", workerOutput({ stage: "connect", connected: false, serviceUser: "not_attempted", reads: {} }),
        "stopped-before-reads"],
      ["timeout", { workerError: "timeout" }, "worker-error"],
    ];
    for (const [name, output, outcome] of cases) {
      freshServerStart();
      const route = loadRoute(entra, { overrides: READS, worker: () => output });
      const response = await route.post(post({ adminHost: host, stage: "admin-reads", token: await apiToken(entra) }));
      assert.deepEqual([response.status, (await response.json()).readsOutcome], [200, outcome], name);
    }
  } finally { await entra.close(); }
});

// The browser helper: the Client Tenant Connection's MSAL client is a stub that records every call.
async function loadBrowser({ env: extraEnv = {}, origin = "http://localhost:3000", account, silent, server } = {}) {
  const { CacheLookupPolicy } = await import("@azure/msal-browser");
  const calls = [];
  const requests = [];
  const refuse = name => () => { calls.push(name); throw new Error(`${name} must never be called`); };
  const active = account === undefined ? { homeAccountId: `${operator}.${tenant}`, localAccountId: operator, username: upn,
    idTokenClaims: { oid: operator, tid: tenant } } : account;
  const msalInstance = { getActiveAccount: () => active,
    acquireTokenSilent: async request => { calls.push("acquireTokenSilent"); requests.push(request);
      return silent ? silent(request) : { accessToken: "browser-api-token", tenantId: tenant, account: active }; },
    acquireTokenPopup: refuse("acquireTokenPopup"), acquireTokenRedirect: refuse("acquireTokenRedirect"),
    ssoSilent: refuse("ssoSilent"), loginPopup: refuse("loginPopup"), loginRedirect: refuse("loginRedirect") };
  const fetches = [];
  const fetch = async (url, init) => { fetches.push({ url, ...init, body: JSON.parse(init.body) });
    return server ?? { status: 200, json: async () => ({ stage: "obo-token-validated", auth: { outcome: "verified" } }) }; };
  const run = vm.compileFunction(compile("../lib/entra-final-config.ts"),
    ["exports", "require", "process", "console", "window", "document", "fetch"]);
  const exports = {};
  run(exports, name => name === "./entra-graph-collection" ? {} : name === "@/lib/msal" ? { msalInstance } : name === "@azure/msal-browser"
    ? { CacheLookupPolicy, InteractionRequiredAuthError: class extends Error {}, LogLevel: { Error: 0 },
      PublicClientApplication: class {} } : require(name),
  { env: { NODE_ENV: "development", NEXT_PUBLIC_SHAREPOINT_OBO_DIAGNOSTIC: "1", NEXT_PUBLIC_SHAREPOINT_CLIENT_ID: spClient,
    ...extraEnv } }, console, { location: { origin } }, {}, fetch);
  return { helper: exports, calls, requests, fetches,
    run: (stage = "token-check", adminHost = host) => exports.runSharePointOboDiagnostic(tenant, upn, adminHost, stage) };
}

test("browser: default off, refresh token only, no window or frame, reconnect on failure, token never returned", async () => {
  const disabled = "The SharePoint On-Behalf-Of diagnostic is disabled.";
  for (const options of [{ env: { NEXT_PUBLIC_SHAREPOINT_OBO_DIAGNOSTIC: undefined } },
    { env: { NEXT_PUBLIC_SHAREPOINT_CLIENT_ID: undefined } }, { env: { NEXT_PUBLIC_SHAREPOINT_CLIENT_ID: "not-a-guid" } },
    { env: { NODE_ENV: "production" } }, { origin: "http://127.0.0.1:3000" }]) {
    const b = await loadBrowser(options);
    assert.deepEqual([plain(await b.run()), b.calls, b.fetches.length], [{ detail: disabled }, [], 0], JSON.stringify(options));
  }
  const noReads = await loadBrowser();
  assert.deepEqual([(await noReads.run("admin-reads")).detail, (await noReads.run("other")).detail, noReads.calls],
    [disabled, disabled, []]);
  assert.equal(noReads.helper.localSharePointOboReadsEnabled(), false);
  assert.equal((await loadBrowser({ env: { NEXT_PUBLIC_SHAREPOINT_OBO_READS: "1" } })).helper.localSharePointOboReadsEnabled(), true);
  const badHost = await loadBrowser();
  assert.match((await badHost.run("token-check", "contoso.sharepoint.com")).detail, /admin host/);
  for (const account of [null, { homeAccountId: "h", localAccountId: operator, username: upn, idTokenClaims: { oid: operator,
    tid: otherTenant } }, { homeAccountId: "h", localAccountId: operator, username: "other@example.invalid",
    idTokenClaims: { oid: operator, tid: tenant } }]) {
    const b = await loadBrowser({ account });
    const result = await b.run();
    assert.match(result.detail, /Reconnect the Client Tenant Connection/);
    assert.deepEqual([b.calls, b.fetches.length], [[], 0]);
  }
  // Success: one silent request for exactly the API scope, from the cached refresh token only, nothing stored.
  const ok = await loadBrowser({ server: { status: 200, json: async () => ({ stage: "obo-token-validated", auth: { outcome: "verified" } }) } });
  const result = await ok.run();
  assert.deepEqual(plain(result), { httpStatus: 200, stage: "obo-token-validated", auth: { outcome: "verified" } });
  assert.deepEqual(ok.calls, ["acquireTokenSilent"]);
  assert.deepEqual(Object.keys(ok.requests[0]).sort(), ["account", "authority", "cacheLookupPolicy", "scopes", "storeInCache"]);
  assert.deepEqual([ok.requests[0].authority, ok.requests[0].scopes, ok.requests[0].cacheLookupPolicy,
    plain(ok.requests[0].storeInCache)], [`https://login.microsoftonline.com/${tenant}`, [`api://${spClient}/${SCOPE}`], 3,
    { accessToken: false, idToken: false, refreshToken: false }]);
  assert.equal(ok.fetches.length, 1);
  const sent = ok.fetches[0];
  assert.deepEqual([sent.url, sent.method, sent.redirect, sent.credentials, sent.cache, plain(sent.headers), sent.body],
    ["/api/m365/sharepoint/obo-diagnostic", "POST", "error", "same-origin", "no-store", { "Content-Type": "application/json",
      "X-SharePoint-Selected-Tenant": tenant, "X-SharePoint-Selected-Operator": operator },
    { adminHost: host, stage: "token-check", token: "browser-api-token" }]);
  assert.equal(JSON.stringify(result).includes("browser-api-token"), false);
  const reads = await loadBrowser({ env: { NEXT_PUBLIC_SHAREPOINT_OBO_READS: "1" } });
  await reads.run("admin-reads");
  assert.equal(reads.fetches[0].body.stage, "admin-reads");
  // Silent acquisition fails: stop, ask for a reconnect, report only the error class and AADSTS code.
  for (const [failure, aadsts] of [[{ errorCode: "interaction_required", subError: "",
    errorMessage: `AADSTS50076: ${upn} must use multifactor. Trace ID: trace-value` }, "AADSTS50076"],
  [{ errorCode: "invalid_grant", subError: "consent_required", errorMessage: "AADSTS65001: not consented" }, "AADSTS65001"],
  [{ errorCode: "no_tokens_found" }, null], [new Error("network down"), null]]) {
    const b = await loadBrowser({ silent: () => { throw failure; } });
    const out = plain(await b.run());
    assert.match(out.detail, /Reconnect the Client Tenant Connection/);
    assert.equal(out.aadsts, aadsts);
    assert.deepEqual([b.calls, b.fetches.length], [["acquireTokenSilent"], 0]);
    assert.equal(JSON.stringify(out).includes("trace-value") || JSON.stringify(out).includes(upn), false);
  }
  // A token for another account or tenant is never sent.
  for (const silent of [() => ({ accessToken: "t", tenantId: otherTenant, account: { homeAccountId: `${operator}.${tenant}` } }),
    () => ({ accessToken: "t", tenantId: tenant, account: { homeAccountId: "someone-else" } })]) {
    const b = await loadBrowser({ silent });
    assert.match((await b.run()).detail, /different account or tenant/);
    assert.equal(b.fetches.length, 0);
  }
});

// ─── The hidden site list validation stage (offline preparation, 2026-12-16) ───────────────────────────────────────
const VALIDATION = { SHAREPOINT_SITE_LIST_VALIDATION: "1" };

test("site list validation: its own switch, never with another stage or the reads switch; refusals use nothing", async () => {
  freshServerStart();
  const entra = await mockEntra();
  try {
    const token = await apiToken(entra);
    const body = stage => ({ adminHost: host, stage, token });
    const outcome = async (stage, overrides) => {
      const response = await loadRoute(entra, { overrides }).post(post(body(stage)));
      return [response.status, plain((await response.json()).checks ?? null)];
    };
    assert.deepEqual(await outcome("site-list-validation"), [403, { validationEnabled: false, readsDisabled: true }]);
    assert.deepEqual(await outcome("site-list-validation", { ...VALIDATION, ...READS }),
      [403, { validationEnabled: true, readsDisabled: false }]);
    assert.deepEqual(await outcome("token-check", VALIDATION), [403, { validationDisabled: false }]);
    assert.deepEqual(await outcome("admin-reads", { ...VALIDATION, ...READS }), [403, { validationDisabled: false }]);
    // The On-Behalf-Of diagnostic switch is still required, and normal collection must be off in the same run.
    assert.deepEqual(await outcome("site-list-validation", { ...VALIDATION, SHAREPOINT_OBO_DIAGNOSTIC: undefined }), [404, null]);
    const collecting = await outcome("site-list-validation", { ...VALIDATION, SHAREPOINT_COLLECTION_ENABLED: "1" });
    assert.deepEqual([collecting[0], collecting[1].collectionDisabled], [503, false]);
    assert.deepEqual([globalThis[OBO_STATE]?.readsAttempted ?? false, entra.state.keyRequests, entra.state.requests.length],
      [false, 0, 0]);
  } finally { await entra.close(); }
});

test("site list validation: once per server start, its own fixed worker job, counts only in the response and the log",
  async () => {
    freshServerStart();
    const entra = await mockEntra();
    try {
      const sp = spToken();
      entra.state.respond = async () => [200, oboResponse({ access_token: sp, refresh_token: "refresh-secret" })];
      const route = loadRoute(entra, { overrides: VALIDATION });
      const token = await apiToken(entra);
      const response = await route.post(post({ adminHost: host, stage: "site-list-validation", token }));
      const result = await response.json();
      assert.deepEqual([response.status, result.stage, result.outcome, result.auth.outcome, result.auth.stageRequested,
        result.auth.powerShellReached], [200, "site-list-validation-finished", "list-read", "verified", "site-list-validation", true]);
      // The validation worker only, with the released token on its job; the administrative reads worker never runs.
      assert.deepEqual([route.siteListCalls.map(job => ({ ...job })), route.workerCalls.length],
        [[{ token: sp, adminUrl: `https://${host}`, upn }], 0]);
      assert.deepEqual([result.validation.items.kept, result.validation.join.matchedByUrl, result.validation.reference.status],
        [1, 1, "not-configured"]);
      assert.deepEqual(logEntries(route.logs, "sharepoint-site-list-validation").map(entry => entry.outcome), ["list-read"]);
      assertNoSecrets(JSON.stringify(result) + route.logs.join("\n"),
        [token, sp, "refresh-secret", "drop-site", "Drop Person", "fabrikam"]);
      // The attempt is shared with the administrative reads: a second request is refused before anything is validated.
      assert.equal(globalThis[OBO_STATE].readsAttempted, true);
      const again = await loadRoute(entra, { overrides: VALIDATION })
        .post(post({ adminHost: host, stage: "site-list-validation", token: await apiToken(entra) }));
      assert.deepEqual([again.status, entra.state.requests.length, route.siteListCalls.length], [409, 1, 1]);

      // A refusal at the exchange stops before PowerShell, and still uses the attempt.
      freshServerStart();
      entra.state.respond = async () => [400, { error: "invalid_grant", error_description: "AADSTS65001: x" }];
      const refused = loadRoute(entra, { overrides: VALIDATION });
      const stopped = await refused.post(post({ adminHost: host, stage: "site-list-validation", token: await apiToken(entra) }));
      const stoppedBody = await stopped.json();
      assert.deepEqual([stopped.status, stoppedBody.stage, stoppedBody.auth.powerShellReached, refused.siteListCalls.length,
        logEntries(refused.logs, "sharepoint-site-list-validation").length, globalThis[OBO_STATE].readsAttempted],
      [403, "obo-rejected", false, 0, 0, true]);
    } finally { await entra.close(); }
  });

test("site list validation: worker outcomes are reported as findings", async () => {
  const entra = await mockEntra();
  try {
    for (const [name, output, outcome] of [
      ["identity mismatch", siteListOutput({ stage: "identity-mismatch", serviceUser: "mismatch", schema: null, items: null,
        activeSites: null }), "stopped-at-identity"],
      ["list missing", siteListOutput({ schema: { status: "failed", fields: {}, failure: { class: "failed", httpStatus: 404,
        types: ["System.Net.Http.HttpRequestException"] } }, items: { status: "not_attempted", reason: "schema-unavailable",
        records: [] } }), "list-definition-not-read"],
      ["items denied", siteListOutput({ items: { status: "failed", records: [], failure: { class: "access_denied",
        httpStatus: 403, types: [] } } }), "list-items-not-read"],
      ["timeout", { workerError: "timeout" }, "worker-error"]]) {
      freshServerStart();
      const route = loadRoute(entra, { overrides: VALIDATION, siteListWorker: () => output });
      const response = await route.post(post({ adminHost: host, stage: "site-list-validation", token: await apiToken(entra) }));
      assert.deepEqual([response.status, (await response.json()).outcome], [200, outcome], name);
    }
  } finally { await entra.close(); }
});

test("browser: the site list validation has its own switch and posts its own stage", async () => {
  const off = await loadBrowser({ env: { NEXT_PUBLIC_SHAREPOINT_OBO_READS: "1" } });
  assert.deepEqual([(await off.run("site-list-validation")).detail, off.calls, off.helper.localSharePointSiteListValidationEnabled()],
    ["The SharePoint On-Behalf-Of diagnostic is disabled.", [], false]);
  const on = await loadBrowser({ env: { NEXT_PUBLIC_SHAREPOINT_SITE_LIST_VALIDATION: "1" } });
  assert.equal(on.helper.localSharePointSiteListValidationEnabled(), true);
  await on.run("site-list-validation");
  assert.deepEqual([on.calls, on.fetches.length, on.fetches[0].url, on.fetches[0].body.stage],
    [["acquireTokenSilent"], 1, "/api/m365/sharepoint/obo-diagnostic", "site-list-validation"]);
  // Its switch alone exposes nothing without the On-Behalf-Of diagnostic switch.
  const alone = await loadBrowser({ env: { NEXT_PUBLIC_SHAREPOINT_OBO_DIAGNOSTIC: undefined,
    NEXT_PUBLIC_SHAREPOINT_SITE_LIST_VALIDATION: "1" } });
  assert.equal(alone.helper.localSharePointSiteListValidationEnabled(), false);
});
