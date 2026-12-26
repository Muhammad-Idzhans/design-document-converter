import "./offline.mjs";
import test from "node:test";
import assert from "node:assert/strict";
import child from "node:child_process";
import crypto from "node:crypto";
import fs from "node:fs";
import http from "node:http";
import os from "node:os";
import path from "node:path";
import util from "node:util";
import vm from "node:vm";
import zlib from "node:zlib";
import ts from "typescript";
import { createRequire } from "node:module";
import { runtimeModule } from "./m365-runtime.mjs";

const require = createRequire(import.meta.url);
const { SignJWT } = require("jose");

// SharePoint & OneDrive on the hosted Azure Test frontend. Synthetic identifiers and a throwaway certificate made here;
// PowerShell is a recording stub, except where a test says otherwise. Nothing contacts Microsoft or SharePoint.
const tenant = "11111111-1111-1111-1111-111111111111";
const operator = "22222222-2222-2222-2222-222222222222";
const other = "99999999-9999-9999-9999-999999999999";
const pilot = "77777777-7777-7777-7777-777777777777";
const armClient = "33333333-3333-3333-3333-333333333333";
const spClient = "55555555-5555-5555-5555-555555555555";
const host = "contoso-admin.sharepoint.com";
const upn = "operator@example.invalid";
const site = "test.example.invalid";
const captured = "2026-12-25T00:00:00.000Z";
const verified = { tenant, operator, upn };
const HOSTED = { NODE_ENV: "production", M365_HOSTED_COLLECTION: "1", M365_STAGE_C: "1", WEBSITE_HOSTNAME: site,
  NEXTAUTH_URL: `https://${site}`, SHAREPOINT_COLLECTION_ENABLED: "1", SHAREPOINT_HOSTED_CERTIFICATE: "1",
  M365_ALLOWED_TENANTS: tenant, SHAREPOINT_ADMIN_HOSTS: `${tenant}=${host}`,
  // The local pilot's settings: never used on the hosted site.
  EXCHANGE_PROBE_TENANT_ID: pilot, EXCHANGE_PROBE_OPERATOR_ID: other, EXCHANGE_PROBE_OPERATOR_UPN: "setting@example.invalid",
  SHAREPOINT_PROBE_ADMIN_HOST: "pilot-offline-admin.sharepoint.com", SHAREPOINT_CLIENT_ID: spClient, NEXT_PUBLIC_SHAREPOINT_CLIENT_ID: spClient,
  NEXT_PUBLIC_AZURE_CLIENT_ID: armClient, SHAREPOINT_CLIENT_CERT_THUMBPRINT: "AB".repeat(20) };
// The hosted signing key is added below (certificate.setting), after the throwaway certificate exists.
const LOCAL = { NODE_ENV: "development", NEXTAUTH_URL: "http://localhost:3000", M365_HOSTED_COLLECTION: undefined,
  WEBSITE_HOSTNAME: undefined, M365_ALLOWED_TENANTS: undefined, SHAREPOINT_ADMIN_HOSTS: undefined,
  EXCHANGE_PROBE_TENANT_ID: tenant, SHAREPOINT_PROBE_ADMIN_HOST: host };
const SHELL = { executable: "/runtime/pwsh/pwsh", args: script => ["-Fixed", "-EncodedCommand", script],
  options: { cwd: "/private", killSignal: "SIGKILL", env: { HOME: "/private" } } };
const now = () => Math.floor(Date.now() / 1000);
const b64 = value => Buffer.from(JSON.stringify(value)).toString("base64url");
const token = (exp = now() + 3600) => `${b64({ alg: "RS256", typ: "JWT" })}.${b64({ aud: host, exp })}.c2lnbmF0dXJl`;
const decode = call => Buffer.from(call.args.at(-1), "base64").toString("utf16le");
const compiled = new Map();
const compile = file => {
  if (!compiled.has(file)) compiled.set(file, ts.transpileModule(fs.readFileSync(new URL(file, import.meta.url), "utf8"),
    { compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022 } }).outputText);
  return compiled.get(file);
};

function load({ env = {}, platform = "linux", respond = () => ({}), refuse, graph = [], worker } = {}) {
  const calls = { execs: [], jobs: [], turns: 0, logs: [], graph: [] };
  delete globalThis[Symbol.for("document-generator.sharepoint-obo.state")];
  const processStub = { env: { ...HOSTED, ...env }, platform };
  // Microsoft Graph answers for the tenant of the token; everything else can only be the local stand-in for Entra.
  const fetchStub = async (url, init) => {
    if (!String(url).startsWith("https://graph.microsoft.com/")) return fetch(url, init);
    calls.graph.push([url, init.headers.Authorization]);
    const answer = graph.find(item => init.headers.Authorization === `Bearer ${item.graphToken}`);
    if (!answer) return Response.json({ error: { code: "InvalidAuthenticationToken" } }, { status: 401 });
    return Response.json({ value: [{ id: answer.tenant, verifiedDomains: answer.domains.map(name => ({ name })) }] });
  };
  const evaluate = (file, resolve) => {
    const exports = {};
    vm.compileFunction(compile(file), ["exports", "require", "process", "console", "Buffer", "fetch"])(exports, resolve,
      processStub, { warn: line => calls.logs.push(String(line)) }, Buffer, fetchStub);
    return exports;
  };
  const { HostedWorkerError } = evaluate("../app/api/m365/hosted-worker.ts", require);
  const modules = {
    "../runtime": runtimeModule(processStub),
    "../teams/collector": { teamsPowerShellPath: () => "C:\\pwsh.exe" },
    "../hosted-worker": worker ?? { HostedWorkerError, withHostedPowerShell: async run => {
      calls.turns += 1;
      if (refuse) throw new HostedWorkerError(refuse);
      return run(SHELL);
    } },
    "node:child_process": { execFile: worker?.execFile ?? ((file, args, options, callback) => {
      calls.execs.push({ file, args, options });
      return { stdin: { on() {}, end(data) {
        calls.jobs.push(JSON.parse(data));
        setImmediate(() => callback(null, JSON.stringify(respond(JSON.parse(data)))));
      } } };
    }) },
  };
  const resolve = name => modules[name] ?? require(name);
  for (const name of ["diagnostic", "admin-auth", "obo-auth", "collector"]) {
    modules[`./${name}`] = evaluate(`../app/api/m365/sharepoint/${name}.ts`, resolve);
  }
  return { calls, process: processStub, admin: modules["./admin-auth"], obo: modules["./obo-auth"], collector: modules["./collector"],
    diagnostic: modules["./diagnostic"] };
}

// A minimal self-signed X.509 certificate and the app setting made of it, so that no key file is needed in the repository.
function throwawayCertificate({ from = -1, days = 30, type = "rsa", options = { modulusLength: 2048 } } = {}) {
  const { privateKey, publicKey } = crypto.generateKeyPairSync(type, options);
  const der = (tag, ...parts) => {
    const body = Buffer.concat(parts);
    const length = body.length < 128 ? [body.length] : body.length < 256 ? [0x81, body.length]
      : [0x82, body.length >> 8, body.length & 255];
    return Buffer.concat([Buffer.from([tag, ...length]), body]);
  };
  const algorithm = Buffer.from("300d06092a864886f70d01010b0500", "hex");
  const name = der(0x30, der(0x31, der(0x30, Buffer.from("0603550403", "hex"), der(0x0c, Buffer.from("throwaway")))));
  const time = day => der(0x17, Buffer.from(new Date(Date.now() + day * 86_400_000).toISOString().replace(/^20|[-:T]|\.\d+/g, "")));
  const body = der(0x30, der(0x02, Buffer.from([1])), algorithm, name, der(0x30, time(from), time(days)), name,
    publicKey.export({ type: "spki", format: "der" }));
  const raw = der(0x30, body, algorithm, der(0x03, Buffer.from([0]), crypto.sign("sha256", body, privateKey)));
  const pkcs8 = privateKey.export({ type: "pkcs8", format: "der" });
  return { raw, pkcs8, publicKey, privateKey, thumbprint: crypto.createHash("sha1").update(raw).digest("hex").toUpperCase(),
    setting: `${raw.toString("base64")}.${pkcs8.toString("base64")}` };
}
const certificate = throwawayCertificate();
HOSTED.SHAREPOINT_HOSTED_CERTIFICATE_KEY = certificate.setting;

// Pieces of the private key, in the forms in which it could leak.
const secrets = ({ setting, pkcs8, privateKey }) => {
  const { d, p } = privateKey.export({ format: "jwk" });
  const text = pkcs8.toString("base64");
  return [setting.slice(0, 60), text.slice(0, 60), text.slice(200, 260), text.slice(-60), pkcs8.toString("hex").slice(100, 160), d, p,
    Buffer.from(d, "base64url").toString("hex")];
};
function assertNoKey(what, holder = certificate) {
  const seen = typeof what === "string" ? what : JSON.stringify(what);
  for (const piece of secrets(holder)) assert.equal(seen.includes(piece), false, "key material found");
  assert.equal(seen.includes("PRIVATE KEY"), false);
}

const failed = checks => Object.entries(checks).filter(([, value]) => !value).map(([name]) => name);

test("hosted collection needs the full hosted configuration; local development still works", () => {
  const { obo } = load();
  assert.equal(obo.sharePointCollectionEnabled(), true);
  const { checks, config } = obo.sharePointOboConfiguration("collection", verified);
  assert.deepEqual(failed(checks), []);
  assert.deepEqual([config.tenant, config.operator, config.upn], [tenant, operator, upn]);
  for (const options of [{ env: { SHAREPOINT_COLLECTION_ENABLED: undefined } }, { env: { M365_HOSTED_COLLECTION: undefined } },
    { env: { M365_STAGE_C: undefined } }, { env: { NODE_ENV: "test" } }, { platform: "win32" },
    { env: { WEBSITE_HOSTNAME: undefined } }, { env: { NEXTAUTH_URL: "https://elsewhere.example.invalid" } },
    { env: { DISABLE_AUTH: "true" } }, { env: { NEXT_PUBLIC_DISABLE_AUTH: "true" } }]) {
    const refused = load(options).obo;
    assert.equal(refused.sharePointCollectionEnabled(), false, JSON.stringify(options));
    assert.equal(refused.sharePointOboConfiguration("collection", verified).config, null, JSON.stringify(options));
  }
  const local = load({ env: LOCAL, platform: "win32" }).obo;
  assert.equal(local.sharePointCollectionEnabled(), true);
  assert.equal(local.sharePointOboConfiguration("collection").config.operator, other);
  assert.equal("hostedCertificateEnabled" in local.sharePointOboConfiguration("collection").checks, false);
});

test("hosted configuration takes the operator only from the verified connection and needs the certificate switch", () => {
  const { obo } = load();
  assert.deepEqual(failed(obo.sharePointOboConfiguration("collection").checks),
    ["approvedIdentityConfigured", "approvedAdminHostConfigured", "verifiedConnectionMatches"]);
  for (const tenantId of [other, pilot]) {
    const result = obo.sharePointOboConfiguration("collection", { ...verified, tenant: tenantId });
    assert.deepEqual([result.checks.approvedIdentityConfigured, result.checks.verifiedConnectionMatches, result.config],
      [false, false, null]);
  }
  for (const value of [undefined, "true", "0"]) {
    const result = load({ env: { SHAREPOINT_HOSTED_CERTIFICATE: value } }).obo.sharePointOboConfiguration("collection", verified);
    assert.deepEqual([failed(result.checks), result.config], [["hostedCertificateEnabled"], null]);
  }
});

test("every SharePoint diagnostic stays off in the hosted runtime", () => {
  const { obo, admin, diagnostic } = load({ env: { SHAREPOINT_OBO_DIAGNOSTIC: "1", SHAREPOINT_OBO_READS: "1",
    SHAREPOINT_ADMIN_DIAGNOSTIC: "1", SHAREPOINT_ADMIN_POPUP_DIAGNOSTIC: "1", SHAREPOINT_ADMIN_READS: "1",
    SHAREPOINT_ACCESS_DIAGNOSTIC: "1" } });
  assert.deepEqual([obo.sharePointOboDiagnosticEnabled(), obo.sharePointOboReadsEnabled(), admin.sharePointAdminDiagnosticEnabled(),
    admin.sharePointAdminReadsEnabled(), admin.sharePointAdminStageBEnabled(), diagnostic.sharePointDiagnosticEnabled()],
  Array(6).fill(false));
  assert.equal(obo.sharePointOboConfiguration().config, null);
  assert.equal(obo.sharePointOboConfiguration("collection", verified).config, null);
});

const LOGIN = "https://login.example.invalid/token";
const sign = (loaded, thumbprint = certificate.thumbprint) =>
  loaded.admin.signClientAssertion({ clientId: spClient, thumbprint }, LOGIN, now());

test("hosted signer: Microsoft's PS256 assertion is signed inside this process, without PowerShell or a file", async () => {
  const run = load();
  const signed = await sign(run);
  assert.equal(signed.failure, null);
  const [header, payload, signature] = signed.assertion.split(".");
  const read = part => JSON.parse(Buffer.from(part, "base64url").toString("utf8"));
  assert.deepEqual(read(header), { alg: "PS256", typ: "JWT",
    "x5t#S256": crypto.createHash("sha256").update(certificate.raw).digest("base64url") });
  const { jti, nbf, iat, exp, ...claims } = read(payload);
  assert.deepEqual(claims, { aud: LOGIN, iss: spClient, sub: spClient });
  assert.match(jti, /^[0-9a-f-]{36}$/);
  assert.deepEqual([iat - nbf, exp - nbf], [0, 300]);
  assert.equal(crypto.verify("sha256", Buffer.from(`${header}.${payload}`), { key: certificate.publicKey, saltLength: 32,
    padding: crypto.constants.RSA_PKCS1_PSS_PADDING }, Buffer.from(signature, "base64url")), true);
  assert.deepEqual([run.calls.turns, run.calls.execs.length, run.calls.logs], [0, 0, []]);
  assertNoKey(signed);
  // The gate still compares the certificate with the approved configuration.
  assert.equal((await sign(run, "CD".repeat(20))).failure, "certificate-thumbprint-mismatch");
  // The thumbprint setting belongs to local Windows and is not used here.
  for (const value of [undefined, "CD".repeat(20)]) {
    const { config } = load({ env: { SHAREPOINT_CLIENT_CERT_THUMBPRINT: value } }).obo.sharePointOboConfiguration("collection", verified);
    assert.equal(config.thumbprint, certificate.thumbprint);
    assertNoKey(config);
  }
  // The file-based signer is gone: an App Service certificate would be shared with Production.
  assert.equal("SHAREPOINT_HOSTED_SIGNER_SCRIPT" in run.admin, false);
  assert.equal(fs.readFileSync(new URL("../app/api/m365/sharepoint/admin-auth.ts", import.meta.url), "utf8").includes("/var/ssl"), false);
});

test("every unusable hosted key is refused with a fixed reason before anything is contacted", async () => {
  const other = throwawayCertificate();
  const [cert, key] = certificate.setting.split(".");
  const ec = throwawayCertificate({ type: "ec", options: { namedCurve: "P-256" } });
  const pem = certificate.privateKey.export({ type: "pkcs8", format: "pem" });
  const cases = [
    ["missing", undefined, "hosted-key-missing"], ["empty", "  ", "hosted-key-missing"],
    ["certificate only", cert, "hosted-key-malformed"], ["key only", `.${key}`, "hosted-key-malformed"],
    ["no key", `${cert}.`, "hosted-key-malformed"], ["three parts", `${certificate.setting}.${key}`, "hosted-key-malformed"],
    ["swapped", `${key}.${cert}`, "hosted-key-malformed"], ["cut off", certificate.setting.slice(0, -40), "hosted-key-malformed"],
    ["line break inside", `${cert.slice(0, 64)}\n${cert.slice(64)}.${key}`, "hosted-key-malformed"],
    ["quoted", `"${certificate.setting}"`, "hosted-key-malformed"], ["PEM", pem, "hosted-key-malformed"],
    ["base64url", certificate.setting.replaceAll("+", "-").replaceAll("/", "_").replaceAll("=", ""), "hosted-key-malformed"],
    ["encrypted key", `${cert}.${certificate.privateKey.export({ type: "pkcs8", format: "der", cipher: "aes-256-cbc",
      passphrase: "synthetic" }).toString("base64")}`, "hosted-key-malformed"],
    ["data after the certificate", `${Buffer.concat([certificate.raw, Buffer.alloc(3)]).toString("base64")}.${key}`, "hosted-key-malformed"],
    ["too large", `${cert}.${"A".repeat(16_384)}`, "hosted-key-malformed"],
    ["another key", `${cert}.${other.setting.split(".")[1]}`, "hosted-key-mismatch"],
    ["another type of key", `${cert}.${ec.setting.split(".")[1]}`, "hosted-key-mismatch"],
    ["not RSA", ec.setting, "certificate-key-unsupported"],
    ["RSA 1024", throwawayCertificate({ options: { modulusLength: 1024 } }).setting, "certificate-key-unsupported"],
    ["expired", throwawayCertificate({ from: -30, days: -1 }).setting, "certificate-expired"],
    ["not yet valid", throwawayCertificate({ from: 1 }).setting, "certificate-not-yet-valid"],
    ["over 90 days", throwawayCertificate({ days: 90 }).setting, "certificate-validity-too-long"],
  ];
  for (const [name, value, reason] of cases) {
    // Without a listed admin host, Microsoft Graph would be the first thing contacted.
    const run = load({ env: { SHAREPOINT_HOSTED_CERTIFICATE_KEY: value, SHAREPOINT_ADMIN_HOSTS: undefined } });
    const { checks, config } = await run.obo.sharePointCollectionConfiguration(verified, "graph-token", new AbortController().signal);
    assert.deepEqual([failed(checks), config], [["approvedAdminHostConfigured", "hostedCertificateUsable"], null], name);
    assert.deepEqual(run.calls.logs, [`[sharepoint-hosted-certificate] {"outcome":"refused","reason":"${reason}"}`], name);
    assert.deepEqual({ ...await sign(run) }, { assertion: null, failure: reason }, name);
    assert.deepEqual([run.calls.graph.length, run.calls.turns, run.calls.execs.length], [0, 0, 0], name);
    assertNoKey(run.calls.logs);
  }
  // Up to 90 days is accepted, and so is white space around the pasted value.
  for (const value of [throwawayCertificate({ days: 88.9 }).setting, ` ${certificate.setting}\r\n`]) {
    assert.deepEqual(failed(load({ env: { SHAREPOINT_HOSTED_CERTIFICATE_KEY: value } }).obo
      .sharePointOboConfiguration("collection", verified).checks), []);
  }
});

test("the key alone turns nothing on, and outside the hosted runtime it is ignored", async () => {
  for (const env of [{ SHAREPOINT_HOSTED_CERTIFICATE: undefined }, { SHAREPOINT_HOSTED_CERTIFICATE: "true" }]) {
    const run = load({ env });
    assert.deepEqual({ ...await sign(run) }, { assertion: null, failure: "hosted-certificate-not-enabled" });
    assert.deepEqual({ ...run.admin.hostedSigningCertificate() }, { thumbprint: "", failure: "hosted-certificate-not-enabled" });
    assert.equal(run.obo.sharePointOboConfiguration("collection", verified).config, null);
    assert.deepEqual([run.calls.turns, run.calls.execs.length, run.calls.logs], [0, 0, []]);
  }
  for (const options of [{ env: { M365_HOSTED_COLLECTION: undefined } }, { env: LOCAL, platform: "win32" }]) {
    assert.equal(load(options).admin.hostedSigningCertificate().failure, "hosted-certificate-not-enabled");
  }
  // Local Windows: always its own signer and certificate store, and still no exportable key.
  const local = load({ env: LOCAL, platform: "win32", respond: () => ({ status: "signed", failure: null, keyExportable: true,
    certificate: certificate.raw.toString("base64"), assertion: "a.b.c" }) });
  assert.equal(local.obo.sharePointOboConfiguration("collection").config.thumbprint, "AB".repeat(20));
  assert.equal((await sign(local)).failure, "certificate-key-exportable");
  assert.deepEqual([local.calls.turns, local.calls.execs.length], [0, 1]);
  assert.equal(decode(local.calls.execs[0]), local.admin.SHAREPOINT_ASSERTION_SIGNER_SCRIPT);
  assertNoKey(local.calls);
  // The local signer script is exactly the one validated on Windows.
  assert.equal(crypto.createHash("sha256").update(local.admin.SHAREPOINT_ASSERTION_SIGNER_SCRIPT).digest("hex"),
    "47deaad11414f190480507b8fd89dea7c6ae52f042831ad698828e22c6e4119b");
});

test("only the signer reads the key setting, and nothing that reaches a browser imports it", () => {
  const root = new URL("../", import.meta.url);
  const files = ["app", "lib", "components", "hooks", "contexts", "types"].filter(folder => fs.existsSync(new URL(folder, root)))
    .flatMap(folder => fs.readdirSync(new URL(folder, root), { recursive: true }).map(name => `${folder}/${name.replaceAll("\\", "/")}`))
    .filter(name => /\.(ts|tsx|js|jsx|mjs)$/.test(name));
  const text = name => fs.readFileSync(new URL(name, root), "utf8");
  assert.deepEqual(files.filter(name => text(name).includes("SHAREPOINT_HOSTED_CERTIFICATE_KEY")), ["app/api/m365/sharepoint/admin-auth.ts"]);
  const importers = files.filter(name => /from "[^"]*(admin-auth|obo-auth)"|import\("[^"]*(admin-auth|obo-auth)"\)/.test(text(name)));
  assert.ok(importers.length > 0);
  for (const name of importers) assert.match(name, /^app\/api\//);
  assert.equal(/\benv\s*:/.test(text("next.config.ts")), false);
});

test("hosted worker: the fixed launcher with the hosted shell; the token goes in once, on stdin only", async () => {
  const { calls, collector } = load({ respond: job => ({ stage: "complete", runtime: "Core 7.6.11", moduleVersion: "3.5.0",
    commandAllowlist: "verified", connected: true, serviceUser: "matched", responses: Object.fromEntries(job.commands.map(command =>
      [command, { status: "empty", records: [], truncated: false, unexpected: [] }])), readFailures: {}, disconnected: true }) });
  const secret = token();
  const release = task => task(secret, { tenant, operator, upn, adminUrl: `https://${host}` });
  const signal = new AbortController().signal;
  const reads = await collector.collectSharePoint(release, ["sharepoint:deleted-sites"], captured, undefined, signal);
  assert.deepEqual(Object.keys(reads.responses), ["Get-PnPTenantDeletedSite"]);
  assert.equal(calls.turns, 1);
  const [call] = calls.execs;
  assert.equal(call.file, SHELL.executable);
  assert.equal(decode(call), collector.SHAREPOINT_COLLECTOR_LAUNCHER);
  assert.deepEqual({ ...call.options, signal: null }, { ...SHELL.options, signal: null, timeout: 180_000,
    maxBuffer: 7 * 1024 * 1024 + 64 * 1024 });
  assert.equal(call.options.signal, signal);
  assert.deepEqual(calls.jobs, [{ token: secret, adminUrl: `https://${host}`, upn, commands: ["Get-PnPTenantDeletedSite"] }]);
  assert.equal(JSON.stringify(calls.execs).includes(secret) || calls.logs.join("").includes(secret), false);
});

test("a hosted server that cannot run a worker answers 503, never empty or denied, and starts nothing", async () => {
  const release = value => task => task(value, { tenant, operator, upn, adminUrl: `https://${host}` });
  for (const [refuse, message] of [["low-memory", /low on memory/], ["runtime-unavailable", /runtime is not available/]]) {
    const { calls, collector } = load({ refuse });
    await assert.rejects(collector.collectSharePoint(release(token()), ["sharepoint:sharing"], captured),
      error => error instanceof collector.SharePointCollectionError && error.status === 503 && message.test(error.message));
    assert.equal(calls.execs.length, 0);
  }
  // A token that could expire during the run (after a long wait for a turn) is not used.
  for (const value of [token(now() + 170), "not-a-token"]) {
    const { calls, collector } = load();
    await assert.rejects(collector.collectSharePoint(release(value), ["sharepoint:sharing"], captured), { status: 503 });
    assert.equal(calls.execs.length, 0);
    assert.equal(calls.logs.join("").includes(value), false);
  }
});

// Two client tenants: each with its own operator, SharePoint name, Graph token and Microsoft signing key.
const party = (digit, name) => {
  const id = `${digit.repeat(8)}-${digit.repeat(4)}-4${digit.repeat(3)}-8${digit.repeat(3)}-`;
  return { tenant: id + digit.repeat(12), operator: id + "0".repeat(11) + "1", upn: `operator@${name}.example.invalid`,
    domains: [`${name}.example.invalid`, `${name}.onmicrosoft.com`, `${name}.mail.onmicrosoft.com`], graphToken: `graph-token-of-${name}`,
    host: `${name}-admin.sharepoint.com`, keys: crypto.generateKeyPairSync("rsa", { modulusLength: 2048 }) };
};
const A = party("a", "alpha-offline");
const B = party("b", "beta-offline");
const connection = ({ tenant: tid, operator: oid, upn: name }) => ({ tenant: tid, operator: oid, upn: name });
const selection = who => ({ tenant: who.tenant, operator: who.operator });
const TWO = { M365_ALLOWED_TENANTS: "*", SHAREPOINT_ADMIN_HOSTS: undefined };
const signal = new AbortController().signal;
const configure = (loaded, who, graphToken = who?.graphToken) =>
  loaded.obo.sharePointCollectionConfiguration(who && connection(who), graphToken, signal);

// The browser's API token for one tenant, signed with that tenant's own key.
const apiToken = (who, claims = {}, key = who.keys.privateKey) => new SignJWT({ ver: "2.0", tid: who.tenant, oid: who.operator,
  azp: armClient, azpacr: "0", scp: "SharePointConfiguration.Collect", uti: crypto.randomUUID(), iat: now() - 60, nbf: now() - 60,
  exp: now() + 3600, iss: `https://login.microsoftonline.com/${who.tenant}/v2.0`, aud: spClient, ...claims })
  .setProtectedHeader({ alg: "RS256", typ: "JWT", kid: "test-key" }).sign(key);
const sharePointToken = (who, claims = {}) => `${b64({ alg: "RS256", typ: "JWT" })}.${b64({
  aud: "00000003-0000-0ff1-ce00-000000000000", iss: `https://sts.windows.net/${who.tenant}/`, ver: "1.0", tid: who.tenant,
  oid: who.operator, upn: who.upn, appid: spClient, scp: "AllSites.FullControl", nbf: now() - 60, exp: now() + 3600, ...claims })}.c2ln`;

// Microsoft Entra's stand-in: like the real one, a tenant publishes only its own keys and knows only its own SharePoint.
async function entraFor(answer) {
  const requests = [];
  const server = http.createServer(async (req, res) => {
    let body = "";
    for await (const chunk of req) body += chunk;
    const who = [A, B].find(item => req.url.startsWith(`/${item.tenant}/`));
    const send = (status, json) => { res.writeHead(status, { "content-type": "application/json" }); res.end(JSON.stringify(json)); };
    if (req.url.endsWith("/discovery/v2.0/keys")) {
      return send(200, { keys: [{ ...who.keys.publicKey.export({ format: "jwk" }), kid: "test-key", use: "sig", alg: "RS256" }] });
    }
    const form = new URLSearchParams(body);
    const audience = JSON.parse(Buffer.from(form.get("client_assertion").split(".")[1], "base64url")).aud;
    requests.push({ tenant: who.tenant, scope: form.get("scope"), assertion: form.get("assertion"), audience, body });
    const custom = await answer?.(who);
    if (custom) return send(...custom);
    if (form.get("scope") !== `https://${who.host}/AllSites.FullControl`) {
      return send(400, { error: "invalid_resource", error_description: "AADSTS500011: The resource principal was not found." });
    }
    return send(200, { token_type: "Bearer", scope: form.get("scope"), access_token: sharePointToken(who) });
  });
  await new Promise(resolve => server.listen(0, "127.0.0.1", resolve));
  return { requests, authority: `http://127.0.0.1:${server.address().port}`,
    close: () => new Promise(resolve => { server.closeAllConnections(); server.close(resolve); }) };
}

const site2 = (options = {}) => load({ graph: [A, B], ...options,
  env: { ...TWO, ...options.env },
  respond: options.respond ?? (job => ({ stage: "complete", runtime: "Core 7.6.11", moduleVersion: "3.5.0",
    commandAllowlist: "verified", connected: true, serviceUser: "matched", readFailures: {}, disconnected: true,
    responses: Object.fromEntries(job.commands.map(command => [command, { status: "captured", truncated: false, unexpected: [],
      records: [{ Url: job.adminUrl }] }])) })) });
// The route's steps for one request, with the real configuration, exchange, signer and worker job.
async function collect(run, entra, who, presented, cancel) {
  const { config } = await configure(run, who);
  assert.equal(run.obo.beginOboRequest(config.tenant), true);
  try {
    const { auth, useToken } = await run.obo.acquireSharePointTokenOnBehalfOf(presented ?? await apiToken(who), config, selection(who),
      { release: true }, { authority: entra.authority });
    return { config, auth, reads: useToken && await run.collector.collectSharePoint(useToken, ["sharepoint:deleted-sites"], captured,
      undefined, cancel) };
  } finally { run.obo.endOboRequest(config.tenant); }
}
const workers = run => run.calls.jobs;

test("two client tenants at the same time: each keeps its own admin host, keys, token endpoint, token and worker job", async () => {
  // Microsoft Entra answers only when both tenants' exchanges are waiting, so the two requests overlap.
  let release;
  const both = new Promise(resolve => { release = resolve; });
  const entra = await entraFor(async () => { if (entra.requests.length === 2) release(); await both; });
  try {
    const run = site2();
    const results = await Promise.all([collect(run, entra, A), collect(run, entra, B)]);
    assert.equal(run.calls.turns, 2); // One PowerShell process per collection: signing needs none.
    for (const [index, who] of [A, B].entries()) {
      const { config, auth, reads } = results[index];
      assert.equal(auth.outcome, "verified");
      assert.deepEqual([config.tenant, config.operator, config.upn, config.adminHost], [who.tenant, who.operator, who.upn, who.host]);
      assert.deepEqual(reads.responses["Get-PnPTenantDeletedSite"].records, [{ Url: `https://${who.host}` }]);
      const [exchange, ...more] = entra.requests.filter(request => request.tenant === who.tenant);
      assert.equal(more.length, 0);
      assert.equal(exchange.scope, `https://${who.host}/AllSites.FullControl`);
      assert.equal(exchange.audience, `${entra.authority}/${who.tenant}/oauth2/v2.0/token`);
      assert.equal(JSON.parse(Buffer.from(exchange.assertion.split(".")[1], "base64url")).tid, who.tenant);
      const job = workers(run).find(item => item.upn === who.upn);
      assert.equal(JSON.parse(Buffer.from(job.token.split(".")[1], "base64url")).tid, who.tenant);
      assert.equal(job.adminUrl, `https://${who.host}`);
    }
    assert.deepEqual(run.calls.graph.map(([, authorization]) => authorization).sort(),
      [`Bearer ${A.graphToken}`, `Bearer ${B.graphToken}`]);
    const log = run.calls.logs.join("");
    for (const secret of [A.host, B.host, A.graphToken, A.tenant, B.upn]) assert.equal(log.includes(secret), false, secret);
  } finally { await entra.close(); }
});

test("switching from tenant A to tenant B reuses nothing; tokens are accepted once, per tenant", async () => {
  const entra = await entraFor();
  try {
    const run = site2();
    const uti = "same-identifier-in-both-tenants";
    const [first, second] = [await apiToken(A, { uti }), await apiToken(B, { uti })];
    assert.equal((await collect(run, entra, A, first)).auth.outcome, "verified");
    const b = await collect(run, entra, B, second);
    assert.equal(b.auth.outcome, "verified");
    assert.equal(b.config.adminHost, B.host);
    assert.deepEqual(entra.requests.map(request => request.tenant), [A.tenant, B.tenant]);
    for (const [who, token] of [[A, first], [B, second]]) {
      const replay = await collect(run, entra, who, token);
      assert.deepEqual([failed(replay.auth.checks.apiToken), replay.reads], [["notReplayed"], null]);
    }
    assert.equal(entra.requests.length, 2);
    // One request at a time per tenant; the end of one tenant's request never frees another's.
    assert.deepEqual([A, A, B].map(who => run.obo.beginOboRequest(who.tenant)), [true, false, true]);
    run.obo.endOboRequest(B.tenant);
    assert.deepEqual([A, B].map(who => run.obo.beginOboRequest(who.tenant)), [false, true]);
  } finally { await entra.close(); }
});

test("another tenant's or operator's token or selection is refused before the exchange, the signer and the worker", async () => {
  const entra = await entraFor();
  try {
    const run = site2();
    const { config } = await configure(run, A);
    const cases = [
      ["B's token on A's connection", await apiToken(B), selection(A), "api-token-signature"],
      ["B's token naming A", await apiToken(B, { tid: A.tenant, oid: A.operator, iss: `https://login.microsoftonline.com/${A.tenant}/v2.0` }),
        selection(A), "api-token-signature"],
      ["B's issuer signed by A", await apiToken(A, { iss: `https://login.microsoftonline.com/${B.tenant}/v2.0` }), selection(A), "api-token-claim-iss"],
      ["another operator of A", await apiToken(A, { oid: other }), selection(A), "api-token-claims"],
      ["B selected on A's connection", await apiToken(A), selection(B), "api-token-claims"],
      ["another operator selected", await apiToken(A), { tenant: A.tenant, operator: other }, "api-token-claims"],
    ];
    for (const [name, presented, selected, failure] of cases) {
      const result = await run.obo.acquireSharePointTokenOnBehalfOf(presented, config, selected, { release: true }, { authority: entra.authority });
      assert.deepEqual([result.auth.failure.class, result.useToken], [failure, null], name);
    }
    assert.deepEqual([entra.requests.length, run.calls.turns, run.calls.jobs.length], [0, 0, 0]);
  } finally { await entra.close(); }
});

test("every wrong claim of the browser's token is refused before the key is used or Microsoft Entra is asked", async () => {
  const entra = await entraFor();
  try {
    const run = site2();
    const { config } = await configure(run, A);
    let signed = 0;
    const signAssertion = async () => { signed += 1; return { assertion: null, failure: "unexpected" }; };
    const t = now();
    for (const [name, claims, failure] of [
      ["Graph audience", { aud: "https://graph.microsoft.com" }, "api-token-audience"], ["SharePoint audience", { aud: `https://${A.host}` }, "api-token-audience"],
      ["version 1 audience", { aud: `api://${spClient}` }, "api-token-version"], ["several audiences", { aud: [spClient, "x"] }, "api-token-audience"],
      ["expired", { iat: t - 4000, nbf: t - 4000, exp: t - 400 }, "api-token-expired"], ["not yet valid", { nbf: t + 900 }, "api-token-claim-nbf"],
      ["old", { iat: t - 3000, nbf: t - 3000 }, "api-token-too-old"], ["about to expire", { exp: t + 90 }, "api-token-claims"],
      ["another scope", { scp: "user_impersonation" }, "api-token-claims"], ["an extra scope", { scp: "SharePointConfiguration.Collect x" }, "api-token-claims"],
      ["application token", { idtyp: "app" }, "api-token-claims"], ["with roles", { roles: ["x"] }, "api-token-claims"],
      ["another client", { azp: other }, "api-token-claims"], ["a confidential client", { azpacr: "1" }, "api-token-claims"],
      ["another tenant", { tid: B.tenant }, "api-token-claims"], ["another operator", { oid: other }, "api-token-claims"],
      ["version 1", { ver: "1.0" }, "api-token-claims"]]) {
      const result = await run.obo.acquireSharePointTokenOnBehalfOf(await apiToken(A, claims), config, selection(A), { release: true },
        { authority: entra.authority, signAssertion });
      assert.deepEqual([result.auth.stage, result.auth.failure.class, result.useToken], ["api-token", failure, null], name);
    }
    assert.deepEqual([signed, entra.requests.length, run.calls.turns], [0, 0, 0]);
  } finally { await entra.close(); }
});

test("every wrong claim of the exchanged SharePoint token is refused, and no worker starts", async () => {
  const t = now();
  for (const [name, claims, check] of [
    ["another tenant", { tid: B.tenant }, "tenantMatches"], ["another tenant's issuer", { iss: `https://sts.windows.net/${B.tenant}/` }, "issuerValid"],
    ["another operator", { oid: other }, "operatorMatches"], ["another account name", { upn: "x@example.invalid" }, "upnMatches"],
    ["another tenant's SharePoint", { aud: `https://${B.host}` }, "audienceExact"], ["the root site", { aud: "https://alpha-offline.sharepoint.com" }, "audienceExact"],
    ["Graph", { aud: "https://graph.microsoft.com" }, "audienceExact"], ["another scope", { scp: "AllSites.Read" }, "scopeExact"],
    ["an extra scope", { scp: "AllSites.FullControl TermStore.ReadWrite.All" }, "scopeExact"], ["another client", { appid: armClient }, "clientMatches"],
    ["application token", { roles: ["Sites.FullControl.All"] }, "delegatedUserToken"], ["expired", { exp: t - 10 }, "unexpired"],
    ["about to expire", { exp: t + 200 }, "unexpired"], ["not yet valid", { nbf: t + 600 }, "notBeforeValid"]]) {
    const entra = await entraFor(who => [200, { token_type: "Bearer", scope: `https://${who.host}/AllSites.FullControl`,
      access_token: sharePointToken(who, claims) }]);
    try {
      const run = site2();
      const { auth, reads } = await collect(run, entra, A);
      assert.deepEqual([auth.outcome, auth.stage, reads], ["rejected", "access-token", null], name);
      assert.ok(failed(auth.checks.sharePointToken).includes(check), name);
      assert.deepEqual([entra.requests.length, run.calls.turns], [1, 0], name);
    } finally { await entra.close(); }
  }
});

test("a tenant that is not allowed, no verified connection, no allow list or the switch off: nothing is contacted", async () => {
  for (const [name, env, who] of [["not allowed", { M365_ALLOWED_TENANTS: A.tenant }, B], ["no allow list", { M365_ALLOWED_TENANTS: undefined }, A],
    ["no connection", {}, undefined], ["certificate switch off by default", { SHAREPOINT_HOSTED_CERTIFICATE: undefined }, A],
    ["collection switch off", { SHAREPOINT_COLLECTION_ENABLED: undefined }, A]]) {
    const run = site2({ env });
    assert.equal((await configure(run, who, A.graphToken)).config, null, name);
    assert.deepEqual([run.calls.graph.length, run.calls.turns], [0, 0], name);
  }
});

test("the admin host comes from the tenant's own domains or the server's list, and is never guessed", async () => {
  const answers = [
    ["renamed or several names", { ...A, domains: ["alpha-offline.onmicrosoft.com", "renamed-offline.onmicrosoft.com"] }],
    ["no onmicrosoft.com domain", { ...A, domains: ["alpha.example.invalid", "alpha-offline.mail.onmicrosoft.com"] }],
    ["look-alike domains", { ...A, domains: ["alpha-offline.onmicrosoft.com.example.invalid", "x/alpha-offline.onmicrosoft.com", "alpha-offline.onmicrosoft.us"] }],
    ["another organization", { ...B, graphToken: A.graphToken }],
  ];
  for (const [name, answer] of answers) {
    const run = site2({ graph: [answer] });
    const { checks, config } = await configure(run, A);
    assert.deepEqual([failed(checks), config], [["approvedAdminHostConfigured"], null], name);
    assert.equal(run.calls.logs.join("").includes("alpha"), false);
  }
  assert.equal((await configure(site2(), A, "expired")).config, null);
  assert.equal((await configure(site2(), A, null)).config, null);

  const list = { SHAREPOINT_ADMIN_HOSTS: ` ${A.tenant.toUpperCase()} = Renamed-offline-admin.sharepoint.com ,${other}=${B.host}` };
  const listed = site2({ env: list });
  assert.equal((await configure(listed, A)).config.adminHost, "renamed-offline-admin.sharepoint.com");
  assert.equal(listed.calls.graph.length, 0);
  assert.equal((await configure(listed, B)).config.adminHost, B.host);
  for (const value of ["", "=", "=renamed-offline.sharepoint.com", "=https://renamed-offline-admin.sharepoint.com", "=evil.example.invalid"]) {
    const run = site2({ env: { SHAREPOINT_ADMIN_HOSTS: A.tenant + value } });
    assert.equal((await configure(run, A)).config, null, value);
  }
});

test("a wrong admin host or a failed exchange ends in a clear refusal, without another host, tenant or identity", async () => {
  const wrong = await entraFor();
  const down = await entraFor(who => who === A && [400, { error: "invalid_grant", error_description: "AADSTS65001: no consent" }]);
  // Entra answering tenant A's request with a token of tenant B must be impossible, and is refused all the same.
  const crossed = await entraFor(who => who === A && [200, { token_type: "Bearer", scope: `https://${A.host}/AllSites.FullControl`,
    access_token: sharePointToken(B) }]);
  try {
    for (const [entra, env, code, stage] of [[wrong, { SHAREPOINT_ADMIN_HOSTS: `${A.tenant}=${B.host}` }, "AADSTS500011", "on-behalf-of-exchange"],
      [down, {}, "AADSTS65001", "on-behalf-of-exchange"], [crossed, {}, null, "access-token"]]) {
      const run = site2({ env });
      const { auth, reads } = await collect(run, entra, A);
      assert.deepEqual([auth.outcome, auth.stage, auth.failure.aadsts, reads], ["rejected", stage, code, null]);
      assert.deepEqual([entra.requests.length, workers(run).length], [1, 0]);
      assert.equal((await collect(run, entra, B)).auth.outcome, "verified");
      assert.deepEqual(workers(run).map(job => job.adminUrl), [`https://${B.host}`]);
    }
  } finally { await Promise.all([wrong.close(), down.close(), crossed.close()]); }
});

// The real combined route with the real SharePoint modules. Every other service is a stub that notes its read.
function site3(run, entra, who, { signals = {} } = {}) {
  const calls = { order: [], forwarded: [] };
  const connected = signals.connection ?? new AbortController();
  const identity = { status: "verified", binding: { tenant: who.tenant, operator: who.operator }, operator: connection(who), signal: connected.signal };
  class ExchangeCollectionError extends Error {}
  class TeamsCollectionError extends Error {}
  class IntuneCollectionError extends Error {}
  const off = () => false;
  const modules = {
    "next-auth/jwt": { getToken: async () => ({ sub: "owner" }) }, "../public-dns": { publicDnsLookupEnabled: off },
    "../stage-c": { stageCRequestAllowed: () => true, STAGE_C_BINDING_HEADER: "X-M365-Verified-Binding",
      STAGE_C_TOKEN_HEADER: "X-M365-Graph-Token", recordAccessDenials() {}, verifyStageCBinding: async () => identity },
    "@/lib/entra-graph-collection": { SECTIONS: { overview: {} }, EntraTokenRejected: class extends Error {}, entraGraphReader: () => null,
      deniedEntraCategories: () => ({ checked: [], denied: [] }),
      collectEntraSnapshot: async () => (calls.order.push("entra"), [{ category: "overview", result: { status: "captured", data: [] } }]) },
    "../../exchange/mail-flow": { ALERT_POLICIES: "exchange:alert-policies", ExchangeCollectionError, isExchangeCollectionCategory: off,
      requireApprovedPhase3hCategories() {} },
    "../../intune/controlled-generate/collector": { INTUNE_CATEGORIES: ["intune:device-compliance"], IntuneCollectionError,
      deniedIntuneCategories: () => ({ checked: [], denied: [] }),
      collectIntune: async () => (calls.order.push("intune"), { capturedAt: captured, responses: {} }) },
    "../../intune/controlled-generate/delegation": { verifyIntuneDelegation: () => true },
    "../../teams/collector": { TEAMS_CATEGORIES: [], TeamsCollectionError },
    "../../teams/delegation": { teamsInteractiveSignInEnabled: off, teamsConnectionCheckOnly: off, teamsCollectionEnabled: off },
    "../../sharepoint/collector": run.collector,
    "../../sharepoint/obo-auth": { ...run.obo, acquireSharePointTokenOnBehalfOf: (...args) =>
      run.obo.acquireSharePointTokenOnBehalfOf(...args, { authority: entra.authority }) },
  };
  const route = {};
  Object.assign(run.process.env, { NEXTAUTH_SECRET: "session", ENTRA_RENDER_SECRET: "x".repeat(32) });
  vm.compileFunction(compile("../app/api/m365/entra/generate/route.ts"), ["exports", "require", "process", "console", "fetch"])(route,
    name => modules[name] ?? assert.fail(`unexpected module ${name}`), run.process, { warn: line => run.calls.logs.push(String(line)) },
    async (_url, init) => (calls.forwarded.push(init), Response.json({ task_id: `entra-${"a".repeat(32)}` }, { status: 202 })));
  return { calls, connected, async post({ selected = COMBINED, presented, headers = {}, fields = {} } = {}) {
    const form = new FormData();
    const own = { "x-m365-graph-token": who.graphToken };
    for (const [name, value] of Object.entries({ projectTitle: "Synthetic", selected: JSON.stringify(selected), ...fields })) form.set(name, value);
    for (const [service, field, value] of [["intune", "intuneToken", "intune"], ["sharepoint", "sharePointToken", presented ?? await apiToken(who)]]) {
      if (!selected.some(key => String(key).startsWith(`${service}:`))) continue;
      form.set(field, value);
      Object.assign(own, { [`x-${service}-selected-tenant`]: who.tenant, [`x-${service}-selected-operator`]: who.operator });
    }
    return route.POST(new Request(`https://${site}/api/m365/entra/generate`, { method: "POST", body: form, signal: signals.request,
      headers: { host: site, origin: `https://${site}`, "sec-fetch-site": "same-origin", ...own, ...headers } }));
  } };
}
const ALONE = ["sharepoint:sharing", "sharepoint:deleted-sites"];
const COMBINED = ["overview", ...ALONE, "intune:device-compliance"];
const worked = (job, more) => ({ stage: "complete", runtime: "Core 7.6.11", moduleVersion: "3.5.0", commandAllowlist: "verified",
  connected: true, serviceUser: "matched", readFailures: {}, disconnected: true, responses: Object.fromEntries(job.commands.map(command =>
    [command, { status: "empty", records: [], truncated: false, unexpected: [], ...(command === "Get-PnPTenantSite" && { detailed: true }) }])), ...more });
const refusedBy = (error, description, more) => who => who === A && [400, { error, error_description: description, ...more }];

test("a failure of SharePoint alone leaves out only SharePoint in a combined export, and stays a clear error on its own", async () => {
  const t = now();
  const worker = more => ({ respond: job => worked(job, more) });
  const cases = [
    ["expired certificate", { env: { SHAREPOINT_HOSTED_CERTIFICATE_KEY: throwawayCertificate({ from: -30, days: -1 }).setting } }, "server-config", 503],
    ["missing key", { env: { SHAREPOINT_HOSTED_CERTIFICATE_KEY: undefined } }, "server-config", 503],
    ["invalid key", { env: { SHAREPOINT_HOSTED_CERTIFICATE_KEY: "x.y" } }, "server-config", 503],
    ["certificate switch off", { env: { SHAREPOINT_HOSTED_CERTIFICATE: undefined } }, "server-config", 503],
    ["client IDs differ", { env: { NEXT_PUBLIC_SHAREPOINT_CLIENT_ID: other } }, "server-config", 503],
    ["admin address unknown", { graph: [{ ...A, domains: ["alpha-offline.onmicrosoft.com", "renamed-offline.onmicrosoft.com"] }] }, "server-config", 503],
    ["exchange refused", { answer: refusedBy("invalid_grant", "AADSTS65001: no consent") }, "collection", 403],
    ["certificate not registered", { answer: refusedBy("invalid_client", "AADSTS700027: not registered") }, "collection", 403],
    ["Conditional Access", { answer: refusedBy("interaction_required", "AADSTS50076: MFA", { claims: "{}" }) }, "collection", 403],
    ["exchange answers nonsense", { answer: who => who === A && [200, []] }, "collection", 403],
    ["exchange unreachable", { unreachable: true }, "collection", 403],
    ["sign-in token too old after a long wait", { claims: { iat: t - 3000, nbf: t - 3000 } }, "collection", 403],
    ["sign-in token expired", { claims: { iat: t - 4000, nbf: t - 4000, exp: t - 400 } }, "collection", 403],
    ["sign-in token about to expire", { claims: { exp: t + 90 } }, "collection", 403],
    ["low memory", { refuse: "low-memory" }, "collection", 503],
    ["no runtime", { refuse: "runtime-unavailable" }, "collection", 503],
    ["worker crash", { respond: () => ({ workerError: "exit" }) }, "collection", 502],
    ["worker did not start", { respond: () => ({ workerError: "spawn" }) }, "collection", 502],
    ["worker time-out", { respond: () => ({ workerError: "timeout" }) }, "collection", 504],
    ["no output", { respond: () => null }, "collection", 502],
    ["commands not verified", worker({ commandAllowlist: "mismatch" }), "collection", 502],
    ["connection refused", worker({ connected: false }), "collection", 502],
    ["account not confirmed", worker({ serviceUser: "failed" }), "collection", 502],
    ["cleanup not confirmed", worker({ disconnected: false }), "collection", 502],
    ["responses missing", worker({ responses: {} }), "collection", 502],
    ["SharePoint rejects the token", worker({ readFailures: { "Get-PnPTenant": { class: "unauthorized", httpStatus: 401 } } }), "collection", 403],
    ["busy", { busy: true }, "busy", 429],
  ];
  for (const [name, { answer, unreachable, claims, busy, ...options }, stage, status] of cases) {
    const entra = await entraFor(answer);
    try {
      for (const selected of [COMBINED, ALONE]) {
        const run = site2(options);
        const page = site3(run, unreachable ? { authority: "http://127.0.0.1:1" } : entra, A);
        if (busy) assert.equal(run.obo.beginOboRequest(A.tenant), true);
        const response = await page.post({ selected, presented: claims && await apiToken(A, claims) });
        const { detail } = await response.json();
        // The tenant's slot is free again, but a slot that belongs to another request is not given away.
        assert.equal(run.obo.beginOboRequest(A.tenant), !busy, name);
        if (selected === ALONE) {
          assert.deepEqual([response.status, page.calls.order.includes("intune"), page.calls.forwarded.length], [status, false, 0], name);
          assert.match(detail, options.refuse ? /The server is low on memory|runtime is not available/ : /SharePoint/, name);
          continue;
        }
        assert.equal(response.status, 202, `${name}: ${detail}`);
        assert.deepEqual(page.calls.order, ["entra", "intune"], name);
        const [{ body, headers }] = page.calls.forwarded;
        assert.deepEqual(JSON.parse(body.get("selected")), ["overview", "intune:device-compliance"], name);
        assert.deepEqual(JSON.parse(body.get("serviceFailures")), [{ service: "sharepoint",
          reason: status === 504 ? "time_limit" : "authorization_unavailable", categories: ALONE }], name);
        assert.deepEqual([headers["X-M365-Service-Failures"], "X-M365-Verified-SharePoint" in headers, body.has("sharePointReads"),
          body.has("sharePointToken")], ["1", false, false, false], name);
        assert.ok(run.calls.logs.includes(`[sharepoint-access] stage=${stage} outcome=unavailable`), name);
        const log = run.calls.logs.join("");
        for (const value of [A.tenant, A.operator, A.upn, A.host, "renamed"]) assert.equal(log.includes(value), false, name);
        assertNoKey(log);
      }
    } finally { await entra.close(); }
  }
});

test("another tenant, operator, audience or token owner, and a cancel, still stop the whole combined export", async () => {
  const t = now();
  const old = { iat: t - 3000, nbf: t - 3000 };
  const granted = (scope, claims) => who => who === A && [200, { token_type: "Bearer", scope: scope ?? `https://${A.host}/AllSites.FullControl`,
    access_token: sharePointToken(A, claims) }];
  const abortWhen = (which, answer) => signals => answer(() => signals[which].abort());
  const cases = [
    ["another tenant's token", { presented: () => apiToken(B) }], ["another operator's token", { presented: () => apiToken(A, { oid: other }) }],
    ["another operator's old token", { presented: () => apiToken(A, { ...old, oid: other }) }],
    ["another tenant in an old token", { presented: () => apiToken(A, { ...old, tid: B.tenant }) }],
    ["another audience", { presented: () => apiToken(A, { aud: "https://graph.microsoft.com" }) }],
    ["another client", { presented: () => apiToken(A, { azp: other }) }], ["no token", { presented: () => "a.b.c" }],
    ["selected operator", { headers: { "x-sharepoint-selected-operator": other } }],
    ["selected tenant", { headers: { "x-sharepoint-selected-tenant": B.tenant } }],
    ["tenant not allowed", { env: { M365_ALLOWED_TENANTS: B.tenant } }],
    ["exchange returns another tenant", { answer: granted(undefined, { tid: B.tenant }) }],
    ["exchange returns another operator", { answer: granted(undefined, { oid: other }) }],
    ["exchange returns another account", { answer: granted(undefined, { upn: B.upn }) }],
    ["exchange returns another audience", { answer: granted(undefined, { aud: `https://${B.host}` }) }],
    ["exchange returns another scope", { answer: granted(`https://${B.host}/AllSites.FullControl`) }],
    ["SharePoint sees another user", { respond: job => worked(job, { serviceUser: "mismatch", stage: "identity-mismatch" }) }],
    ...["connection", "request"].flatMap(which => [
      [`${which} ended during the exchange`, { ending: abortWhen(which, end => ({ answer: who => { end(); return refusedBy("invalid_grant", "")(who); } })) }],
      [`${which} ended during the read`, { ending: abortWhen(which, end => ({ respond: () => { end(); return { workerError: "timeout" }; } })) }],
      [`${which} ended before the worker`, { ending: abortWhen(which, end => ({ worker: { HostedWorkerError: class extends Error {},
        withHostedPowerShell: async () => { end(); throw new Error("aborted"); } } })) }]]),
  ];
  for (const [name, { ending, presented, headers, ...fixed }] of cases) {
    const signals = { connection: new AbortController(), request: new AbortController() };
    const { answer, ...options } = { ...fixed, ...ending?.(signals) };
    const entra = await entraFor(answer);
    try {
      const run = site2(options);
      const page = site3(run, entra, A, { signals: { connection: signals.connection, request: signals.request.signal } });
      const response = await page.post({ presented: await presented?.(), headers });
      assert.ok(response.status >= 400, `${name}: ${response.status}`);
      assert.deepEqual([page.calls.forwarded.length, page.calls.order.includes("intune")], [0, false], name);
      assert.equal(run.calls.logs.some(line => line.startsWith("[sharepoint-access]")), false, name);
      if (name.startsWith("connection")) assert.equal(response.status, 401, name);
      assert.equal(run.obo.beginOboRequest(A.tenant), true, name);
    } finally { await entra.close(); }
  }
});

test("nothing in a request or in the admin host setting can choose or change a PowerShell command", async () => {
  const entra = await entraFor();
  const READS = ["Get-PnPTenant", "Get-PnPTenantSite", "Get-PnPTenantDeletedSite", "Get-PnPBrowserIdleSignout"];
  const evil = "Set-PnPTenant -SharingCapability Disabled";
  try {
    // Whatever is selected, the program is byte for byte the same; only a subset of four fixed names is sent on stdin.
    const { SHAREPOINT_COLLECTOR_LAUNCHER: launcher, SHAREPOINT_COLLECTOR_SCRIPT: script, SHAREPOINT_CATEGORIES: all } = site2().collector;
    const hostile = { ...A, upn: "a';Set-PnPTenant;$(x)`\"@alpha.example.invalid" };
    for (let bits = 1; bits < 2 ** all.length; bits++) {
      const selected = all.filter((_, index) => bits & 1 << index);
      const run = site2({ respond: job => worked(job) });
      const response = await site3(run, entra, A).post({ selected, headers: { "x-commands": evil, "x-sharepoint-admin-host": B.host },
        fields: { projectTitle: evil, clientName: evil } });
      assert.equal(response.status, 202, await response.text());
      const [call] = run.calls.execs;
      assert.deepEqual([call.file, call.args], [SHELL.executable, SHELL.args(Buffer.from(launcher, "utf16le").toString("base64"))]);
      const [{ token: sent, ...job }] = run.calls.jobs;
      assert.equal(typeof sent, "string");
      assert.deepEqual(Object.keys(job), ["adminUrl", "upn", "commands"]);
      assert.deepEqual([job.adminUrl, job.upn], [`https://${A.host}`, A.upn]);
      assert.ok(job.commands.length > 0 && job.commands.every(command => READS.includes(command)));
      assert.equal(JSON.stringify([call, job]).includes("Set-"), false);
    }
    // An account name that looks like code stays data on stdin.
    const strange = site2({ respond: job => worked(job) });
    await strange.collector.collectSharePoint(task => task(token(), { tenant: A.tenant, operator: A.operator, upn: hostile.upn,
      adminUrl: `https://${A.host}` }), ALONE, captured);
    assert.equal(decode(strange.calls.execs[0]), launcher);
    assert.equal(strange.calls.jobs[0].upn, hostile.upn);

    for (const [name, request] of [
      ...[evil, "Get-PnPTenant", "sharepoint:Set-PnPTenant", `sharepoint:sharing;${evil}`, "sharepoint:__proto__", "sharepoint:constructor",
        ["sharepoint:sharing"], { command: evil }].map(key => [`category ${JSON.stringify(key)}`, { selected: ["overview", "sharepoint:sharing", key] }]),
      ...["commands", "command", "script", "adminUrl", "upn", "sharePointReads", "serviceFailures"].map(key => [`field ${key}`, { fields: { [key]: evil } }]),
      ["operator", { headers: { "x-sharepoint-selected-operator": `${A.operator}';${evil}` } }],
    ]) {
      const run = site2();
      const page = site3(run, entra, A);
      const response = await page.post(request);
      assert.ok([400, 403].includes(response.status), `${name}: ${response.status}`);
      assert.deepEqual([run.calls.execs.length, page.calls.order, page.calls.forwarded.length], [0, [], 0], name);
    }
    for (const value of [`${A.host}';${evil}`, `${A.host}/$(x)`, `${A.host}\n${evil}`, `${A.host}?x`, `x@${A.host}`, `$(x)-admin.sharepoint.com`,
      "a.b-admin.sharepoint.com", `${A.host}.example.invalid`, `${A.host}:8443`]) {
      const run = site2({ env: { SHAREPOINT_ADMIN_HOSTS: `${A.tenant}=${value}` } });
      assert.equal((await configure(run, A)).config, null, value);
      assert.equal((await site3(run, entra, A).post({ selected: ALONE })).status, 503, value);
      assert.equal(run.calls.execs.length, 0, value);
    }

    // The launcher holds exactly the script. The script uses the job only as values and calls no other SharePoint command.
    const packed = /FromBase64String\('([^']+)'\)/.exec(launcher)[1];
    assert.equal(zlib.gunzipSync(Buffer.from(packed, "base64")).toString("utf8"), script);
    const code = script.replace(/^\s*#.*$/gm, "");
    assert.deepEqual([...new Set(code.match(/\$job\.\w+/g))].sort(), ["$job.adminUrl", "$job.commands", "$job.token", "$job.upn"]);
    assert.deepEqual([...new Set(code.match(/\b[A-Z][a-z]+-PnP\w+/g))].sort(),
      ["Connect-PnPOnline", "Disconnect-PnPOnline", "Invoke-PnPSPRestMethod", ...READS].sort());
    assert.deepEqual(code.match(/Invoke-PnPSPRestMethod -.*?(?= -ErrorAction)/g),
      ["Invoke-PnPSPRestMethod -Method Get -Url '/_api/web/currentuser?$select=UserPrincipalName'"]);
    assert.equal(/Invoke-Expression|\biex\b|ScriptBlock\]::Create|Add-Type|Start-Process|Invoke-Command|Invoke-(Web|Rest)/i.test(code), false);
    assert.deepEqual(code.match(/&\s*[$({'"]\S*/g), ["& $read)"]);
  } finally { await entra.close(); }
});

const later = days => Date.now() + days * 86_400_000;
const expiryLines = run => run.calls.logs.filter(line => line.includes("expires-soon"));

test("14 days before the certificate ends: the days left, and at most one log line a day", () => {
  const run = load(); // Valid for 30 more days.
  const days = value => run.admin.hostedSigningCertificate(later(value)).expiresInDays;
  assert.deepEqual([days(0), days(15.5), run.calls.logs], [undefined, undefined, []]);
  assert.deepEqual([days(16.5), days(16.5), days(23.5), days(29.5)], [14, 14, 7, 1]);
  assert.deepEqual(expiryLines(run), [14, 7, 1].map(left => `[sharepoint-hosted-certificate] {"outcome":"expires-soon","days":${left}}`));
  assertNoKey(run.calls.logs);
  assert.deepEqual({ ...run.admin.hostedSigningCertificate(later(30.5)) }, { thumbprint: "", failure: "certificate-expired" });
});

test("the access answer carries only the number of days, on the hosted site and with SharePoint on", async () => {
  const ending = throwawayCertificate({ from: -80, days: 5 });
  const ask = async (env, options) => {
    const run = load({ env: { NEXTAUTH_SECRET: "session", ...env }, ...options });
    const stageC = { stageCRequestAllowed: () => true, stageCSessionIssue: () => null, recordedDenialStatuses: () => ({}),
      verifyStageCBinding: async () => ({ status: "verified", scopes: new Set(), signal }), probeStageCCategories: async () => ({}) };
    const modules = { "next-auth/jwt": { getToken: async () => ({ sub: "owner" }) }, "../../runtime": runtimeModule(run.process), "../stage-c": stageC,
      "../../intune/controlled-generate/delegation": { intuneCollectionEnabled: () => false }, "../../sharepoint/admin-auth": run.admin };
    const route = {};
    vm.compileFunction(compile("../app/api/m365/entra/access/route.ts"), ["exports", "require", "process", "console"])(route,
      name => modules[name] ?? assert.fail(`unexpected module ${name}`), run.process, { warn() {} });
    const answer = await (await route.GET(new Request(`https://${site}/api/m365/entra/access`))).json();
    return { days: answer.sharePointCertificateDays, off: answer.unavailable.includes("sharepoint"), answer };
  };
  const key = { SHAREPOINT_HOSTED_CERTIFICATE_KEY: ending.setting };
  const near = await ask(key);
  assert.deepEqual([near.days, near.off, Object.keys(near.answer)], [5, false, ["statuses", "unavailable", "sharePointCertificateDays"]]);
  assertNoKey(near.answer, ending);
  assert.equal(JSON.stringify(near.answer).includes(ending.thumbprint), false);
  for (const [name, env, options, off] of [["not near the end", {}, {}, false],
    ["expired", { SHAREPOINT_HOSTED_CERTIFICATE_KEY: throwawayCertificate({ from: -30, days: -1 }).setting }, {}, true],
    ["collection off", { ...key, SHAREPOINT_COLLECTION_ENABLED: undefined }, {}, true],
    ["certificate switch off", { ...key, SHAREPOINT_HOSTED_CERTIFICATE: undefined }, {}, true],
    ["local Windows", { ...key, ...LOCAL }, { platform: "win32" }, false]]) {
    const { days, off: actual } = await ask(env, options);
    assert.deepEqual([days, actual], [undefined, off], name);
  }
});

test("the selector shows one warning line with the days left, and nothing without them", () => {
  const compiled = ts.transpileModule(fs.readFileSync(new URL("../components/tasks/EntraExplorer.tsx", import.meta.url), "utf8"),
    { compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022, jsx: ts.JsxEmit.ReactJSX } }).outputText;
  const element = (type, props) => ({ type, props });
  const named = new Proxy({}, { get: (_, key) => key === "Empty" ? { PRESENTED_IMAGE_SIMPLE: "" } : key });
  const alerts = more => {
    let empty = 0;
    const answer = { status: "authorized", statuses: {}, unavailable: [], ...more };
    const modules = { react: { useState: initial => [initial === null && ++empty === 2 ? answer : initial, () => {}], useEffect() {},
      useCallback: callback => callback, useSyncExternalStore: () => false },
    "react/jsx-runtime": { jsx: element, jsxs: element }, "@/lib/m365-stage-c": { stageCEnabled: () => true },
    "@/lib/entra-final-config": { ENTRA_CATEGORIES: [{ id: "defaults", label: "Security Defaults" }], EXCHANGE_CATEGORIES: {},
      DEFENDER_CATEGORIES: {}, PURVIEW_CATEGORIES: {}, PURVIEW_GROUPS: {}, PURVIEW_SHARED_GROUP_IDS: [] } };
    const page = {};
    vm.compileFunction(compiled, ["exports", "require"])(page, name => modules[name] ?? named);
    const collectAlerts = node => !node || typeof node !== "object" ? [] : Array.isArray(node) ? node.flatMap(collectAlerts)
      : [...(node.type === "Alert" ? [node.props] : []), ...collectAlerts(node.props?.children)];
    return collectAlerts(page.default({ tenant, selected: [], onSelect() {} })).map(({ type, title }) => [type, title]);
  };
  const line = days => ["warning", `The SharePoint sign-in certificate of this site expires within ${days}. Ask the administrator of this site to replace it.`];
  assert.deepEqual(alerts({ sharePointCertificateDays: 9 }), [line("9 days")]);
  assert.deepEqual(alerts({ sharePointCertificateDays: 1 }), [line("1 day")]);
  assert.deepEqual(alerts(), []);
});

test("replacing the certificate needs only the new setting: each request signs with the certificate of that moment", async () => {
  const entra = await entraFor();
  const next = throwawayCertificate({ days: 60 });
  try {
    const run = site2();
    const signer = index => JSON.parse(Buffer.from(new URLSearchParams(entra.requests[index].body).get("client_assertion").split(".")[0],
      "base64url"))["x5t#S256"];
    const id = ({ raw }) => crypto.createHash("sha256").update(raw).digest("base64url");
    assert.equal((await collect(run, entra, A)).auth.outcome, "verified");
    run.process.env.SHAREPOINT_HOSTED_CERTIFICATE_KEY = next.setting;
    assert.equal((await collect(run, entra, A)).auth.outcome, "verified");
    assert.deepEqual([signer(0), signer(1)], [id(certificate), id(next)]);
  } finally { await entra.close(); }
});

// The real queue, private folders and process start of hosted-worker.ts. Node.js stands in for PowerShell and tar: each notes
// its command line and its whole environment. The collector's stand-in holds on request, until it is released or killed.
const PROGRAM = String.raw`
const fs = require("node:fs"), path = require("node:path");
const [events, hold, kind] = process.argv.slice(1);
const note = more => fs.appendFileSync(events, JSON.stringify({ kind, pid: process.pid, argv: process.argv.slice(4), env: process.env, ...more }) + "\n");
if (kind === "tar") { fs.mkdirSync(path.join(process.argv.at(-1), "pwsh")); note(); }
else {
  let input = "";
  process.stdin.on("data", data => input += data).on("end", () => {
    const job = JSON.parse(input);
    note({ job });
    fs.writeFileSync("left-behind", job.token);
    if (job.upn.includes("beta") && fs.existsSync(hold)) return setInterval(() => {}, 1000);
    if (job.upn.includes("alpha") && fs.existsSync(hold + "-fail")) { process.stderr.write("failed"); process.exit(3); }
    process.stdout.write(JSON.stringify({ stage: "complete", runtime: "Core 7.6.11", moduleVersion: "3.5.0", commandAllowlist: "verified",
      connected: true, serviceUser: "matched", readFailures: {}, disconnected: true, responses: Object.fromEntries(job.commands.map(command =>
        [command, { status: "captured", truncated: false, unexpected: [], records: [{ Url: job.adminUrl }] }])) }));
  });
}`;

test("the key never leaves this process, and every worker is cleaned up after success, failure and cancel", async () => {
  const root = fs.mkdtempSync(path.join(os.tmpdir(), "hosted-sharepoint-"));
  const [events, hold] = [path.join(root, "events"), path.join(root, "hold")];
  const archive = Buffer.from("synthetic archive");
  fs.writeFileSync(path.join(root, `m365-runtime-${crypto.createHash("sha256").update(archive).digest("hex")}.tar.gz`), archive);
  const folders = () => fs.readdirSync(root).filter(name => /^m365-(worker|unpack)-/.test(name));
  const alive = pid => { try { process.kill(pid, 0); return true; } catch { return false; } };
  const cwd = process.cwd();
  const real = {};
  // Like the server, this process holds the setting in its environment.
  process.env.SHAREPOINT_HOSTED_CERTIFICATE_KEY = certificate.setting;
  const start = (kind, args, options, callback) => child.execFile(process.execPath, ["-e", PROGRAM, events, hold, kind, ...args],
    // Windows needs SystemRoot to start Node.js; everything else is what the program was given.
    { ...options, ...(options.env && { env: { ...options.env, ...(process.env.SystemRoot && { SystemRoot: process.env.SystemRoot }) } }) }, callback);
  vm.compileFunction(compile("../app/api/m365/hosted-worker.ts"), ["exports", "require", "process", "console"])(real, name =>
    name === "node:os" ? { tmpdir: () => root, freemem: () => 8 * 1024 ** 3 }
      : name === "node:child_process" ? { execFile: (file, args, options, callback) => start(file, args, options, callback) } : require(name),
  { cwd: () => root, env: process.env }, { warn() {} });
  const entra = await entraFor();
  try {
    process.chdir(root); // The archive is opened relative to the server's folder.
    delete globalThis[Symbol.for("document-generator.m365-hosted-worker")];
    const run = site2({ worker: { ...real, execFile: (file, args, options, callback) => start("pwsh", args, options, callback) } });
    const results = [await collect(run, entra, A)];
    assert.deepEqual(results[0].reads.responses["Get-PnPTenantDeletedSite"].records, [{ Url: `https://${A.host}` }]);
    assert.deepEqual(folders(), []);

    fs.writeFileSync(`${hold}-fail`, "");
    const failure = await collect(run, entra, A).then(() => assert.fail("a failed worker was accepted"), error => error);
    assert.deepEqual([failure.status, failure.message, folders()], [502, "The SharePoint & OneDrive collection could not be completed.", []]);

    // Cancelled while its worker runs, as after a disconnect or a switch to another tenant: killed, removed, nothing returned.
    fs.writeFileSync(hold, "");
    const cancel = new AbortController();
    const cancelled = collect(run, entra, B, undefined, cancel.signal).then(() => assert.fail("a cancelled run was accepted"), error => error);
    const seen = () => fs.readFileSync(events, "utf8").split("\n").filter(Boolean).map(line => JSON.parse(line));
    for (let round = 0; seen().length < 4; round++) {
      assert.ok(round < 750, "the worker did not start");
      await new Promise(resolve => setTimeout(resolve, 20));
    }
    const { pid } = seen()[3];
    cancel.abort();
    const stopped = await cancelled;
    assert.deepEqual([stopped.status, alive(pid), folders()], [502, false, []]);

    // Cancelled before its turn: no worker at all. The tenant's slot is free again after each of these.
    const late = await collect(run, entra, B, undefined, AbortSignal.abort()).then(() => assert.fail("started after a cancel"), error => error);
    assert.equal(seen().length, 4);
    fs.rmSync(hold);
    assert.equal((await collect(run, entra, B)).auth.outcome, "verified");
    assert.deepEqual(folders(), []);

    const programs = seen();
    assert.deepEqual(programs.map(program => program.kind), ["tar", "pwsh", "pwsh", "pwsh", "pwsh"]);
    assertNoKey(programs);
    for (const { env } of programs) assert.equal(Object.keys(env).some(name => /SHAREPOINT|CERTIFICATE|SECRET/i.test(name)), false);
    assert.ok(entra.requests.length === 5 && run.calls.logs.length > 0);
    assertNoKey(entra.requests);
    assertNoKey(run.calls.logs);
    assertNoKey(results);
    assertNoKey([failure, stopped, late].map(error => util.inspect(error, { depth: 10, showHidden: true })));
    assertNoKey(util.inspect(await configure(run, A), { depth: 10 }));
  } finally {
    process.chdir(cwd);
    delete process.env.SHAREPOINT_HOSTED_CERTIFICATE_KEY;
    delete globalThis[Symbol.for("document-generator.m365-hosted-worker")];
    await entra.close();
    fs.rmSync(root, { recursive: true, force: true, maxRetries: 5 });
  }
});

test("local Windows keeps its settings, only for the settings tenant", async () => {
  const run = load({ env: { ...LOCAL, M365_ALLOWED_TENANTS: `${tenant},${B.tenant}` }, platform: "win32", graph: [B] });
  for (const connected of [undefined, verified]) {
    const { config } = await run.obo.sharePointCollectionConfiguration(connected, B.graphToken, signal);
    assert.deepEqual([config.tenant, config.adminHost, config.operator], [tenant, host, connected?.operator ?? other]);
  }
  assert.equal(run.calls.graph.length, 0);
  assert.equal((await configure(run, B)).config.adminHost, B.host);
});
