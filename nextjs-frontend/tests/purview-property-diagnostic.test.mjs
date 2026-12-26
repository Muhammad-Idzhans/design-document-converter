import "./offline.mjs";
import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import vm from "node:vm";
import ts from "typescript";
import { runtimeModule } from "./m365-runtime.mjs";
import { createRequire } from "node:module";

// Offline only: the worker script is inspected as text and the server gates run with a recording execFile stub.
// Nothing here starts PowerShell or contacts Microsoft.
const require = createRequire(import.meta.url);
const source = fs.readFileSync(new URL("../app/api/m365/exchange/mail-flow.ts", import.meta.url), "utf8");
const worker = source.slice(source.indexOf("const purviewImportScript = String.raw`"));
const script = worker.slice(0, worker.indexOf("\n`;"));
const tenant = "11111111-1111-1111-1111-111111111111";
const operator = "22222222-2222-2222-2222-222222222222";
const client = "33333333-3333-3333-3333-333333333333";
const other = "44444444-4444-4444-4444-444444444444";
const b64 = value => Buffer.from(JSON.stringify(value)).toString("base64url");
const token = (claims = {}) => `${b64({ alg: "RS256" })}.${b64({ aud: "https://outlook.office365.com",
  scp: "Exchange.Manage", tid: tenant, oid: operator, azp: client, exp: Math.floor(Date.now() / 1000) + 600, ...claims })}.sig`;

function psDetailFields() {
  const block = script.slice(script.indexOf("$detailFields = @{"), script.indexOf("$nestedNames"));
  const result = {};
  for (const match of block.matchAll(/'(Get-[A-Za-z]+)' = @\(([^)]*)\)/g)) {
    result[match[1]] = [...match[2].matchAll(/'([A-Za-z]+)'/g)].map(item => item[1]);
  }
  return result;
}

function tsDetailFields() {
  const start = source.indexOf("const fields: Record<string, readonly string[]> = {");
  const block = source.slice(start, source.indexOf("};", start));
  const result = {};
  for (const match of block.matchAll(/"(Get-[A-Za-z]+)": \[([^\]]*)\]/g)) {
    result[match[1]] = [...match[2].matchAll(/"([A-Za-z]+)"/g)].map(item => item[1]);
  }
  return result;
}

test("the diagnostic field candidates are identical in the worker and the server allowlist", () => {
  const ps = psDetailFields();
  const server = tsDetailFields();
  assert.deepEqual(Object.keys(ps).sort(), ["Get-DlpCompliancePolicy", "Get-DlpComplianceRule", "Get-Label", "Get-LabelPolicy"]);
  assert.deepEqual(server, ps);
  for (const names of Object.values(ps)) assert.equal(new Set(names).size, names.length);
  assert.ok(ps["Get-Label"].includes("EncryptionEnabled") && ps["Get-LabelPolicy"].includes("PolicyRBACScopes"));
  assert.ok(ps["Get-DlpComplianceRule"].includes("RestrictAccess"));
});

test("the worker reads only Get- cmdlets and expands label actions only for Get-Label", () => {
  assert.doesNotMatch(script, /(^|[\s(&|;])(Set|New|Remove|Enable|Disable|Add|Update|Start|Stop|Invoke|Import)-(Label|Dlp|Compliance|Mailbox|Retention|Policy|Unified)/m);
  const expansions = [...script.matchAll(/IncludeDetailedLabelActions/g)];
  assert.equal(expansions.length, 1);
  assert.match(script, /\(\$detailShapeMode -or \$collectMode\) -and \$readCommand -eq 'Get-Label'\) \{\s*\$readArguments\['IncludeDetailedLabelActions'\] = \$true/);
  // IncludeExtendedProperties appears only as existing parameter metadata; it is never passed to a read.
  assert.doesNotMatch(script, /\$readArguments\['IncludeExtendedProperties'\]|-IncludeExtendedProperties/);
  // Markers are fixed classes or allowlisted schema tokens; anything else is folded into 'other'.
  assert.match(script, /\^\[A-Za-z0-9\._-\]\{1,64\}\$/);
  assert.match(script, /if \(\$detailShapeMode\) \{ Add-RecordMarkers \$readCommand \$_ \}/);
});

// worker: (call) => [error, stdout] for the callback after stdin is written. A worker marked atSpawn runs inside
// execFile instead and throws to model a synchronous spawn failure.
function load(overrides = {}, worker = () => [null, "null"]) {
  const calls = [];
  const env = { NODE_ENV: "development", NEXTAUTH_URL: "http://localhost:3000", PURVIEW_COLLECTION_ENABLED: "1",
    NEXT_PUBLIC_PURVIEW_READ_PILOT: "1", PURVIEW_DETAIL_SHAPE_PILOT: "1", EXCHANGE_PROBE_TENANT_ID: tenant,
    EXCHANGE_PROBE_OPERATOR_ID: operator, EXCHANGE_PROBE_OPERATOR_UPN: "operator@example.invalid",
    NEXT_PUBLIC_AZURE_CLIENT_ID: client, SystemRoot: "C:\\Windows", ...overrides };
  for (const key of Object.keys(env)) if (env[key] === undefined) delete env[key];
  const context = { exports: {}, Buffer, URL, Date, TextDecoder, process: { env, platform: "win32" }, require: name => {
    if (name === "../runtime") return runtimeModule(context.process);
    if (name === "node:child_process") return { execFile: (file, args, options, callback) => {
      const call = { file, args, options };
      calls.push(call);
      if (worker.atSpawn) worker(call);
      return { stdin: { on() {}, end(input) {
        call.input = input;
        const split = input.indexOf("\n");
        call.scriptLine = split > 0 ? input.slice(0, split) : null;
        call.job = JSON.parse(split > 0 ? input.slice(split + 1) : input);
        callback(...worker(call));
      } } };
    } };
    return require(name);
  } };
  vm.runInNewContext(ts.transpileModule(source, { compilerOptions: { module: ts.ModuleKind.CommonJS,
    target: ts.ScriptTarget.ES2022 } }).outputText, context);
  return { ...context.exports, calls };
}

function request({ selectedTenant = tenant, selectedOperator = operator } = {}) {
  return new Request("http://localhost:3000/api/m365/exchange/purview-pilot", { method: "POST",
    headers: { host: "localhost:3000", origin: "http://localhost:3000", "sec-fetch-site": "same-origin",
      "x-exchange-selected-tenant": selectedTenant, "x-exchange-selected-operator": selectedOperator } });
}

test("the diagnostic is refused before PowerShell unless the existing gates and identity binding pass", async () => {
  for (const [overrides, status] of [
    [{ PURVIEW_COLLECTION_ENABLED: undefined }, 404], [{ NEXT_PUBLIC_PURVIEW_READ_PILOT: undefined }, 404],
    [{ NODE_ENV: "production" }, 404], [{ EXCHANGE_PROBE_OPERATOR_UPN: undefined }, 503],
    [{ PURVIEW_TARGETED_VALIDATION: "1" }, 409],
  ]) {
    const loaded = load(overrides);
    await assert.rejects(loaded.readPurviewImportPilot(request(), token(), tenant, "standard"),
      error => error.status === status, JSON.stringify(overrides));
    assert.equal(loaded.calls.length, 0);
  }
  for (const [req, tok, selected] of [[request({ selectedOperator: other }), token(), tenant],
    [request({ selectedTenant: other }), token(), tenant], [request(), token({ tid: other }), tenant]]) {
    const loaded = load();
    await assert.rejects(loaded.readPurviewImportPilot(req, tok, selected, "standard"), error => error.status === 403);
    assert.equal(loaded.calls.length, 0);
  }
});

test("only the server-only switch turns the read pilot into the property diagnostic", async () => {
  for (const [overrides, detailShape] of [[{}, true], [{ PURVIEW_DETAIL_SHAPE_PILOT: undefined }, false],
    [{ PURVIEW_DETAIL_SHAPE_PILOT: "true" }, false]]) {
    const loaded = load(overrides);
    // The stub worker returns null, which the server rejects, so the first read stops the run.
    await assert.rejects(loaded.readPurviewImportPilot(request(), token(), tenant, "standard"));
    assert.equal(loaded.calls.length, 1);
    const { job } = loaded.calls[0];
    assert.equal(job.readOnly, true);
    assert.equal(job.collect, false);
    assert.equal(job.detailShape, detailShape);
    assert.equal(job.targeted, false);
    assert.equal(job.command, "Get-Label");
  }
});

test("the server keeps only allowlisted marker buckets, tokens and bounded counts", () => {
  const start = source.indexOf("const rawMarkers = raw.markers");
  const block = source.slice(start, source.indexOf("result.markers =", start));
  assert.match(block, /Object\.keys\(rawMarkers\)\.length > 96/);
  assert.match(block, /\^\[A-Za-z\]\{1,40\}\\\.\[A-Za-z\]\{1,40\}\$/);
  assert.match(block, /Object\.keys\(tokens\)\.length > 65/);
  assert.match(block, /\^\[A-Za-z0-9\._-\]\{1,64\}\$/);
  assert.match(block, /Number\(value\) <= 64_000/);
  assert.match(block, /The Purview property diagnostic markers are invalid\./);
});

const { gunzipSync } = await import("node:zlib");
const decodeArgument = call => Buffer.from(call.args.at(-1), "base64").toString("utf16le");

function workerOutput(command, execution = "captured") {
  const names = tsDetailFields()[command];
  const count = execution === "empty" ? 0 : 1;
  return JSON.stringify({ connection: "accepted", sessionIdentity: "verified", imports: { [command]: true },
    cleanup: "confirmed", stage: "complete", failure: null, execution, count, limitExceeded: false,
    fields: Object.fromEntries(names.map(name => [name, { present: 0, null: 0, missing: count, types: [],
      minElements: null, maxElements: null, elementTypes: [], members: {} }])),
    records: [], invalidRecords: 0, capturedAt: "2026-12-11T00:00:00Z", detailShapes: {}, targeted: null,
    markers: { "Text.Tooltip": { single_line: count } } });
}

test("the Purview worker source travels on private stdin; the command line stays under the Windows limit", async () => {
  const loaded = load({}, call => [null, workerOutput(call.job.command)]);
  const bearer = token(); // One token: its expiry comes from the current second.
  const result = await loaded.readPurviewImportPilot(request(), bearer, tenant, "property_diagnostic");
  assert.equal(loaded.calls.length, 4);
  for (const call of loaded.calls) {
    assert.ok(call.args.at(-1).length < 32_767 - 200, "encoded command too long");
    const launcher = decodeArgument(call);
    assert.equal(launcher, loaded.STDIN_SCRIPT_LAUNCHER);
    assert.doesNotMatch(launcher, /exchange-token|Bearer|eyJ/);
    assert.equal(gunzipSync(Buffer.from(call.scriptLine, "base64")).toString("utf8").trimEnd(),
      script.slice("const purviewImportScript = String.raw`".length).replace(/\r\n/g, "\n").trimEnd());
    assert.equal(call.job.detailShape, true);
    assert.equal(call.job.token, bearer);
    assert.equal(call.options.timeout, 75_000);
    assert.equal(call.options.maxBuffer, 512 * 1024);
  }
  assert.deepEqual(loaded.calls.map(call => call.job.command),
    ["Get-Label", "Get-LabelPolicy", "Get-DlpCompliancePolicy", "Get-DlpComplianceRule"]);
  assert.equal(result.detailMode, "property_diagnostic");
  assert.equal(result.commands["Get-Label"].markers["Text.Tooltip"].single_line, 1);
  assert.doesNotMatch(JSON.stringify(result), /exchange-token|operator@example/);
});

test("the explicit diagnostic mode requires the server-only switch and never falls back to the base read", async () => {
  const loaded = load({ PURVIEW_DETAIL_SHAPE_PILOT: undefined });
  await assert.rejects(loaded.readPurviewImportPilot(request(), token(), tenant, "property_diagnostic"), error =>
    error.status === 409 && error.diagnostic.stage === "configuration" && error.diagnostic.reason === "diagnostic_flags_missing");
  assert.equal(loaded.calls.length, 0);
  await assert.rejects(load().readPurviewImportPilot(request({ selectedTenant: other }), token(), tenant,
    "property_diagnostic"), error => error.status === 403 && error.diagnostic.stage === "identity"
      && error.diagnostic.reason === "selected_account_or_token_mismatch");
  await assert.rejects(load({ PURVIEW_COLLECTION_ENABLED: undefined }).readPurviewImportPilot(request(), token(), tenant,
    "property_diagnostic"), error => error.status === 404 && error.diagnostic.stage === "identity");
});

test("worker launch, execution, output and validation failures return sanitized stages and reasons", async () => {
  const cases = [
    [Object.assign(() => { throw Object.assign(new Error("spawn ENAMETOOLONG C:\\secret"), { code: "ENAMETOOLONG" }); },
      { atSpawn: true }),
      { stage: "worker_launch", reason: "ENAMETOOLONG", command: "Get-Label" }],
    [() => [Object.assign(new Error("Command failed: token exchange-token"), { code: 1 }), ""],
      { stage: "worker_execution", reason: "exit_nonzero", command: "Get-Label" }],
    [() => [Object.assign(new Error("killed"), { killed: true, signal: "SIGTERM" }), ""],
      { stage: "worker_execution", reason: "timeout_or_terminated", command: "Get-Label" }],
    [() => [null, "WARNING: tenant operator@example.invalid"],
      { stage: "worker_output", reason: "output_not_json", command: "Get-Label" }],
    [() => [null, JSON.stringify({ connection: "failed", stage: "connect", failure: { category: "AuthenticationError" } })],
      { stage: "validation", reason: "worker_result_invalid", command: "Get-Label", workerStage: "connect",
        workerFailure: "AuthenticationError" }],
  ];
  for (const [worker, expected] of cases) {
    const loaded = load({}, worker);
    let caught;
    await loaded.readPurviewImportPilot(request(), token(), tenant, "property_diagnostic").catch(error => { caught = error; });
    assert.equal(caught?.status, 502);
    assert.deepEqual({ ...caught.diagnostic }, expected);
    assert.doesNotMatch(JSON.stringify({ detail: caught.message, diagnostic: caught.diagnostic }),
      /secret|exchange-token|operator@example|Command failed/);
  }
});

function routeModule(behaviour) {
  const source = fs.readFileSync(new URL("../app/api/m365/exchange/purview-pilot/route.ts", import.meta.url), "utf8");
  class ExchangeCollectionError extends Error { constructor(status, message) { super(message); this.status = status; } }
  class PurviewDiagnosticError extends ExchangeCollectionError {
    constructor(status, message, diagnostic) { super(status, message); this.diagnostic = diagnostic; } }
  const calls = [];
  const context = { exports: {}, Response, process: { env: { NEXT_PUBLIC_PURVIEW_READ_PILOT: "1", NEXTAUTH_SECRET: "s" } },
    require: name => {
      if (name === "next-auth/jwt") return { getToken: async () => ({ sub: "owner" }) };
      if (name === "next/server") return {};
      if (name === "../mail-flow") return { ExchangeCollectionError, PurviewDiagnosticError, requireLocalExchange: () => {},
        readPurviewImportPilot: async (...args) => (calls.push(args), behaviour({ ExchangeCollectionError, PurviewDiagnosticError })) };
      throw new Error(name);
    } };
  vm.runInNewContext(ts.transpileModule(source, { compilerOptions: { module: ts.ModuleKind.CommonJS,
    target: ts.ScriptTarget.ES2022 } }).outputText, context);
  return { post: context.exports.POST, calls };
}

const routeRequest = (body, type = "application/json") => new Request("http://localhost:3000/api/m365/exchange/purview-pilot",
  { method: "POST", headers: { "content-type": type }, body });

test("the route returns the diagnostic result or a sanitized failure body for every failure path", async () => {
  const valid = JSON.stringify({ tenant, token: "t", mode: "property_diagnostic" });
  const ok = routeModule(() => ({ tokenValidation: "passed", detailMode: "property_diagnostic", commands: {} }));
  const success = await ok.post(routeRequest(valid));
  assert.equal(success.status, 200);
  assert.equal((await success.json()).detailMode, "property_diagnostic");
  assert.equal(ok.calls[0][3], "property_diagnostic");
  const failed = await routeModule(({ PurviewDiagnosticError }) => {
    throw new PurviewDiagnosticError(502, "The PowerShell worker could not be started.",
      { stage: "worker_launch", reason: "ENAMETOOLONG", command: "Get-Label" });
  }).post(routeRequest(valid));
  assert.equal(failed.status, 502);
  assert.deepEqual(await failed.json(), { detail: "The PowerShell worker could not be started.",
    diagnostic: { stage: "worker_launch", reason: "ENAMETOOLONG", command: "Get-Label" } });
  const unexpected = await routeModule(() => { throw new TypeError("token eyJabc tenant secret"); }).post(routeRequest(valid));
  assert.equal(unexpected.status, 502);
  const body = await unexpected.json();
  assert.deepEqual(body.diagnostic, { stage: "route", reason: "unexpected_server_error" });
  assert.doesNotMatch(JSON.stringify(body), /eyJ|secret/);
  for (const [request, reason] of [[routeRequest("{"), "invalid_request_json"],
    [routeRequest(JSON.stringify({ tenant, token: "t", mode: "other" })), "invalid_request"],
    [routeRequest(valid, "text/plain"), "invalid_request"]]) {
    const response = await ok.post(request);
    assert.equal(response.status, 400);
    assert.equal((await response.json()).diagnostic.reason, reason);
  }
});

test("normal Purview collection keeps its own path and result validation", async () => {
  const loaded = load({ NEXT_PUBLIC_PURVIEW_READ_PILOT: undefined, PURVIEW_DETAIL_SHAPE_PILOT: undefined },
    call => [null, JSON.stringify({ connection: "accepted", sessionIdentity: "verified", imports: { [call.job.command]: true },
      cleanup: "confirmed", stage: "complete", execution: "empty", count: 0, invalidRecords: 0, limitExceeded: false,
      records: [], capturedAt: "2026-12-11T00:00:00Z" })]);
  const collected = await loaded.collectPurviewConfiguration(request(), token(), tenant, ["purview:sensitivity-labels"]);
  assert.equal(collected.payload.results[0].status, "empty");
  const { job, args } = loaded.calls[0];
  assert.deepEqual([job.collect, job.readOnly, job.detailShape, job.targeted], [true, true, false, false]);
  assert.equal(decodeArgument(loaded.calls[0]), loaded.STDIN_SCRIPT_LAUNCHER);
  assert.ok(args.at(-1).length < 32_767 - 200);
  // A worker that never started still fails closed as before (no records are invented).
  await assert.rejects(load({ NEXT_PUBLIC_PURVIEW_READ_PILOT: undefined }, () => [Object.assign(new Error("x"), { code: 1 }), ""])
    .collectPurviewConfiguration(request(), token(), tenant, ["purview:sensitivity-labels"]), error => error.status === 502);
});

test("the client never throws, sanitizes failure details and reuses the shared panel", async () => {
  const lib = fs.readFileSync(new URL("../lib/entra-final-config.ts", import.meta.url), "utf8");
  const start = lib.indexOf("const DIAGNOSTIC_KEYS");
  const snippet = lib.slice(start, lib.indexOf("export async function runPurviewPropertyDiagnostic"));
  const context = { exports: {} };
  vm.runInNewContext(ts.transpileModule(snippet, { compilerOptions: { module: ts.ModuleKind.CommonJS,
    target: ts.ScriptTarget.ES2022 } }).outputText, context);
  const sanitize = value => JSON.parse(JSON.stringify(context.exports.sanitizePurviewDiagnostic(value)));
  assert.deepEqual(sanitize({ stage: "worker_launch", reason: "ENAMETOOLONG", extra: "x", command: "Get-Label" }),
    { stage: "worker_launch", reason: "ENAMETOOLONG", command: "Get-Label" });
  assert.deepEqual(sanitize({ stage: "route", reason: "user@example.invalid has spaces" }), { stage: "route" });
  assert.equal(sanitize({ reason: "x" }), null);
  assert.match(lib, /mode: "property_diagnostic"/);
  assert.match(lib, /acquireExchangeSession\(tenant, false\)[\s\S]{0,400}"\/api\/m365\/exchange\/purview-pilot"/);
  const page = fs.readFileSync(new URL("../app/(authenticated)/generate/final-config/page.tsx", import.meta.url), "utf8");
  assert.match(page, /purviewPropertyDiagnosticVisible &&\s*<IntuneDiagnosticPanel[^>]*title="Purview Property Diagnostic" summarize=\{purviewPropertySummary\}/);
  const explorer = fs.readFileSync(new URL("../components/tasks/EntraExplorer.tsx", import.meta.url), "utf8");
  assert.match(explorer, /\(purviewPilotEnabled \? !purviewPropertyDiagnostic : defenderPilotEnabled\) &&/);
});

test("the shared panel shows, copies and clears a Purview success or sanitized failure", async () => {
  const panel = fs.readFileSync(new URL("../components/tasks/IntuneDiagnosticPanel.tsx", import.meta.url), "utf8");
  const compiled = ts.transpileModule(panel, { compilerOptions: { module: ts.ModuleKind.CommonJS,
    target: ts.ScriptTarget.ES2022, jsx: ts.JsxEmit.ReactJSX } }).outputText;
  const values = [];
  let cursor = 0;
  let clipboard = "";
  const react = { useState(initial) { const i = cursor++; if (!(i in values)) values[i] = initial;
    return [values[i], value => { values[i] = value; }]; },
  useRef(initial) { const i = cursor++; if (!(i in values)) values[i] = { current: initial }; return values[i]; },
  useEffect() { cursor++; } };
  const jsx = (type, props) => ({ type, props });
  const context = { exports: {}, navigator: { clipboard: { writeText: async text => { clipboard = text; } } },
    require: name => name === "react" ? react : name === "antd" ? { Button: "Button" }
      : name === "react/jsx-runtime" ? { jsx, jsxs: jsx } : (() => { throw new Error(name); })() };
  vm.runInNewContext(compiled, context);
  const summary = context.exports.purviewPropertySummary;
  const outcome = execution => ({ connection: "accepted", sessionIdentity: "verified", cleanup: "confirmed",
    stage: "complete", execution });
  const success = { tokenValidation: "passed", detailMode: "property_diagnostic", commands: {
    "Get-Label": outcome("captured"), "Get-LabelPolicy": outcome("captured"),
    "Get-DlpCompliancePolicy": outcome("empty"), "Get-DlpComplianceRule": outcome("captured") } };
  assert.equal(summary(null), "Ready");
  assert.equal(summary(success), "Completed");
  assert.equal(summary({ ...success, detailMode: "base" }), "Error");
  assert.equal(summary({ ...success, commands: { ...success.commands, "Get-Label": { ...outcome("captured"), cleanup: "unconfirmed" } } }), "Error");
  const failure = { status: 502, detail: "The PowerShell worker could not be started.",
    diagnostic: { stage: "worker_launch", reason: "ENAMETOOLONG", command: "Get-Label" } };
  assert.equal(summary(failure), "Error");
  let runs = 0;
  const props = { runDiagnostic: async () => (runs++, failure), title: "Purview Property Diagnostic", summarize: summary };
  const render = () => { cursor = 0; return context.exports.default(props); };
  const find = (tree, predicate) => {
    if (!tree || typeof tree !== "object") return null;
    if (predicate(tree)) return tree;
    for (const child of [tree.props?.children].flat(Infinity)) { const found = find(child, predicate); if (found) return found; }
    return null;
  };
  const button = (tree, label) => find(tree, node => node.type === "Button" && node.props?.children === label);
  let tree = render();
  assert.equal(runs, 0, "never runs on render");
  assert.equal(button(tree, "Copy JSON").props.disabled, true);
  const first = button(tree, "Run Diagnostic").props.onClick();
  const second = button(tree, "Run Diagnostic").props.onClick();
  await Promise.all([first, second]);
  assert.equal(runs, 1, "duplicate run prevented");
  tree = render();
  assert.equal(find(tree, node => node.props?.role === "status").props.children, "Error");
  const output = find(tree, node => node.type === "pre");
  assert.equal(output.props.children, JSON.stringify(failure, null, 2));
  await button(tree, "Copy JSON").props.onClick();
  assert.deepEqual(JSON.parse(clipboard), failure);
  button(render(), "Clear").props.onClick();
  tree = render();
  assert.equal(find(tree, node => node.type === "pre"), null);
  assert.equal(find(tree, node => node.props?.role === "status").props.children, "Ready");
});

// Real Windows PowerShell 5.1 with stub cmdlets: proves the stdin launcher decodes and runs the full worker in
// diagnostic mode. No ExchangeOnlineManagement import, connection or network call takes place.
test("the real launcher runs the full worker from stdin in diagnostic mode", { skip: process.platform !== "win32" }, async () => {
  const { spawnSync } = await import("node:child_process");
  const { gzipSync } = await import("node:zlib");
  const mock = String.raw`
$script:connected = $false
function Import-Module { param($Name, $RequiredVersion, $ErrorAction) }
function Get-ConnectionInformation {
    if ($script:connected) { [pscustomobject]@{ State='Connected'; TokenStatus='Active'; IsEopSession=$true;
        CertificateAuthentication=$false; TenantID='11111111-1111-1111-1111-111111111111' } }
}
function Connect-IPPSSession { param($AccessToken,$UserPrincipalName,$CommandName,$ShowBanner,$EnableErrorReporting,$ErrorAction)
    $script:connected = $true }
function Disconnect-ExchangeOnline { param($Confirm,$ErrorAction) $script:connected = $false }
function Get-Command { param($Name,[switch]$ListImported,$ErrorAction)
    [pscustomobject]@{ Name=$Name; CommandType='Function'; ModuleName='tmp_mock';
        Parameters=@{ IncludeDetailedLabelActions=[pscustomobject]@{ ParameterType=[switch] } } } }
function Get-Label { param([switch]$IncludeDetailedLabelActions,$ErrorAction)
    [pscustomobject]@{ Name='Synthetic label'; Tooltip="Line one` + "`r`n" + String.raw`Line two"; ContentType='File, Email';
        Guid=[guid]'aaaaaaaa-0000-0000-0000-000000000001'; EncryptionEnabled=$IncludeDetailedLabelActions.IsPresent;
        Settings=@('[contenttype, File, Email]'); LabelActions=@() } }
function Get-LabelPolicy { param($ErrorAction)
    [pscustomobject]@{ Name='Synthetic policy'; Labels=@('aaaaaaaa-0000-0000-0000-000000000001');
        Settings=@('[outlookdefaultlabel, None]') } }
function Get-DlpCompliancePolicy { param($ErrorAction)
    [pscustomobject]@{ Name='Synthetic DLP'; Mode='TestWithNotifications'; ExchangeLocation=@() } }
function Get-DlpComplianceRule { param($ErrorAction)
    $restrict = @(@{ setting = 'UploadText'; value = 'Block' })
    [pscustomobject]@{ Name='Synthetic rule'; BlockAccess=$true; RestrictAccess=$restrict;
        GenerateAlert=@('true','synthetic@example.invalid'); NotifyUser=@('SiteAdmin') } }
`;
  const source = fs.readFileSync(new URL("../app/api/m365/exchange/mail-flow.ts", import.meta.url), "utf8").replace(/\r\n/g, "\n");
  const workerText = source.slice(source.indexOf("const purviewImportScript = String.raw`") + "const purviewImportScript = String.raw`".length,
    source.indexOf("\n`;", source.indexOf("const purviewImportScript")) + 1);
  const launcherMatch = source.match(/export const STDIN_SCRIPT_LAUNCHER = ((?:"[^"]*"\s*\+?\s*)+);/);
  const launcher = vm.runInNewContext(launcherMatch[1]);
  for (const command of ["Get-Label", "Get-LabelPolicy", "Get-DlpCompliancePolicy", "Get-DlpComplianceRule"]) {
    const input = gzipSync(Buffer.from(mock + workerText, "utf8")).toString("base64") + "\n" + JSON.stringify({
      token: "synthetic", tenant, operator: "operator@example.invalid", categories: [], command, readOnly: true,
      detailShape: true, collect: false, importOnly: false, targeted: false });
    const run = spawnSync(`${process.env.SystemRoot || "C:\\Windows"}\\System32\\WindowsPowerShell\\v1.0\\powershell.exe`,
      ["-NoLogo", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "RemoteSigned", "-EncodedCommand",
        Buffer.from(launcher, "utf16le").toString("base64")], { input, encoding: "utf8", timeout: 60_000, windowsHide: true });
    assert.equal(run.status, 0, `${command}: ${run.stderr.slice(0, 600)}`);
    const result = JSON.parse(run.stdout.trim());
    assert.deepEqual([result.connection, result.sessionIdentity, result.cleanup, result.stage, result.execution],
      ["accepted", "verified", "confirmed", "complete", "captured"], command);
    assert.doesNotMatch(run.stdout, /Synthetic label|Synthetic rule|synthetic@example|operator@example|aaaaaaaa-0000/);
    if (command === "Get-Label") {
      assert.equal(result.markers["Tooltip.text"].line_break_or_tab, 1);
      assert.equal(result.markers["Command.parameter"].IncludeDetailedLabelActions, 1);
      assert.equal(result.fields.EncryptionEnabled.present, 1);
      // [key, value] settings text is classified as a key-value pair, not as malformed JSON.
      assert.deepEqual(result.detailShapes.Settings.formats, { key_value_pair: 1 });
    }
    if (command === "Get-DlpComplianceRule") {
      assert.ok(Object.keys(result.markers).length > 0);
      assert.equal(result.fields.RestrictAccess.present, 1);
    }
  }
});

// Real Windows PowerShell with a stub Get-DlpCompliancePolicy; returns the records the worker projects.
async function collectDlpPolicies(policies) {
    const { spawnSync } = await import("node:child_process");
    const { gzipSync } = await import("node:zlib");
    const mock = String.raw`
$script:connected = $false
function Import-Module { param([Parameter(ValueFromRemainingArguments)]$rest) }
function Get-ConnectionInformation { if ($script:connected) { [pscustomobject]@{ State='Connected'; TokenStatus='Active';
    IsEopSession=$true; CertificateAuthentication=$false; TenantID='${tenant}' } } }
function Connect-IPPSSession { param($AccessToken,$UserPrincipalName,$CommandName,$ShowBanner,$EnableErrorReporting,$ErrorAction) $script:connected = $true }
function Disconnect-ExchangeOnline { param($Confirm,$ErrorAction) $script:connected = $false }
function Get-Command { param($Name,[switch]$ListImported,$ErrorAction) [pscustomobject]@{ Name=$Name; CommandType='Function'; ModuleName='tmp_mock'; Parameters=@{} } }
function Get-DlpCompliancePolicy { param($ErrorAction)
${policies} }
`;
    const text = source.replace(/\r\n/g, "\n");
    const start = text.indexOf("const purviewImportScript = String.raw`") + "const purviewImportScript = String.raw`".length;
    const launcher = vm.runInNewContext(text.match(/export const STDIN_SCRIPT_LAUNCHER = ((?:"[^"]*"\s*\+?\s*)+);/)[1]);
    const run = spawnSync(`${process.env.SystemRoot || "C:\\Windows"}\\System32\\WindowsPowerShell\\v1.0\\powershell.exe`,
      ["-NoLogo", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "RemoteSigned", "-EncodedCommand",
        Buffer.from(launcher, "utf16le").toString("base64")], { encoding: "utf8", timeout: 60_000, windowsHide: true,
        input: gzipSync(Buffer.from(mock + text.slice(start, text.indexOf("\n`;", start) + 1), "utf8")).toString("base64") + "\n"
          + JSON.stringify({ token: "synthetic", tenant, operator: "operator@example.invalid", categories: [],
            command: "Get-DlpCompliancePolicy", readOnly: true, collect: true }) });
    assert.equal(run.status, 0, run.stderr.slice(0, 600));
    const result = JSON.parse(run.stdout.trim());
    assert.equal(result.execution, "captured", run.stdout.slice(0, 600));
    return result.records;
}

test("normal collection sends Power BI exclusions only for a policy that covers all workspaces",
  { skip: process.platform !== "win32" }, async () => {
    const records = await collectDlpPolicies(`
    $all = [Collections.ArrayList]@([pscustomobject]@{ Name='All' })
    [pscustomobject]@{ Name='All but two'; PowerBIDlpLocation=$all; PowerBIDlpLocationException=[Collections.ArrayList]@('w1', 'w2') }
    [pscustomobject]@{ Name='All, none'; PowerBIDlpLocation=@('All'); PowerBIDlpLocationException=@() }
    [pscustomobject]@{ Name='One'; PowerBIDlpLocation=@('w3'); PowerBIDlpLocationException=@() }
    [pscustomobject]@{ Name='No Power BI'; PowerBIDlpLocation=@(); PowerBIDlpLocationException=$null }
    [pscustomobject]@{ Name='Other type'; PowerBIDlpLocation=@('All'); PowerBIDlpLocationException=5 }`);
    assert.deepEqual(records.map(record => [record.Name, record.PowerBIDlpLocation, record.PowerBIDlpLocationException]), [
      ["All but two", ["All"], ["w1", "w2"]], ["All, none", ["All"], []], ["One", ["w3"], undefined],
      ["No Power BI", [], undefined], ["Other type", ["All"], { invalidType: true }]]);
  });

test("normal collection reads Exchange and OneDrive exclusions only for a policy that includes the location",
  { skip: process.platform !== "win32" }, async () => {
    const records = await collectDlpPolicies(`
    $all = @([pscustomobject]@{ Name='All'; Type=1 })
    $json = '{"DisplayName":"Finance","PrimarySmtpAddress":"finance@example.invalid"}'
    [pscustomobject]@{ Name='Values'; ExchangeLocation=$all; ExchangeSenderMemberOf=@('{"DisplayName":"No address"}')
        ExchangeSenderMemberOfException=[Collections.ArrayList]@($json, 'plain@example.invalid', [pscustomobject]@{ Name='Object' })
        ExchangeAdaptiveScopesException=@('Scope A'); OneDriveLocation=@(); ExceptIfOneDriveSharedBy=@() }
    [pscustomobject]@{ Name='None'; ExchangeLocation=$all; ExchangeSenderMemberOf=@(); ExchangeSenderMemberOfException=@()
        ExchangeAdaptiveScopesException=@(); OneDriveLocation=$all; ExceptIfOneDriveSharedBy=$null; ExceptIfOneDriveSharedByMemberOf=@($json) }
    [pscustomobject]@{ Name='Not included'; ExchangeLocation=@(); ExchangeSenderMemberOf=@(); ExchangeSenderMemberOfException=$null
        SharePointAdaptiveScopes=@(); OneDriveLocation=$null; ExceptIfOneDriveSharedBy=@() }
    [pscustomobject]@{ Name='Missing'; ExchangeLocation=$all }
    [pscustomobject]@{ Name='Adaptive'; ExchangeLocation=@(); ExchangeAdaptiveScopes=@('Scope A'); ExchangeSenderMemberOf=@()
        ExchangeSenderMemberOfException=@(); ExchangeAdaptiveScopesException=@(); SharePointAdaptiveScopesException=@() }
    [pscustomobject]@{ Name='Unreadable'; ExchangeLocation=$all; ExchangeSenderMemberOf=5
        ExchangeSenderMemberOfException=@('{"Unknown":"shape"}') }`);
    const names = ["ExchangeSenderMemberOf", "ExchangeSenderMemberOfException", "ExchangeAdaptiveScopesException",
      "SharePointAdaptiveScopes", "ExceptIfOneDriveSharedBy", "ExceptIfOneDriveSharedByMemberOf"];
    assert.deepEqual(records.map(record => [record.Name,
      Object.fromEntries(names.filter(name => name in record).map(name => [name, record[name]]))]), [
      ["Values", { ExchangeSenderMemberOf: ["No address"], ExchangeAdaptiveScopesException: ["Scope A"],
        ExchangeSenderMemberOfException: ["finance@example.invalid", "plain@example.invalid", "Object"] }],
      ["None", { ExchangeSenderMemberOf: [], ExchangeSenderMemberOfException: [], ExceptIfOneDriveSharedBy: null,
        ExceptIfOneDriveSharedByMemberOf: ["finance@example.invalid"] }],
      ["Not included", {}], ["Missing", {}],
      ["Adaptive", { ExchangeSenderMemberOf: [], ExchangeSenderMemberOfException: [], ExchangeAdaptiveScopesException: [] }],
      ["Unreadable", { ExchangeSenderMemberOf: { invalidType: true }, ExchangeSenderMemberOfException: { invalidType: true } }]]);
  });

test("the server accepts the corrected key-value settings format and keeps other shape tokens allowlisted", async () => {
  const shaped = (formats) => call => {
    const output = JSON.parse(workerOutput(call.job.command));
    if (call.job.command === "Get-Label") {
      output.detailShapes = { Settings: { formats, keys: {}, unknownKeys: 0, truncated: 0, inspected: 1 } };
    }
    return [null, JSON.stringify(output)];
  };
  const accepted = await load({}, shaped({ key_value_pair: 1 }))
    .readPurviewImportPilot(request(), token(), tenant, "property_diagnostic");
  assert.deepEqual(JSON.parse(JSON.stringify(accepted.commands["Get-Label"].detailShapes.Settings.formats)),
    { key_value_pair: 1 });
  assert.equal(accepted.commands["Get-Label"].elementCountCoverage, "all_returned_records");
  await assert.rejects(load({}, shaped({ invented_format: 1 }))
    .readPurviewImportPilot(request(), token(), tenant, "property_diagnostic"), error => error.status === 502);
});

test("the worker projects the verified follow-up properties in normal collection with bounded shapes", () => {
  const block = script.slice(script.indexOf("$fields = @{"), script.indexOf("$detailFields = @{"));
  for (const name of ["ImmutableId", "Conditions", "TeamsVideoWatermark", "EncryptionProtectionType",
    "PolicyRBACScopes", "EnforcementPlanes", "IsSimulationPolicy", "Locations", "ExchangeLocationException",
    "EndpointDlpRestrictions", "RestrictWebGrounding", "EnforcePortalAccess", "BlockAccessScope",
    "NotifyUserType", "NotifyAllowOverride", "ReportSeverityLevel", "AlertProperties"]) {
    assert.match(block, new RegExp(`'${name}'`), name);
  }
  assert.match(script, /\$entries\.Count -ge 128 -or \$item -isnot \[Collections\.IDictionary\] -or \$item\.Count -gt 32/);
  assert.match(script, /\$items\.Count -ge 16 -or \$item -isnot \[string\] -or \$item\.Length -gt 65536/);
  assert.match(script, /\$name -in @\('AdvancedRule', 'Locations'\) -and \$value -is \[string\]/);
  // Diagnostic limits match the collection: 64 KiB text, depth 32 for nested JSON markers.
  assert.match(script, /if \(\$value\.Length -gt 65536\) \{ \$format = 'over_limit' \}/);
  assert.doesNotMatch(script, /\$value\.Length -gt 16384/);
  assert.match(script, /if \(\$depth -ge 32\) \{ Add-Marker "\$prefix\.depth" 'over_32'; return \}/);
  assert.match(script, /ConvertTo-Json -Depth 12 -Compress/);
});

test("the real launcher runs normal collection with the new rule and policy projections", { skip: process.platform !== "win32" }, async () => {
  const { spawnSync } = await import("node:child_process");
  const { gzipSync } = await import("node:zlib");
  const mock = String.raw`
$script:connected = $false
function Import-Module { param($Name, $RequiredVersion, $ErrorAction) }
function Get-ConnectionInformation {
    if ($script:connected) { [pscustomobject]@{ State='Connected'; TokenStatus='Active'; IsEopSession=$true;
        CertificateAuthentication=$false; TenantID='11111111-1111-1111-1111-111111111111' } }
}
function Connect-IPPSSession { param($AccessToken,$UserPrincipalName,$CommandName,$ShowBanner,$EnableErrorReporting,$ErrorAction)
    $script:connected = $true }
function Disconnect-ExchangeOnline { param($Confirm,$ErrorAction) $script:connected = $false }
function Get-Command { param($Name,[switch]$ListImported,$ErrorAction) [pscustomobject]@{ Name=$Name } }
function Get-DlpComplianceRule { param($ErrorAction)
    $endpoint = [Collections.ArrayList]::new()
    [void]$endpoint.Add(@{ setting='Print'; value='Audit' })
    [void]$endpoint.Add(@{ value='Block'; networkLocation='Synthetic' })
    [pscustomobject]@{ Name='Synthetic rule'; Policy=[guid]'aaaaaaaa-0000-0000-0000-000000000002'; Mode='Enforce';
        BlockAccess=$false; EndpointDlpRestrictions=$endpoint; RestrictWebGrounding=$false;
        AlertProperties=@{ AggregationType='None' }; AdvancedRule=('{"Version":"1.0","Condition":{"ConditionName":"X","Value":"' + ('a' * 20000) + '"}}') } }
`;
  const source = fs.readFileSync(new URL("../app/api/m365/exchange/mail-flow.ts", import.meta.url), "utf8").replace(/\r\n/g, "\n");
  const workerText = source.slice(source.indexOf("const purviewImportScript = String.raw`") + "const purviewImportScript = String.raw`".length,
    source.indexOf("\n`;", source.indexOf("const purviewImportScript")) + 1);
  const launcher = vm.runInNewContext(source.match(/export const STDIN_SCRIPT_LAUNCHER = ((?:"[^"]*"\s*\+?\s*)+);/)[1]);
  const input = gzipSync(Buffer.from(mock + workerText, "utf8")).toString("base64") + "\n" + JSON.stringify({
    token: "synthetic", tenant, operator: "operator@example.invalid", categories: [], command: "Get-DlpComplianceRule",
    readOnly: true, detailShape: false, collect: true, importOnly: false, targeted: false });
  const run = spawnSync(`${process.env.SystemRoot || "C:\\Windows"}\\System32\\WindowsPowerShell\\v1.0\\powershell.exe`,
    ["-NoLogo", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "RemoteSigned", "-EncodedCommand",
      Buffer.from(launcher, "utf16le").toString("base64")], { input, encoding: "utf8", timeout: 60_000, windowsHide: true });
  assert.equal(run.status, 0, run.stderr.slice(0, 600));
  const result = JSON.parse(run.stdout.trim());
  assert.deepEqual([result.execution, result.cleanup, result.invalidRecords], ["captured", "confirmed", 0]);
  const [rule] = result.records;
  assert.equal(rule.Mode, "Enforce");
  assert.equal(rule.RestrictWebGrounding, false);
  assert.deepEqual(rule.EndpointDlpRestrictions.map(entry => Object.fromEntries(entry.Entries.map(pair => [pair.Key, pair.Value]))),
    [{ setting: "Print", value: "Audit" }, { value: "Block", networkLocation: "Synthetic" }]);
  assert.deepEqual(rule.AlertProperties, [{ Entries: [{ Key: "AggregationType", Value: "None" }] }]);
  assert.equal(rule.AdvancedRule.length, 20000 + '{"Version":"1.0","Condition":{"ConditionName":"X","Value":""}}'.length);
});
