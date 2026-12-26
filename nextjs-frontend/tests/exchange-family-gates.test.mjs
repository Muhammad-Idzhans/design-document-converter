import "./offline.mjs";
import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import vm from "node:vm";
import ts from "typescript";
import { runtimeModule } from "./m365-runtime.mjs";
import { createRequire } from "node:module";

// The real route and the real mail-flow gates. PowerShell is never started: execFile is a recording stub, and the
// tokens are unsigned synthetic JWTs. Nothing here contacts Microsoft.
const require = createRequire(import.meta.url);
const compile = path => ts.transpileModule(fs.readFileSync(new URL(path, import.meta.url), "utf8"), {
  compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022 },
}).outputText;
const tenant = "11111111-1111-1111-1111-111111111111";
const operator = "22222222-2222-2222-2222-222222222222";
const client = "33333333-3333-3333-3333-333333333333";
const other = "44444444-4444-4444-4444-444444444444";
const captured = "2026-12-08T00:00:00.000Z";
const SWITCHES = {
  exchange: ["EXCHANGE_COLLECTION_ENABLED", "NEXT_PUBLIC_EXCHANGE_TOKEN_PROBE"],
  defender: ["DEFENDER_COLLECTION_ENABLED", "NEXT_PUBLIC_DEFENDER_COLLECTION"],
  purview: ["PURVIEW_COLLECTION_ENABLED", "NEXT_PUBLIC_PURVIEW_COLLECTION"],
};
const b64 = value => Buffer.from(JSON.stringify(value)).toString("base64url");
const token = (claims = {}) => `${b64({ alg: "RS256" })}.${b64({ aud: "https://outlook.office365.com",
  scp: "Exchange.Manage", tid: tenant, oid: operator, azp: client, exp: Math.floor(Date.now() / 1000) + 600, ...claims })}.sig`;
const purviewWorker = { connection: "accepted", sessionIdentity: "verified", cleanup: "confirmed", stage: "complete",
  imports: {}, execution: "empty", count: 0, invalidRecords: 0, limitExceeded: false, records: [], capturedAt: captured };

function route({ server = [], public: visible = [], overrides = {}, workerResult = "normal" } = {}) {
  const calls = { powershell: [], forwarded: [] };
  const env = { NODE_ENV: "development", NEXTAUTH_URL: "http://localhost:3000", NEXTAUTH_SECRET: "session",
    ENTRA_RENDER_SECRET: "x".repeat(32), EXCHANGE_PROBE_TENANT_ID: tenant, EXCHANGE_PROBE_OPERATOR_ID: operator,
    EXCHANGE_PROBE_OPERATOR_UPN: "operator@example.invalid", NEXT_PUBLIC_AZURE_CLIENT_ID: client,
    DEFENDER_PHASE3H_COLLECTION: "1", SystemRoot: "C:\\Windows" };
  for (const service of server) env[SWITCHES[service][0]] = "1";
  for (const service of visible) env[SWITCHES[service][1]] = "1";
  Object.assign(env, overrides);
  const processStub = { env, platform: "win32" };
  const nextAuth = { getToken: async () => ({ sub: "owner" }) };
  const mailFlow = { exports: {}, Buffer, URL, Date, TextDecoder, process: processStub, require: name => {
    if (name === "../runtime") return runtimeModule(processStub);
    if (name === "next-auth/jwt") return nextAuth;
    if (name === "node:child_process") return { execFile: (_file, _args, _options, callback) => {
      const stdin = { on() {}, end(input) {
        // The Purview worker sends its compressed source as the first stdin line, then the job JSON.
        const job = JSON.parse(input.startsWith("{") ? input : input.slice(input.indexOf("\n") + 1));
        calls.powershell.push(job.command ?? job.categories);
        if (workerResult === "killed") {
          callback(Object.assign(new Error("terminated worker"), { killed: true, signal: "SIGTERM" }), "");
        } else {
          callback(null, job.command && job.command.startsWith("Get-Dlp") || job.command === "Get-Label"
            ? JSON.stringify({ ...purviewWorker, imports: { [job.command]: true } }) : "null");
        }
      } };
      return { stdin };
    } };
    return require(name);
  } };
  vm.runInNewContext(compile("../app/api/m365/exchange/mail-flow.ts"), mailFlow);
  const context = { exports: {}, Buffer, Response, FormData, AbortSignal, URL, process: processStub,
    fetch: async (_url, options) => (calls.forwarded.push(options),
      Response.json({ task_id: "entra-aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa" }, { status: 202 })),
    require: name => {
      if (name === "next-auth/jwt") return nextAuth;
      if (name.includes("exchange/mail-flow")) return mailFlow.exports;
      if (name.includes("entra/public-dns") || name === "../public-dns") return { publicDnsLookupEnabled: () => false };
      if (name.includes("intune/controlled-generate/collector")) return { INTUNE_CATEGORIES: ["intune:device-compliance"] };
      if (name.includes("teams/collector")) return { TEAMS_CATEGORIES: [], TeamsCollectionError: class extends Error {} };
      // Complete stubs for the Teams and SharePoint modules the route imports (both off in these tests).
      if (name.includes("teams/delegation")) return { teamsCollectionEnabled: () => false,
        teamsInteractiveSignInEnabled: () => false, teamsAuthenticationConflict: () => false,
        teamsConnectionCheckOnly: () => false, teamsDedicatedClientId: () => "" };
      if (name.includes("sharepoint/collector")) return { SHAREPOINT_CATEGORIES: ["sharepoint:active-sites",
        "sharepoint:deleted-sites", "sharepoint:sharing", "sharepoint:access-control"],
        SharePointCollectionError: class extends Error {} };
      if (name.includes("sharepoint/obo-auth")) return { sharePointCollectionEnabled: () => false };
      return {};
    } };
  vm.runInNewContext(compile("../app/api/m365/entra/generate/route.ts"), context);
  return { post: context.exports.POST, calls };
}

function request(selected, { exchangeToken = token(), selectedTenant = tenant, selectedOperator = operator } = {}) {
  const form = new FormData();
  form.set("projectTitle", "Synthetic"); form.set("clientName", "Client");
  form.set("selected", JSON.stringify(selected));
  form.set("snapshot", JSON.stringify({ tenant, captured, rows: [] }));
  form.set("exchangeToken", exchangeToken);
  return new Request("http://localhost:3000/api/m365/entra/generate", { method: "POST", body: form,
    headers: { host: "localhost:3000", origin: "http://localhost:3000", "sec-fetch-site": "same-origin",
      "x-exchange-selected-tenant": selectedTenant, "x-exchange-selected-operator": selectedOperator } });
}

const CATEGORY = { exchange: "exchange:mail-flow", defender: "defender:anti-spam", purview: "purview:sensitivity-labels" };

test("a browser-visible switch alone never authorizes collection; disabled services read nothing", async () => {
  for (const service of Object.keys(SWITCHES)) {
    for (const switches of [{ public: [service] }, {}]) {
      const run = route(switches);
      const response = await run.post(request([CATEGORY[service]]));
      // The shared local runtime check (404) or the per-service gate (503) rejects first.
      assert.ok([404, 503].includes(response.status), `${service} ${JSON.stringify(switches)}`);
      assert.equal(run.calls.powershell.length + run.calls.forwarded.length, 0);
    }
  }
});

test("the server switch authorizes collection with or without the selector switch", async () => {
  for (const visible of [["purview"], []]) {
    const run = route({ server: ["purview"], public: visible });
    const response = await run.post(request(["purview:sensitivity-labels"]));
    assert.equal(response.status, 202, JSON.stringify(visible) + " " + JSON.stringify(await response.clone().json()));
    assert.deepEqual(run.calls.powershell, ["Get-Label"]);
    assert.equal(run.calls.forwarded[0].headers["X-M365-Verified-Purview"], "1");
    assert.equal(run.calls.forwarded[0].body.has("exchangeToken"), false);
  }
  // Exchange and Defender reach their unchanged PowerShell readers once authorized; the stub returns no result.
  for (const service of ["exchange", "defender"]) {
    const run = route({ server: [service], public: [service] });
    const response = await run.post(request([CATEGORY[service]]));
    assert.equal(response.status, 502, service);
    assert.equal(run.calls.powershell.length, 1, service);
    assert.equal(run.calls.forwarded.length, 0);
  }
});

test("a killed PowerShell worker reaches the timeout probe and fails combined generation closed", async () => {
  const run = route({ server: ["purview"], workerResult: "killed" });
  const response = await run.post(request(["overview", "purview:sensitivity-labels"]));
  assert.equal(response.status, 504);
  assert.match((await response.json()).detail, /Purview Get-Label did not finish within the time limit/);
  assert.deepEqual(run.calls.powershell, ["Get-Label"]);
  assert.equal(run.calls.forwarded.length, 0);
});

test("mixed requests stop before any read when one selected service is disabled", async () => {
  for (const [server, selected] of [
    [["purview"], ["defender:anti-spam", "purview:sensitivity-labels"]],
    [["exchange", "defender"], ["exchange:mail-flow", "defender:anti-spam", "purview:dlp-policies"]],
    [["defender", "purview"], ["exchange:mail-flow", "purview:sensitivity-labels"]],
  ]) {
    const run = route({ server, public: ["exchange", "defender", "purview"] });
    const response = await run.post(request(selected));
    assert.equal(response.status, 503, JSON.stringify(selected));
    assert.equal(run.calls.powershell.length + run.calls.forwarded.length, 0);
  }
  const all = route({ server: ["defender", "purview"], public: [] });
  const response = await all.post(request(["purview:dlp-policies", "purview:sensitivity-labels"]));
  assert.equal(response.status, 202);
  assert.deepEqual(all.calls.powershell, ["Get-DlpCompliancePolicy", "Get-Label", "Get-DlpComplianceRule"]);
});

test("enabled services still reject the wrong tenant, operator or token before any read", async () => {
  for (const service of Object.keys(SWITCHES)) {
    for (const options of [{ selectedTenant: other }, { selectedOperator: other },
      { exchangeToken: token({ oid: other }) }, { exchangeToken: token({ tid: other }) },
      { exchangeToken: token({ scp: "User.Read" }) }]) {
      const run = route({ server: [service], public: [service] });
      const response = await run.post(request([CATEGORY[service]], options));
      assert.equal(response.status, 403, `${service} ${JSON.stringify(options).slice(0, 60)}`);
      assert.equal(run.calls.powershell.length + run.calls.forwarded.length, 0);
    }
  }
});

test("server switches require the local Windows development runtime", async () => {
  for (const overrides of [{ NODE_ENV: "production" }, { NEXTAUTH_URL: "https://example.invalid" }]) {
    for (const service of Object.keys(SWITCHES)) {
      const run = route({ server: [service], public: [service], overrides });
      const response = await run.post(request([CATEGORY[service]]));
      assert.ok([403, 404].includes(response.status), `${service} ${JSON.stringify(overrides)}`);
      assert.equal(run.calls.powershell.length + run.calls.forwarded.length, 0);
    }
  }
});
