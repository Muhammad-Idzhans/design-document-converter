import "./offline.mjs";
import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import vm from "node:vm";
import ts from "typescript";

const source = fs.readFileSync(new URL("../app/api/m365/intune/read-pilot/route.ts", import.meta.url), "utf8");
const compiled = ts.transpileModule(source, { compilerOptions: { module: ts.ModuleKind.CommonJS,
  target: ts.ScriptTarget.ES2022 } }).outputText;
const tenant = "11111111-1111-1111-1111-111111111111";
const operator = "22222222-2222-2222-2222-222222222222";
const client = "33333333-3333-3333-3333-333333333333";
const policyId = "44444444-4444-4444-4444-444444444444";
const targetId = "55555555-5555-5555-5555-555555555555";
const token = (scopes) => ["eyJhbGciOiJub25lIn0", Buffer.from(JSON.stringify({
  aud: "https://graph.microsoft.com", tid: tenant, oid: operator, azp: client,
  scp: scopes, exp: Math.floor(Date.now() / 1000) + 3600,
})).toString("base64url"), "signature"].join(".");
const required = "DeviceManagementConfiguration.Read.All DeviceManagementApps.Read.All";

function route({ phase2 = true, enabled = true, scopes = required, pages = {}, selectedOperator = operator } = {}) {
  const calls = [];
  const processMock = { platform: "win32", env: { NODE_ENV: "development",
    NEXT_PUBLIC_INTUNE_READ_PILOT: enabled ? "1" : "", INTUNE_PILOT_PHASE2: phase2 ? "1" : "",
    NEXTAUTH_URL: "http://localhost:3000", NEXTAUTH_SECRET: "synthetic-test-only",
    EXCHANGE_PROBE_TENANT_ID: tenant, EXCHANGE_PROBE_OPERATOR_ID: operator,
    NEXT_PUBLIC_AZURE_CLIENT_ID: client } };
  const context = { exports: {}, Buffer, URL, Response, AbortController, setTimeout, clearTimeout,
    process: processMock, require: (name) => name === "next-auth/jwt"
      ? { getToken: async () => ({ sub: "synthetic-owner" }) } : (() => { throw new Error(name); })(),
    fetch: async (url, options) => {
      calls.push({ url, method: options.method });
      assert.equal(options.method, "GET");
      assert.match(url, /^https:\/\/graph\.microsoft\.com\/v1\.0\//);
      const payload = pages[url] ?? { value: [] };
      return new Response(JSON.stringify(payload), { status: 200 });
    } };
  vm.runInNewContext(compiled, context, { filename: "intune-read-pilot.js" });
  const request = { headers: new Headers({ host: "localhost:3000", origin: "http://localhost:3000",
    "sec-fetch-site": "same-origin", "content-type": "application/json",
    "x-intune-selected-tenant": tenant, "x-intune-selected-operator": selectedOperator }),
    text: async () => JSON.stringify({ tenant, token: token(scopes) }) };
  return { post: () => context.exports.POST(request), calls };
}

test("default-off and missing delegated scope stop before Graph", async () => {
  const disabled = route({ enabled: false });
  assert.equal((await disabled.post()).status, 404);
  assert.equal(disabled.calls.length, 0);
  const missingScope = route({ scopes: "DeviceManagementConfiguration.Read.All" });
  assert.equal((await missingScope.post()).status, 403);
  assert.equal(missingScope.calls.length, 0);
  const wrongOperator = route({ selectedOperator: "99999999-9999-9999-9999-999999999999" });
  assert.equal((await wrongOperator.post()).status, 403);
  assert.equal(wrongOperator.calls.length, 0);
});

test("oversized streamed Graph response stops before assignment reads", async () => {
  const config = "https://graph.microsoft.com/v1.0/deviceManagement/deviceConfigurations?$top=10";
  const diagnostic = route({ pages: { [config]: { value: [{ id: policyId,
    displayName: "X".repeat(270000) }] } } });
  const response = await diagnostic.post();
  const result = await response.json();
  assert.equal(result.commands["Device Configuration Policies"].status, "response_limit_exceeded");
  assert.equal(diagnostic.calls.length, 4);
});

test("original sample mode remains list-only", async () => {
  const config = "https://graph.microsoft.com/v1.0/deviceManagement/deviceConfigurations?$top=10";
  const diagnostic = route({ phase2: false, pages: { [config]: { value: [{ id: policyId,
    "@odata.type": "#microsoft.graph.androidGeneralDeviceConfiguration" }] } } });
  const result = await (await diagnostic.post()).json();
  assert.equal(result.mode, "intune_v1_read_only_sample");
  assert.equal(result.commands["Device Configuration Policies"].assignments, "not_read");
  assert.equal(diagnostic.calls.length, 4);
});

test("phase 2 bounds assignment reads and returns only sanitized shapes", async () => {
  const config = "https://graph.microsoft.com/v1.0/deviceManagement/deviceConfigurations?$top=10";
  const compliance = "https://graph.microsoft.com/v1.0/deviceManagement/deviceCompliancePolicies?$top=10";
  const assignment = `https://graph.microsoft.com/v1.0/deviceManagement/deviceConfigurations/${policyId}/assignments?$top=10`;
  const pages = {
    [config]: { value: [{ id: policyId, "@odata.type": "#microsoft.graph.androidGeneralDeviceConfiguration",
      displayName: "SECRET POLICY NAME", description: null, passwordRequired: false },
    { id: "invalid/id", "@odata.type": "#microsoft.graph.windows10GeneralConfiguration" }] },
    [compliance]: { value: [{ id: "invalid/id", "@odata.type": "#microsoft.graph.windows10CompliancePolicy" }] },
    [assignment]: { value: [{ id: targetId, "@odata.type": "#microsoft.graph.deviceConfigurationAssignment",
      target: { "@odata.type": "microsoft.graph.scopeTagGroupAssignmentTarget", targetType: "user",
        entraObjectId: targetId } }] },
  };
  const diagnostic = route({ pages });
  const response = await diagnostic.post();
  assert.equal(response.status, 200);
  const result = await response.json();
  assert.equal(result.mode, "intune_v1_subtypes_assignments");
  assert.equal(result.commands["Device Configuration Policies"].subtypes.allowlisted[
    "#microsoft.graph.windows10GeneralConfiguration"], 1);
  assert.equal(result.commands["Device Configuration Policies"].fields.description.null, 1);
  assert.equal(result.commands["Device Configuration Policies"].assignments.targetFields.entraObjectId.present, 1);
  assert.equal(result.commands["Device Compliance Policies"].assignments.status, "no_valid_sample_policy_id");
  assert.equal(diagnostic.calls.length, 5);
  assert.ok(diagnostic.calls.every(call => call.url.endsWith("?$top=10")));
  const serialized = JSON.stringify(result);
  for (const secret of ["SECRET POLICY NAME", policyId, targetId, "invalid/id", token(required)]) {
    assert.equal(serialized.includes(secret), false);
  }
});

test("phase 2 reports verified Windows subtype support and group target shape without identifiers", async () => {
  const config = "https://graph.microsoft.com/v1.0/deviceManagement/deviceConfigurations?$top=10";
  const assignment = `https://graph.microsoft.com/v1.0/deviceManagement/deviceConfigurations/${policyId}/assignments?$top=10`;
  const diagnostic = route({ pages: {
    [config]: { value: [
      { id: policyId, "@odata.type": "#microsoft.graph.windows10CustomConfiguration" },
      { id: targetId, "@odata.type": "#microsoft.graph.windows10GeneralConfiguration" },
      { id: "66666666-6666-6666-6666-666666666666", "@odata.type": "#microsoft.graph.otherConfiguration" },
    ] },
    [assignment]: { value: [{ id: targetId, target: {
      "@odata.type": "#microsoft.graph.groupAssignmentTarget", groupId: targetId,
    } }] },
  } });
  const result = await (await diagnostic.post()).json();
  const configuration = result.commands["Device Configuration Policies"];
  assert.equal(configuration.subtypes.supportedByOfflineCollector["#microsoft.graph.windows10CustomConfiguration"], true);
  assert.equal(configuration.subtypes.supportedByOfflineCollector["#microsoft.graph.windows10GeneralConfiguration"], true);
  assert.equal(configuration.subtypes.other, 1);
  assert.equal(configuration.assignments.records["@odata.type"].missing, 1);
  assert.equal(configuration.assignments.targetFields.groupId.present, 1);
  assert.equal(configuration.assignments.targetTypes.allowlisted["#microsoft.graph.groupAssignmentTarget"], 1);
  const serialized = JSON.stringify(result);
  for (const secret of [policyId, targetId, "66666666-6666-6666-6666-666666666666"]) {
    assert.equal(serialized.includes(secret), false);
  }
});
