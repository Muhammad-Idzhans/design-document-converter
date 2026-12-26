import "./offline.mjs";
import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import vm from "node:vm";
import ts from "typescript";

// One-shot noncompliance action diagnostic (read-pilot mode). Synthetic Graph responses only; no network or tenant.
const source = fs.readFileSync(new URL("../app/api/m365/intune/read-pilot/route.ts", import.meta.url), "utf8");
const compiled = ts.transpileModule(source, { compilerOptions: { module: ts.ModuleKind.CommonJS,
  target: ts.ScriptTarget.ES2022 } }).outputText;
const tenant = "11111111-1111-1111-1111-111111111111";
const operator = "22222222-2222-2222-2222-222222222222";
const client = "33333333-3333-3333-3333-333333333333";
const policy = "44444444-4444-4444-4444-444444444444";
const BASE = "https://graph.microsoft.com/v1.0/deviceManagement/deviceCompliancePolicies";
const SECRET = "synthetic-policy-name-not-for-output";
const token = (scopes = "DeviceManagementConfiguration.Read.All DeviceManagementApps.Read.All") => ["eyJhbGciOiJub25lIn0",
  Buffer.from(JSON.stringify({ aud: "https://graph.microsoft.com", tid: tenant, oid: operator, azp: client, scp: scopes,
    exp: Math.floor(Date.now() / 1000) + 3600 })).toString("base64url"), "signature"].join(".");

function route(responses, { flag = "1", scopes } = {}) {
  const calls = [];
  const context = { exports: {}, Buffer, URL, Response, AbortController, setTimeout, clearTimeout,
    process: { platform: "win32", env: { NODE_ENV: "development", NEXT_PUBLIC_INTUNE_READ_PILOT: "1",
      INTUNE_PILOT_COMPLIANCE_ACTIONS: flag, NEXTAUTH_URL: "http://localhost:3000", NEXTAUTH_SECRET: "synthetic-test-only",
      EXCHANGE_PROBE_TENANT_ID: tenant, EXCHANGE_PROBE_OPERATOR_ID: operator, NEXT_PUBLIC_AZURE_CLIENT_ID: client } },
    require: (name) => name === "next-auth/jwt" ? { getToken: async () => ({ sub: "synthetic-owner" }) }
      : (() => { throw new Error(name); })(),
    fetch: async (url, options) => {
      calls.push({ url, method: options.method, auth: options.headers.Authorization });
      const [status, body] = responses[url] ?? [200, { value: [] }];
      return new Response(JSON.stringify(body), { status });
    } };
  vm.runInNewContext(compiled, context, { filename: "intune-read-pilot.js" });
  const request = { headers: new Headers({ host: "localhost:3000", origin: "http://localhost:3000",
    "sec-fetch-site": "same-origin", "content-type": "application/json",
    "x-intune-selected-tenant": tenant, "x-intune-selected-operator": operator }),
    text: async () => JSON.stringify({ tenant, token: token(scopes) }) };
  return { post: async () => { const response = await context.exports.POST(request);
    return { status: response.status, body: JSON.parse(await response.text()) }; }, calls };
}

const listed = { [`${BASE}?$top=10`]: [200, { value: [{ id: policy, displayName: SECRET,
  "@odata.type": "#microsoft.graph.windows10CompliancePolicy" }] }] };

test("route error on the rule list is reported with stage, status and a redacted Graph error", async () => {
  const r = route({ ...listed,
    [`${BASE}/${policy}/scheduledActionsForRule`]: [400, { error: { code: "No method match route template",
      message: `No OData route exists that match template ~/singleton/navigation/key/navigation with http verb GET for request /deviceManagement/deviceCompliancePolicies('${policy}')/scheduledActionsForRule.` } }],
    [`${BASE}/${policy}?$expand=scheduledActionsForRule($expand=scheduledActionConfigurations)`]: [200, {
      id: policy, displayName: SECRET, scheduledActionsForRule: [{ id: "rule-1", ruleName: "PasswordRequired",
        scheduledActionConfigurations: [{ id: "a1", actionType: "block", gracePeriodHours: 0,
          notificationTemplateId: "00000000-0000-0000-0000-000000000000", notificationMessageCCList: [] }] }] }] });
  const { status, body } = await r.post();
  assert.equal(status, 200);
  assert.equal(body.mode, "intune_v1_compliance_actions");
  assert.deepEqual(body.failedStage, { operation: "list_scheduled_actions_for_rule", stage: "http_status" });
  const [list, rules, expanded] = body.reads;
  assert.deepEqual(list.identifierFormats, ["guid"]);
  assert.equal(rules.httpStatus, 400);
  assert.equal(rules.graphError.code, "No method match route template");
  assert.ok(rules.graphError.message.includes("('<id>')"));
  assert.equal(expanded.operation, "get_policy_expand_scheduled_actions");
  assert.equal(expanded.stage, "complete");
  assert.equal(expanded.recordCount, 1);
  assert.equal(expanded.actionConfigurationCount, 1);
  assert.deepEqual(expanded.actionTypes, { block: 1 });
  assert.deepEqual(expanded.identifierFormats, ["url_safe_other"]);
  assert.deepEqual(expanded.actionProperties.properties.gracePeriodHours, ["number"]);
  const text = JSON.stringify(body);
  for (const hidden of [SECRET, policy, "PasswordRequired", "eyJhbGciOiJub25lIn0"]) assert.ok(!text.includes(hidden), hidden);
  assert.ok(r.calls.every(call => call.method === "GET" && call.url.startsWith("https://graph.microsoft.com/v1.0/")));
  assert.equal(r.calls.length, 3);
});

test("successful documented reads list rule and action shapes without values", async () => {
  const r = route({ ...listed,
    [`${BASE}/${policy}/scheduledActionsForRule`]: [200, { value: [{ id: "rule-1", ruleName: "PasswordRequired" },
      { id: "bad/rule" }] }],
    [`${BASE}/${policy}/scheduledActionsForRule/rule-1/scheduledActionConfigurations`]: [200, { value: [
      { id: "a1", actionType: "notification", gracePeriodHours: 24, notificationMessageCCList: [policy] },
      { id: "a2", actionType: "futureAction" }] }] });
  const { body } = await r.post();
  assert.equal(body.failedStage, null);
  const rules = body.reads[1];
  assert.deepEqual(rules.identifierFormats, ["url_safe_other", "outside_url_safe_form"]);
  assert.deepEqual(rules.properties, { id: ["string"], ruleName: ["string"] });
  const actions = body.reads[2];
  assert.equal(actions.operation, "list_scheduled_action_configurations");
  assert.deepEqual(actions.actionTypes, { notification: 1 });
  assert.equal(actions.actionTypeOther, 1);
  assert.deepEqual(actions.properties.notificationMessageCCList, ["array"]);
  assert.ok(!r.calls.some(call => call.url.includes("bad")));
  assert.ok(!JSON.stringify(body).includes(policy));
  assert.equal(body.commands["2. list_scheduled_actions_for_rule"].status, "sample_captured");
});

test("diagnostic stays behind the existing gates and flag", async () => {
  const missingScope = route(listed, { scopes: "DeviceManagementConfiguration.Read.All" });
  assert.equal((await missingScope.post()).status, 403);
  assert.equal(missingScope.calls.length, 0);
  const off = route(listed, { flag: "" });
  const { body } = await off.post();
  assert.notEqual(body.mode, "intune_v1_compliance_actions");
});
