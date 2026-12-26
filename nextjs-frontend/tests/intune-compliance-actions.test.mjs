import "./offline.mjs";
import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import vm from "node:vm";
import ts from "typescript";

// Noncompliance actions through the nested expansion of the compliance policy GET (live-validated 2026-12-13).
// Synthetic Graph responses only; no network, tenant or token access.
const BASE = "https://graph.microsoft.com/v1.0";
const ROOT = "/deviceManagement/deviceCompliancePolicies";
const P1 = "44444444-4444-4444-4444-444444444444";
const R1 = "aaaaaaaa-1111-4111-8111-111111111111";
const R2 = "aaaaaaaa-2222-4222-8222-222222222222";
const TEMPLATE = "cccccccc-0000-4000-8000-000000000001";
const NIL = "00000000-0000-0000-0000-000000000000";
const TYPE = "#microsoft.graph.windows10CompliancePolicy";
const EXPAND = "?$expand=scheduledActionsForRule($expand=scheduledActionConfigurations)";
const LIST = `${BASE}${ROOT}?$top=100`;
const DETAIL = `${BASE}${ROOT}/${P1}`;
const RULES = `${ROOT}/${P1}/scheduledActionsForRule`;
const configs = (rule) => `${RULES}/${rule}/scheduledActionConfigurations`;
const plain = (value) => JSON.parse(JSON.stringify(value));
const compile = (path) => ts.transpileModule(fs.readFileSync(new URL(path, import.meta.url), "utf8"), {
  compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022 },
}).outputText;

function collector(pages, statuses = {}) {
  const calls = [];
  const context = { exports: {}, Buffer, URL, AbortController, AbortSignal, setTimeout, clearTimeout,
    fetch: async (url, options) => {
      calls.push(url);
      assert.equal(options.method, "GET");
      if (statuses[url]) return new Response("", { status: statuses[url] });
      return new Response(JSON.stringify(pages[url] ?? { value: [] }), { status: 200 });
    } };
  vm.runInNewContext(compile("../app/api/m365/intune/controlled-generate/collector.ts"), context);
  return { collect: signal => context.exports.collectIntune("synthetic-token", ["intune:device-compliance"], undefined, signal),
    calls };
}

const listed = { [LIST]: { value: [{ id: P1, "@odata.type": TYPE, displayName: "Synthetic compliance" }] } };
const expanded = (rules, extra = {}) => ({ ...listed, [DETAIL + EXPAND]: { id: P1, "@odata.type": TYPE,
  bitLockerEnabled: true, ...(rules !== undefined && { scheduledActionsForRule: rules }), ...extra } });
// The structure returned by the live diagnostic: one rule (GUID ID, null ruleName) with one block action.
const liveRule = { id: R1, ruleName: null, scheduledActionConfigurations: [{ id: "a1", gracePeriodHours: 0,
  actionType: "block", notificationTemplateId: NIL, notificationMessageCCList: [] }] };

test("live response structure: one expanded read, no direct navigation request", async () => {
  const c = collector(expanded([liveRule]));
  const result = await c.collect();
  assert.deepEqual(plain(result.responses[RULES]), { value: [{ id: R1, ruleName: null }] });
  assert.deepEqual(plain(result.responses[configs(R1)]), { value: [{ id: "a1", gracePeriodHours: 0, actionType: "block",
    notificationTemplateId: NIL, notificationMessageCCList: [] }] });
  assert.equal(c.calls.filter(url => url === DETAIL + EXPAND).length, 1);
  assert.ok(!c.calls.some(url => url.split("?")[0].endsWith("/scheduledActionsForRule")
    || url.includes("/scheduledActionConfigurations")));
  assert.ok(!c.calls.includes(DETAIL)); // No duplicate plain detail read when the expansion succeeds.
  const row = result.responses[ROOT].value[0];
  assert.equal(row.bitLockerEnabled, true);
  assert.equal(row.__detailStatus, "captured");
  assert.equal(row.scheduledActionsForRule, undefined); // The relationship is never merged into the policy row.
});

test("an aborted snapshot collection does not start an Intune request", async () => {
  const controller = new AbortController();
  controller.abort();
  const c = collector(expanded([liveRule]));
  const { responses } = await c.collect(controller.signal);
  assert.equal(responses[ROOT].status, "retrieval_failed");
  assert.deepEqual(c.calls, []);
});

test("multiple rules and actions are kept, duplicates removed by source ID, zero and null preserved", async () => {
  const c = collector(expanded([
    { id: R1, ruleName: "PasswordRequired", extra: "dropped", scheduledActionConfigurations: [
      { id: "a1", actionType: "block", gracePeriodHours: 0, notificationTemplateId: null },
      { id: "a2", actionType: "notification", gracePeriodHours: 24, notificationTemplateId: TEMPLATE,
        notificationMessageCCList: [R2] },
      { id: "A1", actionType: "block", gracePeriodHours: 0 }] },
    { id: R2, ruleName: null, scheduledActionConfigurations: [{ id: "b1", actionType: "retire", gracePeriodHours: 720 }] },
    { id: R1.toUpperCase(), ruleName: "Duplicate" }]));
  const result = await c.collect();
  assert.deepEqual(plain(result.responses[RULES]), { value: [{ id: R1, ruleName: "PasswordRequired" }, { id: R2, ruleName: null }] });
  assert.deepEqual(plain(result.responses[configs(R1)]).value.map(item => [item.id, item.gracePeriodHours, item.notificationTemplateId]),
    [["a1", 0, null], ["a2", 24, TEMPLATE]]);
  assert.deepEqual(plain(result.responses[configs(R2)]).value.map(item => item.actionType), ["retire"]);
});

test("empty, missing and malformed relationships keep distinct states", async () => {
  let result = await collector(expanded([])).collect();
  assert.deepEqual(plain(result.responses[RULES]), { value: [] });
  result = await collector(expanded(undefined)).collect();
  assert.deepEqual(plain(result.responses[RULES]), { status: "retrieval_failed" });
  result = await collector(expanded({ not: "a list" })).collect();
  assert.deepEqual(plain(result.responses[RULES]), { status: "retrieval_failed" });
  result = await collector(expanded([{ id: R1, ruleName: null }, { id: R2, scheduledActionConfigurations: "bad" },
    "not-a-rule"])).collect();
  assert.deepEqual(plain(result.responses[RULES]), { value: [{ id: R1, ruleName: null }, { id: R2 }], incomplete: true });
  assert.equal(result.responses[configs(R1)], undefined); // Missing action collection: left unstored (Not collected).
  assert.deepEqual(plain(result.responses[configs(R2)]), { status: "retrieval_failed" });
});

test("nested continuation links, truncation and non-object items are incomplete, never captured", async () => {
  const many = Array.from({ length: 51 }, (_, index) => ({ id: `x${index}`, actionType: "notification", gracePeriodHours: 1 }));
  const result = await collector(expanded([
    { id: R1, scheduledActionConfigurations: [liveRule.scheduledActionConfigurations[0]],
      "scheduledActionConfigurations@odata.nextLink": `${BASE}${configs(R1)}?$skiptoken=1` },
    { id: R2, scheduledActionConfigurations: many },
    { id: "r3", scheduledActionConfigurations: [null, { id: "c1", actionType: "wipe" }] }],
  { "scheduledActionsForRule@odata.nextLink": `${BASE}${RULES}?$skiptoken=1` })).collect();
  assert.equal(result.responses[RULES].incomplete, true);
  assert.equal(result.responses[configs(R1)].incomplete, true);
  assert.equal(result.responses[configs(R2)].incomplete, true);
  assert.equal(result.responses[configs(R2)].value.length, 50);
  assert.deepEqual(plain(result.responses[configs("r3")]), { value: [{ id: "c1", actionType: "wipe" }], incomplete: true });
  const rules = Array.from({ length: 6 }, (_, index) => ({ id: `r${index}`, scheduledActionConfigurations: [] }));
  const truncated = await collector(expanded(rules)).collect();
  assert.equal(truncated.responses[RULES].value.length, 5);
  assert.equal(truncated.responses[RULES].incomplete, true);
});

test("HTTP 400 and other failures keep the settings through the plain read and report the action state", async () => {
  for (const [status, state, plainReads] of [[400, "retrieval_failed", 1], [500, "retrieval_failed", 1],
    [403, "permission_denied", 0]]) {
    const c = collector({ ...listed, [DETAIL]: { id: P1, "@odata.type": TYPE, bitLockerEnabled: false } },
      { [DETAIL + EXPAND]: status });
    const result = await c.collect();
    assert.deepEqual(plain(result.responses[RULES]), { status: state }, String(status));
    assert.equal(c.calls.filter(url => url === DETAIL).length, plainReads, String(status));
    const row = result.responses[ROOT].value[0];
    assert.equal(row.__detailStatus, status === 403 ? "permission_denied" : "captured", String(status));
    if (status !== 403) assert.equal(row.bitLockerEnabled, false);
    assert.ok(!c.calls.some(url => url.endsWith("/scheduledActionsForRule")));
  }
  // A response for another policy identity is not accepted.
  const mismatch = collector({ ...listed, [DETAIL + EXPAND]: { id: R1, "@odata.type": TYPE, scheduledActionsForRule: [liveRule] } });
  const result = await mismatch.collect();
  assert.deepEqual(plain(result.responses[RULES]), { status: "retrieval_failed" });
  assert.equal(result.responses[configs(R1)], undefined);
});

test("unmapped compliance subtypes still read their actions through the expansion", async () => {
  const c = collector({ [LIST]: { value: [{ id: P1, "@odata.type": "#microsoft.graph.macOSCompliancePolicy" }] },
    [DETAIL + EXPAND]: { id: P1, "@odata.type": "#microsoft.graph.macOSCompliancePolicy", passwordRequired: true,
      scheduledActionsForRule: [liveRule] } });
  const result = await c.collect();
  assert.equal(result.responses[configs(R1)].value.length, 1);
  assert.equal(result.responses[ROOT].value[0].__detailStatus, undefined);
  assert.equal(result.responses[ROOT].value[0].passwordRequired, undefined); // Unmapped settings are not merged.
});
