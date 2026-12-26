import "./offline.mjs";
import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import vm from "node:vm";
import ts from "typescript";

// Phase 5 reference alignment: synthetic Graph responses only; no network, tenant or token access.
const BASE = "https://graph.microsoft.com/v1.0";
const CONFIG = "/deviceManagement/deviceConfigurations";
const COMPLIANCE = "/deviceManagement/deviceCompliancePolicies";
const ANDROID = "/deviceAppManagement/androidManagedAppProtections";
const IOS = "/deviceAppManagement/iosManagedAppProtections";
const P1 = "44444444-4444-4444-4444-444444444444";
const P2 = "55555555-5555-5555-5555-555555555555";
const G1 = "66666666-6666-4666-8666-666666666666";
const SECRET = "synthetic-secret-sentinel";
const token = (scp) => ["eyJhbGciOiJub25lIn0", Buffer.from(JSON.stringify({ scp })).toString("base64url"), "sig"].join(".");
// Objects built inside the vm context have other prototypes; compare their JSON shape.
const same = (actual, expected) => assert.deepEqual(JSON.parse(JSON.stringify(actual)), expected);
const compile = (path) => ts.transpileModule(fs.readFileSync(new URL(path, import.meta.url), "utf8"), {
  compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022 },
}).outputText;

function collector(pages, statuses = {}) {
  const calls = [];
  const context = { exports: {}, Buffer, URL, AbortController, setTimeout, clearTimeout,
    fetch: async (url, options) => {
      calls.push({ url, method: options.method });
      if (statuses[url]) return new Response("", { status: statuses[url] });
      return new Response(JSON.stringify(pages[url] || { value: [] }), { status: 200 });
    } };
  vm.runInNewContext(compile("../app/api/m365/intune/controlled-generate/collector.ts"), context);
  return { collect: context.exports.collectIntune, textSafety: context.exports.textSafety, calls };
}

const oma = (kind, displayName, omaUri, value, extra = {}) => ({
  "@odata.type": `#microsoft.graph.omaSetting${kind}`, displayName, omaUri, value, ...extra });

test("OMA settings are projected by type; payloads and sensitive values are never forwarded", async () => {
  const list = { value: [{ id: P1, "@odata.type": "#microsoft.graph.windows10CustomConfiguration",
    displayName: "Synthetic OMA", roleScopeTagIds: ["0"], supportsScopeTags: true }] };
  const detail = { id: P1, "@odata.type": "#microsoft.graph.windows10CustomConfiguration", omaSettings: [
    oma("String", "Domain", "./Vendor/MSFT/Policy/Config/Synthetic/Domain", "synthetic.example",
      { description: "Synthetic", isEncrypted: true, secretReferenceValueId: SECRET }),
    oma("Integer", "Days", "./Vendor/MSFT/Policy/Config/Synthetic/Days", 0),
    oma("Boolean", "Allow", "./Vendor/MSFT/Policy/Config/Synthetic/Allow", false),
    oma("FloatingPoint", "Ratio", "./Vendor/MSFT/Policy/Config/Synthetic/Ratio", 1.5),
    oma("DateTime", "Start", "./Vendor/MSFT/Policy/Config/Synthetic/Start", "2026-12-01T10:00:00Z"),
    oma("StringXml", "Xml", "./Vendor/MSFT/Policy/Config/Synthetic/Xml", SECRET),
    oma("Base64", "Tag", "./Vendor/MSFT/Policy/Config/Synthetic/Tag", SECRET),
    oma("String", "Wi-Fi password", "./Vendor/MSFT/Synthetic/Key", SECRET),
    oma("String", "Masked", "./Vendor/MSFT/Synthetic/Masked", "*****"),
    oma("String", "Long", "./Vendor/MSFT/Synthetic/Long", SECRET + "x".repeat(1100)),
    oma("Integer", "Shape", "./Vendor/MSFT/Synthetic/Shape", "5"),
    oma("Future", "Unknown", "./Vendor/MSFT/Synthetic/Unknown", SECRET),
    { "@odata.type": "#microsoft.graph.omaSettingString", displayName: "Missing", omaUri: "./Vendor/MSFT/Synthetic/M" },
  ] };
  const c = collector({ [`${BASE}${CONFIG}?$top=100`]: list, [`${BASE}${CONFIG}/${P1}`]: detail });
  const result = await c.collect(token(""), ["intune:device-configuration"]);
  const row = result.responses[CONFIG].value[0];
  assert.equal(row.roleScopeTagIds, undefined);
  assert.equal(row.supportsScopeTags, undefined);
  const settings = row.omaSettings;
  same(settings.map(item => item.value ?? item.valueStatus), ["synthetic.example", 0, false, 1.5,
    "2026-12-01T10:00:00Z", "payload", "payload", "sensitive", "protected", "long", "invalid", "unsupported_type",
    "not_returned"]);
  assert.equal(settings[0].description, "Synthetic");
  assert.equal(settings[11]["@odata.type"], "unverified");
  assert.ok(!JSON.stringify(result).includes(SECRET));
  assert.ok(!JSON.stringify(result).includes("isEncrypted"));
  assert.ok(c.calls.every(call => call.method === "GET" && !call.url.includes("PlainText") && call.url.startsWith(BASE)));
});

test("Windows general text, text lists and macOS payload are redacted or dropped before forwarding", async () => {
  const list = { value: [
    { id: P1, "@odata.type": "#microsoft.graph.windows10GeneralConfiguration", displayName: "General",
      edgeFirstRunUrl: `Password=${SECRET}`, edgeHomepageUrls: ["https://synthetic.example", `pwd=${SECRET}`],
      defenderProcessesToExclude: ["synthetic.exe"], personalizationDesktopImageUrl: "x".repeat(1025),
      passwordRequired: false, wiFiScanInterval: 0, authenticationPreferredAzureADTenantDomainName: SECRET },
    { id: P2, "@odata.type": "#microsoft.graph.macOSCustomConfiguration", displayName: "macOS",
      payloadName: "com.synthetic.preferences", payloadFileName: "synthetic.mobileconfig",
      payload: Buffer.from(SECRET).toString("base64") }] };
  const c = collector({ [`${BASE}${CONFIG}?$top=100`]: list });
  const result = await c.collect(token(""), ["intune:device-configuration"]);
  const [general, mac] = result.responses[CONFIG].value;
  same(general.edgeFirstRunUrl, { redacted: "sensitive" });
  same(general.edgeHomepageUrls, { redacted: "sensitive" });
  same(general.defenderProcessesToExclude, ["synthetic.exe"]);
  same(general.personalizationDesktopImageUrl, { redacted: "long" });
  assert.equal(general.passwordRequired, false);
  assert.equal(general.wiFiScanInterval, 0);
  assert.equal(general.authenticationPreferredAzureADTenantDomainName, undefined); // beta only, never forwarded
  assert.equal(mac.payloadName, "com.synthetic.preferences");
  assert.equal(mac.payload, undefined);
  assert.ok(!JSON.stringify(result).includes(SECRET));
  assert.ok(!JSON.stringify(result).includes(Buffer.from(SECRET).toString("base64")));
});

test("compliance noncompliance actions use the expanded v1.0 policy read and projections", async () => {
  const rules = `${COMPLIANCE}/${P1}/scheduledActionsForRule`;
  const configs = `${rules}/r1/scheduledActionConfigurations`;
  const expand = "?$expand=scheduledActionsForRule($expand=scheduledActionConfigurations)";
  const c = collector({
    [`${BASE}${COMPLIANCE}?$top=100`]: { value: [{ id: P1, "@odata.type": "#microsoft.graph.windows10CompliancePolicy" }] },
    [`${BASE}${COMPLIANCE}/${P1}${expand}`]: { id: P1, "@odata.type": "#microsoft.graph.windows10CompliancePolicy",
      scheduledActionsForRule: [
        { id: "r1", ruleName: "PasswordRequired", extra: SECRET, scheduledActionConfigurations: [{ id: "a1",
          actionType: "block", gracePeriodHours: 0, notificationTemplateId: "00000000-0000-0000-0000-000000000000",
          notificationMessageCCList: [], extra: SECRET }] },
        { id: "../bad", scheduledActionConfigurations: [{ id: "b1", actionType: "wipe" }] }] },
  });
  const result = await c.collect(token(""), ["intune:device-compliance"]);
  same(result.responses[rules].value, [{ id: "r1", ruleName: "PasswordRequired" }, { id: "../bad" }]);
  same(result.responses[configs].value[0], { id: "a1", actionType: "block", gracePeriodHours: 0,
    notificationTemplateId: "00000000-0000-0000-0000-000000000000", notificationMessageCCList: [] });
  assert.ok(!c.calls.some(call => call.url === BASE + rules));
  assert.ok(!Object.keys(result.responses).some(key => key.includes("../bad")));
  assert.ok(!c.calls.some(call => call.url.includes("../bad") || call.url.includes("%2E%2E")));
  assert.ok(!JSON.stringify(result).includes(SECRET));
});

test("app protection T_ identifiers read the apps relationship with package and bundle IDs only", async () => {
  const android = `T_${P1}`, ios = `T_${P2}`;
  const c = collector({
    [`${BASE}${ANDROID}?$top=100`]: { value: [{ id: android, "@odata.type": "#microsoft.graph.androidManagedAppProtection",
      isAssigned: true, deployedAppCount: 2, appGroupType: "allApps" }] },
    [`${BASE}${IOS}?$top=100`]: { value: [{ id: ios, "@odata.type": "#microsoft.graph.iosManagedAppProtection",
      isAssigned: false, deployedAppCount: 0 }] },
    [`${BASE}${ANDROID}/${android}/apps`]: { value: [
      { id: "x1", version: "1", mobileAppIdentifier: { "@odata.type": "#microsoft.graph.androidMobileAppIdentifier",
        packageId: "com.microsoft.office.outlook", extra: SECRET } },
      { id: "x2", mobileAppIdentifier: { "@odata.type": "#microsoft.graph.androidMobileAppIdentifier",
        packageId: "com.microsoft.teams" } }] },
  });
  const result = await c.collect(token(""), ["intune:app-protection"]);
  const row = result.responses[ANDROID].value[0];
  assert.equal(row.isAssigned, true);
  assert.equal(row.deployedAppCount, 2);
  assert.equal(row.appGroupType, undefined); // Not part of the documented v1.0 projection.
  same(result.responses[`${ANDROID}/${android}/apps`].value.map(app => app.mobileAppIdentifier.packageId),
    ["com.microsoft.office.outlook", "com.microsoft.teams"]);
  assert.ok(result.responses[`${IOS}/${ios}/apps`]);
  assert.ok(result.responses[`${ANDROID}/${android}/assignments`]);
  assert.ok(!JSON.stringify(result).includes(SECRET));
  assert.ok(c.calls.every(call => call.method === "GET" && !call.url.includes("/beta/")));
});

test("group names are read once per referenced group only with Group.ReadBasic.All", async () => {
  const pages = {
    [`${BASE}${CONFIG}?$top=100`]: { value: [
      { id: P1, "@odata.type": "#microsoft.graph.windows10GeneralConfiguration" },
      { id: P2, "@odata.type": "#microsoft.graph.windows10GeneralConfiguration" }] },
    [`${BASE}${CONFIG}/${P1}/assignments?$top=100`]: { value: [
      { target: { "@odata.type": "#microsoft.graph.groupAssignmentTarget", groupId: G1 } },
      { target: { "@odata.type": "#microsoft.graph.allDevicesAssignmentTarget" } }] },
    [`${BASE}${CONFIG}/${P2}/assignments?$top=100`]: { value: [
      { target: { "@odata.type": "#microsoft.graph.exclusionGroupAssignmentTarget", groupId: G1.toUpperCase(),
        deviceAndAppManagementAssignmentFilterId: SECRET } }] },
    [`${BASE}/groups/${G1}?$select=id,displayName`]: { id: G1, displayName: "Synthetic Pilot", mail: SECRET },
  };
  const granted = collector(pages);
  const result = await granted.collect(token("DeviceManagementConfiguration.Read.All Group.ReadBasic.All"),
    ["intune:device-configuration"]);
  const groupCalls = granted.calls.filter(call => call.url.includes("/groups/"));
  same(groupCalls.map(call => call.url), [`${BASE}/groups/${G1}?$select=id,displayName`]);
  same(result.responses[`/groups/${G1}`], { id: G1, displayName: "Synthetic Pilot" });
  assert.ok(!JSON.stringify(result).includes(SECRET));

  const withoutScope = collector(pages);
  const denied = await withoutScope.collect(token("DeviceManagementConfiguration.Read.All"), ["intune:device-configuration"]);
  assert.equal(withoutScope.calls.filter(call => call.url.includes("/groups/")).length, 0);
  same(denied.responses[`/groups/${G1}`], { status: "not_authorized" });

  const forbidden = collector(pages, { [`${BASE}/groups/${G1}?$select=id,displayName`]: 403 });
  const failed = await forbidden.collect(token("Group.ReadBasic.All"), ["intune:device-configuration"]);
  same(failed.responses[`/groups/${G1}`], { status: "permission_denied" });

  const wrongId = collector({ ...pages, [`${BASE}/groups/${G1}?$select=id,displayName`]: { id: P1, displayName: "x" } });
  const mismatch = await wrongId.collect(token("Group.ReadBasic.All"), ["intune:device-configuration"]);
  same(mismatch.responses[`/groups/${G1}`], { status: "retrieval_failed" });
});

test("shared text safety rules", () => {
  const { textSafety } = collector({});
  assert.equal(textSafety("plain"), "returned");
  assert.equal(textSafety("***"), "protected");
  assert.equal(textSafety("x".repeat(1025)), "long");
  assert.equal(textSafety("value", "./Vendor/MSFT/WiFi/Profile/Synthetic/WlanXml"), "sensitive");
  assert.equal(textSafety("Server=x;Password=y"), "sensitive");
  assert.equal(textSafety(5), "invalid");
});
