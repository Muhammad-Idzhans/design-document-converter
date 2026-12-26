import "./offline.mjs";
import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import vm from "node:vm";
import ts from "typescript";

// Mocked collectors only; nothing here contacts Microsoft or starts PowerShell.
const compile = path => ts.transpileModule(fs.readFileSync(new URL(path, import.meta.url), "utf8"), {
  compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022 },
}).outputText;
const tenant = "11111111-1111-1111-1111-111111111111";
const operator = "22222222-2222-2222-2222-222222222222";
const captured = "2026-12-08T00:00:00.000Z";

function route({ cancelled = false } = {}) {
  const calls = { purview: [], intune: [], forwarded: [], identity: [] };
  const context = { exports: {}, Buffer, Response, FormData, AbortSignal, URL, process: {
    env: { NEXTAUTH_SECRET: "session", ENTRA_RENDER_SECRET: "x".repeat(32), NEXTAUTH_URL: "http://localhost:3000",
      NODE_ENV: "development" }, platform: "win32" },
    fetch: async (_url, options) => (calls.forwarded.push(options),
      Response.json({ task_id: "entra-aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa" }, { status: 202 })),
    require: name => {
      if (name === "next-auth/jwt") return { getToken: async () => ({ sub: "owner" }) };
      if (name.includes("entra/public-dns") || name === "../public-dns") return { publicDnsLookupEnabled: () => false };
      if (name.includes("intune/controlled-generate/collector")) return {
        INTUNE_CATEGORIES: ["intune:device-configuration", "intune:device-compliance", "intune:app-protection"],
        collectIntune: async (_token, selected, stamp) => (calls.intune.push(selected), { capturedAt: stamp,
          responses: Object.fromEntries(selected.map(id => [id, { value: [] }])) }) };
      if (name.includes("intune/controlled-generate/delegation")) return { verifyIntuneDelegation: () => true };
      if (name.includes("exchange/mail-flow")) return { isExchangeCollectionCategory: () => false,
        requireApprovedPhase3hCategories: () => {}, requireLocalExchange: () => {}, ExchangeCollectionError: class extends Error {},
        purviewCollectionEnabled: () => true,
        // Stage B (2026-12-16): the shared Exchange-family identity is bound before any service is read.
        requireExchangeFamilyIdentity: (_request, _token, _tenant, services) => calls.identity.push(services),
        collectPurviewConfiguration: async (_request, _token, _tenant, categories) => {
          calls.purview.push([...categories]);
          if (cancelled) throw new DOMException("cancelled", "AbortError");
          return { verifiedTenantId: tenant, verifiedOperatorId: operator, payload: { provenance: "live", results: [] } };
        } };
      // Complete stubs for the Teams and SharePoint modules the route imports (both off in these tests).
      if (name.includes("teams/delegation")) return { teamsCollectionEnabled: () => false,
        teamsInteractiveSignInEnabled: () => false, teamsAuthenticationConflict: () => false,
        teamsConnectionCheckOnly: () => false, teamsDedicatedClientId: () => "" };
      if (name.includes("teams/collector")) return { TEAMS_CATEGORIES: [], TeamsCollectionError: class extends Error {} };
      if (name.includes("sharepoint/collector")) return { SHAREPOINT_CATEGORIES: ["sharepoint:active-sites",
        "sharepoint:deleted-sites", "sharepoint:sharing", "sharepoint:access-control"],
        SharePointCollectionError: class extends Error {} };
      if (name.includes("sharepoint/obo-auth")) return { sharePointCollectionEnabled: () => false };
      return {};
    } };
  vm.runInNewContext(compile("../app/api/m365/entra/generate/route.ts"), context);
  return { post: context.exports.POST, calls };
}

function request(selected, { intune = false } = {}) {
  const form = new FormData();
  form.set("projectTitle", "Synthetic"); form.set("clientName", "Client");
  form.set("selected", JSON.stringify(selected));
  form.set("snapshot", JSON.stringify({ tenant, captured, rows: [] }));
  form.set("exchangeToken", "exchange-token");
  if (intune) form.set("intuneToken", "intune-token");
  return new Request("http://localhost:3000/api/m365/entra/generate", { method: "POST", body: form,
    headers: { origin: "http://localhost:3000", "sec-fetch-site": "same-origin",
      "x-exchange-selected-tenant": tenant, "x-exchange-selected-operator": operator,
      ...(intune ? { "x-intune-selected-tenant": tenant, "x-intune-selected-operator": operator } : {}) } });
}

test("DLP Rules without DLP Policies are rejected before any tenant collection", async () => {
  for (const [selected, intune] of [
    [["purview:dlp-rules"], false],
    [["purview:sensitivity-labels", "purview:dlp-rules"], false],
    [["purview:dlp-rules", "purview-group:shared:general", "purview:sensitivity-labels"], false],
    [["intune:device-compliance", "purview:dlp-rules"], true],
  ]) {
    const run = route();
    const response = await run.post(request(selected, { intune }));
    assert.equal(response.status, 400, JSON.stringify(selected));
    assert.equal(run.calls.purview.length + run.calls.intune.length + run.calls.forwarded.length, 0);
  }
});

test("DLP Policies still collect their attached DLP Rules, alone or with other services", async () => {
  for (const [selected, intune] of [
    [["purview:dlp-policies"], false],
    [["purview:dlp-policies", "purview:dlp-rules"], false],
    [["intune:device-compliance", "purview:dlp-policies"], true],
  ]) {
    const run = route();
    const response = await run.post(request(selected, { intune }));
    assert.equal(response.status, 202, JSON.stringify(selected));
    assert.deepEqual(JSON.parse(JSON.stringify(run.calls.identity)), [{ exchange: false, defender: false, purview: true }]);
    assert.deepEqual(run.calls.purview, [["purview:dlp-policies", "purview:dlp-rules"]]);
    assert.ok(JSON.parse(run.calls.forwarded[0].body.get("selected")).includes("purview:dlp-rules"));
    assert.equal(run.calls.forwarded[0].headers["X-M365-Verified-Purview"], "1");
  }
});

test("a cancelled DLP collection forwards nothing, so no document claims a DLP inventory", async () => {
  const run = route({ cancelled: true });
  const response = await run.post(request(["purview:dlp-policies"]));
  assert.ok(response.status >= 400);
  assert.equal(run.calls.purview.length, 1);
  assert.equal(run.calls.forwarded.length, 0);
});
