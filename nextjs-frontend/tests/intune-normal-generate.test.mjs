import "./offline.mjs";
import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import vm from "node:vm";
import ts from "typescript";

const compile = path => ts.transpileModule(fs.readFileSync(new URL(path, import.meta.url), "utf8"), {
  compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022 },
}).outputText;
const tenant = "11111111-1111-1111-1111-111111111111";
const operator = "22222222-2222-2222-2222-222222222222";
const captured = "2026-12-07T00:00:00.000Z";
function route(authorized = true) {
  const forwarded = [];
  const collected = [];
  const context = { exports: {}, Buffer, Response, FormData, AbortSignal, URL, process: {
    env: { NEXTAUTH_SECRET: "session", ENTRA_RENDER_SECRET: "x".repeat(32), NEXTAUTH_URL: "http://localhost:3000" },
    platform: "win32" },
    fetch: async (_url, options) => {
      forwarded.push(options);
      return Response.json({ task_id: "entra-aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa" }, { status: 202 });
    },
    require: name => {
      if (name === "next-auth/jwt") return { getToken: async () => ({ sub: "owner" }) };
      if (name.includes("entra/public-dns") || name === "../public-dns") return { publicDnsLookupEnabled: () => false };
      if (name.includes("intune/controlled-generate/collector")) return {
        INTUNE_CATEGORIES: ["intune:device-configuration", "intune:device-compliance", "intune:app-protection"],
        collectIntune: async (_token, selected, stamp) => (collected.push(selected), { capturedAt: stamp,
          responses: Object.fromEntries(selected.map(id => [id, { value: [] }])) }) };
      if (name.includes("intune/controlled-generate/delegation")) return { verifyIntuneDelegation: () => authorized };
      if (name.includes("exchange/mail-flow")) return { isExchangeCollectionCategory: () => false,
        requireApprovedPhase3hCategories: () => {}, ExchangeCollectionError: class extends Error {} };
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
  return { post: context.exports.POST, forwarded, collected };
}
function request(selected) {
  const form = new FormData();
  form.set("projectTitle", "Synthetic"); form.set("clientName", "Client");
  form.set("selected", JSON.stringify(selected));
  form.set("snapshot", JSON.stringify({ tenant, captured, rows: [] }));
  form.set("intuneToken", "synthetic-token");
  return new Request("http://localhost:3000/api/m365/entra/generate", { method: "POST", body: form,
    headers: { origin: "http://localhost:3000", "sec-fetch-site": "same-origin",
      "x-intune-selected-tenant": tenant, "x-intune-selected-operator": operator } });
}
test("normal Generate forwards selected Intune categories into the owned task without a console route", async () => {
  const run = route();
  const response = await run.post(request(["intune:device-compliance"]));
  assert.equal(response.status, 202);
  assert.equal(run.forwarded.length, 1);
  const form = run.forwarded[0].body;
  assert.equal(form.has("intuneToken"), false);
  assert.equal(JSON.parse(form.get("selected"))[0], "intune:device-compliance");
  assert.equal(JSON.parse(form.get("intuneReads")).verifiedOperatorId, operator);
  assert.equal(run.forwarded[0].headers["X-M365-Verified-Intune"], "1");
});
test("normal Generate rejects an unverified Intune token before collection", async () => {
  const run = route(false);
  const response = await run.post(request(["intune:device-compliance"]));
  assert.equal(response.status, 403);
  assert.equal(run.forwarded.length, 0);
});
test("normal Generate rejects SharePoint categories before any tenant read while identity binding is unverified", async () => {
  for (const selected of [["sharepoint:active-sites"], ["sharepoint:sharing", "intune:device-compliance"]]) {
    const run = route();
    const response = await run.post(request(selected));
    assert.equal(response.status, 400, JSON.stringify(selected));
    assert.equal(run.collected.length, 0);
    assert.equal(run.forwarded.length, 0);
  }
});
test("normal Generate rejects Teams categories before any tenant read while delegated authorization is unverified", async () => {
  for (const selected of [["teams:guest-access"], ["teams:meeting-policies", "intune:device-compliance"],
    ["intune:device-compliance", "teams:external-access"]]) {
    const run = route();
    const response = await run.post(request(selected));
    assert.equal(response.status, 400, JSON.stringify(selected));
    assert.equal(run.collected.length, 0);
    assert.equal(run.forwarded.length, 0);
  }
});
