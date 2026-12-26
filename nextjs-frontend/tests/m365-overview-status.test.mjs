import "./offline.mjs";
import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import vm from "node:vm";
import ts from "typescript";

// Offline only: the Microsoft 365 overview step presentation for each backend ai_status.
function load() {
  const source = fs.readFileSync(new URL("../lib/m365-overview-status.ts", import.meta.url), "utf8");
  const output = ts.transpileModule(source, {
    compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022 } }).outputText;
  const sandbox = { exports: {} };
  vm.runInNewContext(output, { module: sandbox, exports: sandbox.exports, Object });
  return sandbox.exports;
}

const { overviewPresentation } = load();

test("complete overviews are green without a warning", () => {
  assert.deepEqual({ ...overviewPresentation("completed") }, { tone: "success" });
});

test("partial overviews are a green success with no fallback message", () => {
  // The backend still records "partial" with its sanitized counts; only the screen treats it as success.
  assert.deepEqual({ ...overviewPresentation("partial") }, { tone: "success" });
  assert.equal(overviewPresentation("partial").description, undefined);
});

test("an unexpected AI failure is distinct from AI that is not configured", () => {
  assert.deepEqual({ ...overviewPresentation("unavailable") },
    { tone: "error", description: "AI unavailable. Standard descriptions were used." });
  const disabled = overviewPresentation("disabled");
  assert.equal(disabled.tone, "neutral");
  assert.match(disabled.description, /not configured\. Standard descriptions were used\.$/);
});

test("pending, running and unknown states are not settled", () => {
  for (const value of ["pending", "running", "", undefined, null, "toString", "__proto__", 1]) {
    assert.equal(overviewPresentation(value), null);
  }
});

test("the stepper shows complete and partial AI as success and keeps the Azure steps unchanged", () => {
  const view = fs.readFileSync(new URL("../components/tasks/ProcessingView.tsx", import.meta.url), "utf8");
  assert.match(view, /isEntra && index === 1 \? overviewPresentation\(entraAiStatus\) : null/);
  assert.match(view, /index === 1 && entraStage === "render" && overview\?\.tone === "success"/);
  assert.match(view, /\{ label: "Writing Microsoft 365 Service Overviews with AI", doneAt: 85 \}/);
  assert.match(view, /\{ label: "Writing Service Overviews with AI", doneAt: 85 \}/);
  assert.doesNotMatch(view, /Some overviews (were unavailable|used standard descriptions)/);
  assert.doesNotMatch(view, /ExclamationCircleFilled|#faad14/);
  const source = fs.readFileSync(new URL("../lib/m365-overview-status.ts", import.meta.url), "utf8");
  assert.doesNotMatch(source, /Some overviews used standard descriptions/);
});

// Combined Microsoft 365 generation (Stage B, owner-approved 2026-12-16).
const { collectingMessage, partialGenerationNotice } = load();

test("the pending screen names the selected services in document order, without per-service progress", () => {
  assert.equal(collectingMessage(["users", "teams:meeting-policies", "exchange:mail-flow", "purview-group:shared:general",
    "purview:sensitivity-labels", "sharepoint:sharing", "defender:anti-spam", "intune:device-compliance"]),
  "Collecting 7 Microsoft 365 services: Microsoft Entra ID, Microsoft Exchange Online, Microsoft Defender, "
    + "Microsoft Purview, Microsoft Intune, SharePoint & OneDrive and Microsoft Teams...");
  assert.equal(collectingMessage(["sharepoint:sharing", "sharepoint:active-sites"]), "Collecting SharePoint & OneDrive...");
  assert.equal(collectingMessage(["overview", "intune:app-protection"]),
    "Collecting 2 Microsoft 365 services: Microsoft Entra ID and Microsoft Intune...");
  for (const selected of [[], ["unknown:thing"], [1, null]]) {
    assert.equal(collectingMessage(selected), "Collecting the selected Microsoft 365 configurations...");
  }
});

test("a partially completed document names its missing services and is never shown as complete", () => {
  assert.equal(partialGenerationNotice("limited", []), null);
  assert.equal(partialGenerationNotice("partial", [{ service: "teams", name: "ignored" }]),
    "Partially completed. Microsoft Teams could not be collected within the time limit and is shown as Not available "
      + "in the document.");
  assert.equal(partialGenerationNotice("partial", [{ service: "teams" }, { service: "exchange" }, { service: "purview" }]),
    "Partially completed. Microsoft Exchange Online, Microsoft Purview and Microsoft Teams could not be collected within "
      + "the time limit and are shown as Not available in the document.");
  assert.equal(partialGenerationNotice("partial", [], ["Meeting Policies"]), "No usable result for Meeting Policies.");
  assert.match(partialGenerationNotice("partial", [{ service: "teams" }], ["Named Locations"]),
    /Microsoft Teams.*No usable result for Named Locations\./);
  const omission = partialGenerationNotice("partial", [{ service: "sharepoint", reason: "authorization_unavailable" }]);
  assert.match(omission, /^SharePoint & OneDrive could not be collected for this export\. Its selected categories are shown as Not available\.$/);
  assert.doesNotMatch(omission, /time limit|denied/);
  const teamsDenied = partialGenerationNotice("partial", [{ service: "teams", reason: "access_denied" }]);
  assert.equal(teamsDenied, "You do not have access to Microsoft Teams for this connection. "
    + "Its selected categories are shown as Not available.");
  // A timeout elsewhere keeps its own sentence beside the access notice; a reason that is not the denial stays a timeout.
  const mixed = partialGenerationNotice("partial", [{ service: "teams", reason: "access_denied" }, { service: "intune" }]);
  assert.match(mixed, /^Partially completed\. Microsoft Intune could not be collected within the time limit.*do not have access to Microsoft Teams/);
  assert.doesNotMatch(mixed, /Teams could not be collected/);
  assert.match(partialGenerationNotice("partial", [{ service: "teams", reason: "other" }]), /Microsoft Teams could not be collected within the time limit/);
  const intune = partialGenerationNotice("partial", [{ service: "intune", reason: "authorization_unavailable" }]);
  assert.match(intune, /Microsoft Intune access could not be verified for this connection/);
  assert.doesNotMatch(intune, /time limit|do not have access/);
  // Unknown or malformed entries still mark the document as partial, without repeating backend text.
  for (const failures of [[], null, [{ service: "<script>" }], [{ name: "Microsoft Teams" }], "teams"]) {
    assert.equal(partialGenerationNotice("partial", failures),
      "Partially completed. Some selected services could not be collected within the time limit and are shown as Not "
        + "available in the document.");
  }
  for (const completeness of ["complete", undefined, null, "PARTIAL"]) {
    assert.equal(partialGenerationNotice(completeness, [{ service: "teams" }]), null);
  }
});
