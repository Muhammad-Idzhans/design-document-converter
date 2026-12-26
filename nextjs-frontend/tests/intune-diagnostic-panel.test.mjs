import "./offline.mjs";
import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import vm from "node:vm";
import ts from "typescript";

const source = fs.readFileSync(new URL("../components/tasks/IntuneDiagnosticPanel.tsx", import.meta.url), "utf8");
const compiled = ts.transpileModule(source, { compilerOptions: { module: ts.ModuleKind.CommonJS,
  target: ts.ScriptTarget.ES2022, jsx: ts.JsxEmit.ReactJSX } }).outputText;

function harness(runDiagnostic, props = {}) {
  const values = [];
  let cursor = 0;
  let clipboard = "";
  const react = {
    useState(initial) {
      const index = cursor++;
      if (!(index in values)) values[index] = initial;
      return [values[index], value => { values[index] = value; }];
    },
    useRef(initial) {
      const index = cursor++;
      if (!(index in values)) values[index] = { current: initial };
      return values[index];
    },
    useEffect() { cursor++; },
  };
  const jsx = (type, props) => ({ type, props });
  const context = { exports: {}, navigator: { clipboard: { writeText: async text => { clipboard = text; } } },
    require(name) {
      if (name === "react") return react;
      if (name === "antd") return { Button: "Button" };
      if (name === "react/jsx-runtime") return { jsx, jsxs: jsx };
      throw new Error(name);
    } };
  vm.runInNewContext(compiled, context);
  function render() { cursor = 0; return context.exports.default({ runDiagnostic, ...props }); }
  function find(tree, predicate) {
    if (!tree || typeof tree !== "object") return null;
    if (predicate(tree)) return tree;
    for (const child of [tree.props?.children].flat(Infinity)) {
      const found = find(child, predicate);
      if (found) return found;
    }
    return null;
  }
  const button = (tree, label) => find(tree, node => node.type === "Button" && node.props?.children === label);
  return { render, button, find, clipboard: () => clipboard, summary: context.exports.diagnosticSummary,
    alertSummary: context.exports.alertPolicySummary };
}

test("manual run prevents duplicates, formats a sanitized response, copies and clears it", async () => {
  let count = 0;
  let resolve;
  const pending = new Promise(done => { resolve = done; });
  const ui = harness(async () => { count++; return pending; });
  let tree = ui.render();
  assert.equal(ui.button(tree, "Copy JSON").props.disabled, true);
  const first = ui.button(tree, "Run Diagnostic").props.onClick();
  const second = ui.button(tree, "Run Diagnostic").props.onClick();
  assert.equal(count, 1);
  const result = { tokenValidation: "passed", commands: { configuration: { status: "sample_captured", count: 5 },
    apps: { status: "empty", count: 0 } } };
  resolve(result);
  await Promise.all([first, second]);
  tree = ui.render();
  const viewer = ui.find(tree, node => node.type === "pre");
  assert.equal(viewer.props.children, JSON.stringify(result, null, 2));
  assert.equal(ui.summary(result), "Completed");
  await ui.button(tree, "Copy JSON").props.onClick();
  assert.equal(ui.clipboard(), JSON.stringify(result, null, 2));
  ui.button(tree, "Clear").props.onClick();
  tree = ui.render();
  assert.equal(ui.find(tree, node => node.type === "pre"), null);
  assert.equal(ui.button(tree, "Copy JSON").props.disabled, true);
});

test("empty, failed, and unauthorized mocked outcomes have distinct summaries", () => {
  const ui = harness(async () => ({}));
  assert.equal(ui.summary({ tokenValidation: "passed", commands: { android: { status: "empty" },
    ios: { status: "empty" } } }), "Empty");
  assert.equal(ui.summary({ tokenValidation: "passed", commands: { configuration: {
    status: "permission_denied" } } }), "Error");
  assert.equal(ui.summary({ detail: "Use the signed-in local Document Generator." }), "Error");
});

test("the same panel runs the Alert Policies diagnostic only on click, with its own title and summary", async () => {
  let count = 0;
  const result = { command: "Get-ProtectionAlert", connection: "accepted", sessionIdentity: "verified", cleanup: "confirmed",
    execution: "captured", limitExceeded: false, count: 3, properties: { Category: { present: 3, null: 0, missing: 0,
      types: ["System.String"] } } };
  const ui = harness(async () => { count++; return result; }, { title: "Alert Policies Diagnostic",
    description: "Alert description", summarize: value => harness(async () => ({})).alertSummary(value) });
  let tree = ui.render();
  assert.equal(count, 0, "nothing runs on render");
  assert.equal(tree.props["aria-label"], "Alert Policies Diagnostic");
  assert.ok(ui.find(tree, node => node.type === "span" && node.props?.role === "status" && node.props.children === "Ready"));
  await ui.button(tree, "Run Diagnostic").props.onClick();
  assert.equal(count, 1);
  tree = ui.render();
  assert.equal(ui.find(tree, node => node.type === "pre").props["aria-label"], "Sanitized Alert Policies Diagnostic JSON");
  assert.ok(ui.find(tree, node => node.type === "span" && node.props?.role === "status" && node.props.children === "Completed"));
  await ui.button(tree, "Copy JSON").props.onClick();
  assert.equal(ui.clipboard(), JSON.stringify(result, null, 2));
  const summary = ui.alertSummary;
  assert.equal(summary({ ...result, execution: "empty" }), "Empty");
  for (const bad of [{ detail: "The local Alert Policies diagnostic is disabled." }, { ...result, cleanup: "unconfirmed" },
    { ...result, sessionIdentity: "unverified" }, { ...result, execution: "permission_denied" },
    { ...result, execution: "unavailable" }, { ...result, execution: "partial", limitExceeded: true }]) {
    assert.equal(summary(bad), "Error", JSON.stringify(bad).slice(0, 80));
  }
});

test("the Alert Policies panel replaces the console hook and is gated by the existing local flags", () => {
  const page = fs.readFileSync(new URL("../app/(authenticated)/generate/final-config/page.tsx", import.meta.url), "utf8");
  assert.equal(page.includes("window.runAlertPolicyDiagnostic"), false);
  assert.match(page, /alertPolicyDiagnosticVisible = useSyncExternalStore\(subscribeCollectionAvailability,\s+localAlertPolicyDiagnosticEnabled/);
  assert.match(page, /appLoggedIn && alertPolicyDiagnosticVisible &&\s+<IntuneDiagnosticPanel/);
});
