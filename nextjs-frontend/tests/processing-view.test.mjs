// The Microsoft 365 processing page against a backend whose status checks fail now and then. Everything is synthetic.
import "./offline.mjs";
import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import vm from "node:vm";
import ts from "typescript";

const TASK = "entra-" + "a".repeat(32);
const code = ts.transpileModule(fs.readFileSync(new URL("../components/tasks/ProcessingView.tsx", import.meta.url), "utf8"),
  { compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022, jsx: ts.JsxEmit.ReactJSX } }).outputText;

/** Runs the component with a minimal React and a hand-driven timer. `answers` are the status responses in turn. */
function open(answers) {
  const state = [], effects = [], requests = [], visited = [];
  let cursor, timer = null, tree;
  const slot = initial => { const i = cursor++; if (!(i in state)) state[i] = initial; return i; };
  const react = {
    useState: initial => { const i = slot(initial); return [state[i], value => { state[i] = value; }]; },
    useRef: initial => state[slot({ current: initial })],
    useEffect: (run, deps) => { const i = slot(null); effects.push({ i, run, deps }); },
  };
  const element = (type, props) => ({ type, props });
  const router = { push: path => visited.push(path) }, params = { taskId: TASK };
  const modules = { react, "react/jsx-runtime": { jsx: element, jsxs: element, Fragment: "fragment" }, antd: { Button: "button", Spin: "spin", Steps: "steps" },
    "next/navigation": { useRouter: () => router, useParams: () => params },
    "@/lib/m365-overview-status": { overviewPresentation: () => null, partialGenerationNotice: () => null, collectingMessage: () => "" },
    "@/lib/m365-stage-c": { fetchM365Task: async (url, init) => {
      requests.push([url, init.method ?? "GET"]);
      const answer = answers.length > 1 ? answers.shift() : answers[0];
      if (answer instanceof Error) throw answer;
      return Response.json(answer.body, { status: answer.status });
    } } };
  const scope = { exports: {}, AbortController, encodeURIComponent, console, clearInterval: () => { timer = null; }, setInterval: run => { timer = run; return 1; },
    require: name => modules[name] ?? new Proxy({}, { get: (_, icon) => icon }) };
  vm.runInNewContext(code, scope);
  const render = () => {
    cursor = 0; effects.length = 0;
    tree = scope.exports.default({ generatorType: "final-config" });
    for (const { i, run, deps } of effects) {
      if (state[i] && deps.every((value, n) => value === state[i].deps[n])) continue;
      state[i]?.stop?.();
      state[i] = { deps, stop: run() };
    }
  };
  const words = node => Array.isArray(node) ? node.map(words).join(" ") : node && typeof node === "object" ? words(node.props?.children) : typeof node === "string" ? node : "";
  const button = node => Array.isArray(node) ? node.map(button).find(Boolean) : node?.type === "button" ? node : node?.props ? button(node.props.children) : undefined;
  const settle = async () => { await new Promise(resolve => setImmediate(resolve)); render(); };
  return { requests, visited, waiting: () => timer !== null, text: () => words(tree), click: () => button(tree).props.onClick(),
    start: async () => { render(); await settle(); }, next: async () => { timer?.(); await settle(); } };
}
const working = { status: 200, body: { status: "processing", stage: "render", ai_status: "completed" } };
const done = { status: 200, body: { ...working.body, status: "completed" } };
const bad = (status, detail = "The Entra task service could not serve this request.") => ({ status, body: { detail } });

test("one failed status check does not end a Microsoft 365 generation that succeeds", async () => {
  for (const failure of [bad(502), bad(503), bad(504), bad(404), new Error("network")]) {
    const page = open([working, failure, done]);
    await page.start();
    await page.next();
    assert.ok(page.waiting());
    assert.doesNotMatch(page.text(), /Processing Failed|Status Unavailable/);
    await page.next();
    assert.match(page.text(), /Your document is ready/);
    assert.equal(page.waiting(), false);
    assert.deepEqual(page.requests, Array(3).fill(["/api/m365/entra/tasks/" + TASK, "GET"]), "the page only reads the status");
  }
});

test("after six failed checks in a row the page sends the user to History, not to a new generation", async () => {
  const failing = [bad(502), new Error("network"), bad(404), bad(502), bad(503)];
  const page = open([...failing, working, ...failing, bad(502)]);
  await page.start();
  for (let i = 0; i < 10; i++) await page.next();
  assert.ok(page.waiting(), "a successful check starts the count again");
  await page.next();
  assert.equal(page.waiting(), false);
  assert.match(page.text(), /Status Unavailable .*could not serve this request\. Your document may still be completed\. Check Generation History before you generate it again\./);
  page.click();
  assert.deepEqual(page.visited, ["/history"]);
});

test("a real failure and a refusal are still shown at once", async () => {
  for (const [answer, reason] of [[{ status: 200, body: { status: "failed", stage: "render", error: "Not built." } }, /Not built\./],
    [bad(401, "Reconnect."), /Reconnect\./], [bad(403, "Unable to verify access."), /Unable to verify access\./]]) {
    const page = open([working, answer]);
    await page.start();
    await page.next();
    assert.match(page.text(), /Processing Failed/);
    assert.match(page.text(), reason);
    assert.equal(page.waiting(), false);
    page.click();
    assert.deepEqual(page.visited, ["/generate/final-config"]);
  }
});
