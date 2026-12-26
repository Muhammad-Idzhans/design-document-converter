import "./offline.mjs";
import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import vm from "node:vm";
import ts from "typescript";

// Offline only: a task whose cost the backend could not lock (cost_lock_skipped) never shows an estimate.
const read = (path) => fs.readFileSync(new URL(path, import.meta.url), "utf8");

function load() {
  const output = ts.transpileModule(read("../lib/cost.ts"), {
    compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022 } }).outputText;
  const sandbox = { exports: {} };
  vm.runInNewContext(output, { module: sandbox, exports: sandbox.exports });
  return sandbox.exports;
}

const { resolveCost, costNote, LEGACY_RATES } = load();
const plain = (value) => JSON.parse(JSON.stringify(value));
const METRICS = { llm_tokens_prompt: 1000, llm_tokens_completion: 500, vision_tokens_prompt: 200,
  vision_tokens_completion: 50, content_understanding_pages: 3 };
const SKIPPED = "'gpt-5.7-future': no confirmed price in model_pricing.json";

test("an unlocked task whose cost lock was skipped shows no cost and the reason, not an estimate", () => {
  const record = { cost_metrics: METRICS, cost_lock_skipped: SKIPPED };
  assert.equal(resolveCost(record), null);
  assert.match(costNote(record), /gpt-5\.7-future/);
});

test("a locked cost always wins, whatever else the record holds", () => {
  const record = { cost_metrics: METRICS, cost_lock_skipped: SKIPPED,
    cost_summary: { total_usd: 0.027444, total_myr: 0.12, exchange_rate: 4.45, calculated_at: "2026-12-22T10:00:00Z" } };
  assert.deepEqual(plain(resolveCost(record)), { costUsd: 0.027444, costMyr: 0.12, exchangeRate: 4.45, isLocked: true,
    calculatedAt: "2026-12-22T10:00:00Z", breakdownUsd: null, notIncluded: [], usedDefaultRates: false });
  record.cost_summary = { ...record.cost_summary, breakdown_usd: { llm: 0.02, vision: 0.007, content_understanding: 0.000444 },
    not_included: ["2 web search calls by the writer agent"], settings_source: "built-in defaults" };
  assert.deepEqual(plain(resolveCost(record).breakdownUsd), { llm: 0.02, vision: 0.007, contentUnderstanding: 0.000444 });
  assert.match(costNote(record), /4\.45\. .*built-in rates.*Not included: 2 web search calls/);
});

test("an older record without a lock is estimated with fixed rates that the current Settings cannot change", () => {
  // 1000 x 2 + 500 x 8 (LLM) + 200 x 2.5 + 50 x 10 (vision) per million, plus 3 pages x 5 per thousand, at 4.08.
  const expectedUsd = (1000 * 2 + 500 * 8 + 200 * 2.5 + 50 * 10) / 1e6 + 3 * 5 / 1000;
  for (const flag of [undefined, null, ""]) {
    const cost = resolveCost({ cost_metrics: METRICS, cost_lock_skipped: flag }, { exchangeRate: 9, llmInput: 99 });
    assert.equal(cost.isLocked, false);
    assert.ok(Math.abs(cost.costUsd - expectedUsd) < 1e-12);
    assert.ok(Math.abs(cost.costMyr - expectedUsd * 4.08) < 1e-12);
    const { llm, vision, contentUnderstanding } = cost.breakdownUsd;
    assert.ok(Math.abs(llm + vision + contentUnderstanding - cost.costUsd) < 1e-12);
  }
  assert.equal(LEGACY_RATES.exchangeRate, 4.08);
  for (const empty of [null, {}, { status: "completed" }]) assert.equal(resolveCost(empty), null);
  assert.equal(costNote({ status: "completed" }), "No usage was recorded");
  assert.match(costNote({ status: "processing" }), /when generation finishes/);
});

test("the old rates are never applied to another model or to a Microsoft 365 document", () => {
  const using = (...keys) => ({ status: "completed",
    cost_metrics: { ...METRICS, llm_usage: Object.fromEntries(keys.map((key) => [key, {}])) } });
  assert.ok(resolveCost(using("gpt-4.1", "vision:gpt-4o")));
  for (const record of [using("gpt-5.6-terra"), using("gpt-4.1", "vision:gpt-5.6-terra"), using("gpt-5.6-terra|long"),
    { ...using(), taskId: "entra-" + "a".repeat(32) }]) {
    assert.equal(resolveCost(record), null);
    assert.match(costNote(record), /not locked/);
  }
});

test("Dashboard, History and Review use one cost result and never the current Settings", () => {
  for (const file of ["../app/(authenticated)/dashboard/page.tsx", "../app/(authenticated)/history/page.tsx",
    "../components/tasks/ReviewView.tsx"]) {
    const source = read(file);
    assert.match(source, /resolveCost\((task|record|taskRecord)\)/, file);
    assert.doesNotMatch(source, /\/api\/settings|llmInput|visionInput/, file);
  }
  for (const file of ["dashboard", "history"]) {
    assert.match(read(`../app/(authenticated)/${file}/page.tsx`), /fetchM365Task\('\/api\/m365\/entra\/tasks'\)/, file);
  }
});

test("the history route passes the field through, so History and the Dashboard can apply the guard", () => {
  const route = read("../app/api/history/route.ts");
  assert.match(route, /c\.cost_summary, c\.cost_lock_skipped, c\.blobPath/);
  assert.match(read("../lib/cost.ts"), /if \(record\.cost_lock_skipped \|\|/);
});
