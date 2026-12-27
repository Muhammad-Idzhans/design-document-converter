import "./offline.mjs";
import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import vm from "node:vm";
import { createRequire } from "node:module";
import ts from "typescript";

// Offline: the Cosmos DB container and the browser are fakes, all values are synthetic.
const nodeRequire = createRequire(import.meta.url);
const read = (file) => fs.readFileSync(new URL(file, import.meta.url), "utf8");
const SHARED = { id: "app-settings", exchangeRate: 4.08, visionInput: 2.5, visionOutput: 10, llmInput: 2, llmCompletion: 8,
  contentUnderstanding: 5, llmDeployment: "gpt-4.1", llmBillingMode: "standard-token", note: "kept", _etag: "e1", _ts: 1 };

function api(documents, documentId) {
  const writes = [];
  const missing = () => Object.assign(new Error("missing"), { code: 404 });
  const container = {
    item: (id) => ({
      read: async () => { if (documents[id] === "down") throw new Error("down"); if (!documents[id]) throw missing(); return { resource: documents[id] }; },
      replace: async (body, options) => {
        if (options.accessCondition.condition !== documents[id]._etag) throw Object.assign(new Error(), { code: 412 });
        writes.push(["replace", id]); documents[id] = { ...body, _etag: "e2" }; return { resource: documents[id] };
      },
    }),
    items: { create: async (body) => { writes.push(["create", body.id]); documents[body.id] = { ...body, _etag: "n1" }; return { resource: body }; } },
  };
  const mod = { exports: {} };
  vm.runInNewContext(ts.transpileModule(read("../app/api/settings/route.ts"), { compilerOptions: {
    module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022, esModuleInterop: true } }).outputText, {
    module: mod, exports: mod.exports, Intl, console: { error() {} },
    process: { env: { COSMOS_DB_URI: "https://x.invalid", COSMOS_DB_KEY: "k", COSMOS_DB_SETTINGS_DOCUMENT_ID: documentId } },
    require: (name) => ({
      "@azure/cosmos": { CosmosClient: class { database() { return { container: () => container }; } } },
      "@/lib/api-auth": { pageRefusal: () => null, signInRefusal: async () => null, requestOwner: async () => ({ owner: "user-a", signedIn: true }) },
      "next/server": { NextResponse: Response },
    })[name],
  });
  return { writes, documents, get: async () => (await mod.exports.GET({})).json(),
    post: async (body) => { const r = await mod.exports.POST({ json: async () => body }); return { status: r.status, body: await r.json() }; } };
}

test("saving the visible fields keeps every other stored value", async () => {
  const app = api({ "app-settings-test": { ...SHARED, id: "app-settings-test" } }, "app-settings-test");
  assert.deepEqual([(await app.get()).source, (await app.get()).canSave], ["saved", true]);
  assert.equal((await app.post({ contentUnderstanding: 6, source: "x", id: "other", extra: 1 })).status, 200);
  const stored = app.documents["app-settings-test"], { _ts, ...expected } = { ...SHARED, id: "app-settings-test" };
  assert.deepEqual({ ...stored, lastUpdated: undefined }, { ...expected, contentUnderstanding: 6, _etag: "e2", lastUpdated: undefined });
  await app.post({ exchangeRate: 4.17 });
  // The attestation covers the rates it was given for: a changed rate removes it, as before.
  assert.equal(app.documents["app-settings-test"].llmDeployment, undefined);
  assert.equal(app.documents["app-settings-test"].visionInput, 2.5);
});

test("unusable numbers and empty requests are refused and nothing is written", async () => {
  const app = api({ "app-settings": { ...SHARED } }, "app-settings-test");
  for (const body of [{ exchangeRate: 0 }, { llmInput: -1 }, { visionInput: "abc" }, { exchangeRate: null }, { exchangeRate: true }, {}, [], null, { note: "x" }]) {
    assert.equal((await app.post(body)).status, 400, JSON.stringify(body));
  }
  assert.deepEqual(app.writes, []);
});

test("an environment document is created from the shared one, which is never written", async () => {
  const app = api({ "app-settings": { ...SHARED } }, "app-settings-test");
  const first = await app.get();
  assert.deepEqual([first.source, first.exchangeRate], ["shared", 4.08]);
  assert.equal((await app.post({ exchangeRate: 4.2 })).status, 200);
  assert.equal((await app.post({ exchangeRate: 4.3 })).status, 200);
  assert.deepEqual(app.writes, [["create", "app-settings-test"], ["replace", "app-settings-test"]]);
  assert.deepEqual(app.documents["app-settings"], SHARED);
  assert.deepEqual([(await app.get()).source, (await app.get()).exchangeRate], ["saved", 4.3]);
});

test("Production's settings document can be read but never saved, whatever the configuration says", async () => {
  for (const id of [undefined, "", "  ", "app-settings", " app-settings "]) {
    const app = api({ "app-settings": { ...SHARED } }, id);
    assert.deepEqual([(await app.get()).exchangeRate, (await app.get()).canSave], [4.08, false]);
    assert.equal((await app.post({ exchangeRate: 4.2 })).status, 403);
    assert.deepEqual([app.writes, app.documents["app-settings"]], [[], SHARED]);
  }
  const shown = page({ settings: { ...SHARED, canSave: false }, configuration: CONFIGURATION });
  await shown.start();
  shown.find((n) => n.props.onValuesChange).props.onValuesChange();
  assert.equal(shown.find((n) => n.props.onFinish).props.disabled, true);
  assert.equal(button(shown, "Save Settings").props.disabled, true);
  assert.match(shown.text(), /shared with Production, so they are read-only here/);
});

test("without any document the defaults are named as defaults, and an outage is an error", async () => {
  assert.deepEqual([(await api({}).get()).source, (await api({}).get()).exchangeRate], ["defaults", 4.45]);
  const down = api({ "app-settings-test": "down" }, "app-settings-test");
  assert.equal((await down.get()).error, "Failed to read settings");
  assert.equal((await down.post({ exchangeRate: 4.2 })).status, 500);
});

/** Runs the page with just enough of React to load, edit, discard and save. */
function page({ settings, configuration, rates }) {
  const React = nodeRequire("react");
  const states = [], refs = [], effects = [], fields = {}, calls = [], notes = [];
  let index = 0, refIndex = 0;
  const form = { setFieldsValue: (values) => Object.assign(fields, values), resetFields: () => { throw new Error("resetFields"); } };
  const stubs = {
    react: { ...React, default: React,
      useState: (initial) => { const i = index++; if (!(i in states)) states[i] = initial; return [states[i], (v) => { states[i] = v; }]; },
      useRef: (initial) => { const i = refIndex++; return refs[i] ??= { current: initial }; },
      useEffect: (effect) => { if (!effects.done) effects.push(effect); } },
    "react/jsx-runtime": nodeRequire("react/jsx-runtime"),
    antd: { Form: Object.assign(() => null, { useForm: () => [form], Item: "item" }), Typography: { Title: "h", Text: "span" },
      Card: "card", Input: "input", Button: "button", Divider: "hr", Row: "row", Col: "col", Space: "space",
      message: { success: (t) => notes.push(["success", t]), error: (t) => notes.push(["error", t]) } },
    "@ant-design/icons": new Proxy({}, { get: () => "icon" }),
  };
  const mod = { exports: {} };
  vm.runInNewContext(ts.transpileModule(read("../app/(authenticated)/settings/page.tsx"), { compilerOptions: {
    module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022, jsx: ts.JsxEmit.ReactJSX, esModuleInterop: true } }).outputText, {
    module: mod, exports: mod.exports, console: { error() {} }, require: (name) => stubs[name],
    fetch: async (url, init) => {
      calls.push([url, init?.body && JSON.parse(init.body)]);
      if (url === "/api/settings/models") return configuration ? Response.json(configuration) : Response.json({ error: "x" }, { status: 503 });
      if (url === "/api/settings") return init ? Response.json({ success: true, settings: { ...settings, ...JSON.parse(init.body), lastUpdated: "later" } })
        : Response.json(settings ?? { error: "x" }, { status: settings ? 200 : 500 });
      return Response.json(rates);
    },
  });
  const view = () => { index = refIndex = 0; const tree = mod.exports.default(); effects.done = true; return tree; };
  const walk = (node, visit) => {
    if (Array.isArray(node)) return node.forEach((child) => walk(child, visit));
    if (typeof node === "string" || typeof node === "number") return visit(node);
    if (!node?.props) return;
    if (typeof node.type === "function" && ["ModelSections", "ModelDetails", "PriceBox"].includes(node.type.name)) return walk(node.type(node.props), visit);
    visit(node);
    if (node.type === "input") return visit(" $" + node.props.value + " "); // what a price box shows
    for (const [key, value] of Object.entries(node.props)) if (key === "children" || key === "label" || key === "title") walk(value, visit);
  };
  const settle = () => new Promise((resolve) => setTimeout(resolve, 5));
  return { fields, calls, notes, settle,
    start: async () => { view(); effects.forEach((effect) => effect()); await settle(); },
    text: () => { let out = ""; walk(view(), (n) => { if (typeof n !== "object") out += n; }); return out; },
    find: (match) => { let found; walk(view(), (n) => { if (typeof n === "object" && match(n)) found ??= n; }); return found; } };
}
const button = (app, label) => app.find((n) => n.type === "button" && [n.props.children].flat().join("").trim() === label);
const RATE = { input: 2, cached_input: 0.2, cache_write: 2.5, output: 12 };
const CONFIGURATION = { settings_found: true, settings_rates: { llm: false, vision: false }, prices_verified: "2026-12-24",
  long_context_prompt_tokens: 272000, not_priced: ["Web searches"], content_understanding: { contextualization_per_1m_tokens: 1, models: {} },
  models: [{ deployment: "deployment-a", model: "model-a", version: "2026-07-09", deployment_type: "Global Standard", region: "r",
    reported_model: null, used_for: ["Outline"], price_source: "model", rates: { short: RATE, long: { ...RATE, input: 4 } }, valid_until: null }] };

test("Discard returns to the loaded values, and after a save to the saved values", async () => {
  const app = page({ settings: SHARED, configuration: CONFIGURATION });
  await app.start();
  assert.equal(app.fields.exchangeRate, 4.08);
  const edit = (values) => { Object.assign(app.fields, values); app.find((n) => n.props.onValuesChange).props.onValuesChange(); };
  assert.equal(button(app, "Discard Changes").props.disabled, true);
  edit({ exchangeRate: 4.5 });
  assert.equal(button(app, "Discard Changes").props.disabled, false);
  button(app, "Discard Changes").props.onClick();
  assert.equal(app.fields.exchangeRate, 4.08);
  assert.equal(button(app, "Save Settings").props.disabled, true);
  edit({ exchangeRate: 4.2 });
  await app.find((n) => n.props.onFinish).props.onFinish({ exchangeRate: 4.2, contentUnderstanding: 5 });
  edit({ exchangeRate: 4.9 });
  button(app, "Discard Changes").props.onClick();
  assert.equal(app.fields.exchangeRate, 4.2);
});

test("the page shows the configured model and only the price fields that have an effect", async () => {
  const names = (app) => ["visionInput", "visionOutput", "llmInput", "llmCompletion", "contentUnderstanding", "exchangeRate"]
    .filter((name) => app.find((n) => n.props.name === name));
  const app = page({ settings: SHARED, configuration: CONFIGURATION });
  await app.start();
  assert.deepEqual(names(app), ["contentUnderstanding", "exchangeRate"]);
  assert.match(app.text(), /model-a.*\$2\.00.*\$12\.00.*Deployment: deployment-a.*Version: 2026-07-09.*Global Standard.*Used for: Outline.*\$2\.50.*Web searches/s);
  assert.doesNotMatch(read("../app/(authenticated)/settings/page.tsx"), /GPT-4|gpt-5/i);
  const legacy = page({ settings: SHARED, configuration: { ...CONFIGURATION, settings_rates: { llm: true, vision: true } } });
  await legacy.start();
  assert.equal(names(legacy).length, 6);
  const offline = page({ settings: SHARED });
  await offline.start();
  assert.match(offline.text(), /could not be read from the backend/);
});

// The backend's own words for the steps; "image analysis" is what makes a model the vision model.
const IMAGES = "Design Document image analysis", OUTLINE = "Design Document outline";
const MODEL = CONFIGURATION.models[0];
const boxes = (app) => { // label and value of every price box that cannot be edited
  const found = [];
  app.find((n) => { if (n.type === "input" && n.props.readOnly) found.push(`${n.props["aria-label"].replace(" (per 1M tokens)", "")}: ${n.props.value}`); });
  return found;
};
const open = async (configuration, settings = SHARED) => { const app = page({ settings, configuration }); await app.start(); return app; };

test("the vision model is recognised by the words the backend uses", () => {
  assert.match(read("../../python-backend-test/pricing.py"), /\("Design Document image analysis", AZURE_OPENAI_DEPLOYMENT_NAME, "vision"\)/);
  assert.equal(read("../../python-backend-test/pricing.py").match(/image analysis"/gi).length, 1);
});

test("one model for both purposes keeps both sections, with its other prices only once", async () => {
  const app = await open({ ...CONFIGURATION, models: [{ ...MODEL, used_for: [OUTLINE, IMAGES] }] });
  assert.match(app.text(), /Vision Model \(model-a\).*LLM Model \(model-a\).*Vision and LLM use the same model\. .*Prices checked on 2026-12-24/s);
  assert.deepEqual(boxes(app), ["Input Price: 2.00", "Output Price: 12.00", "Input Price: 2.00", "Completion Price: 12.00",
    "Cached Input Price: 0.20", "Cache Write Price: 2.50", "Long Input Price: 4.00", "Long Output Price: 12.00",
    "Long Cached Input Price: 0.20", "Long Cache Write Price: 2.50", "Contextualization Price: 1.00"]);
  assert.match(app.text(), /more than 272,000 input tokens/);
});

test("different models are shown in their own sections, also a second LLM model", async () => {
  const app = await open({ ...CONFIGURATION, models: [{ ...MODEL, used_for: [IMAGES] },
    { ...MODEL, deployment: "deployment-b", model: "model-b", used_for: [OUTLINE], rates: { short: { ...RATE, input: 0.125 } }, valid_until: "2027-01-01" },
    { ...MODEL, deployment: null, model: null, used_for: ["Writer"], price_source: "none", rates: null }] });
  assert.match(app.text(), /Vision Model \(model-a\).*LLM Model \(model-b\).*\$0\.125.*ends on 2027-01-01.*No price is confirmed for very long requests.*LLM Model \(not reported yet\).*No confirmed price/s);
  assert.doesNotMatch(app.text(), /same model/);
  assert.equal(app.text().match(/Vision Model/g).length, 1);
});

test("a model without a confirmed price has no price boxes", async () => {
  const app = await open({ ...CONFIGURATION, models: [{ ...MODEL, used_for: [IMAGES, OUTLINE], price_source: "none", rates: null }] });
  assert.equal(app.text().match(/No confirmed price\. The cost of documents that use this model is shown as unavailable\./g).length, 2);
  assert.deepEqual(boxes(app), ["Contextualization Price: 1.00"]);
});

test("prices from the settings stay editable, each field once", async () => {
  const priced = { ...MODEL, price_source: "settings", rates: null };
  const app = await open({ ...CONFIGURATION, settings_rates: { llm: true, vision: false },
    models: [{ ...MODEL, used_for: [IMAGES] }, { ...priced, deployment: "b", model: "model-b", used_for: [OUTLINE] }, { ...priced, deployment: "c", model: "model-c", used_for: ["Writer"] }] });
  assert.match(app.text(), /Vision Model \(model-a\).*LLM Model \(model-b, model-c\)/s);
  const names = [];
  app.find((n) => { if (n.props.name) names.push(n.props.name); });
  assert.deepEqual(names, ["exchangeRate", "llmInput", "llmCompletion", "contentUnderstanding"]);
  assert.deepEqual(boxes(app).slice(0, 2), ["Input Price: 2.00", "Output Price: 12.00"]);
});

test("the model that Content Understanding bills is shown with its prices", async () => {
  const app = await open({ ...CONFIGURATION, content_understanding: { contextualization_per_1m_tokens: 1, models: { "model-cu": { input: 0.4, cached_input: 0.1, output: 1.6 } } } });
  assert.match(app.text(), /Also billed by this service: model-cu, contextualization/);
  assert.deepEqual(boxes(app).slice(-4), ["model-cu Input Price: 0.40", "model-cu Output Price: 1.60", "model-cu Cached Input Price: 0.10", "Contextualization Price: 1.00"]);
});

test("prices of the backend have no form field, so Save sends only the editable values", async () => {
  for (const settings of [SHARED, { ...SHARED, canSave: false }]) {
    const app = await open({ ...CONFIGURATION, models: [{ ...MODEL, used_for: [IMAGES, OUTLINE] }] }, settings);
    const fields = [];
    app.find((n) => { if (n.type === "item") fields.push([n.props.name, [n.props.children].flat()[0].props.readOnly === true]); });
    assert.ok(fields.length > 5);
    for (const [name, locked] of fields) assert.equal(locked, name === undefined, String(name));
    assert.deepEqual(fields.filter(([name]) => name).map(([name]) => name), ["exchangeRate", "contentUnderstanding"]);
  }
  const app = await open(CONFIGURATION);
  await app.find((n) => n.props.onFinish).props.onFinish({ exchangeRate: 4.2, contentUnderstanding: 5 });
  assert.deepEqual(app.calls.at(-1), ["/api/settings", { exchangeRate: 4.2, contentUnderstanding: 5 }]);
});

test("without the backend no model or price is shown, and the other settings still work", async () => {
  const app = await open(undefined);
  assert.match(app.text(), /could not be read from the backend/);
  assert.doesNotMatch(app.text(), /Vision Model|LLM Model|same model|Also billed/);
  assert.deepEqual(boxes(app), []);
  app.find((n) => n.props.onValuesChange).props.onValuesChange();
  assert.equal(button(app, "Save Settings").props.disabled, false);
});

test("settings that did not load cannot be overwritten with defaults", async () => {
  const app = page({ configuration: CONFIGURATION });
  await app.start();
  app.find((n) => n.props.onValuesChange).props.onValuesChange();
  assert.equal(button(app, "Save Settings").props.disabled, true);
  assert.match(app.text(), /could not be loaded/);
});

test("the live rate uses the documented endpoint and the value the page shows", async () => {
  const app = page({ settings: SHARED, configuration: CONFIGURATION, rates: { result: "success", rates: { MYR: 4.169958 } } });
  await app.start();
  await button(app, "Auto Fetch Live Rate").props.onClick();
  assert.equal(app.calls.at(-1)[0], "https://open.er-api.com/v6/latest/USD");
  assert.equal(app.fields.exchangeRate, 4.17);
  const failed = page({ settings: SHARED, configuration: CONFIGURATION, rates: { result: "error" } });
  await failed.start();
  await button(failed, "Auto Fetch Live Rate").props.onClick();
  assert.equal(failed.fields.exchangeRate, 4.08);
  assert.equal(failed.notes.at(-1)[0], "error");
});
