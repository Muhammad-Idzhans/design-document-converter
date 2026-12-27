import "./offline.mjs";
import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import vm from "node:vm";
import { createRequire } from "node:module";
import ts from "typescript";

// Offline: Cosmos DB and the backend are fakes, all data is synthetic. NextAuth's own token code and middleware run for
// real, so forged, expired and foreign cookies are refused by the same check the deployed application uses.
const nodeRequire = createRequire(import.meta.url);
const { encode } = nodeRequire("next-auth/jwt");
const { NextRequest } = nodeRequire("next/server");
const read = (file) => fs.readFileSync(new URL(file, import.meta.url), "utf8");

const SECRET = "synthetic-nextauth-secret-0123456789";
const RENDER_SECRET = "synthetic-render-secret-0123456789abcdef";
const ORIGIN = "http://localhost:3000";
const ENV = { NODE_ENV: "test", NEXTAUTH_URL: ORIGIN, NEXTAUTH_SECRET: SECRET, ENTRA_RENDER_SECRET: RENDER_SECRET,
  COSMOS_DB_SETTINGS_DOCUMENT_ID: "app-settings-test", NEXT_PUBLIC_API_URL: "http://backend.invalid", COSMOS_DB_URI: "https://cosmos.invalid", COSMOS_DB_KEY: "synthetic" };
const SETTINGS = { id: "app-settings", exchangeRate: 4.45, llmInput: 2, llmCompletion: 8, _etag: "etag-1" };
// The same cases are checked against the backend's rules in python-backend-dev/test_legacy_route_security.py.
const ENVIRONMENTS = JSON.parse(read("document-environment-cases.json"));
const HERE = ENVIRONMENTS.environments.production;
const HERE_ONLY = { environment: "production" };
const M365_TASK = "entra-" + "a".repeat(32);
Object.assign(process.env, { NEXTAUTH_URL: ORIGIN, NEXTAUTH_SECRET: SECRET });
delete process.env.DISABLE_AUTH;
delete process.env.NEXT_PUBLIC_DISABLE_AUTH;

function load({ env = {}, upstream, items = [{ id: "dev-1" }], here = () => Response.json(HERE) } = {}) {
  const calls = { cosmos: [], fetch: [] };
  Object.defineProperty(calls, "queries", { value: [] }); // not part of the comparisons below
  const container = {
    items: { query: (spec) => { calls.cosmos.push("query"); calls.queries.push(spec); return { fetchAll: async () => ({ resources: items }) }; } },
    item: () => ({
      read: async () => { calls.cosmos.push("read"); return { resource: SETTINGS }; },
      replace: async (body) => { calls.cosmos.push("replace"); return { resource: body }; },
    }),
  };
  const stubs = {
    "@azure/cosmos": { CosmosClient: class { database() { return { container: () => container }; } } },
  };
  const run = (file) => {
    const mod = { exports: {} };
    const code = ts.transpileModule(read(file), {
      compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022, esModuleInterop: true } }).outputText;
    vm.runInNewContext(code, {
      module: mod, exports: mod.exports, process: { env: { ...ENV, ...env } }, Response, Request, Headers, URL,
      URLSearchParams, AbortSignal, console: { error() {}, log() {} },
      require: (name) => stubs[name] ?? nodeRequire(name),
      fetch: async (url, init) => {
        calls.fetch.push({ url: String(url), init });
        if (String(url).endsWith("/api/environment")) return here();
        return upstream ? upstream(String(url), init) : Response.json({ status: "deleted" });
      },
    });
    return mod.exports;
  };
  stubs["@/lib/api-auth"] = run("../lib/api-auth.ts");
  stubs["@/lib/document-environment"] = run("../lib/document-environment.ts");
  stubs["../../stage-c"] = { stageCRequested: () => false };
  stubs["../../../runtime"] = run("../app/api/m365/runtime.ts");
  return { calls, run };
}

const cookieFor = async (user, options = {}) =>
  "next-auth.session-token=" + await encode({ token: { sub: user }, secret: SECRET, ...options });
const VISITOR = "0b6e2f1c-3a4d-4e5f-8a9b-c0d1e2f30415";
const historyOf = async (app, cookie) =>
  (await app.run("../app/api/history/route.ts").GET(request("/api/history", { cookie }))).json();
const request = (path, { cookie, method = "GET", body, headers = {} } = {}) => new NextRequest(ORIGIN + path, {
  method, body: body && JSON.stringify(body), headers: { ...(cookie && { cookie }), ...headers } });
const task = (taskId) => ({ params: Promise.resolve({ taskId }) });

const backend = (app, method, path, options = {}) =>
  app.run("../app/api/backend/[...path]/route.ts")[method](request("/api/backend/" + path, { ...options, method }));

/** What still needs a signed-in user, as [name, call]: Azure Resources and saving Settings. */
const signedInOnly = (app, options) => [
  ["Settings write", () => app.run("../app/api/settings/route.ts")
    .POST(request("/api/settings", { ...options, method: "POST", body: { exchangeRate: 4.5 } }))],
  ["Azure subscriptions", () => backend(app, "GET", "azure/subscriptions", options)],
  ["Azure resource groups", () => backend(app, "GET", `azure/subscriptions/${VISITOR}/resourcegroups`, options)],
  ["Azure resources", () => backend(app, "GET", `azure/subscriptions/${VISITOR}/resourcegroups/rg/resources`, options)],
  ["Azure document", () => backend(app, "POST", "final-config/generate", { ...options, body: {} })],
];

/** What the shared pages use, as [name, call]. */
const shared = (app, options) => {
  const settings = app.run("../app/api/settings/route.ts");
  return [
    ["History read", () => app.run("../app/api/history/route.ts").GET(request("/api/history", options))],
    ["Settings read", () => settings.GET(request("/api/settings", options))],
    ["Model configuration", () => app.run("../app/api/settings/models/route.ts").GET(request("/api/settings/models", options))],
    ["Task status", () => backend(app, "GET", "status/dev-abcdef012345", options)],
    ["Document delete", () => app.run("../app/api/tasks/[taskId]/route.ts")
      .DELETE(request("/api/tasks/dev-abcdef012345", { ...options, method: "DELETE" }), task("dev-abcdef012345"))],
    ["Upload", () => backend(app, "POST", "upload", { ...options, body: {} })],
    ["Process", () => backend(app, "POST", "process/dev-abcdef012345", { ...options, body: {} })],
    ["Download", () => backend(app, "GET", "download/dev-abcdef012345", options)],
  ];
};
const operations = (app, options) => [...shared(app, options), ...signedInOnly(app, options)];

test("Azure Resources and saving Settings need a valid session, and are refused before any data access", async () => {
  const invalid = {
    missing: undefined,
    garbage: "next-auth.session-token=not-a-token",
    "signed with another secret": await cookieFor("user-a", { secret: "another-secret" }),
    expired: await cookieFor("user-a", { maxAge: -3600 }),
    "without a user": "next-auth.session-token=" + await encode({ token: { email: "a@example.com" }, secret: SECRET }),
  };
  for (const env of [{}, { DISABLE_AUTH: "true", NEXT_PUBLIC_DISABLE_AUTH: "true" }]) {
    for (const [label, cookie] of Object.entries(invalid)) {
      const app = load({ env });
      for (const [name, call] of signedInOnly(app, { cookie })) {
        const response = await call();
        assert.equal(response.status, 401, `${name}, ${label} cookie`);
        assert.equal(response.headers.get("cache-control"), "no-store");
      }
      assert.deepEqual(app.calls, { cosmos: [], fetch: [] });
      // The shared pages work, but never as the user an invalid cookie names.
      for (const [name, call] of shared(app, { cookie })) assert.equal((await call()).status, 200, `${name}, ${label} cookie`);
      const owners = app.calls.fetch.map(({ init }) => init.headers["X-Entra-Owner"]).filter(Boolean);
      assert.ok(owners.length >= 5 && owners.every((owner) => /^visitor-[0-9a-f-]{36}$/.test(owner)));
    }
  }
});

test("a visitor's browser can follow its own document, and only that one", async () => {
  const app = load({ upstream: () => Response.json({ task_id: "abcdef012345" }) });
  const owner = () => app.calls.fetch.at(-1).init.headers["X-Entra-Owner"];
  const started = await backend(app, "POST", "upload", { body: {} });
  const [pair, ...attributes] = started.headers.get("set-cookie").split("; ");
  assert.deepEqual(attributes, ["Path=/", "HttpOnly", "SameSite=Lax"]);
  assert.equal(owner(), pair.replace("document-visitor=", "visitor-"));
  const creator = owner();
  for (const path of ["status/abcdef012345", "thumbnails/abcdef012345/slide_1.jpg"]) {
    const response = await backend(app, "GET", path, { cookie: pair });
    assert.equal(owner(), creator);
    assert.equal(response.headers.get("set-cookie"), null);
  }
  await backend(app, "GET", "status/abcdef012345");
  assert.notEqual(owner(), creator); // another browser
  // A made-up cookie never becomes another user, and a signed-in user stays that user.
  for (const value of ["user-a", "visitor-user-a", "", VISITOR.toUpperCase(), VISITOR + "x", "../" + VISITOR]) {
    await backend(app, "GET", "status/abcdef012345", { cookie: "document-visitor=" + value });
    assert.match(owner(), /^visitor-[0-9a-f-]{36}$/);
    assert.notEqual(owner(), "visitor-" + value);
  }
  const signedIn = await backend(app, "POST", "upload", { cookie: `${await cookieFor("user-a")}; document-visitor=${VISITOR}`, body: {} });
  assert.deepEqual([owner(), signedIn.headers.get("set-cookie")], ["user-a", null]);
  const https = load({ env: { NEXTAUTH_URL: "https://test.example" } });
  assert.match((await backend(https, "POST", "upload", { body: {} })).headers.get("set-cookie"), /; Secure$/);
  // The list tells every browser that it may delete the finished document.
  const list = load({ items: [{ id: "abcdef012345", status: "completed", owner: creator, ...HERE_ONLY }] });
  for (const cookie of [pair, undefined, "document-visitor=" + VISITOR]) {
    const { data, signedIn: session } = await historyOf(list, cookie);
    assert.deepEqual([data[0].can_open, data[0].can_delete, session], [true, true, false]);
  }
});

test("a valid session token sent as a bearer is not accepted in place of the cookie", async () => {
  const token = await encode({ token: { sub: "user-a" }, secret: SECRET });
  const app = load();
  for (const [name, call] of operations(app, { headers: { authorization: "Bearer " + token } })) {
    assert.equal((await call()).status, 403, name);
  }
  assert.deepEqual(app.calls, { cosmos: [], fetch: [] });
});

test("on an https site only the secure session cookie is accepted", async () => {
  process.env.NEXTAUTH_URL = "https://test.example"; // read by NextAuth itself
  try {
    const plain = await cookieFor("user-a");
    for (const [cookie, status] of [["__Secure-" + plain, 200], [plain, 401]]) {
      const app = load({ env: { NEXTAUTH_URL: "https://test.example" } });
      for (const [name, call] of signedInOnly(app, { cookie, headers: { origin: "https://test.example" } })) {
        assert.equal((await call()).status, status, name);
      }
    }
  } finally {
    process.env.NEXTAUTH_URL = ORIGIN;
  }
});

test("a signed-in user can read History, read and save Settings, and delete a legacy document", async () => {
  const app = load();
  const options = { cookie: await cookieFor("user-a"), headers: { origin: ORIGIN, "sec-fetch-site": "same-origin" } };
  for (const [name, call] of [...shared(app, options), ...signedInOnly(app, options).slice(0, 1)]) {
    assert.equal((await call()).status, 200, name);
  }
  assert.deepEqual(app.calls.cosmos, ["query", "read", "read", "replace"]);
  assert.deepEqual(app.calls.fetch.map(({ url, init }) => [init.method, url]),
    [[undefined, "http://backend.invalid/api/environment"], [undefined, "http://backend.invalid/api/model-configuration"],
      ["GET", "http://backend.invalid/api/status/dev-abcdef012345"],
      ["DELETE", "http://backend.invalid/api/tasks/dev-abcdef012345"],
      ["POST", "http://backend.invalid/api/upload"], ["POST", "http://backend.invalid/api/process/dev-abcdef012345"],
      ["GET", "http://backend.invalid/api/download/dev-abcdef012345"]]);
  for (const { init } of app.calls.fetch) assert.equal(init.headers.Authorization, "Bearer " + RENDER_SECRET);
  for (const { init } of app.calls.fetch.slice(2)) assert.equal(init.headers["X-Entra-Owner"], "user-a");
});

test("cross-site requests are refused even with a valid session", async () => {
  const cookie = await cookieFor("user-a");
  for (const headers of [{ origin: "https://other.example" }, { "sec-fetch-site": "cross-site" }]) {
    const app = load();
    for (const [name, call] of operations(app, { cookie, headers })) {
      assert.equal((await call()).status, 403, name);
    }
    assert.deepEqual(app.calls, { cosmos: [], fetch: [] });
  }
});

test("the owner always comes from the session, never from the request", async () => {
  const cookie = await cookieFor("user b/ü");
  const app = load();
  await backend(app, "GET", "status/abcdef012345?owner=user-a", { cookie, headers: { "x-entra-owner": "user-a" } });
  assert.equal(app.calls.fetch[0].init.headers["X-Entra-Owner"], encodeURIComponent("user b/ü"));
});

test("everyone sees the same History and can delete what is finished or failed; creators stay on the server", async () => {
  const me = encodeURIComponent("user b/ü");
  const ids = { own: "a", "own-running": "b", other: "c", "other-running": "d", old: "e", empty: "f", odd: "0", failed: "1", "old-failed": "2" };
  const nameOf = ({ id }) => Object.keys(ids).find((name) => ids[name].repeat(12) === id);
  const cost = { total_cost_usd: 1.23 };
  const app = load({ items: Object.entries({
    own: { owner: me, status: "completed" }, "own-running": { owner: me, status: "processing" },
    other: { owner: "user-a", status: "completed" }, "other-running": { owner: "user-a", status: "processing" },
    old: { status: "completed", cost_summary: cost }, empty: { owner: "", status: "completed" }, odd: { owner: [me], status: "completed" },
    failed: { owner: "user-a", status: "failed" }, "old-failed": { status: "failed" },
  }).map(([name, record]) => ({ id: ids[name].repeat(12), ...HERE_ONLY, ...record })) });
  const open = { own: true, "own-running": false, other: true, "other-running": false, old: true, empty: true, odd: false, failed: false, "old-failed": false };
  const running = ["own-running", "other-running"];
  for (const [cookie, mine] of [[undefined, []], [await cookieFor("someone"), []], [await cookieFor("user b/ü"), ["own", "own-running"]]]) {
    const { data, hidden, signedIn } = await (await app.run("../app/api/history/route.ts")
      .GET(request("/api/history?owner=user-a", { cookie }))).json();
    assert.deepEqual(data.map((item) => [nameOf(item), item.can_open, item.can_delete]),
      Object.keys(open).map((name) => [name, open[name] || mine.includes(name), !running.includes(name) || mine.includes(name)]));
    assert.deepEqual([hidden, signedIn], [0, Boolean(cookie)]);
    assert.deepEqual(data.find((item) => nameOf(item) === "old").cost_summary, cost);
    assert.ok(data.every((item) => !["owner", "environment", "state", "serviceFailures"].some((key) => key in item)));
    await backend(app, "GET", "download/abcdef012345", { cookie });
    const { headers } = app.calls.fetch.at(-1).init;
    assert.deepEqual([headers["X-Shared-History"], headers["X-Legacy-Documents"]], ["1", "1"]);
  }
  assert.doesNotMatch(app.calls.queries[0].query.split(" WHERE ")[1], /owner/);
});

test("an old failed generation without a recorded environment is listed but never opens; contradictions stay hidden", async () => {
  const count = async (record, options = {}) => {
    const { data, hidden } = await historyOf(load({ items: [{ id: "abcdef012345", taskId: "abcdef012345", status: "failed", ...record }], ...options }));
    return [data.length, hidden, data[0]?.can_open, data[0]?.can_delete];
  };
  const kept = [0, 1, undefined, undefined], absent = [0, 0, undefined, undefined];
  for (const record of [{}, { owner: null, environment: null, storage: null }, { owner: "user-b" }]) {
    assert.deepEqual(await count(record), [1, 0, false, false]);
  }
  for (const record of [{ status: "completed" }, { status: "processing" }, { environment: ["production"] },
    { storage: { container: "synthetic-dev" } }, { storage: { container: "" } }, { storage: "synthetic-prod" }]) {
    assert.deepEqual(await count(record), kept, JSON.stringify(record));
  }
  assert.deepEqual(await count({ environment: "dev" }), absent);
  assert.deepEqual(await count({}, { here: () => Response.json(ENVIRONMENTS.environments.dev) }), absent); // never in Test
  assert.equal((await count({ ...HERE_ONLY, status: "completed", isDeleted: true }))[2], false);
});

test("Microsoft 365 documents are listed for everyone with their name, but without creator, tenant or services", async () => {
  const record = { id: M365_TASK, taskId: M365_TASK, documentType: "Microsoft 365 Final Configuration", state: "saved", owner: "user-a",
    filename: "Client", generated_filename: "Client_Microsoft_365_Configuration", tenantId: "secret tenant", blobPath: "entra-history/secret",
    createdAt: "2026-12-26T00:00:00Z", cost_summary: { total_usd: 1 }, cost_metrics: { llm_tokens_prompt: 1 }, serviceFailures: [{ service: "secret" }],
    environment: "production", storage: { container: "synthetic-prod", secret: 1 } };
  const list = (change, options = {}, cookie) => historyOf(load({ items: [{ ...record, ...change }], ...options }), cookie);
  for (const cookie of [undefined, await cookieFor("user-b"), await cookieFor("user-a")]) {
    const { data, hidden } = await list({}, {}, cookie);
    assert.deepEqual([data, hidden], [[{ id: M365_TASK, taskId: M365_TASK, documentType: record.documentType, createdAt: record.createdAt,
      status: "completed", completeness: "partial", filename: "Client", generated_filename: "Client_Microsoft_365_Configuration",
      cost_metrics: record.cost_metrics, cost_summary: record.cost_summary, can_open: true, can_delete: true }], 0]);
    assert.doesNotMatch(JSON.stringify(data), /secret|user-a/);
  }
  assert.equal("completeness" in (await list({ serviceFailures: [] })).data[0], false);
  // An interrupted deletion stays listed, so that anyone can finish it.
  const [interrupted] = (await list({ state: "deleting" })).data;
  assert.deepEqual([interrupted.status, interrupted.can_open, interrupted.can_delete], ["deleting", false, true]);
  const dev = { here: () => Response.json(ENVIRONMENTS.environments.dev) }, inDev = { storage: { container: "synthetic-dev" } };
  for (const [change, options, listed] of [[{ state: "pending" }, {}, 0], [{ state: "saving" }, {}, 0], [{ state: "deleting", environment: "dev" }, {}, 0], [{ environment: "dev" }, {}, 0],
    [{ environment: undefined }, {}, 0], [{ storage: { container: "synthetic-dev" } }, {}, 0], [{}, dev, 0],
    [{ environment: undefined, storage: undefined }, dev, 1], [{ environment: "dev", ...inDev }, dev, 1]]) {
    assert.equal((await list(change, options)).data.length, listed, JSON.stringify(change));
  }
  // The shared route cannot reach one, whoever asks.
  for (const path of ["status/", "download/"]) assert.equal((await backend(load(), "GET", path + M365_TASK)).status, 404);
});

test("a user's own Microsoft 365 documents replace their shared entries, so nothing is counted twice", () => {
  const { mergeHistory } = load().run("../lib/merge-history.ts");
  const merged = mergeHistory([{ taskId: "a" }, { taskId: M365_TASK, can_delete: true }, { taskId: "entra-b", can_delete: true }], [{ taskId: M365_TASK, name: "mine" }]);
  assert.deepEqual(JSON.parse(JSON.stringify(merged)), [{ taskId: "a" }, { taskId: "entra-b", can_delete: true }, { taskId: M365_TASK, name: "mine" }]);
});

test("History lists only documents proven to belong to this environment, by the same rules as the backend", async () => {
  const me = "user-a", cookie = await cookieFor(me);
  for (const [name, here] of Object.entries(ENVIRONMENTS.environments)) {
    for (const { note, id, record, [name]: expected } of ENVIRONMENTS.cases) {
      const app = load({ items: [{ id, taskId: id, owner: me, status: "completed", ...record }], here: () => Response.json(here) });
      const { data, hidden } = await historyOf(app, cookie);
      assert.deepEqual([data.length, hidden], [Number(expected === "here"), Number(expected === "unproven")], `${name}: ${note}`);
      assert.equal(app.calls.fetch[0].init.headers.Authorization, "Bearer " + RENDER_SECRET);
      const visitor = await historyOf(app);
      assert.deepEqual([visitor.data.length, visitor.hidden], [data.length, hidden], `${name}: ${note}`);
    }
  }
});

test("History shows nothing when the backend cannot confirm its environment", async () => {
  const items = [{ id: "abcdef012345", owner: "user-a", status: "completed", ...HERE_ONLY }];
  const answers = [() => { throw new Error("secret detail"); }, () => new Response("x", { status: 404 }), () => new Response("not json"),
    () => Response.json(null), ...[{ name: "" }, { name: 1 }, { prefix: undefined }, { container: "" }, { container: null }]
      .map((change) => () => Response.json({ ...HERE, ...change }))];
  for (const [options, count] of [...answers.map((here) => [{ here }, 1]), [{ env: { ENTRA_RENDER_SECRET: "short" } }, 0]]) {
    const app = load({ items, ...options });
    const response = await app.run("../app/api/history/route.ts").GET(request("/api/history", { cookie: await cookieFor("user-a") }));
    assert.equal(response.status, 503);
    assert.deepEqual(Object.keys(await response.json()), ["error"]);
    assert.equal(app.calls.fetch.length, count);
  }
});

test("sign-in is not offered without the Enfrasys tenant", async () => {
  for (const [tenant, count] of [["", 0], ["synthetic-tenant", 1]]) {
    let options;
    const mod = { exports: {} };
    vm.runInNewContext(ts.transpileModule(read("../app/api/auth/[...nextauth]/route.ts"), { compilerOptions: {
      module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022, esModuleInterop: true } }).outputText, { module: mod, exports: mod.exports,
      process: { env: { ENFRASYS_APPLICATION_CLIENT_ID: "id", ENFRASYS_CLIENT_SECRET_VALUE: "synthetic", ENFRASYS_DIRECTORY_TENANT_ID: tenant } },
      require: (name) => name === "next-auth" ? (config) => { options = config; } : name.startsWith("next-auth/") ? (config) => config : {} });
    assert.equal(options.providers.length, count);
    if (count) assert.equal(options.providers[0].tenantId, tenant);
  }
});

test("only the listed backend requests are forwarded, and nothing else can be reached", async () => {
  const cookie = await cookieFor("user-a");
  const sub = "0b6e2f1c-3a4d-4e5f-8a9b-c0d1e2f30415";
  const allowed = [["GET", "download/dev-abcdef012345?filename=a%20b"], ["GET", `status/${sub}`], ["GET", "thumbnails/abcdef012345/slide_12.jpg"],
    ["GET", "azure/subscriptions"], ["GET", `azure/subscriptions/${sub}/resourcegroups`],
    ["GET", `azure/subscriptions/${sub}/resourcegroups/rg-%C3%BC_(1).x/resources`], ["POST", "process/abcdef012345"],
    ["POST", "upload"], ["POST", "final-config/generate"]];
  const app = load();
  for (const [method, path] of allowed) {
    assert.equal((await backend(app, method, path, { cookie })).status, 200, path);
    assert.equal(app.calls.fetch.at(-1).url, "http://backend.invalid/api/" + path.replace("(1)", "(1)"));
  }
  const refused = [["GET", ""], ["GET", "upload"], ["POST", "status/abcdef012345"], ["GET", "m365/entra/tasks"], ["POST", "m365/entra/generate"],
    ["GET", "model-configuration"], ["GET", "environment"], ["GET", `status/${M365_TASK}`], ["GET", "status/abcdef012345/x"], ["GET", "status/..%2Fupload"],
    ["GET", "status/%2e%2e"], ["GET", "status/%252e%252e"], ["GET", "status/abcdef012345%0A"], ["GET", "status/abcdef012345%00"], ["GET", "status/%E0%A4%A"],
    ["GET", "thumbnails/abcdef012345/source_x.pptx"], ["GET", "thumbnails/abcdef012345/..%2Fslide_1.jpg"], ["GET", "azure/subscriptions/x/resourcegroups"],
    ["GET", `azure/subscriptions/${sub}/resourcegroups/%2e%2e/resources`], ["GET", `azure/subscriptions/${sub}/resourcegroups/a%3Fb/resources`],
    ["GET", `azure/subscriptions/${sub}/resourcegroups/a%2Fb/resources`], ["GET", "status/abcdef012345%3Fx"]];
  const before = app.calls.fetch.length;
  for (const [method, path] of refused) assert.equal((await backend(app, method, path, { cookie })).status, 404, `${method} ${path}`);
  assert.equal(app.calls.fetch.length, before);
});

test("the Azure token is passed only to the Azure requests, and answers carry only the needed headers", async () => {
  const cookie = await cookieFor("user-a");
  const app = load({ upstream: () => new Response("x", { status: 409, headers: { "content-type": "text/plain", "set-cookie": "a=b", server: "s" } }) });
  const headers = { "x-azure-authorization": "Bearer synthetic-arm" };
  const response = await backend(app, "GET", "azure/subscriptions", { cookie, headers });
  await backend(app, "GET", "status/abcdef012345", { cookie, headers });
  assert.deepEqual(app.calls.fetch.map(({ init }) => init.headers["X-Azure-Authorization"]), ["Bearer synthetic-arm", undefined]);
  assert.deepEqual([response.status, response.headers.get("set-cookie"), response.headers.get("server")], [409, null, null]);
  assert.match(response.headers.get("cache-control"), /no-store/);
  const down = load({ upstream: () => { throw new Error("secret detail"); } });
  const failed = await backend(down, "GET", "status/abcdef012345", { cookie });
  assert.equal(failed.status, 502);
  assert.doesNotMatch(await failed.text(), /secret detail/);
  assert.equal((await backend(load({ env: { ENTRA_RENDER_SECRET: "short" } }), "GET", "status/abcdef012345", { cookie })).status, 503);
});

test("no page calls the backend directly", () => {
  for (const folder of ["../app/(authenticated)/", "../components/"]) {
    const root = new URL(folder, import.meta.url);
    for (const file of fs.readdirSync(root, { recursive: true }).filter((name) => /\.tsx?$/.test(name))) {
      assert.doesNotMatch(fs.readFileSync(new URL(file.replaceAll("\\", "/"), root), "utf8"), /NEXT_PUBLIC_API_URL|localhost:8000/, file);
    }
  }
});

test("without NEXTAUTH_SECRET every legacy route fails closed", async () => {
  const app = load({ env: { NEXTAUTH_SECRET: "" } });
  for (const [name, call] of operations(app, { cookie: await cookieFor("user-a") })) {
    assert.equal((await call()).status, 503, name);
  }
  assert.deepEqual(app.calls, { cosmos: [], fetch: [] });
});

test("the legacy delete route refuses Microsoft 365 documents and path-like ids", async () => {
  const cookie = await cookieFor("user-a");
  const app = load();
  const route = app.run("../app/api/tasks/[taskId]/route.ts");
  for (const id of [M365_TASK, M365_TASK.toUpperCase(), "..", "../m365/entra/tasks", "%2e%2e", "a/b", "a\\b", "a?b", "a#b", "a\n", ""]) {
    const response = await route.DELETE(request("/api/tasks/x", { cookie, method: "DELETE" }), task(id));
    assert.equal(response.status, 404, JSON.stringify(id));
  }
  assert.deepEqual(app.calls.fetch, []);
});

test("deleting asks the backend for exactly the selected document, marked as shared, whoever asks", async () => {
  for (const cookie of [undefined, await cookieFor("user-a")]) {
    const app = load(), route = app.run("../app/api/tasks/[taskId]/route.ts");
    // A caller cannot choose the owner or add anything to the request.
    const response = await route.DELETE(request("/api/tasks/dev-abcdef012345?task=dev-bbbbbbbbbbbb",
      { cookie, method: "DELETE", headers: { "x-entra-owner": "user-b" } }), task("dev-abcdef012345"));
    assert.equal(response.status, 200);
    assert.equal(app.calls.fetch.length, 1);
    const [{ url, init }] = app.calls.fetch;
    assert.deepEqual([init.method, url], ["DELETE", "http://backend.invalid/api/tasks/dev-abcdef012345"]);
    assert.deepEqual(Object.keys(init.headers), ["Authorization", "X-Entra-Owner", "X-Shared-History"]);
    assert.equal(init.headers["X-Shared-History"], "1");
    assert.match(init.headers["X-Entra-Owner"], cookie ? /^user-a$/ : /^visitor-[0-9a-f-]{36}$/);
  }
});

test("everyone reads and deletes a saved Microsoft 365 document; saving it again stays with its creator", async () => {
  const DOCX = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
  const app = load({ upstream: (url, init) => {
    // Stands in for the backend rule: the saved record belongs to user-a. Saving is never marked as shared.
    assert.equal(init.headers.Authorization, "Bearer " + RENDER_SECRET);
    assert.equal(init.headers["X-Shared-History"], init.method === "POST" ? undefined : "1");
    assert.ok(url.startsWith("http://backend.invalid/api/m365/entra/tasks/" + M365_TASK + "?"));
    if (init.headers["X-Entra-Owner"] !== "user-a" && !init.headers["X-Shared-History"]) return Response.json({ detail: "Not found" }, { status: 404 });
    return new Response("{}", { headers: { "content-type": url.includes("document=true") ? DOCX : "application/json" } });
  } });
  const route = app.run("../app/api/m365/entra/tasks/[taskId]/route.ts");
  const path = "/api/m365/entra/tasks/" + M365_TASK;
  for (const [user, change] of [["user-a", 200], ["user-b", 404], [null, 401]]) {
    const cookie = user ? await cookieFor(user) : undefined;
    // A caller cannot choose the owner or mark a request as shared.
    const headers = { "x-entra-owner": "user-a", "x-shared-history": "1" };
    for (const [method, query, status] of [["GET", "", 200], ["GET", "?document=true", 200], ["POST", "", change], ["DELETE", "", 200]]) {
      const response = await route[method](request(path + query, { cookie, method, headers }), task(M365_TASK));
      assert.equal(response.status, status, `${user} ${method}${query}`);
    }
  }
  assert.equal(app.calls.fetch.length, 11, "signed out, saving never reaches the backend");
  for (const headers of [{ authorization: "Bearer x" }, { origin: "https://other.invalid" }, { "sec-fetch-site": "cross-site" }]) {
    for (const method of ["GET", "DELETE"]) {
      assert.equal((await route[method](request(path, { headers, method }), task(M365_TASK))).status, 403);
    }
  }
  assert.equal(app.calls.fetch.length, 11);
});

test("only the Final Configuration pages need a session; the others are open", async () => {
  const { unstable_doesMiddlewareMatch } = nodeRequire("next/experimental/testing/server");
  const app = load();
  const middleware = app.run("../middleware.ts");
  const event = { waitUntil() {} };
  const cookie = await cookieFor("user-a");
  const matches = (url) => unstable_doesMiddlewareMatch({ config: middleware.config, nextConfig: {}, url });
  for (const path of ["/generate/final-config", "/generate/final-config/tasks/dev-1/processing", "/generate/final-config/tasks/dev-1/review"]) {
    assert.ok(matches(path), path);
    const refused = await middleware.default(request(path), event);
    assert.equal(refused.status, 307, path);
    const target = new URL(refused.headers.get("location"));
    assert.equal(target.pathname, "/");
    assert.equal(target.searchParams.get("callbackUrl"), path);
    const allowed = await middleware.default(request(path, { cookie }), event);
    assert.notEqual(allowed?.status, 307, path);
  }
  for (const path of ["/history", "/history/dev-abcdef012345", "/dashboard", "/settings", "/generate/design-document",
    "/generate/design-document/tasks/dev-1/setup"]) assert.ok(!matches(path), path);
  // The start page leads to the Design Document, unless a sign-in brought the user here.
  for (const [path, location] of [["/", ORIGIN + "/generate/design-document"], ["/?callbackUrl=%2Fgenerate%2Ffinal-config", null], ["/?error=Callback", null]]) {
    assert.equal((await middleware.default(request(path), event)).headers.get("location"), location, path);
  }
});

test("every API route except NextAuth itself checks its caller, and only the shared ones do so without a session", () => {
  const root = new URL("../app/api/", import.meta.url);
  const routes = fs.readdirSync(root, { recursive: true }).map((file) => file.replaceAll("\\", "/"))
    .filter((file) => file.endsWith("route.ts") && !file.startsWith("auth/"));
  assert.ok(routes.length >= 15);
  const open = ["backend/[...path]/route.ts", "history/route.ts", "settings/models/route.ts", "settings/route.ts", "tasks/[taskId]/route.ts"];
  for (const file of routes) {
    const source = fs.readFileSync(new URL(file, root), "utf8");
    if (open.includes(file)) assert.match(source, /(refusal|foreign) = pageRefusal\(request\);/, file);
    else assert.match(source, /await getToken\(/, file);
  }
});
