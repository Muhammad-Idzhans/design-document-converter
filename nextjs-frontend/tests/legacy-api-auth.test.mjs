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

const cookieFor = async (user, { member = true, oid, ...options } = {}) =>
  "next-auth.session-token=" + await encode({ token: { sub: user, member, oid }, secret: SECRET, ...options });
const historyOf = async (app, cookie) =>
  (await app.run("../app/api/history/route.ts").GET(request("/api/history", { cookie }))).json();
const request = (path, { cookie, method = "GET", body, headers = {} } = {}) => new NextRequest(ORIGIN + path, {
  method, body: body && JSON.stringify(body), headers: { ...(cookie && { cookie }), ...headers } });
const task = (taskId) => ({ params: Promise.resolve({ taskId }) });

const backend = (app, method, path, options = {}) =>
  app.run("../app/api/backend/[...path]/route.ts")[method](request("/api/backend/" + path, { ...options, method }));

/** The legacy operations, as [name, call]. */
const operations = (app, options) => {
  const settings = app.run("../app/api/settings/route.ts");
  return [
    ["History read", () => app.run("../app/api/history/route.ts").GET(request("/api/history", options))],
    ["Settings read", () => settings.GET(request("/api/settings", options))],
    ["Model configuration", () => app.run("../app/api/settings/models/route.ts").GET(request("/api/settings/models", options))],
    ["Task status", () => backend(app, "GET", "status/dev-abcdef012345", options)],
    ["Settings write", () => settings.POST(request("/api/settings", { ...options, method: "POST", body: { exchangeRate: 4.5 } }))],
    ["Document delete", () => app.run("../app/api/tasks/[taskId]/route.ts")
      .DELETE(request("/api/tasks/dev-abcdef012345", { ...options, method: "DELETE" }), task("dev-abcdef012345"))],
    ["Upload", () => backend(app, "POST", "upload", { ...options, body: {} })],
  ];
};

test("requests without a valid session are refused before any data access", async () => {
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
      for (const [name, call] of operations(app, { cookie })) {
        const response = await call();
        assert.equal(response.status, 401, `${name}, ${label} cookie`);
        assert.equal(response.headers.get("cache-control"), "no-store");
      }
      assert.deepEqual(app.calls, { cosmos: [], fetch: [] });
    }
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
      for (const [name, call] of operations(app, { cookie, headers: { origin: "https://test.example" } })) {
        assert.equal((await call()).status, status, name);
      }
    }
  } finally {
    process.env.NEXTAUTH_URL = ORIGIN;
  }
});

test("a signed-in user can read History, read and save Settings, and delete a legacy document", async () => {
  const app = load();
  for (const [name, call] of operations(app, { cookie: await cookieFor("user-a"),
    headers: { origin: ORIGIN, "sec-fetch-site": "same-origin" } })) {
    assert.equal((await call()).status, 200, name);
  }
  assert.deepEqual(app.calls.cosmos, ["query", "read", "read", "replace"]);
  assert.deepEqual(app.calls.fetch.map(({ url, init }) => [init.method, url]),
    [[undefined, "http://backend.invalid/api/environment"], [undefined, "http://backend.invalid/api/model-configuration"],
      ["GET", "http://backend.invalid/api/status/dev-abcdef012345"],
      ["DELETE", "http://backend.invalid/api/tasks/dev-abcdef012345"],
      ["POST", "http://backend.invalid/api/upload"]]);
  for (const { init } of app.calls.fetch) assert.equal(init.headers.Authorization, "Bearer " + RENDER_SECRET);
  for (const { init } of app.calls.fetch.slice(2)) assert.equal(init.headers["X-Entra-Owner"], "user-a");
});

test("cross-site changes are refused even with a valid session", async () => {
  const cookie = await cookieFor("user-a");
  for (const headers of [{ origin: "https://other.example" }, { "sec-fetch-site": "cross-site" }]) {
    const app = load();
    for (const [name, call] of operations(app, { cookie, headers }).slice(3)) {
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

test("History is shared, says what each user may do, and never sends a creator to the browser", async () => {
  const me = encodeURIComponent("user b/ü");
  const ids = { own: "a", "own-running": "b", other: "c", "other-running": "d", old: "e", empty: "f", odd: "0" };
  const nameOf = ({ id }) => Object.keys(ids).find((name) => ids[name].repeat(12) === id);
  const app = load({ items: Object.entries({
    own: { owner: me, status: "completed" }, "own-running": { owner: me, status: "processing" },
    other: { owner: "user-a", status: "completed" }, "other-running": { owner: "user-a", status: "processing" },
    old: { status: "completed" }, empty: { owner: "", status: "completed" }, odd: { owner: [me], status: "completed" },
  }).map(([name, record]) => ({ id: ids[name].repeat(12), ...HERE_ONLY, ...record })) });
  const response = await app.run("../app/api/history/route.ts")
    .GET(request("/api/history?owner=user-a", { cookie: await cookieFor("user b/ü") }));
  const { data, hidden } = await response.json();
  assert.deepEqual(data.map((item) => [nameOf(item), item.can_open, item.can_delete]), [["own", true, true], ["own-running", true, true],
    ["other", true, false], ["other-running", false, false], ["odd", false, false]]);
  assert.equal(hidden, 2);
  assert.ok(data.every((item) => !("owner" in item) && !("environment" in item)));
  // A guest, and a session from before membership was recorded, gets only their own documents.
  for (const member of [false, undefined, null, "true", 1]) {
    const cookie = "next-auth.session-token=" + await encode({ token: { sub: "user b/ü", member }, secret: SECRET });
    const own = await historyOf(app, cookie);
    assert.deepEqual([own.shared, own.hidden, own.data.map(nameOf)], [false, 0, ["own", "own-running"]]);
    await backend(app, "GET", "download/abcdef012345", { cookie, headers: { "x-shared-history": "1" } });
    assert.equal(app.calls.fetch.at(-1).init.headers["X-Shared-History"], undefined);
  }
  await backend(app, "GET", "download/abcdef012345", { cookie: await cookieFor("user-a") });
  assert.equal(app.calls.fetch.at(-1).init.headers["X-Shared-History"], "1");
  assert.doesNotMatch(app.calls.queries[0].query.split(" WHERE ")[1], /owner/);
});

test("documents without a creator are only for the members an administrator named, and nobody can delete them", async () => {
  const oid = "0b6e2f1c-3a4d-4e5f-8a9b-c0d1e2f30415", another = "1b6e2f1c-3a4d-4e5f-8a9b-c0d1e2f30415";
  const cost = { total_cost_usd: 1.23 };
  const items = [{ status: "completed", cost_summary: cost }, { status: "completed", owner: null }, { status: "completed", owner: "" },
    { status: "failed" }, { status: "completed", isDeleted: true }].map((record, i) => ({ id: String(i).repeat(12), ...HERE_ONLY, ...record }));
  items.push({ id: "abcdef012345", status: "completed" }); // its environment is not recorded: hidden from a named member too
  const readers = { LEGACY_DOCUMENT_READERS: ` ${another}, ${oid.toUpperCase()} ` };
  const seen = async (env, cookie) => {
    const app = load({ env, items });
    const { data, hidden } = await historyOf(app, cookie);
    await backend(app, "GET", "download/000000000000", { cookie, headers: { "x-legacy-documents": "1" } });
    return [data.map((item) => [item.can_open, item.can_delete]), hidden, app.calls.fetch.at(-1).init.headers["X-Legacy-Documents"], data];
  };
  const [rows, hidden, header, data] = await seen(readers, await cookieFor("user-a", { oid }));
  assert.deepEqual([rows, hidden, header], [[[true, false], [true, false], [true, false], [false, false], [false, false]], 1, "1"]);
  assert.deepEqual(data[0].cost_summary, cost);
  assert.ok(data.every((item) => !("owner" in item)));
  for (const [env, cookie, count] of [
    [{}, await cookieFor("user-a", { oid }), 6], [{ LEGACY_DOCUMENT_READERS: "" }, await cookieFor("user-a", { oid }), 6],
    [{ LEGACY_DOCUMENT_READERS: "*" }, await cookieFor("user-a", { oid }), 6], [{ LEGACY_DOCUMENT_READERS: another }, await cookieFor("user-a", { oid }), 6],
    [{ LEGACY_DOCUMENT_READERS: oid.slice(0, -1) }, await cookieFor("user-a", { oid }), 6], [{ LEGACY_DOCUMENT_READERS: "user-a" }, await cookieFor("user-a", { oid }), 6],
    [readers, await cookieFor("user-a"), 6], [readers, await cookieFor("user-a", { oid: "" }), 6], [readers, await cookieFor("user-a", { oid: [oid] }), 6],
    [readers, await cookieFor("user-a", { oid, member: false }), 0]]) {
    const [none, left, sent] = await seen(env, cookie);
    assert.deepEqual([none, left, sent], [[], count, undefined], JSON.stringify(env));
  }
});

test("History lists only documents proven to belong to this environment, by the same rules as the backend", async () => {
  const me = "user-a", cookie = await cookieFor(me);
  for (const [name, here] of Object.entries(ENVIRONMENTS.environments)) {
    for (const { note, id, record, [name]: expected } of ENVIRONMENTS.cases) {
      const app = load({ items: [{ id, taskId: id, owner: me, status: "completed", ...record }], here: () => Response.json(here) });
      const { data, hidden } = await historyOf(app, cookie);
      assert.deepEqual([data.length, hidden], [Number(expected === "here"), Number(expected === "unproven")], `${name}: ${note}`);
      assert.equal(app.calls.fetch[0].init.headers.Authorization, "Bearer " + RENDER_SECRET);
      const guest = await historyOf(app, await cookieFor("guest", { member: false }));
      assert.deepEqual([guest.data.length, guest.hidden], [0, 0], `${name}: ${note}`);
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

test("sign-in is not offered without the Enfrasys tenant, and only its own accounts are members", async () => {
  for (const [tenant, count] of [["", 0], ["synthetic-tenant", 1]]) {
    let options;
    const mod = { exports: {} };
    vm.runInNewContext(ts.transpileModule(read("../app/api/auth/[...nextauth]/route.ts"), { compilerOptions: {
      module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022, esModuleInterop: true } }).outputText, { module: mod, exports: mod.exports,
      process: { env: { ENFRASYS_APPLICATION_CLIENT_ID: "id", ENFRASYS_CLIENT_SECRET_VALUE: "synthetic", ENFRASYS_DIRECTORY_TENANT_ID: tenant } },
      require: (name) => name === "next-auth" ? (config) => { options = config; } : name.startsWith("next-auth/") ? (config) => config : {} });
    assert.equal(options.providers.length, count);
    if (!count) continue;
    assert.equal(options.providers[0].tenantId, tenant);
    const tid = "11111111-1111-4111-8111-111111111111", iss = `https://login.microsoftonline.com/${tid}/v2.0`;
    const member = async (claims) => (await options.callbacks.jwt({ token: { sub: "u", member: true }, profile: { name: "n", tid, iss, ...claims } })).member;
    for (const claims of [{}, { idp: iss }, { idp: `https://sts.windows.net/${tid}/` }, { acct: 0 }]) assert.equal(await member(claims), true);
    for (const claims of [{ idp: "https://sts.windows.net/22222222-2222-4222-8222-222222222222/" }, { idp: "live.com" }, { idp: "mail" }, { idp: "" },
      { idp: null }, { acct: 1 }, { acct: "1" }, { tid: "" }, { tid: undefined }]) assert.equal(await member(claims), false, JSON.stringify(claims));
    assert.equal((await options.callbacks.jwt({ token: { sub: "u" } })).member, undefined);
    assert.equal((await options.callbacks.jwt({ token: { sub: "u", oid: "old" }, profile: { tid, iss, oid: "new" } })).oid, "new");
    assert.equal((await options.callbacks.jwt({ token: { sub: "u", oid: "old" }, profile: { tid, iss } })).oid, undefined);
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

test("another user's Microsoft 365 task, document and delete are refused; the owner's succeed", async () => {
  const DOCX = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
  const app = load({ upstream: (url, init) => {
    // Stands in for the backend rule: the record belongs to user-a.
    assert.equal(init.headers.Authorization, "Bearer " + RENDER_SECRET);
    if (init.headers["X-Entra-Owner"] !== "user-a") return Response.json({ detail: "Not found" }, { status: 404 });
    return new Response("{}", { headers: { "content-type": url.includes("document=true") ? DOCX : "application/json" } });
  } });
  const route = app.run("../app/api/m365/entra/tasks/[taskId]/route.ts");
  const path = "/api/m365/entra/tasks/" + M365_TASK;
  for (const [user, status] of [["user-a", 200], ["user-b", 404], [null, 401]]) {
    const cookie = user ? await cookieFor(user) : undefined;
    // A caller cannot choose the owner.
    const headers = { "x-entra-owner": "user-a" };
    for (const [method, query] of [["GET", ""], ["GET", "?document=true"], ["DELETE", ""]]) {
      const response = await route[method](request(path + query, { cookie, method, headers }), task(M365_TASK));
      assert.equal(response.status, status, `${user} ${method}${query}`);
    }
  }
  assert.equal(app.calls.fetch.length, 6, "the signed-out requests never reach the backend");
});

test("every application page needs a session, including each History page", async () => {
  const { unstable_doesMiddlewareMatch } = nodeRequire("next/experimental/testing/server");
  const app = load();
  const middleware = app.run("../middleware.ts");
  const event = { waitUntil() {} };
  const cookie = await cookieFor("user-a");
  for (const path of ["/history", "/history/dev-abcdef012345", "/history/" + M365_TASK, "/dashboard", "/settings",
    "/generate/design-document", "/generate/final-config/tasks/dev-1/review"]) {
    assert.ok(unstable_doesMiddlewareMatch({ config: middleware.config, nextConfig: {}, url: path }), path);
    const refused = await middleware.default(request(path), event);
    assert.equal(refused.status, 307, path);
    const target = new URL(refused.headers.get("location"));
    assert.equal(target.pathname, "/");
    assert.equal(target.searchParams.get("callbackUrl"), path);
    const allowed = await middleware.default(request(path, { cookie }), event);
    assert.notEqual(allowed?.status, 307, path);
  }
});

test("every API route except NextAuth itself contains a session check", () => {
  const root = new URL("../app/api/", import.meta.url);
  const routes = fs.readdirSync(root, { recursive: true }).map((file) => file.replaceAll("\\", "/"))
    .filter((file) => file.endsWith("route.ts") && !file.startsWith("auth/"));
  assert.ok(routes.length >= 15);
  for (const file of routes) {
    assert.match(fs.readFileSync(new URL(file, root), "utf8"), /await (getToken|sessionRefusal|changeRefusal)\(/, file);
  }
});
