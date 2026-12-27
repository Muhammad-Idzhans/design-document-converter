import "./offline.mjs";
import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import http from "node:http";
import vm from "node:vm";
import { createRequire } from "node:module";
import ts from "typescript";

// Attacks on the session and on Production's settings document. NextAuth and the Cosmos DB client run for real; the database
// is a server on this computer and all data is synthetic.
const nodeRequire = createRequire(import.meta.url);
const { encode, decode } = nodeRequire("next-auth/jwt");
const { AuthHandler } = nodeRequire("../node_modules/next-auth/core/index.js") /* not exported by the package */;
const SECRET = "synthetic-nextauth-secret-0123456789", ORIGIN = "http://localhost:3000";
const COOKIE = "next-auth.session-token";
Object.assign(process.env, { NEXTAUTH_URL: ORIGIN, NEXTAUTH_SECRET: SECRET });

function run(file, { env = {}, stubs = {}, ...globals } = {}) {
  const mod = { exports: {} };
  vm.runInNewContext(ts.transpileModule(fs.readFileSync(new URL(file, import.meta.url), "utf8"), { compilerOptions: {
    module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022, esModuleInterop: true } }).outputText, {
    module: mod, exports: mod.exports, process: { env }, Response, Request, Headers, URL, console: { error() {}, log() {} },
    require: name => stubs[name] ?? nodeRequire(name), ...globals });
  return mod.exports;
}

function authOptions() {
  let options;
  run("../app/api/auth/[...nextauth]/route.ts", { stubs: { "next-auth": { default: value => { options = value; }, __esModule: true } },
    env: { ENFRASYS_APPLICATION_CLIENT_ID: "app", ENFRASYS_CLIENT_SECRET_VALUE: "synthetic", ENFRASYS_DIRECTORY_TENANT_ID: "tenant" } });
  return { ...options, secret: SECRET, logger: { error() {}, warn() {}, debug() {} } };
}

/** One NextAuth request as the browser of the given session would send it. */
async function auth(action, { token, cookie, method = "GET", body = {} } = {}) {
  const options = authOptions(), headers = {}, host = ORIGIN;
  const csrf = await AuthHandler({ req: { host, headers, action: "csrf", method: "GET", cookies: {} }, options });
  const cookies = Object.fromEntries(csrf.cookies.map(({ name, value }) => [name, value]));
  if (token || cookie) cookies[COOKIE] = cookie ?? await encode({ token, secret: SECRET });
  const response = await AuthHandler({ options, req: { host, headers, action, method, cookies,
    body: { csrfToken: csrf.body.csrfToken, ...body } } });
  const set = (response.cookies ?? []).filter(({ name }) => name === COOKIE);
  return { body: response.body, set, session: set[0]?.value ? await decode({ token: set[0].value, secret: SECRET }) : null };
}

const GUEST = { sub: "guest-a", name: "Guest", email: "guest@example.invalid", accessToken: "arm-token",
  clientConnectionSession: "private-binding" };

test("a browser cannot make itself another user by updating its session", async () => {
  const forged = { sub: "user-b", accessToken: "forged", clientConnectionSession: "forged", user: { name: "Other" } };
  const { body, session } = await auth("session", { token: GUEST, method: "POST", body: { data: forged, ...forged } });
  assert.equal(session.sub, "guest-a");
  assert.equal(session.accessToken, "arm-token");
  assert.equal(session.clientConnectionSession, "private-binding");
  assert.equal(body.user.name, "Guest");
  assert.doesNotMatch(JSON.stringify(body), /private-binding|guest-a/); // the binding and the user ids stay on the server
});

test("invalid and expired sessions give no user, and signing out clears the cookie", async () => {
  const valid = await encode({ token: GUEST, secret: SECRET });
  const cookies = { garbage: "not-a-token", tampered: valid.slice(0, -4) + (valid.endsWith("AAAA") ? "BBBB" : "AAAA"),
    expired: await encode({ token: GUEST, secret: SECRET, maxAge: -3600 }),
    foreign: await encode({ token: GUEST, secret: "another-secret" }) };
  for (const [label, cookie] of Object.entries(cookies)) {
    const { body, session } = await auth("session", { cookie });
    assert.equal(Object.keys(body).length, 0, label);
    assert.equal(session, null, label);
  }
  const { set } = await auth("signout", { token: GUEST, method: "POST" });
  assert.ok(set.length);
  for (const { value, options } of set) {
    assert.equal(value, "");
    assert.equal(options.maxAge, 0);
  }
});

test("a failing database or backend is reported without its internal message", async () => {
  const fail = () => { throw new Error("internal host name"); };
  const stubs = { "@/lib/api-auth": { pageRefusal: () => null, requestOwner: async () => ({ owner: "user-a", signedIn: true }) },
    "@/lib/document-environment": { documentEnvironment: async () => ({ name: "dev", prefix: "dev-", container: "synthetic" }) },
    "@azure/cosmos": { CosmosClient: class { database() { return { container: () => ({ items: { query: fail } }) }; } } } };
  const env = { COSMOS_DB_URI: "https://cosmos.invalid", COSMOS_DB_KEY: "synthetic", ENTRA_RENDER_SECRET: "s".repeat(32) };
  for (const response of [
    await run("../app/api/history/route.ts", { stubs, env }).GET(new Request(ORIGIN + "/api/history")),
    await run("../app/api/tasks/[taskId]/route.ts", { stubs, env, fetch: fail })
      .DELETE(new Request(ORIGIN, { method: "DELETE" }), { params: Promise.resolve({ taskId: "dev-abcdef012345" }) }),
  ]) {
    assert.equal(response.status, 500);
    assert.doesNotMatch(await response.text(), /internal host name/);
  }
});

test("History keeps a document that could not be deleted, and says so", async () => {
  const detail = "The document could not be deleted completely. Try again.", taskId = "dev-abcdef012345";
  const route = run("../app/api/tasks/[taskId]/route.ts", { env: { ENTRA_RENDER_SECRET: "s".repeat(32) },
    stubs: { "@/lib/api-auth": { pageRefusal: () => null, requestOwner: async () => ({ owner: "user-a", signedIn: true }) } },
    fetch: async () => Response.json({ detail }, { status: 503 }) });
  const remove = () => route.DELETE(new Request(ORIGIN, { method: "DELETE" }), { params: Promise.resolve({ taskId }) });
  assert.equal((await remove()).status, 503);

  // The page's own delete handler, from its source.
  const page = fs.readFileSync(new URL("../app/(authenticated)/history/page.tsx", import.meta.url), "utf8").replaceAll("\r\n", "\n");
  const source = page.slice(page.indexOf("const handleDelete ="), page.indexOf("// Column definitions"));
  const shown = [];
  let dialog, rows = [{ taskId }];
  const handleDelete = vm.runInNewContext(ts.transpileModule(source + "\nhandleDelete;", { compilerOptions: {
    target: ts.ScriptTarget.ES2022, jsx: ts.JsxEmit.React } }).outputText, { Error, encodeURIComponent, console: { error() {} },
    React: { createElement: () => null }, ExclamationCircleOutlined: null, Modal: { confirm: value => { dialog = value; } },
    message: { error: text => shown.push(["error", text]), success: text => shown.push(["success", text]) },
    fetch: remove, setTasks: change => { rows = change(rows); } });
  handleDelete(taskId);
  await dialog.onOk();
  assert.deepEqual(shown, [["error", detail]]);
  assert.equal(rows.length, 1);
});

test("History asks before it deletes, names the document and removes only the selected one", async () => {
  const page = fs.readFileSync(new URL("../app/(authenticated)/history/page.tsx", import.meta.url), "utf8").replaceAll("\r\n", "\n");
  const source = page.slice(page.indexOf("const handleDelete ="), page.indexOf("// Column definitions"));
  const M365 = "entra-" + "a".repeat(32), OTHER_M365 = "entra-" + "b".repeat(32), all = ["dev-abcdef012345", "dev-bbbbbbbbbbbb", M365, OTHER_M365];
  for (const [taskId, url] of [["dev-abcdef012345", "/api/tasks/dev-abcdef012345"], [M365, "/api/m365/entra/tasks/" + M365]]) {
    const sent = [], texts = [];
    let dialog, rows = all.map(id => ({ taskId: id }));
    const send = async (path, init) => { sent.push([init.method, path]); return Response.json({ status: "deleted" }); };
    const handleDelete = vm.runInNewContext(ts.transpileModule(source + "\nhandleDelete;", { compilerOptions: {
      target: ts.ScriptTarget.ES2022, jsx: ts.JsxEmit.React } }).outputText, { Error, encodeURIComponent, console: { error() {} },
      React: { createElement: (_type, _props, ...children) => { texts.push(...children); return null; } }, ExclamationCircleOutlined: null,
      Modal: { confirm: value => { dialog = value; } }, message: { error: assert.fail, success() {} },
      fetch: send, fetchM365Task: send, setTasks: change => { rows = change(rows); } });
    handleDelete(taskId, "Client_Design");
    assert.deepEqual([sent.length, rows.length], [0, 4], "nothing happens before the confirmation");
    assert.ok(texts.includes("Client_Design") && texts.some(text => /for everyone/.test(text)));
    assert.deepEqual([dialog.okText, dialog.cancelText, dialog.onCancel], ["Yes, delete it", "Cancel", undefined]);
    await dialog.onOk();
    assert.deepEqual(sent, [["DELETE", url]]);
    assert.deepEqual(Array.from(rows, row => row.taskId), all.filter(id => id !== taskId));
  }
});

test("no configured document name can make the real Cosmos DB client write Production's settings", async () => {
  // Like Cosmos DB: a document is found by its name inside the partition of the request, and "/id" is the partition key.
  const PRODUCTION = { id: "app-settings", exchangeRate: 4.45, _etag: "\"1\"" };
  const requests = [];
  const server = http.createServer(async (request, response) => {
    let text = "";
    for await (const chunk of request) text += chunk;
    const partition = request.headers["x-ms-documentdb-partitionkey"];
    const reply = (status, body) => {
      response.writeHead(status, { "content-type": "application/json", etag: "\"1\"" });
      response.end(JSON.stringify(body));
    };
    if (request.method === "GET" && !partition) { // the account, or the settings container
      return reply(200, { id: "synthetic", writableLocations: [], readableLocations: [], partitionKey: { paths: ["/id"], kind: "Hash" } });
    }
    const [key] = JSON.parse(partition ?? "[null]"), name = decodeURIComponent(request.url.split("?")[0].split("/docs/")[1] ?? "");
    requests.push({ method: request.method, key, name, id: text ? JSON.parse(text).id : undefined });
    if (request.method === "GET") return key === "app-settings" && name === key ? reply(200, PRODUCTION) : reply(404, { code: "NotFound" });
    return reply(request.method === "POST" ? 201 : 200, JSON.parse(text));
  });
  await new Promise(resolve => server.listen(0, "127.0.0.1", resolve));
  try {
    for (const id of [undefined, "", " ", "app-settings", " app-settings ", "app-settings\n", "app-settings/", "/app-settings",
      "app-settings?x", "app-settings#x", "x/../app-settings", "%61pp-settings", "app%2Dsettings", "App-Settings", "app-settings-test"]) {
      requests.length = 0;
      const route = run("../app/api/settings/route.ts", { stubs: { "@/lib/api-auth": { pageRefusal: () => null, signInRefusal: async () => null, requestOwner: async () => ({ owner: "user-a", signedIn: true }) } },
        env: { COSMOS_DB_URI: `http://127.0.0.1:${server.address().port}`, COSMOS_DB_KEY: "c3ludGhldGlj", ...(id !== undefined && { COSMOS_DB_SETTINGS_DOCUMENT_ID: id }) } });
      const { status } = await route.POST(new Request(ORIGIN + "/api/settings", { method: "POST", body: JSON.stringify({ exchangeRate: 9 }) }));
      const writes = requests.filter(({ method }) => method !== "GET");
      const own = (id ?? "").trim();
      if (!own || own === "app-settings") {
        assert.equal(status, 403, JSON.stringify(id));
        assert.equal(requests.length, 0);
      }
      for (const { key, id: written } of writes) {
        assert.equal(key, own, JSON.stringify(id));
        assert.equal(written, own, JSON.stringify(id));
      }
      if (own === "app-settings-test") assert.deepEqual([status, writes.length], [200, 1]); // the check itself sees writes
    }
  } finally {
    server.closeAllConnections();
    server.close();
  }
});
