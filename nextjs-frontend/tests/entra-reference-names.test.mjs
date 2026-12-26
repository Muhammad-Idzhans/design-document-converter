import "./offline.mjs";
import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import vm from "node:vm";
import ts from "typescript";

// Offline only. Both generation paths share this module. Graph reads go through a recording mock.
const source = fs.readFileSync(new URL("../lib/entra-graph-collection.ts", import.meta.url), "utf8")
  + "\nexports.__test = { referenceNames, collectEntraSnapshot, deniedEntraCategories, SECTIONS, SCOPES: ENTRA_GRAPH_SCOPES, GraphFailure, MAX_REFERENCE_USERS, MAX_REFERENCE_GROUPS };\n";

function load() {
  const sandbox = { exports: {} };
  const output = ts.transpileModule(source, {
    compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022 } }).outputText;
  vm.runInNewContext(output, { module: sandbox, exports: sandbox.exports, URL,
    encodeURIComponent, Promise, Set, Map, Object, Array, JSON, Error, String, RegExp, TextEncoder }, { filename: "entra-graph-collection.js" });
  return sandbox.exports.__test;
}

const plain = value => JSON.parse(JSON.stringify(value));
const USER = "bbbbbbbb-0000-0000-0000-000000000001";
const MISSING = "bbbbbbbb-0000-0000-0000-000000000002";
const LOCATION = "cccccccc-0000-0000-0000-000000000001";
const policy = users => ({ category: "policies", id: "p", result: { status: "captured", data: { conditions: { users } } } });

test("Users select the reference columns plus account status and licences, under User.Read.All", () => {
  const { SECTIONS } = load();
  assert.equal(SECTIONS.users.fields, "id,displayName,userPrincipalName,userType,onPremisesSyncEnabled,identities,"
    + "companyName,creationType,accountEnabled,assignedLicenses");
  assert.equal(SECTIONS.deleted.fields.includes("identities"), false);
});

test("reference names resolve referenced users and named locations with read-only GETs", async () => {
  const { referenceNames, GraphFailure } = load();
  const calls = [];
  const get = async path => {
    calls.push(path);
    if (path.startsWith("/identity/conditionalAccess/namedLocations")) {
      return { value: [{ id: LOCATION, displayName: "Head office" }] };
    }
    if (path.includes(USER)) return { id: USER, displayName: "Ana Admin", userPrincipalName: "ana@contoso.example" };
    throw new GraphFailure("unavailable", "Not found.");
  };
  const result = plain(await referenceNames(get, [
    policy({ includeUsers: ["All", USER.toUpperCase()], excludeUsers: [MISSING, "GuestsOrExternalUsers"] }),
    { category: "users", result: { status: "captured", data: { conditions: { users: { includeUsers: ["ffffffff-0000-0000-0000-000000000000"] } } } } },
  ], "policies", { names: new Map() }));
  assert.deepEqual(result, { status: "captured", data: { "Reference names": {
    users: { [USER]: "Ana Admin (ana@contoso.example)" }, namedLocations: { [LOCATION]: "Head office" }, groups: {} } } });
  // Keywords and other categories are never looked up; a deleted user is left unresolved, not reported as a gap.
  assert.deepEqual(calls.slice(1).sort(), [
    `/users/${USER}?$select=id,displayName,userPrincipalName`, `/users/${MISSING}?$select=id,displayName,userPrincipalName`]);
  assert.match(calls[0], /\?\$select=id,displayName$/);
});

test("reference name gaps are reported as partial, and user lookups are capped", async () => {
  const { referenceNames, GraphFailure, MAX_REFERENCE_USERS } = load();
  const many = Array.from({ length: MAX_REFERENCE_USERS + 5 },
    (_, index) => `dddddddd-0000-0000-0000-${String(index).padStart(12, "0")}`);
  let userCalls = 0;
  const result = plain(await referenceNames(async path => {
    if (path.startsWith("/users/")) { userCalls++; return { id: "x", displayName: "User" }; }
    throw new GraphFailure("permission_denied", "Graph denied access.");
  }, [policy({ includeUsers: many })], "policies", { names: new Map() }));
  assert.equal(userCalls, MAX_REFERENCE_USERS);
  assert.equal(result.status, "partial");
  assert.match(result.message, /Named location names: Graph denied access\./);
  assert.match(result.message, new RegExp(`only the first ${MAX_REFERENCE_USERS} referenced users`));
});

const GROUP = "aaaaaaaa-0000-0000-0000-000000000001";
const OTHER_GROUP = "aaaaaaaa-0000-0000-0000-000000000002";
const GONE_GROUP = "aaaaaaaa-0000-0000-0000-000000000003";
const methods = configurations => ({ category: "methods", result: { status: "captured",
  data: { authenticationMethodConfigurations: configurations } } });

test("the Entra token requests the existing Group.ReadBasic.All grant and no other new scope", () => {
  const { SCOPES } = load();
  assert.deepEqual(plain(SCOPES), ["Organization.Read.All", "Policy.Read.All", "User.Read.All", "Domain.Read.All",
    "Group.ReadBasic.All"].map(scope => "https://graph.microsoft.com/" + scope));
});

test("group names come from bounded, deduplicated GET /groups/{id}?$select=id,displayName lookups", async () => {
  const { referenceNames, GraphFailure } = load();
  const calls = [];
  const get = async path => {
    calls.push(path);
    if (path.startsWith("/identity/conditionalAccess/namedLocations")) return { value: [] };
    if (path.includes(GROUP)) return { id: GROUP, displayName: "Finance Team" };
    if (path.includes(OTHER_GROUP)) return { id: OTHER_GROUP, displayName: "Auditors" };
    throw new GraphFailure("unavailable", "Not found.");
  };
  const groups = { names: new Map() };
  const rows = [
    methods([{ id: "TemporaryAccessPass", includeTargets: [{ targetType: "group", id: GROUP.toUpperCase() },
      { targetType: "group", id: "all_users" }, { targetType: "user", id: OTHER_GROUP }],
      excludeTargets: [{ targetType: "group", id: GONE_GROUP }] },
    { id: "MicrosoftAuthenticator", featureSettings: { displayAppInformationRequiredState: {
      includeTarget: { targetType: "group", id: OTHER_GROUP }, excludeTarget: { targetType: "group", id: GROUP } } } }]),
    policy({ includeGroups: [GROUP, OTHER_GROUP], excludeGroups: [GONE_GROUP] }),
  ];
  const fromMethods = plain(await referenceNames(get, rows, "methods", groups));
  assert.deepEqual(fromMethods, { status: "captured", data: { "Reference names": { users: {}, namedLocations: {},
    groups: { [GROUP]: "Finance Team", [OTHER_GROUP]: "Auditors" } } } });
  // Methods read no named locations; user targets and the all_users keyword are never looked up as groups.
  assert.deepEqual(calls.sort(), [GROUP, OTHER_GROUP, GONE_GROUP].map(id => `/groups/${id}?$select=id,displayName`).sort());
  calls.length = 0;
  const fromPolicies = plain(await referenceNames(get, rows, "policies", groups));
  assert.deepEqual(fromPolicies.data["Reference names"].groups, { [GROUP]: "Finance Team", [OTHER_GROUP]: "Auditors" });
  assert.equal(fromPolicies.status, "captured");
  // Each group is read once per export; the policies pass only reads named locations.
  assert.deepEqual(calls, ["/identity/conditionalAccess/namedLocations?$select=id,displayName"]);
  assert.ok(calls.every(path => !/members|memberOf|transitive/i.test(path)));
});

test("a denied group lookup keeps IDs unresolved, stops further group reads and is reported as partial", async () => {
  const { referenceNames, GraphFailure, MAX_REFERENCE_GROUPS } = load();
  let groupCalls = 0;
  const denied = plain(await referenceNames(async path => {
    if (path.startsWith("/groups/")) { groupCalls++; throw new GraphFailure("permission_denied", "Graph denied access."); }
    return { value: [] };
  }, [policy({ includeGroups: [GROUP, OTHER_GROUP] })], "policies", { names: new Map() }));
  assert.equal(groupCalls, 1);
  assert.deepEqual(denied.data["Reference names"].groups, {});
  assert.equal(denied.status, "partial");
  assert.equal(denied.message, "Group names: Graph denied access.");

  const many = Array.from({ length: MAX_REFERENCE_GROUPS + 3 },
    (_, index) => `eeeeeeee-0000-0000-0000-${String(index).padStart(12, "0")}`);
  groupCalls = 0;
  const capped = plain(await referenceNames(async path => {
    if (path.startsWith("/groups/")) { groupCalls++; return { displayName: "Group" }; }
    return { value: [] };
  }, [policy({ includeGroups: many })], "policies", { names: new Map() }));
  assert.equal(groupCalls, MAX_REFERENCE_GROUPS);
  assert.equal(Object.keys(capped.data["Reference names"].groups).length, MAX_REFERENCE_GROUPS);
  assert.match(capped.message, new RegExp(`only the first ${MAX_REFERENCE_GROUPS} referenced groups`));
});

test("an Entra category is remembered as denied only when Microsoft refused every read collected for it", async () => {
  const { collectEntraSnapshot, deniedEntraCategories, GraphFailure } = load();
  const refuse = path => path.startsWith("/users") || path.startsWith("/domains");
  const get = async path => {
    if (refuse(path)) throw new GraphFailure("permission_denied", "refused");
    if (path.startsWith("/directory")) throw new GraphFailure("retrieval_failed", "outage");
    return { value: [] };
  };
  const selected = ["users", "domains", "deleted", "overview"];
  const rows = await collectEntraSnapshot(get, "11111111-1111-1111-1111-111111111111", "2026-12-18T00:00:00.000Z", selected);
  const result = plain(deniedEntraCategories(rows, selected));
  assert.deepEqual(result.checked, selected);
  // Users and Domains were refused; Deleted Users failed for another reason and Overview was readable.
  assert.deepEqual(result.denied.sort(), ["domains", "users"]);
  // A category with any readable or partial row is never a denial, and nothing unknown is invented.
  const mixed = [{ category: "users", result: { status: "permission_denied" } }, { category: "users", result: { status: "captured" } }];
  assert.deepEqual(plain(deniedEntraCategories(mixed, ["users", "nothing", "sspr"])), { checked: ["users", "sspr"], denied: [] });
});
