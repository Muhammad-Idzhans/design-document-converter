import "./offline.mjs";
import { realModules } from "./offline.mjs";
import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import vm from "node:vm";
import zlib from "node:zlib";
import { spawn, spawnSync } from "node:child_process";
import ts from "typescript";
import { createRequire } from "node:module";
import { runtimeModule } from "./m365-runtime.mjs";

const require = createRequire(import.meta.url);

// The hidden SharePoint site list validation (offline preparation, 2026-12-16). Synthetic values, a stubbed worker or,
// for the worker script itself, stubbed PnP commands under the real PowerShell 7. Nothing contacts Microsoft or
// SharePoint. Values are markers ("drop-...", "Drop Person", fabrikam) that must never reach a summary or a log.
const env = { NODE_ENV: "development", NEXTAUTH_URL: "http://localhost:3000", SHAREPOINT_OBO_DIAGNOSTIC: "1",
  SHAREPOINT_SITE_LIST_VALIDATION: "1" };
const compile = file => ts.transpileModule(fs.readFileSync(new URL(file, import.meta.url), "utf8"),
  { compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022 } }).outputText;
const plain = value => JSON.parse(JSON.stringify(value));

function evaluateModule(file, resolve, globals) {
  const run = vm.compileFunction(compile(file), ["exports", "require", "process", "console"]);
  const exports = {};
  run(exports, resolve, globals.process, globals.console);
  return exports;
}

function load({ overrides = {}, platform = "win32", execFile, pwsh = "C:\\pwsh.exe" } = {}) {
  const logs = [];
  const globals = { process: { env: { ...env, ...overrides }, platform, cwd: () => "C:\\repo\\nextjs-frontend" },
    console: { warn: line => logs.push(String(line)) } };
  const child = { execFile: execFile ?? (() => { throw new Error("no PowerShell process expected"); }) };
  const teams = { teamsPowerShellPath: () => pwsh };
  const base = name => name === "node:child_process" ? child : name === "../teams/collector" ? teams
    : name === "../runtime" ? runtimeModule(globals.process) : require(name);
  const diagnostic = evaluateModule("../app/api/m365/sharepoint/diagnostic.ts", base, globals);
  const admin = evaluateModule("../app/api/m365/sharepoint/admin-auth.ts",
    name => name === "./diagnostic" ? diagnostic : base(name), globals);
  const obo = evaluateModule("../app/api/m365/sharepoint/obo-auth.ts",
    name => name === "./diagnostic" ? diagnostic : name === "./admin-auth" ? admin : base(name), globals);
  const collector = evaluateModule("../app/api/m365/sharepoint/collector.ts",
    name => name === "./diagnostic" ? diagnostic : base(name), globals);
  const siteList = evaluateModule("../app/api/m365/sharepoint/site-list-validation.ts",
    name => name === "./obo-auth" ? obo : name === "./diagnostic" ? diagnostic : name === "./collector" ? collector
      : base(name), globals);
  return { siteList, collector, logs };
}

const FIELDS = ["SiteUrl", "SiteId", "LastActivityOn", "TimeCreated", "CreatedBy", "FileViewedOrEdited", "PageViews",
  "PagesVisited", "NumOfFiles"];
const LIST = "/_api/web/lists/GetByTitle('DO_NOT_DELETE_SPLIST_TENANTADMIN_AGGREGATED_SITECOLLECTIONS')";
const MARKERS = ["drop-", "Drop Person", "drop.person", "fabrikam", "Someone", "Other Person", "2024-", "2026-12", "sp-token"];
function assertNoValues(text) {
  for (const marker of MARKERS) assert.equal(String(text).includes(marker), false, `leaked ${marker}`);
}

test("switch: default off; needs the On-Behalf-Of diagnostic switch and local Windows development", () => {
  assert.equal(load().siteList.sharePointSiteListValidationEnabled(), true);
  for (const overrides of [{ SHAREPOINT_SITE_LIST_VALIDATION: undefined }, { SHAREPOINT_SITE_LIST_VALIDATION: "true" },
    { SHAREPOINT_OBO_DIAGNOSTIC: undefined }, { NODE_ENV: "production" }, { NEXTAUTH_URL: "https://example.invalid" }]) {
    assert.equal(load({ overrides }).siteList.sharePointSiteListValidationEnabled(), false, JSON.stringify(overrides));
  }
  assert.equal(load({ platform: "linux" }).siteList.sharePointSiteListValidationEnabled(), false);
});

test("requests: two fixed GET URLs, exactly the nine fields, the root host only, at most one page; four commands only", () => {
  const { siteList, collector } = load();
  assert.deepEqual(plain(siteList.SITE_LIST_FIELDS), FIELDS);
  assert.deepEqual(plain(siteList.SITE_LIST_COLUMNS.map(entry => entry.column)), ["Last activity (UTC)", "Date created",
    "Created by", "Files viewed or edited", "Page views", "Page visits", "Files"]);
  assert.equal(siteList.SITE_LIST_SCHEMA_URL, `${LIST}/fields?$select=InternalName,TypeAsString&$filter=`
    + FIELDS.map(name => `InternalName%20eq%20'${name}'`).join("%20or%20"));
  // SharePoint is asked only for entries on the tenant's root host: personal OneDrive sites (the -my host) are not sent.
  assert.equal(siteList.siteListItemsUrl(["SiteUrl", "PageViews"], "https://contoso-admin.sharepoint.com"),
    `${LIST}/items?$select=SiteUrl,PageViews&$filter=startswith(SiteUrl,'https://contoso.sharepoint.com')`
    + `&$top=${collector.MAX_SHAREPOINT_SITES}`);
  assert.equal(siteList.tenantRootUrl("https://contoso-admin.sharepoint.com"), "https://contoso.sharepoint.com");
  for (const invalid of ["https://contoso.sharepoint.com", "https://contoso-my.sharepoint.com",
    "https://contoso-admin.sharepoint.com/", "https://x'-admin.sharepoint.com", null]) {
    assert.equal(siteList.tenantRootUrl(invalid), null, String(invalid));
  }
  assert.throws(() => siteList.siteListItemsUrl(["SiteUrl"], "https://contoso.sharepoint.com"));
  const script = siteList.SITE_LIST_WORKER_SCRIPT;
  // Every REST call is a GET; the list reads are raw (no automatic paging) with the fixed Accept header.
  const calls = script.match(/(?<!Get-Command )Invoke-PnPSPRestMethod -[^\n]*/g);
  // The only other mention is the pre-connection check that -Raw and -Accept exist.
  assert.match(script, /\$rest = Get-Command Invoke-PnPSPRestMethod -ErrorAction Stop\n/);
  assert.deepEqual(calls, ["Invoke-PnPSPRestMethod -Method Get -Url $url -Accept $accept -Raw -ErrorAction Stop",
    "Invoke-PnPSPRestMethod -Method Get -Url '/_api/web/currentuser?$select=UserPrincipalName' -ErrorAction Stop"]);
  assert.match(script, /\$allowed = @\('Connect-PnPOnline', 'Disconnect-PnPOnline', 'Get-PnPTenantSite', 'Invoke-PnPSPRestMethod'\)/);
  assert.ok(script.includes("$listPath + '/items?$select=' + ($selected -join ',') + "
    + "'&$filter=startswith(SiteUrl,''' + $rootUrl + ''')&$top=' + $maxSites"));
  assert.ok(script.includes("$rootUrl = $job.adminUrl -creplace '-admin\\.sharepoint\\.com$', '.sharepoint.com'"));
  // The root host comes from the admin URL only after the job's admin URL was validated.
  const validated = script.indexOf("{ throw 'Invalid validation job.' }");
  assert.ok(validated > 0 && validated < script.indexOf("$rootUrl = "));
  // Without a plain text SiteUrl (which SharePoint can filter), the items are not requested at all.
  const notFilterable = script.indexOf("elseif ($present['SiteUrl'] -cne 'Text') { $items['reason'] = 'site-url-not-filterable' }");
  assert.ok(notFilterable > 0 && notFilterable < script.indexOf("$response = Invoke-FixedGet ($listPath"));
  assert.ok(script.includes(`$schemaUrl = '${siteList.SITE_LIST_SCHEMA_URL.replaceAll("'", "''")}'`));
  assert.ok(script.includes("Get-PnPTenantSite -ErrorAction Stop"));
  for (const forbidden of [/-Method (Post|Put|Patch|Delete|Merge)/i, /Get-PnPListItem|Get-PnPList\b/, /(Set|New|Add|Remove)-PnP/,
    /IncludeOneDriveSites|IncludePersonalSite/, /-Content\b/, /-Detailed/, /offline_access|refresh/i, /endswith|\$skip\b/]) {
    assert.equal(forbidden.test(script), false, String(forbidden));
  }
  // Should the filter not be honoured, entries without a site URL, personal OneDrive sites and other hosts are dropped
  // before any field is projected.
  const project = script.indexOf("$records.Add((Convert-Item");
  for (const drop of ["withoutSiteUrl'] += 1; continue", "personalSitesExcluded'] += 1; continue", "outsideFilter'] += 1; continue"]) {
    assert.ok(script.indexOf(drop) > 0 && script.indexOf(drop) < project, drop);
  }
  // The launcher carries exactly this script and stays under Windows' command-line limit.
  const launcher = siteList.SITE_LIST_WORKER_LAUNCHER;
  const packed = launcher.match(/FromBase64String\('([A-Za-z0-9+/=]+)'\)/)[1];
  assert.equal(zlib.gunzipSync(Buffer.from(packed, "base64")).toString("utf8"), script);
  assert.ok(Buffer.from(launcher, "utf16le").toString("base64").length < 32_000);
});

test("worker runner: the launcher on PowerShell 7, the job on stdin only, reduced environment, failures by class", async () => {
  const runs = [];
  const execFile = (file, args, options, callback) => {
    const stdin = { written: null, on() {}, end(text) { this.written = text; } };
    runs.push({ file, args, options, stdin });
    setImmediate(() => callback(null, JSON.stringify({ stage: "complete" }), ""));
    return { stdin };
  };
  const { siteList } = load({ execFile });
  const job = { token: "sp-token", adminUrl: "https://contoso-admin.sharepoint.com", upn: "operator@example.invalid" };
  assert.deepEqual(plain(await siteList.runSiteListWorker(job)), { stage: "complete" });
  const [run] = runs;
  assert.equal(run.file, "C:\\pwsh.exe");
  assert.equal(run.args.includes("sp-token"), false);
  assert.equal(Buffer.from(run.args.at(-1), "base64").toString("utf16le"), siteList.SITE_LIST_WORKER_LAUNCHER);
  assert.deepEqual(JSON.parse(run.stdin.written), job);
  assert.equal(run.options.timeout, siteList.SITE_LIST_TIMEOUT_MS);
  assert.equal(Object.keys(run.options.env).some(key => /SECRET|TOKEN|CLIENT|THUMBPRINT|NEXTAUTH/i.test(key)), false);
  const missing = load({ pwsh: null });
  assert.deepEqual(plain(await missing.siteList.runSiteListWorker(job)), { workerError: "runtime-unavailable" });
  const failing = load({ execFile: (file, args, options, callback) => {
    setImmediate(() => callback(Object.assign(new Error("drop-me"), { killed: true, code: 1 }), "sp-token drop-me", ""));
    return { stdin: { on() {}, end() {} } }; } });
  assert.deepEqual(plain(await failing.siteList.runSiteListWorker(job)), { workerError: "timeout", exitCode: 1, errorCode: null });
});

test("export file: optional, absolute .csv outside the repository, size-limited, never required", async () => {
  const { siteList } = load();
  const files = new Map([["C:\\exports\\active-sites.csv", "URL\r\n"], ["C:\\exports\\big.csv", "x"],
    ["C:\\exports\\folder.csv", null], ["C:\\exports\\dated.csv", "URL\n"]]);
  const fake = { stat: async file => { if (!files.has(file)) throw Object.assign(new Error("drop-me"), { code: "ENOENT" });
    return { isFile: () => files.get(file) !== null, size: file.includes("big") ? 6 * 1024 * 1024 : 5,
      ...(file.includes("dated") ? { mtimeMs: 1_700_000_000_000 } : {}) }; },
  readFile: async file => files.get(file) };
  const read = setting => siteList.readReferenceExport(setting, { fs: fake, cwd: "C:\\repo\\nextjs-frontend" });
  assert.deepEqual(plain(await read(undefined)), { status: "not-configured" });
  assert.deepEqual(plain(await read("  ")), { status: "not-configured" });
  for (const refused of ["active-sites.csv", "C:\\exports\\active-sites.xlsx", "C:\\repo\\active-sites.csv",
    "C:\\Repo\\nextjs-frontend\\outputs\\active-sites.csv", "C:\\repo"]) {
    assert.deepEqual(plain(await read(refused)), { status: "path-refused" }, refused);
  }
  assert.deepEqual(plain(await read("C:\\exports\\active-sites.csv")), { status: "loaded", text: "URL\r\n", modifiedMs: null });
  // The file's last-modified time is kept, to measure how fresh the export is.
  assert.deepEqual(plain(await read("C:\\exports\\dated.csv")), { status: "loaded", text: "URL\n",
    modifiedMs: 1_700_000_000_000 });
  assert.deepEqual(plain(await read("C:\\exports\\big.csv")), { status: "too-large" });
  assert.deepEqual(plain(await read("C:\\exports\\folder.csv")), { status: "unreadable" });
  assert.deepEqual(plain(await read("C:\\exports\\missing.csv")), { status: "unreadable" });
  // A repository next to (not inside) another folder of the same prefix is not confused with it.
  files.set("C:\\repo-exports\\a.csv", "URL\n");
  assert.equal((await read("C:\\repo-exports\\a.csv")).status, "loaded");
});

test("CSV: quoted fields, doubled quotes, embedded line breaks, CRLF and a byte order mark; malformed input refused", () => {
  const { siteList } = load();
  assert.deepEqual(plain(siteList.parseCsv("\uFEFFa,b,c\r\n\"x, y\",\"say \"\"hi\"\"\",\"two\nlines\"\r\n,,\n")),
    [["a", "b", "c"], ["x, y", "say \"hi\"", "two\nlines"], ["", "", ""]]);
  assert.deepEqual(plain(siteList.parseCsv("a\n\nb")), [["a"], ["b"]]);
  // Blank rows, including one empty quoted field, carry no site and are dropped.
  assert.deepEqual(plain(siteList.parseCsv("\"\"\r\nx")), [["x"]]);
  assert.equal(siteList.parseCsv("\"unterminated"), null);
  assert.equal(siteList.parseCsv("a\nb\nc", { rows: 1, columns: 5 }), null);
  assert.equal(siteList.parseCsv("a,b,c", { rows: 5, columns: 1 }), null);
});

// Four kept entries (site 4 is not in the export) and the matching export.
const site = n => `https://fabrikam.sharepoint.com/sites/drop-site-${n}`;
const records = [
  { SiteUrl: site(1), SiteId: "aaaaaaaa-0000-0000-0000-000000000001", LastActivityOn: "2026-12-14T10:00:00Z",
    TimeCreated: "2024-03-12T07:45:12Z", CreatedBy: "drop.person@fabrikam.example", FileViewedOrEdited: 5, PageViews: 12,
    PagesVisited: 4, NumOfFiles: 30 },
  { SiteUrl: `${site(2)}/`, SiteId: "AAAAAAAA-0000-0000-0000-000000000002", LastActivityOn: null,
    TimeCreated: "2024-04-05T23:30:00Z", CreatedBy: "Drop Person", FileViewedOrEdited: 0, PageViews: 0, PagesVisited: 0,
    NumOfFiles: 3 },
  { SiteUrl: site(3), SiteId: "aaaaaaaa-0000-0000-0000-000000000003", LastActivityOn: "0001-01-01T00:00:00Z",
    TimeCreated: "2024-05-06T00:00:00Z", CreatedBy: "", FileViewedOrEdited: 2.5, PageViews: 7, NumOfFiles: 1 },
  { SiteUrl: site(4), SiteId: "aaaaaaaa-0000-0000-0000-000000000004", TimeCreated: "2024-12-20T00:00:00Z",
    CreatedBy: "Other Person", FileViewedOrEdited: 1, PageViews: 1, PagesVisited: 1, NumOfFiles: 9 },
];
const csv = [
  "URL,Site name,Last activity (UTC),Date created,Created by,Files viewed or edited,Page views,Page visits,Files",
  `${site(1)},"drop, one",12/14/2026,3/12/2024,drop.person@fabrikam.example,5,12,4,30`,
  `${site(2).toUpperCase()},"drop ""two""",,4/6/2024,Drop  person,,0,1,3`,
  `${site(3)},drop three,12/1/2026,6/5/2024,Someone,3,7,,"1,000"`,
  `${site(1)},duplicate,,,,,,,`,
  "https://fabrikam.sharepoint.com/sites/drop-export-only,only,,,,,,,",
  ",no url,,,,,,,",
].join("\r\n");

test("comparison: joined by URL; dates by day with the export's date order; counts exactly; Created by ignoring case", () => {
  const { siteList } = load();
  const result = plain(siteList.compareWithExport(records, csv));
  assert.deepEqual(result.join, { exportRows: 6, duplicateExportUrls: 1, withoutUrl: 1, otherHost: null, matched: 3,
    exportOnly: 1, listOnly: 1, listOnlyExcludedFromActiveSitesPage: 0 });
  assert.equal(result.siteList, null);
  assert.deepEqual(result.columnsFound, ["Last activity (UTC)", "Date created", "Created by", "Files viewed or edited",
    "Page views", "Page visits", "Files"]);
  assert.deepEqual(result.columns, {
    "Last activity (UTC)": { counts: { equal: 1, bothBlank: 1, listBlank: 1 }, exportDateForms: { "month-first-only": 1 } },
    "Date created": { counts: { equal: 1, withinOneDay: 1, equalIfDayFirst: 1 }, exportDateForms: { ambiguous: 3 } },
    "Created by": { counts: { equal: 2, listBlank: 1 }, forms: { list: { emailLike: 1, other: 1 },
      export: { emailLike: 1, other: 2 } } },
    "Files viewed or edited": { counts: { equal: 1, exportBlankListZero: 1, differs: 1 } },
    "Page views": { counts: { equal: 3 } },
    "Page visits": { counts: { equal: 1, differs: 1, bothBlank: 1 } },
    Files: { counts: { equal: 2, differs: 1 } },
  });
  assertNoValues(JSON.stringify(result));
  assert.deepEqual(plain(siteList.compareWithExport(records, "Site name,Files\r\nx,1")),
    { status: "unrecognised-columns", columnsFound: ["Files"] });
  assert.deepEqual(plain(siteList.compareWithExport(records, "\"broken")), { status: "unreadable" });
  // A day/month export is recognised by its date order rather than read wrongly.
  const dayFirst = plain(siteList.compareWithExport(records, `URL,Date created\r\n${site(4)},20/12/2024`));
  assert.deepEqual(dayFirst.columns["Date created"], { counts: { equal: 1 }, exportDateForms: { "day-first-only": 1 } });
});

test("Active sites page: Microsoft's documented exclusions by site URL and by site template", () => {
  const { siteList } = load();
  const excluded = (url, template = null) => siteList.excludedFromActiveSitesPage(url, template);
  for (const url of ["https://contoso.sharepoint.com/sites/contentTypeHub", "https://contoso.sharepoint.com/sites/CompliancePolicyCenter/",
    "https://contoso.sharepoint.com/portal/hub", "https://contoso.sharepoint.com/search",
    "https://contoso-my.sharepoint.com/personal/a_contoso_com"]) assert.equal(excluded(url), true, url);
  for (const template of ["CENTRALADMIN#0", "TENANTADMIN#0", "SPSPERS#10", "SPSMSITEHOST#0", "POINTPUBLISHINGHUB#0",
    "POINTPUBLISHINGPERSONAL#0", "POINTPUBLISHINGTOPIC#0", "TEAMCHANNEL#0", "TEAMCHANNEL#1", "CSPCONTAINER#0",
    "RedirectSite#0", "POLICYCTR#0", "REVIEWCTR#0", "FunSite#0", "TestSite#0"]) {
    assert.equal(excluded("https://contoso.sharepoint.com/sites/x", template), true, template);
  }
  for (const [url, template] of [["https://contoso.sharepoint.com", "SITEPAGEPUBLISHING#0"],
    ["https://contoso.sharepoint.com/sites/search", "STS#3"], ["https://contoso.sharepoint.com/sites/apps", "APPCATALOG#0"],
    ["https://contoso.sharepoint.com/sites/x", "GROUP#0"], ["https://contoso.sharepoint.com/sites/x", "POINTPUBLISHINGTOPIC#1"],
    ["https://contoso.sharepoint.com/sites/x", "TEAMCHANNEL#2"], [null, null]]) {
    assert.equal(excluded(url, template), false, `${url} ${template}`);
  }
});

const now = Date.UTC(2026, 11, 16, 12, 0, 0);
const active = [{ Url: site(1), SiteId: "aaaaaaaa-0000-0000-0000-000000000001", Template: "GROUP#0" },
  { Url: site(2), SiteId: "aaaaaaaa-0000-0000-0000-000000000002" }, { Url: site(3), SiteId: "bbbbbbbb-0000-0000-0000-000000000003" },
  { Url: "https://fabrikam.sharepoint.com/sites/drop-new", SiteId: "cccccccc-0000-0000-0000-000000000004",
    Template: "drop-template" },
  { Url: null, SiteId: null }];
const schemaFields = { SiteUrl: "Text", SiteId: "Text", LastActivityOn: "DateTime", TimeCreated: "DateTime",
  CreatedBy: "Text", FileViewedOrEdited: "Number", PageViews: "Number", PagesVisited: "Number", NumOfFiles: "Number",
  Unrequested: "Text" };
const workerOutput = (overrides = {}) => ({ stage: "complete", runtime: "Core 7.7.1", moduleVersion: "3.5.0",
  commandAllowlist: "verified", connected: true, serviceUser: "matched", serviceUserFailure: null,
  schema: { status: "succeeded", fields: schemaFields, failure: null },
  items: { status: "succeeded", reason: null, selected: [...FIELDS, "Unrequested"], filterApplied: true, returned: 4,
    nextLinkPresent: false, personalSitesExcluded: 0, outsideFilter: 0, withoutSiteUrl: 0,
    unexpected: ["PageViews", "drop-field"], records, failure: null },
  activeSites: { status: "succeeded", truncated: false, records: active, failure: null },
  disconnected: true, failure: null, leak: "drop-leak sp-token", ...overrides });

test("summary: field definitions, value classes, freshness and coverage as counts only", () => {
  const { siteList } = load();
  const fabrikamAdmin = "https://fabrikam-admin.sharepoint.com";
  const summary = plain(siteList.summarizeSiteListValidation(workerOutput(), { status: "not-configured" }, now,
    fabrikamAdmin));
  assert.deepEqual([summary.outcome, summary.stage, summary.serviceUser, summary.commandAllowlist, summary.disconnected],
    ["list-read", "complete", "matched", "verified", true]);
  assert.deepEqual(summary.schema.fields.CreatedBy, { present: true, type: "Text", selectable: true });
  assert.equal("Unrequested" in summary.schema.fields, false);
  assert.deepEqual(summary.items, { status: "succeeded", reason: null, selected: FIELDS, filterApplied: true, limit: 2000,
    returned: 4, kept: 4, nextLinkPresent: false, personalSitesExcluded: 0, outsideFilter: 0, withoutSiteUrl: 0,
    unexpected: ["PageViews"], failure: null });
  assert.deepEqual(summary.fields.LastActivityOn, { present: 2, null: 1, missing: 1, kinds: { string: 2 },
    formats: { "iso-utc": 1, "min-date": 1 }, newestAgeDays: 2 });
  assert.equal(summary.fields.TimeCreated.newestAgeDays,
    Math.floor(now / 86_400_000) - Date.UTC(2024, 11, 20) / 86_400_000);
  assert.deepEqual(summary.fields.FileViewedOrEdited.formats, { "positive-integer": 2, zero: 1, "non-integer": 1 });
  assert.deepEqual(summary.fields.PagesVisited, { present: 3, null: 0, missing: 1, kinds: { number: 3 },
    formats: { "positive-integer": 2, zero: 1 }, newestAgeDays: null });
  assert.deepEqual(summary.fields.CreatedBy.formats, { "email-like": 1, text: 2, empty: 1 });
  assert.deepEqual(summary.fields.SiteId.formats, { guid: 4 });
  assert.deepEqual(summary.activeSites, { status: "succeeded", count: 5, truncated: false, failure: null });
  assert.deepEqual(summary.join, { activeSites: 5, matchedByUrl: 3, matchedBySiteId: 2, siteIdAgrees: 2, siteIdDiffers: 1,
    siteIdUnavailable: 0, activeWithoutListEntry: 2, withoutEntryNotOnRootHost: 0, withoutEntryExcludedFromActiveSitesPage: 0,
    withoutEntryUnexplained: 2, listEntriesWithoutActiveSite: 1, duplicateListUrls: 0 });
  assert.deepEqual(summary.reference, { status: "not-configured" });
  // The gaps are reported as failed checks: two sites without an entry, a site ID that differs, no export.
  assert.deepEqual([summary.checks, summary.allChecksPassed], [{ personalSitesExcludedByServer: true, listComplete: true,
    siteListComplete: true, listCoversSiteList: false, siteIdsAgree: false, exportCompared: false, exportFresh: null,
    exportSameTenant: null, exportMatchesSiteList: null, listCoversExport: null }, false]);
  assertNoValues(JSON.stringify(summary));
  // With the export loaded, the comparison is added; still counts only.
  const compared = plain(siteList.summarizeSiteListValidation(workerOutput(),
    { status: "loaded", text: csv, modifiedMs: now - 3_600_000 }, now, fabrikamAdmin));
  assert.deepEqual([compared.reference.status, compared.reference.join.matched, compared.reference.join.otherHost,
    compared.reference.exportAgeHours, compared.reference.siteList.expectedMissing], ["compared", 3, 0, 1, 1]);
  assertNoValues(JSON.stringify(compared));
});

test("summary: anything unexpected from the worker is dropped; each stopping point has its own outcome", () => {
  const { siteList } = load();
  const injected = plain(siteList.summarizeSiteListValidation(workerOutput({
    stage: "drop-stage", runtime: "drop-runtime", serviceUser: "drop-user",
    schema: { status: "succeeded", fields: { ...schemaFields, CreatedBy: "User", PageViews: "drop-type" } },
    items: { status: "succeeded", selected: ["SiteUrl", "drop-field"], unexpected: [], records: [{ SiteUrl: site(9),
      PageViews: { nested: "drop-nested" }, CreatedBy: ["drop-array"], Secret: "drop-secret" }, "drop-string"] },
    activeSites: { status: "drop-status", records: active } }), { status: "not-configured" }, now));
  assert.deepEqual([injected.stage, injected.runtime, injected.serviceUser, injected.activeSites.status, injected.join],
    [null, null, null, "not_attempted", null]);
  assert.deepEqual(injected.schema.fields.CreatedBy, { present: true, type: "User", selectable: false });
  assert.deepEqual(injected.schema.fields.PageViews, { present: true, type: "other", selectable: false });
  assert.deepEqual([injected.items.selected, injected.items.kept, Object.keys(injected.fields)], [["SiteUrl"], 2, ["SiteUrl"]]);
  assertNoValues(JSON.stringify(injected));
  const outcome = output => siteList.summarizeSiteListValidation(output, { status: "not-read" }, now).outcome;
  assert.equal(outcome({ workerError: "spawn", errorCode: "ENAMETOOLONG" }), "worker-error");
  assert.equal(outcome("drop-me not json"), "worker-error");
  assert.equal(outcome(workerOutput({ stage: "identity-unverified", serviceUser: "failed" })), "stopped-at-identity");
  assert.equal(outcome(workerOutput({ stage: "connect", connected: false, serviceUser: "not_attempted" })), "stopped-before-reads");
  assert.equal(outcome(workerOutput({ schema: { status: "failed", fields: {} } })), "list-definition-not-read");
  assert.equal(outcome(workerOutput({ items: { status: "empty", records: [] } })), "list-empty");
  // No filterable SiteUrl: the items were deliberately not requested.
  for (const reason of ["site-url-unavailable", "site-url-not-filterable"]) {
    assert.equal(outcome(workerOutput({ items: { status: "not_attempted", reason } })), "list-items-not-requested");
  }
  assert.equal(outcome(workerOutput({ items: { status: "not_attempted", reason: "schema-unavailable" } })),
    "list-items-not-read");
  const failure = plain(siteList.summarizeSiteListValidation(workerOutput({ items: { status: "failed", records: [],
    failure: { class: "access_denied", httpStatus: 403, types: ["System.Net.Http.HttpRequestException", "drop me"] } } }),
  { status: "not-read" }, now));
  assert.deepEqual(failure.items.failure, { class: "access_denied", httpStatus: 403,
    types: ["System.Net.Http.HttpRequestException", "other"] });
});

test("run: the token is released once, to the worker only; the export is read only after the list was read", async () => {
  const { siteList, logs } = load();
  const identity = { tenant: "t", operator: "o", upn: "operator@example.invalid",
    adminUrl: "https://contoso-admin.sharepoint.com" };
  let released = 0;
  const release = async task => { released += 1; return task("sp-token", identity); };
  const jobs = [];
  let referenceReads = 0;
  const readReference = async () => { referenceReads += 1; return { status: "loaded", text: csv, modifiedMs: null }; };
  const worker = output => async job => { jobs.push(job); return output; };
  const summary = await siteList.runSiteListValidation(release, undefined,
    { worker: worker(workerOutput()), readReference, now: () => now });
  assert.deepEqual([released, plain(jobs), referenceReads, summary.reference.status],
    [1, [{ token: "sp-token", adminUrl: identity.adminUrl, upn: identity.upn }], 1, "compared"]);
  // The identity's admin URL gives the root host: this export's rows are all of another tenant.
  assert.deepEqual([summary.reference.join.otherHost, summary.checks.exportSameTenant], [4, false]);
  assert.equal(JSON.stringify(summary).includes("contoso"), false);
  assert.equal(logs.length, 1);
  assert.ok(logs[0].startsWith("[sharepoint-site-list-validation] "));
  assertNoValues(logs.join("\n") + JSON.stringify(summary));
  // Not read: the export is not opened.
  const denied = await siteList.runSiteListValidation(release, undefined, { readReference, now: () => now,
    worker: worker(workerOutput({ items: { status: "failed", records: [], failure: { class: "access_denied" } } })) });
  assert.deepEqual([denied.outcome, denied.reference.status, referenceReads], ["list-items-not-read", "not-read", 1]);
  // The release itself fails: nothing ran.
  const broken = await siteList.runSiteListValidation(async () => { throw new Error("drop-me sp-token"); }, undefined,
    { worker: worker(workerOutput()), readReference, now: () => now });
  assert.deepEqual([broken.outcome, broken.workerError, jobs.length, referenceReads], ["worker-error", "start-failed", 2, 1]);
  assertNoValues(logs.join("\n"));
});

// A consistent tenant: three sites in the list, the site list (plus two sites the Active sites page does not show) and
// the export. Each check passes; each kind of gap is then detected.
const ROOT = "https://contoso.sharepoint.com";
const ADMIN = "https://contoso-admin.sharepoint.com";
const id = n => `aaaaaaaa-0000-0000-0000-00000000000${n}`;
const cleanRecords = [1, 2, 3].map(n => ({ SiteUrl: `${ROOT}/sites/drop-${n}`, SiteId: id(n), PageViews: n }));
const cleanActive = [...[1, 2, 3].map(n => ({ Url: `${ROOT}/sites/drop-${n}`, SiteId: id(n), Template: "GROUP#0" })),
  { Url: `${ROOT}/search`, SiteId: null, Template: "SRCHCEN#0" },
  { Url: "https://contoso-my.sharepoint.com/", SiteId: null, Template: "SPSMSITEHOST#0" }];
const cleanCsv = (urls = [1, 2, 3].map(n => `${ROOT}/sites/drop-${n}`)) => ["URL,Page views",
  ...urls.map((url, index) => `${url},${index + 1}`)].join("\r\n");
const cleanItems = (overrides = {}) => ({ status: "succeeded", reason: null, selected: ["SiteUrl", "SiteId", "PageViews"],
  filterApplied: true, returned: 3, nextLinkPresent: false, personalSitesExcluded: 0, outsideFilter: 0, withoutSiteUrl: 0,
  unexpected: [], records: cleanRecords, failure: null, ...overrides });
const exportFile = (text = cleanCsv(), ageHours = 2) => ({ status: "loaded", text, modifiedMs: now - ageHours * 3_600_000 });

test("checks: completeness and coverage pass on a consistent tenant; every gap is detected", () => {
  const { siteList } = load();
  const run = ({ items = {}, active = {}, reference = exportFile(), adminUrl = ADMIN } = {}) => plain(
    siteList.summarizeSiteListValidation(workerOutput({ items: cleanItems(items),
      activeSites: { status: "succeeded", truncated: false, records: cleanActive, failure: null, ...active } }),
    reference, now, adminUrl));
  const passed = run();
  assert.deepEqual([passed.outcome, passed.allChecksPassed], ["list-read", true]);
  assert.deepEqual(passed.checks, { personalSitesExcludedByServer: true, listComplete: true, siteListComplete: true,
    listCoversSiteList: true, siteIdsAgree: true, exportCompared: true, exportFresh: true, exportSameTenant: true,
    exportMatchesSiteList: true, listCoversExport: true });
  assert.deepEqual([passed.items.filterApplied, passed.items.limit, passed.items.outsideFilter], [true, 2000, 0]);
  assert.deepEqual(passed.join, { activeSites: 5, matchedByUrl: 3, matchedBySiteId: 3, siteIdAgrees: 3, siteIdDiffers: 0,
    siteIdUnavailable: 0, activeWithoutListEntry: 2, withoutEntryNotOnRootHost: 1, withoutEntryExcludedFromActiveSitesPage: 1,
    withoutEntryUnexplained: 0, listEntriesWithoutActiveSite: 0, duplicateListUrls: 0 });
  assert.deepEqual(passed.reference.join, { exportRows: 3, duplicateExportUrls: 0, withoutUrl: 0, otherHost: 0, matched: 3,
    exportOnly: 0, listOnly: 0, listOnlyExcludedFromActiveSitesPage: 0 });
  assert.deepEqual(passed.reference.siteList, { sites: 5, excludedFromActiveSitesPage: 2, notOnRootHost: 0,
    notExpectedButInExport: 0, expectedInExport: 3, expectedFound: 3, expectedMissing: 0, exportNotInSiteList: 0 });
  assert.equal(passed.reference.exportAgeHours, 2);
  assertNoValues(JSON.stringify(passed));
  assert.equal(JSON.stringify(passed).includes("contoso"), false);

  const failing = (name, options, outcome, failed) => {
    const result = run(options);
    assert.equal(result.outcome, outcome, name);
    assert.equal(result.allChecksPassed, false, name);
    assert.deepEqual(Object.keys(result.checks).filter(key => result.checks[key] !== true), failed, name);
    assertNoValues(JSON.stringify(result));
    return result;
  };
  // Incomplete: a next link, or the 2,000-entry limit reached (with or without a next link, or exceeded).
  failing("next link", { items: { nextLinkPresent: true } }, "list-incomplete", ["listComplete"]);
  const full = Array.from({ length: 2000 }, (_, n) => cleanRecords[n] ?? { SiteUrl: `${ROOT}/sites/drop-${n + 1}` });
  const atLimit = failing("2,000 entries", { items: { returned: 2000, records: full } }, "list-incomplete", ["listComplete"]);
  assert.deepEqual([atLimit.items.returned, atLimit.items.kept, atLimit.items.nextLinkPresent], [2000, 2000, false]);
  const over = failing("over the limit", { items: { returned: 2001, records: [...full, { SiteUrl: `${ROOT}/sites/drop-x` }] } },
    "list-incomplete", ["listComplete"]);
  assert.equal(over.items.kept, 2000);
  failing("site list truncated", { active: { truncated: true } }, "list-read", ["siteListComplete"]);
  // The filter: anything SharePoint should have left out arrived (and was dropped).
  for (const items of [{ personalSitesExcluded: 1 }, { outsideFilter: 1 }, { withoutSiteUrl: 1 }, { filterApplied: false }]) {
    failing(JSON.stringify(items), { items }, "list-filter-not-honoured", ["personalSitesExcludedByServer"]);
  }
  // Coverage: a site of the site list and a row of the export without an entry in the list.
  const missing = failing("list misses a site", { items: { returned: 2, records: cleanRecords.slice(0, 2) } }, "list-read",
    ["listCoversSiteList", "listCoversExport"]);
  assert.deepEqual([missing.join.withoutEntryUnexplained, missing.reference.join.exportOnly], [1, 1]);
  // The export: a site missing, a site not in the site list, another tenant's rows, stale, unrecognised, not configured.
  const short = failing("export misses a site", { reference: exportFile(cleanCsv([`${ROOT}/sites/drop-1`, `${ROOT}/sites/drop-2`])) },
    "list-read", ["exportMatchesSiteList"]);
  assert.deepEqual([short.reference.siteList.expectedMissing, short.reference.join.listOnly], [1, 1]);
  const extra = failing("export has an unknown site", { reference: exportFile(cleanCsv([...[1, 2, 3]
    .map(n => `${ROOT}/sites/drop-${n}`), `${ROOT}/sites/drop-unknown`])) }, "list-read",
  ["exportMatchesSiteList", "listCoversExport"]);
  assert.equal(extra.reference.siteList.exportNotInSiteList, 1);
  failing("another tenant's export", { reference: exportFile(cleanCsv(["https://fabrikam.sharepoint.com/sites/drop-1"])) },
    "list-read", ["exportSameTenant", "exportMatchesSiteList", "listCoversExport"]);
  const stale = failing("stale export", { reference: exportFile(cleanCsv(), 30) }, "list-read", ["exportFresh"]);
  assert.equal(stale.reference.exportAgeHours, 30);
  const future = run({ reference: exportFile(cleanCsv(), -5) });
  assert.deepEqual([future.reference.exportAgeHours, future.checks.exportFresh, future.allChecksPassed], [null, null, false]);
  failing("unrecognised export", { reference: exportFile("Name\r\nx") }, "list-read",
    ["exportCompared", "exportSameTenant", "exportMatchesSiteList", "listCoversExport"]);
  failing("no export", { reference: { status: "not-configured" } }, "list-read",
    ["exportCompared", "exportFresh", "exportSameTenant", "exportMatchesSiteList", "listCoversExport"]);
  // Without the identity's admin URL, the root host is unknown: the host checks cannot be measured.
  const noHost = run({ adminUrl: null });
  assert.deepEqual([noHost.checks.exportSameTenant, noHost.reference.join.otherHost, noHost.allChecksPassed], [null, null, false]);
  // Site IDs: a disagreement fails; no site ID field at all cannot be measured and does not fail on its own.
  failing("site IDs differ", { items: { records: [{ ...cleanRecords[0], SiteId: id(9) }, ...cleanRecords.slice(1)] } },
    "list-read", ["siteIdsAgree"]);
  const noIds = run({ items: { records: cleanRecords.map(entry => ({ SiteUrl: entry.SiteUrl, PageViews: entry.PageViews })) } });
  assert.deepEqual([noIds.checks.siteIdsAgree, noIds.allChecksPassed], [null, true]);
  // The items not requested (no filterable SiteUrl): nothing to check against.
  const notRequested = run({ items: { status: "not_attempted", reason: "site-url-not-filterable", filterApplied: false,
    returned: 0, records: [] } });
  assert.deepEqual([notRequested.outcome, notRequested.items.reason, notRequested.checks.listComplete,
    notRequested.allChecksPassed], ["list-items-not-requested", "site-url-not-filterable", null, false]);
});

// ─── The worker script under the real PowerShell 7, with every PnP command stubbed (offline) ───────────────────────
const LOCAL_PWSH = [path.join(process.env.ProgramFiles || "C:\\Program Files", "PowerShell", "7", "pwsh.exe"),
  path.join(process.env.LOCALAPPDATA || "", "Microsoft", "WindowsApps", "pwsh.exe")]
  .find(file => fs.existsSync(file) || Boolean(fs.lstatSync(file, { throwIfNoEntry: false })));

const stubPrelude = String.raw`
$pnpStub = New-Module -Name PnP.PowerShell -ScriptBlock {
$Scenario = $env:SP_TEST_SCENARIO
$script:spConnected = $false
function Connect-PnPOnline { param($Url, $AccessToken, $ErrorAction)
    if ($AccessToken -cne 'sp-secret' -or $Url -cne 'https://contoso-admin.sharepoint.com') { throw 'stub expects the job token and admin URL' }
    $script:spConnected = $true }
function Disconnect-PnPOnline { param($ErrorAction) if (-not $script:spConnected) { throw 'not connected' } }
function Invoke-PnPSPRestMethod { param($Method, $Url, $Accept, [switch]$Raw, $Content, $ErrorAction)
    if ($Method -cne 'Get' -or $null -ne $Content) { throw 'only GET without content is allowed' }
    if ($Url -ceq '/_api/web/currentuser?$select=UserPrincipalName') {
        if ($Raw) { throw 'the identity is read parsed' }
        if ($Scenario -eq 'mismatch') { return [pscustomobject]@{ UserPrincipalName = 'other@example.invalid' } }
        return [pscustomobject]@{ UserPrincipalName = 'Operator@Example.invalid' } }
    if ($Scenario -eq 'mismatch') { throw 'no list read after an identity mismatch' }
    if (-not $Raw -or $Accept -cne 'application/json;odata=nometadata') { throw 'list reads must be raw, nometadata' }
    if ($Url -ceq $env:SP_TEST_SCHEMA_URL) {
        if ($Scenario -eq 'list-missing') { throw [System.Net.Http.HttpRequestException]::new('Response status code does not indicate success: 404 (Not Found). drop-me') }
        $types = [ordered]@{ SiteUrl = $(if ($Scenario -eq 'url-field') { 'URL' } else { 'Text' }); SiteId = 'Text'; LastActivityOn = 'DateTime'; TimeCreated = 'DateTime'; CreatedBy = $(if ($Scenario -eq 'user-field') { 'User' } else { 'Text' }); FileViewedOrEdited = 'Number'; PageViews = 'Number'; PagesVisited = 'Number'; NumOfFiles = 'Number'; Unrequested = 'Text' }
        if ($Scenario -eq 'no-site-url') { $types.Remove('SiteUrl') }
        $value = @(foreach ($key in $types.Keys) { [ordered]@{ InternalName = $key; TypeAsString = $types[$key] } })
        return ([ordered]@{ value = $value } | ConvertTo-Json -Depth 5 -Compress) }
    if ($Url -ceq $env:SP_TEST_ITEMS_URL) {
        if ($Scenario -eq 'url-field') { throw 'items requested without a filterable SiteUrl' }
        if ($Scenario -eq 'items-denied') { throw [System.Net.Http.HttpRequestException]::new('Response status code does not indicate success: 403 (Forbidden). drop-me') }
        if ($Scenario -eq 'list-threshold') { throw [System.Net.Http.HttpRequestException]::new('Response status code does not indicate success: 500 (Internal Server Error). Microsoft.SharePoint.SPQueryThrottledException: The attempted operation is prohibited because it exceeds the list view threshold. drop-me') }
        return $env:SP_TEST_ITEMS_JSON }
    throw 'unexpected REST call' }
function Get-PnPTenantSite { param($Identity, $Filter, [switch]$Detailed, [switch]$IncludeOneDriveSites, $ErrorAction)
    if ($null -ne $Identity -or $null -ne $Filter -or $Detailed -or $IncludeOneDriveSites) { throw 'unexpected site read' }
    [pscustomobject]@{ Url = 'https://contoso.sharepoint.com/sites/a'; SiteId = [guid]'aaaaaaaa-0000-0000-0000-000000000001'; Title = 'drop-me'; Template = 'GROUP#0' }
    [pscustomobject]@{ Url = 'https://contoso.sharepoint.com/sites/b'; SiteId = 'not-a-guid'; Title = 'drop-me'; Template = 'drop-me template' }
    if ($Scenario -eq 'at-limit') { [pscustomobject]@{ Url = 'https://contoso.sharepoint.com/sites/c'; SiteId = [guid]'aaaaaaaa-0000-0000-0000-000000000003'; Template = 'STS#3' } } }
Export-ModuleMember -Function '*-PnP*'
}
Microsoft.PowerShell.Core\Import-Module $pnpStub
function Import-Module { param($Name, $RequiredVersion, $Cmdlet, $ErrorAction)
    if ($Name -cne 'PnP.PowerShell' -or $RequiredVersion -cne '3.5.0') { throw 'expected the pinned PnP.PowerShell version' }
    if (((@($Cmdlet) | Sort-Object) -join ',') -cne 'Connect-PnPOnline,Disconnect-PnPOnline,Get-PnPTenantSite,Invoke-PnPSPRestMethod') { throw 'expected the fixed four-command allowlist' } }
function Get-Module { param([Parameter(ValueFromRemainingArguments)]$rest) [pscustomobject]@{ Version = [version]'3.5.0' } }
`;

// What SharePoint returns under the root-host filter, and (filter-ignored) what it would return were the filter not
// honoured: a personal OneDrive site, the OneDrive host, a host that merely starts with the root host's name, an entry
// without a site URL and a null entry. The worker's second check drops each of those before any field is projected.
const rootItems = [
  { SiteUrl: "https://contoso.sharepoint.com/sites/a", SiteId: "aaaaaaaa-0000-0000-0000-000000000001",
    LastActivityOn: "2026-12-14T10:00:00Z", TimeCreated: "2024-03-12T07:45:12Z", CreatedBy: "Kept Person",
    FileViewedOrEdited: 5, PageViews: 12, PagesVisited: 4.5, NumOfFiles: 30 },
  { SiteUrl: { Description: "drop-me", Url: "https://contoso.sharepoint.com/sites/b" }, SiteId: null, LastActivityOn: null,
    PageViews: { nested: "drop-me" }, NumOfFiles: "drop-me".padEnd(3000, "x") },
  { SiteUrl: "https://contoso.sharepoint.com/", CreatedBy: "Root Person" }];
const unfiltered = [
  { SiteUrl: "https://contoso-my.sharepoint.com/personal/drop-personal_contoso_com", CreatedBy: "drop-personal" },
  { SiteUrl: "https://contoso-my.sharepoint.com/", CreatedBy: "drop-my-host" },
  { SiteUrl: "https://contoso.sharepoint.com.drop-evil.example/sites/x", CreatedBy: "drop-other-host" },
  { SiteId: "drop-no-url", CreatedBy: "drop-no-url" },
  null];
const itemsJson = scenario => JSON.stringify({ value: scenario === "filter-ignored" ? [...rootItems, ...unfiltered] : rootItems,
  ...(scenario === "next-link" || scenario === "at-limit"
    ? { "odata.nextLink": "https://contoso-admin.sharepoint.com/_api/drop-next" } : {}) });

// maxSites below 2,000 runs the same script with a smaller limit, to show what happens at the limit.
function runWorker(siteList, scenario, job, maxSites = 2000) {
  const selected = FIELDS.filter(name => !(scenario === "user-field" && name === "CreatedBy"));
  const script = siteList.SITE_LIST_WORKER_SCRIPT.replace("$maxSites = 2000\n", `$maxSites = ${maxSites}\n`);
  assert.equal(script === siteList.SITE_LIST_WORKER_SCRIPT, maxSites === 2000);
  const itemsUrl = siteList.siteListItemsUrl(selected, "https://contoso-admin.sharepoint.com")
    .replace(/&\$top=2000$/, `&$top=${maxSites}`);
  return new Promise((resolve, reject) => {
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), "sharepoint-site-list-"));
    const file = path.join(dir, "worker.ps1");
    fs.writeFileSync(file, "\uFEFF" + stubPrelude + script, "utf8");
    const child = spawn(LOCAL_PWSH, ["-NoLogo", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", file],
      { windowsHide: true, env: { ...process.env, SP_TEST_SCENARIO: scenario, SP_TEST_SCHEMA_URL: siteList.SITE_LIST_SCHEMA_URL,
        SP_TEST_ITEMS_URL: itemsUrl, SP_TEST_ITEMS_JSON: itemsJson(scenario) } });
    let stdout = "";
    child.stdout.on("data", chunk => { stdout += chunk; });
    child.stderr.resume();
    const timer = setTimeout(() => child.kill(), 120000);
    child.on("error", reject);
    child.on("close", () => {
      clearTimeout(timer);
      fs.rmSync(dir, { recursive: true, force: true });
      // The token, dropped entries and dropped shapes never leave the worker (kept values go to this server only).
      for (const leak of ["sp-secret", "drop-me", "drop-personal", "drop-my-host", "drop-evil", "drop-other-host",
        "drop-no-url", "drop-next", "xxxx"]) {
        if (stdout.includes(leak)) return reject(new Error(`${scenario}: worker output contains ${leak}`));
      }
      try { resolve(JSON.parse(stdout.trim())); } catch (error) { reject(error); }
    });
    child.stdin.end(JSON.stringify(job));
  });
}

test("worker: GET only after SharePoint confirms the operator; root host only; limit detected; failures by class",
  { skip: !LOCAL_PWSH }, async () => {
    const { siteList } = load();
    const job = { token: "sp-secret", adminUrl: "https://contoso-admin.sharepoint.com", upn: "operator@example.invalid" };
    const scenarios = ["matched", "next-link", "user-field", "no-site-url", "list-missing", "items-denied", "mismatch",
      "filter-ignored", "url-field", "list-threshold"];
    const outputs = await Promise.all([...scenarios.map(scenario => runWorker(siteList, scenario, job)),
      runWorker(siteList, "at-limit", job, 2),
      runWorker(siteList, "matched", { ...job, token: "" }), runWorker(siteList, "matched", { ...job, upn: "not-a-upn" }),
      runWorker(siteList, "matched", { ...job, adminUrl: "https://contoso.sharepoint.com" })]);
    const [matched, nextLink, userField, noSiteUrl, listMissing, itemsDenied, mismatch, filterIgnored, urlField,
      listThreshold, atLimit, ...invalid] = outputs;
    assert.deepEqual([matched.stage, matched.serviceUser, matched.commandAllowlist, matched.moduleVersion, matched.connected,
      matched.disconnected, matched.failure], ["complete", "matched", "verified", "3.5.0", true, true, null]);
    assert.deepEqual(matched.schema.fields, { SiteUrl: "Text", SiteId: "Text", LastActivityOn: "DateTime",
      TimeCreated: "DateTime", CreatedBy: "Text", FileViewedOrEdited: "Number", PageViews: "Number", PagesVisited: "Number",
      NumOfFiles: "Number" });
    const items = matched.items;
    // The stub served the items only for the exact URL with the root-host filter and $top=2000.
    assert.deepEqual([items.status, items.selected, items.filterApplied, items.returned, items.nextLinkPresent,
      items.personalSitesExcluded, items.outsideFilter, items.withoutSiteUrl, items.unexpected],
    ["succeeded", FIELDS, true, 3, false, 0, 0, 0, ["NumOfFiles", "PageViews"]]);
    const keptRecords = [
      { SiteUrl: "https://contoso.sharepoint.com/sites/a", SiteId: "aaaaaaaa-0000-0000-0000-000000000001",
        LastActivityOn: "2026-12-14T10:00:00Z", TimeCreated: "2024-03-12T07:45:12Z", CreatedBy: "Kept Person",
        FileViewedOrEdited: 5, PageViews: 12, PagesVisited: 4.5, NumOfFiles: 30 },
      { SiteUrl: "https://contoso.sharepoint.com/sites/b", SiteId: null, LastActivityOn: null },
      { SiteUrl: "https://contoso.sharepoint.com/", CreatedBy: "Root Person" }];
    assert.deepEqual(items.records, keptRecords);
    assert.deepEqual(matched.activeSites, { status: "succeeded", truncated: false, failure: null, records: [
      { Url: "https://contoso.sharepoint.com/sites/a", SiteId: "aaaaaaaa-0000-0000-0000-000000000001", Template: "GROUP#0" },
      { Url: "https://contoso.sharepoint.com/sites/b", SiteId: null, Template: null }] });
    // Through the summary, nothing but counts and classes remains.
    const summary = plain(siteList.summarizeSiteListValidation(matched, { status: "not-configured" }, now, job.adminUrl));
    assert.deepEqual([summary.outcome, summary.items.kept, summary.join.matchedByUrl, summary.join.siteIdAgrees,
      summary.checks.personalSitesExcludedByServer, summary.checks.listComplete], ["list-read", 3, 2, 1, true, true]);
    for (const value of ["contoso", "Kept Person", "Root Person", "GROUP", "2026-12-14", "aaaaaaaa"]) {
      assert.equal(JSON.stringify(summary).includes(value), false, value);
    }
    assert.equal(nextLink.items.nextLinkPresent, true);
    assert.equal(siteList.summarizeSiteListValidation(nextLink, { status: "not-read" }, now, job.adminUrl).outcome,
      "list-incomplete");
    // Were the filter not honoured, the second check drops everything outside the root host before projection.
    assert.deepEqual([filterIgnored.items.returned, filterIgnored.items.personalSitesExcluded, filterIgnored.items.outsideFilter,
      filterIgnored.items.withoutSiteUrl, filterIgnored.items.records], [8, 1, 2, 2, keptRecords]);
    assert.equal(siteList.summarizeSiteListValidation(filterIgnored, { status: "not-read" }, now, job.adminUrl).outcome,
      "list-filter-not-honoured");
    // A SiteUrl that SharePoint cannot filter as text: the items are not requested at all (the stub refuses them).
    assert.deepEqual([urlField.schema.fields.SiteUrl, urlField.items.status, urlField.items.reason, urlField.items.filterApplied,
      urlField.items.records, urlField.activeSites.status, urlField.stage],
    ["URL", "not_attempted", "site-url-not-filterable", false, [], "succeeded", "complete"]);
    assert.equal(siteList.summarizeSiteListValidation(urlField, { status: "not-read" }, now, job.adminUrl).outcome,
      "list-items-not-requested");
    // At the limit (2 here, 2,000 in use): the next link is reported, the entries and the site list are cut and flagged.
    assert.deepEqual([atLimit.items.returned, atLimit.items.records.length, atLimit.items.nextLinkPresent,
      atLimit.activeSites.truncated, atLimit.activeSites.records.length], [3, 2, true, true, 2]);
    assert.deepEqual([listThreshold.items.status, listThreshold.items.failure.class, listThreshold.items.failure.httpStatus,
      listThreshold.items.records], ["failed", "list_view_threshold", 500, []]);
    // A person field cannot be selected by name: it is left out of the request (the stub checks the exact URL).
    assert.deepEqual([userField.schema.fields.CreatedBy, userField.items.status, userField.items.selected.includes("CreatedBy")],
      ["User", "succeeded", false]);
    assert.deepEqual([noSiteUrl.items.status, noSiteUrl.items.reason, noSiteUrl.activeSites.status, noSiteUrl.stage],
      ["not_attempted", "site-url-unavailable", "succeeded", "complete"]);
    assert.deepEqual([listMissing.schema.status, listMissing.schema.failure.httpStatus, listMissing.items.reason,
      listMissing.activeSites.status], ["failed", 404, "schema-unavailable", "succeeded"]);
    assert.deepEqual([itemsDenied.items.status, itemsDenied.items.failure.class, itemsDenied.items.failure.httpStatus,
      itemsDenied.items.records], ["failed", "access_denied", 403, []]);
    assert.deepEqual([mismatch.stage, mismatch.serviceUser, mismatch.schema, mismatch.items, mismatch.activeSites,
      mismatch.disconnected], ["identity-mismatch", "mismatch", null, null, null, true]);
    for (const out of invalid) {
      assert.deepEqual([out.stage, out.connected, out.failure.class, out.schema], ["runtime", false, "failed", null]);
    }
  });

// The real PnP.PowerShell 3.5.0 under the hardened import, only in a container without a network (offline.mjs):
// Connect-PnPOnline is replaced, so no connection is attempted. Exactly the four allowlisted cmdlets must be visible, with -Raw and -Accept available.
test("worker: the real PnP.PowerShell 3.5.0 exposes exactly the four commands, with -Raw and -Accept (offline)",
  { skip: !realModules }, () => {
    const { siteList } = load();
    const dir = fs.mkdtempSync(path.join(os.tmpdir(), "sharepoint-site-list-pnp-"));
    const file = path.join(dir, "worker.ps1");
    fs.writeFileSync(file, "\uFEFFfunction Connect-PnPOnline { param($Url, $AccessToken, $ErrorAction) throw 'offline test: no connection' }\n"
      + siteList.SITE_LIST_WORKER_SCRIPT, "utf8");
    try {
      const result = spawnSync(realModules.pwsh, ["-NoLogo", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", file], {
        input: JSON.stringify({ token: "sp-secret", adminUrl: "https://contoso-admin.sharepoint.com", upn: "operator@example.invalid" }),
        encoding: "utf8", timeout: 180000, env: { ...process.env, PNPPOWERSHELL_UPDATECHECK: "Off", PNPPOWERSHELL_DISABLETELEMETRY: "true",
          OFFLINE_TEST_MODULES: realModules.modules } });
      assert.equal(result.stdout.includes("sp-secret"), false);
      const out = JSON.parse(result.stdout.trim());
      assert.deepEqual([out.moduleVersion, out.commandAllowlist, out.stage, out.connected, out.disconnected, out.schema],
        ["3.5.0", "verified", "connect", false, false, null]);
      assert.match(out.runtime, /^Core 7\./);
    } finally { fs.rmSync(dir, { recursive: true, force: true }); }
  });
