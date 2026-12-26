import "./offline.mjs";
import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import net from "node:net";
import vm from "node:vm";
import ts from "typescript";

// Offline only. Every lookup goes through a recording mock resolver; no DNS query is sent.
const read = file => fs.readFileSync(new URL(file, import.meta.url), "utf8");
const source = read("../app/api/m365/entra/public-dns.ts");

function load(env = {}, Resolver = class { constructor() { throw new Error("real resolver must not be created in tests"); } }) {
  const sandbox = { exports: {} };
  const output = ts.transpileModule(source, {
    compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022 } }).outputText;
  const require = name => {
    if (name === "node:net") return net;
    assert.equal(name, "node:dns/promises");
    return { Resolver };
  };
  vm.runInNewContext(output, { module: sandbox, exports: sandbox.exports, require, process: { env },
    setTimeout, clearTimeout, Promise, Date, Set }, { filename: "public-dns.js" });
  return sandbox.exports;
}

const plain = value => JSON.parse(JSON.stringify(value));
const failure = code => Object.assign(new Error(code), { code });

function resolver(mx, txt) {
  const calls = [];
  return { calls, cancel() { calls.push("cancel"); },
    async resolveMx(name) { calls.push(["MX", name]); const value = mx[name]; if (value instanceof Error) throw value; return value; },
    async resolveTxt(name) { calls.push(["TXT", name]); const value = txt[name]; if (value instanceof Error) throw value; return value; } };
}

test("public DNS lookups are off unless the server enables them", () => {
  assert.equal(load().publicDnsLookupEnabled(), false);
  assert.equal(load({ ENTRA_DNS_LOOKUP_ENABLED: "true" }).publicDnsLookupEnabled(), false);
  assert.equal(load({ NEXT_PUBLIC_ENTRA_DNS_LOOKUP_ENABLED: "1" }).publicDnsLookupEnabled(), false);
  assert.equal(load({ ENTRA_DNS_LOOKUP_ENABLED: "1" }).publicDnsLookupEnabled(), true);
});

test("verified public domains, including onmicrosoft.com, from a selected Domain category are eligible", () => {
  const { eligibleDnsDomains, DNS_LIMITS } = load();
  const row = (id, isVerified = true, status = "captured") => ({ category: "domains", id, result: { status, data: { id, isVerified } } });
  const snapshot = { rows: [row("Contoso.com"), row("contoso.com"), row("tenant-offline.onmicrosoft.com"),
    row("unverified.com", false), row("string-true.com", "true"), row("partial.com", true, "partial"), row("bad host!"),
    row("dc.corp"), row("nas.local"), row("site.internal"), row("server"), row("10.0.0.5"), row("contoso.example"),
    { category: "overview", result: { status: "captured", data: { id: "other.com", isVerified: true } } }] };
  assert.equal(eligibleDnsDomains(["defaults"], snapshot), null);
  assert.equal(eligibleDnsDomains("domains", snapshot), null);
  assert.deepEqual(plain(eligibleDnsDomains(["domains"], snapshot)), ["contoso.com", "tenant-offline.onmicrosoft.com"]);
  assert.deepEqual(plain(eligibleDnsDomains(["domains/contoso.com"], snapshot)), ["contoso.com", "tenant-offline.onmicrosoft.com"]);
  assert.deepEqual(plain(eligibleDnsDomains(["domains"], { rows: null })), []);
  const many = { rows: Array.from({ length: 60 }, (_, index) => row(`d${index}.com`)) };
  assert.equal(eligibleDnsDomains(["domains"], many).length, DNS_LIMITS.domains);
});

test("only names that can exist in public DNS are accepted", () => {
  const { publicDomainName } = load();
  for (const value of ["contoso.com", "Contoso.COM", "tenant-offline.onmicrosoft.com", "xn--bcher-kva.example.de", "a.b.co.uk"]) {
    assert.equal(publicDomainName(value), value.toLowerCase(), value);
  }
  for (const value of ["localhost", "contoso", "contoso.local", "host.internal", "printer.lan", "dc.corp", "nas.home.arpa",
    "box.home", "web.localhost", "site.test", "contoso.example", "x.invalid", "1.1.1.10", "10.0.0.1", "-bad.com",
    "bad-.com", "a..com", "contoso.com.", "under_score.com", "a".repeat(64) + ".com", ".com", "", null, 7]) {
    assert.equal(publicDomainName(value), null, String(value));
  }
});

test("only approved public resolvers are used, never the host resolver", () => {
  assert.deepEqual(plain(load().publicDnsResolvers()), ["1.1.1.1", "8.8.8.8"]);
  assert.deepEqual(plain(load({ ENTRA_DNS_RESOLVERS: " " }).publicDnsResolvers()), ["1.1.1.1", "8.8.8.8"]);
  assert.deepEqual(plain(load({ ENTRA_DNS_RESOLVERS: "9.9.9.9, 2620:fe::fe" }).publicDnsResolvers()), ["9.9.9.9", "2620:fe::fe"]);
  for (const value of ["10.0.0.53", "127.0.0.1", "192.168.1.1", "172.16.0.53", "100.64.0.1", "169.254.169.254", "::1",
    "fd00::53", "fe80::1", "::ffff:10.0.0.1", "dns.example.com", "1.1.1.1:53", "1.1.1.1,1.1.1.1", "1.1.1.1,8.8.8.8,9.9.9.9", "1.1.1.1,"]) {
    assert.equal(load({ ENTRA_DNS_RESOLVERS: value }).publicDnsResolvers(), null, value);
  }
  const created = [];
  class Recording { constructor(options) { created.push({ options, servers: null }); }
    setServers(servers) { created.at(-1).servers = servers; } }
  load({}, Recording).publicResolver(["1.1.1.1", "8.8.8.8"]);
  assert.deepEqual(plain(created), [{ options: { timeout: 2500, tries: 1 }, servers: ["1.1.1.1", "8.8.8.8"] }]);
});

test("DMARC policy is read only from a single valid record", () => {
  const { dmarcPolicy } = load();
  assert.equal(dmarcPolicy("v=DMARC1; p=reject; rua=mailto:a@contoso.com"), "reject");
  assert.equal(dmarcPolicy("v=DMARC1;p=Quarantine"), "quarantine");
  assert.equal(dmarcPolicy("v = DMARC1 ; p = none ;"), "none");
  for (const record of ["v=DMARC1", "v=DMARC1; p=block", "v=DMARC1; p=none; p=reject", "v=dmarc1; p=reject",
    "p=reject; v=DMARC1", "v=DMARC1; p reject", " v=DMARC1; p=reject", "v=DMARC10; p=reject"]) {
    assert.equal(dmarcPolicy(record), null, record);
  }
});

test("lookups distinguish published, missing, invalid, multiple and failed results", async () => {
  const { lookupPublicDns, DNS_LIMITS } = load();
  const mock = resolver({
    "found.com": [{ priority: 10, exchange: "B.com" }, { priority: 0, exchange: "found-com.mail.protection.outlook.com" }],
    "null.com": [{ priority: 0, exchange: "" }],
    "missing.com": failure("ENODATA"),
    "nxdomain.com": failure("ENOTFOUND"),
    "timeout.com": failure("ETIMEOUT"),
    "refused.com": failure("EREFUSED"),
    "other.com": failure("ECONNREFUSED"),
    "many.com": Array.from({ length: 30 }, (_, index) => ({ priority: index, exchange: `mx${index}.com` })),
  }, {
    "_dmarc.found.com": [["v=DMARC1; p=reject; ", "rua=mailto:dmarc@found.com"], ["unrelated text"]],
    "_dmarc.null.com": [["v=DMARC1; p=none"], ["v=DMARC1; p=quarantine"]],
    "_dmarc.missing.com": [["google-site-verification=abc"]],
    "_dmarc.nxdomain.com": failure("ENOTFOUND"),
    "_dmarc.timeout.com": failure("ESERVFAIL"),
    "_dmarc.refused.com": [["V=dmarc1; p=quarantine"]],
    "_dmarc.other.com": [["v=DMARC1; rua=mailto:a@other.com"]],
    "_dmarc.many.com": [["v=DMARC1; p=none; rua=mailto:" + "x".repeat(2000)]],
  });
  const domains = ["found.com", "null.com", "missing.com", "nxdomain.com", "timeout.com", "refused.com", "other.com", "many.com"];
  const result = plain(await lookupPublicDns(domains, ["1.1.1.1"], mock));
  assert.ok(!Number.isNaN(Date.parse(result.capturedAt)));
  assert.deepEqual(result.resolvers, ["1.1.1.1"]);
  const byDomain = Object.fromEntries(result.domains.map(entry => [entry.domain, entry]));
  assert.deepEqual(result.domains.map(entry => entry.domain), domains);
  // Multiple MX records are kept in priority order.
  assert.deepEqual(byDomain["found.com"].mx, { status: "found", records: [
    { priority: 0, exchange: "found-com.mail.protection.outlook.com" }, { priority: 10, exchange: "b.com" }] });
  // TXT strings are joined into one record; unrelated TXT values are ignored.
  assert.deepEqual(byDomain["found.com"].dmarc, { status: "found", records: ["v=DMARC1; p=reject; rua=mailto:dmarc@found.com"] });
  assert.deepEqual(byDomain["null.com"].mx, { status: "null_mx", records: [{ priority: 0, exchange: "" }] });
  assert.deepEqual(byDomain["null.com"].dmarc, { status: "multiple", records: ["v=DMARC1; p=none", "v=DMARC1; p=quarantine"] });
  assert.deepEqual(byDomain["missing.com"], { domain: "missing.com",
    mx: { status: "missing", records: [] }, dmarc: { status: "missing", records: [] } });
  assert.deepEqual(byDomain["nxdomain.com"].mx, { status: "nxdomain", records: [] });
  assert.deepEqual(byDomain["nxdomain.com"].dmarc, { status: "missing", records: [] });
  assert.equal(byDomain["timeout.com"].mx.status, "timeout");
  assert.equal(byDomain["timeout.com"].dmarc.status, "servfail");
  assert.equal(byDomain["refused.com"].mx.status, "refused");
  assert.deepEqual(byDomain["refused.com"].dmarc, { status: "invalid", records: ["V=dmarc1; p=quarantine"] });
  assert.equal(byDomain["other.com"].mx.status, "lookup_failed");
  assert.deepEqual(byDomain["other.com"].dmarc, { status: "invalid", records: ["v=DMARC1; rua=mailto:a@other.com"] });
  assert.equal(byDomain["many.com"].mx.records.length, DNS_LIMITS.records);
  assert.equal(byDomain["many.com"].dmarc.status, "found");
  assert.equal(byDomain["many.com"].dmarc.records[0].length, DNS_LIMITS.recordLength);
  // Only MX on the domain and TXT on _dmarc.<domain>; nothing else is queried.
  assert.deepEqual(mock.calls.filter(call => call !== "cancel").map(([type, name]) => `${type} ${name}`).sort(),
    domains.flatMap(name => [`MX ${name}`, `TXT _dmarc.${name}`]).sort());
});

test("the overall budget ends pending lookups as timeouts and keeps the existing limits", async () => {
  const { DNS_LIMITS } = load();
  assert.deepEqual(plain(DNS_LIMITS), { domains: 50, records: 20, recordLength: 1000, timeoutMs: 2500, budgetMs: 20000, concurrency: 10 });
  let cancel;
  const pending = new Promise((_, reject) => { cancel = () => reject(failure("ECANCELLED")); });
  const mock = { calls: 0, cancel() { cancel(); },
    resolveMx() { this.calls += 1; return pending; }, resolveTxt() { this.calls += 1; return pending; } };
  // The same module with the 20 s budget timer firing at once, so no real time passes.
  const sandbox = { exports: {} };
  const output = ts.transpileModule(source, { compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022 } }).outputText;
  vm.runInNewContext(output, { module: sandbox, exports: sandbox.exports,
    require: name => name === "node:net" ? net : { Resolver: class {} }, process: { env: {} },
    setTimeout: fn => setTimeout(fn, 0), clearTimeout, Promise, Date, Set }, { filename: "public-dns.js" });
  const quick = sandbox.exports;
  const names = Array.from({ length: 60 }, (_, index) => `d${index}.com`);
  const timed = plain(await quick.lookupPublicDns(names, ["1.1.1.1"], mock));
  assert.equal(timed.domains.length, DNS_LIMITS.domains);
  assert.ok(timed.domains.every(entry => entry.mx.status === "timeout" && entry.dmarc.status === "timeout"));
  // Only the first concurrency batch was started before the budget ran out.
  assert.equal(mock.calls, DNS_LIMITS.concurrency * 2);
});

test("the generate route gates lookups on the server switch and never accepts browser DNS results", () => {
  const route = read("../app/api/m365/entra/generate/route.ts");
  const gate = route.indexOf("if (publicDnsLookupEnabled())");
  assert.ok(gate > 0);
  assert.ok(route.indexOf("lookupPublicDns(") > gate);
  assert.ok(route.indexOf('headers["X-M365-Public-DNS"] = "1"') > gate);
  assert.match(route, /form\.has\("dnsReads"\)/);
  // The collection path's accepted browser fields exclude dnsReads.
  const allowed = route.match(/\["selected", "snapshot", "exchangeToken"[^\]]*\]/)[0];
  assert.doesNotMatch(allowed, /dnsReads/);
  // DNS helper receives only names and the approved public resolvers: no token, form or request object.
  assert.match(route, /lookupPublicDns\(domains, servers\)/);
  // An invalid resolver setting stops the request instead of falling back to the host resolver.
  assert.ok(route.indexOf("publicDnsResolvers()") > gate);
  assert.ok(route.indexOf("publicDnsResolvers()") < route.indexOf("lookupPublicDns("));
  assert.match(route, /if \(!servers\) return error\(503/);
});
