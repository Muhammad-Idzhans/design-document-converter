import "./offline.mjs";
import test from "node:test";
import assert from "node:assert/strict";
import fs from "node:fs";
import vm from "node:vm";
import ts from "typescript";
import dayjs from "dayjs";

// Offline only: how stored createdAt values are read, sorted and shown on Generation History and the Dashboard.
const read = (path) => fs.readFileSync(new URL(path, import.meta.url), "utf8");

function load(DateImpl = Date) {
  const output = ts.transpileModule(read("../lib/timestamps.ts"), {
    compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022 } }).outputText;
  const sandbox = { exports: {} };
  vm.runInNewContext(output, { module: sandbox, exports: sandbox.exports, Date: DateImpl, Number });
  return sandbox.exports;
}

const { parseStoredTimestamp, storedTimestampMs } = load();
const iso = (value) => parseStoredTimestamp(value)?.toISOString() ?? null;

// The three shapes the backends store for the same instant (10:00 UTC, which is 18:00 in Malaysia).
const AZURE_AND_DESIGN = "2026-12-22T10:00:00.123456";
const MICROSOFT_365 = "2026-12-22T10:00:00.123456+00:00";
const ORIGINAL_Z = "2026-12-22T10:00:00.123456Z";

test("a value with no zone marker is read as UTC", () => {
  assert.equal(iso(AZURE_AND_DESIGN), "2026-12-22T10:00:00.123Z");
});

test("values that carry Z or an offset are used exactly as stored", () => {
  assert.equal(iso(MICROSOFT_365), "2026-12-22T10:00:00.123Z");
  assert.equal(iso(ORIGINAL_Z), "2026-12-22T10:00:00.123Z");
  assert.equal(iso("2026-12-22T18:00:00+08:00"), "2026-12-22T10:00:00.000Z");
  assert.equal(iso("2026-12-22T05:00:00-05:00"), "2026-12-22T10:00:00.000Z");
  assert.equal(iso("2026-12-22T18:00:00+0800"), "2026-12-22T10:00:00.000Z");
  assert.equal(iso("2026-12-22T18:00:00+08"), "2026-12-22T10:00:00.000Z");
});

test("every stored shape of the same moment is the same instant", () => {
  assert.equal(parseStoredTimestamp(AZURE_AND_DESIGN).getTime(), parseStoredTimestamp(MICROSOFT_365).getTime());
  assert.equal(parseStoredTimestamp(AZURE_AND_DESIGN).getTime(), parseStoredTimestamp(ORIGINAL_Z).getTime());
});

test("fractions of any length and the other ISO spellings are accepted", () => {
  assert.equal(iso("2026-12-22T10:00:00"), "2026-12-22T10:00:00.000Z");
  assert.equal(iso("2026-12-22T10:00:00.5"), "2026-12-22T10:00:00.500Z");
  assert.equal(iso("2026-12-22T10:00:00.123"), "2026-12-22T10:00:00.123Z");
  assert.equal(iso("2026-12-22T10:00:00.123456789"), "2026-12-22T10:00:00.123Z");
  assert.equal(iso("2026-12-22 10:00:00.123456"), "2026-12-22T10:00:00.123Z");
  assert.equal(iso("2026-12-22T10:00"), "2026-12-22T10:00:00.000Z");
  assert.equal(iso("2026-12-22T10:00:00.123456z"), "2026-12-22T10:00:00.123Z");
  assert.equal(iso("  2026-12-22T10:00:00.123456  "), "2026-12-22T10:00:00.123Z");
});

test("engines that are stricter than Node get the canonical spelling: 3 fraction digits, Z or +HH:MM", () => {
  const seen = [];
  const Spy = class extends Date { constructor(...args) { super(...args); seen.push(args[0]); } };
  const { parseStoredTimestamp: parse } = load(Spy);
  for (const value of ["2026-12-22T10:00:00.123456", "2026-12-22 10:00:00.5", "2026-12-22T10:00", "2026-12-22T18:00:00.123456+0800",
    "2026-12-22T18:00:00+08", "2026-12-22T10:00:00.123456z", "2026-12-22"]) parse(value);
  assert.deepEqual(seen, ["2026-12-22T10:00:00.123Z", "2026-12-22T10:00:00.500Z", "2026-12-22T10:00Z",
    "2026-12-22T18:00:00.123+08:00", "2026-12-22T18:00:00+08:00", "2026-12-22T10:00:00.123Z", "2026-12-22"]);
});

test("a date with no time is the UTC start of that day", () => {
  assert.equal(iso("2026-12-22"), "2026-12-22T00:00:00.000Z");
});

test("missing or unrecognisable values are null and sort as 0", () => {
  for (const value of [undefined, null, "", "   ", "yesterday", "22 Dec 2026 10:00", 1766397600000, {}, [],
    "2026-13-45T10:00:00", "2026-12-22T25:00:00", "2026-12-22T10:00:00+99:99x"]) {
    assert.equal(parseStoredTimestamp(value), null, String(value));
    assert.equal(storedTimestampMs(value), 0, String(value));
  }
});

test("history sorts by real time across document types, newest first", () => {
  // The Azure document is created an hour AFTER the Microsoft 365 one, although its stored text has no offset.
  const records = [
    { id: "m365", createdAt: "2026-12-22T10:00:00.000000+00:00" },
    { id: "undated" },
    { id: "azure", createdAt: "2026-12-22T11:00:00.000000" },
    { id: "design-older", createdAt: "2026-12-22T09:30:00.000000" },
    { id: "original-z", createdAt: "2026-12-22T09:45:00.000000Z" },
  ];
  const sorted = [...records].sort((a, b) => storedTimestampMs(b.createdAt) - storedTimestampMs(a.createdAt));
  assert.deepEqual(sorted.map((r) => r.id), ["azure", "m365", "original-z", "design-older", "undated"]);
});

// Time zones are applied exactly once, by dayjs, when the instant is formatted in the viewer's zone.
function inZone(zone, work) {
  const before = process.env.TZ;
  process.env.TZ = zone;
  try {
    assert.equal(Intl.DateTimeFormat().resolvedOptions().timeZone, zone, "the test time zone did not take effect");
    return work();
  } finally {
    if (before === undefined) delete process.env.TZ; else process.env.TZ = before;
  }
}
const shown = (value, format) => dayjs(parseStoredTimestamp(value)).format(format);

test("Malaysia shows 6:00 PM for every stored shape: converted once, not twice and not zero times", () => {
  inZone("Asia/Kuala_Lumpur", () => {
    for (const value of [AZURE_AND_DESIGN, MICROSOFT_365, ORIGINAL_Z, "2026-12-22T18:00:00.123456+08:00"]) {
      assert.equal(shown(value, "D MMM YYYY h:mm A"), "22 Dec 2026 6:00 PM", value);
    }
  });
});

test("the display follows the viewer's zone without a hardcoded offset", () => {
  inZone("UTC", () => assert.equal(shown(AZURE_AND_DESIGN, "D MMM, h:mm A"), "22 Dec, 10:00 AM"));
  inZone("America/Los_Angeles", () => {
    assert.equal(shown(AZURE_AND_DESIGN, "D MMM, h:mm A"), "22 Dec, 2:00 AM");
    assert.equal(shown(MICROSOFT_365, "D MMM, h:mm A"), "22 Dec, 2:00 AM");
  });
});

test("Dashboard year and month follow local time at the boundaries", () => {
  const bucket = (value) => {
    const local = dayjs(parseStoredTimestamp(value));
    return `${local.year()}-${local.month() + 1}`;
  };
  inZone("Asia/Kuala_Lumpur", () => {
    // 15:59:59 UTC is 23:59:59 in Malaysia; one second later is 00:00:00 on 1 January.
    assert.equal(bucket("2026-12-31T15:59:59.000000"), "2026-12");
    assert.equal(bucket("2026-12-31T16:00:00.000000"), "2027-1");
    assert.equal(bucket("2026-12-31T16:00:00.000000+00:00"), "2027-1");
    assert.equal(bucket("2026-11-30T16:00:00.000000"), "2026-12");
  });
  inZone("UTC", () => {
    assert.equal(bucket("2026-12-31T16:00:00.000000"), "2026-12");
    assert.equal(bucket("2027-01-01T00:00:00.000000"), "2027-1");
  });
  inZone("America/Los_Angeles", () => {
    assert.equal(bucket("2027-01-01T07:59:59.000000"), "2026-12");
    assert.equal(bucket("2027-01-01T08:00:00.000000"), "2027-1");
  });
});

test("both pages read createdAt only through the shared helper", () => {
  for (const page of ["../app/(authenticated)/history/page.tsx", "../app/(authenticated)/dashboard/page.tsx"]) {
    const source = read(page);
    assert.match(source, /from '@\/lib\/timestamps'/, page);
    assert.doesNotMatch(source, /dayjs\((text|task\.createdAt|t\.createdAt)\)/, page);
    assert.doesNotMatch(source, /Date\.parse\(/, page);
  }
});
