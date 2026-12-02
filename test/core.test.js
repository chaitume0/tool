const test = require("node:test");
const assert = require("node:assert");
const C = require("../lib/core.js");
const { mk } = C;

const rec = (o = {}) => ({ values: [], source: "a.xlsx", parent: "Parent 1", folderId: "37248", verifiedId: "37248",
  direction: "UP", sourceRow: 2, timestamp: null, matchStatus: "", matchId: "", matchedTime: "", timeDifference: "",
  directionVerified: "YES", verificationStatus: "VERIFIED", ...o });
const t = (h, m, s) => mk(2000, 1, 1, h, m, s);

test("midnight rollover for time-only text", () => {
  const [v, roll] = C.alignTimes(["23:59:58", "00:00:02", "00:05"]);
  assert.ok(roll);
  assert.equal((v[1] - v[0]) / 1000, 4);
  assert.equal((v[2] - v[1]) / 1000, 298);
});
test("excel time cells (1899-12-30 dates) behave as time-only", () => {
  const d = (h, m, s) => new Date(Date.UTC(1899, 11, 30, h, m, s));
  const [v, roll] = C.alignTimes([d(23, 59, 58), d(0, 0, 2)]);
  assert.ok(roll);
  assert.equal((v[1] - v[0]) / 1000, 4);
});
test("explicit datetimes", () => {
  const [v] = C.alignTimes([new Date(Date.UTC(2025, 2, 4, 23, 59)), new Date(Date.UTC(2025, 2, 5, 0, 1))]);
  assert.equal((v[1] - v[0]) / 1000, 120);
});
test("separate date column", () => {
  const [v] = C.alignTimes(["23:59:00", "00:01:00"], ["2025-03-04", "2025-03-05"]);
  assert.equal((v[1] - v[0]) / 1000, 120);
});
test("string formats and invalid values", () => {
  assert.equal(C.fmtDateTime(C.parseDateTime("2025-03-04 10:11:12")), "2025-03-04 10:11:12");
  assert.equal(C.fmtDateTime(C.parseDateTime("25/12/2025 10:11")), "2025-12-25 10:11:00");
  assert.equal(C.fmtDateTime(C.parseDateTime("12/25/2025 10:11:00")), "2025-12-25 10:11:00");
  assert.equal(C.parseDateTime("bad-time"), null);
  assert.equal(C.parseDateTime("25:00"), null);
  assert.equal(C.parseDateTime(""), null);
});
test("trail ordering across overnight", () => {
  const p1 = { parent: "Parent 1", start: mk(2000, 1, 1, 23, 57), records: [], rollover: false };
  const p2 = { parent: "Parent 2", start: mk(2000, 1, 1, 4, 30), records: [], rollover: false };
  const [ordered, text, roll] = C.orderTrails([p1], [p2]);
  assert.deepEqual(ordered, [p1, p2]);
  assert.ok(roll);
  assert.match(text, /Parent 1/);
});
test("tolerance, closest, one-to-one", () => {
  const first = [rec({ timestamp: t(4, 33, 52), sourceRow: 2 }), rec({ timestamp: t(4, 34, 5), sourceRow: 3 })];
  const second = [rec({ timestamp: t(4, 33, 56), source: "b.xlsx", parent: "Parent 2" })];
  assert.equal(C.matchRecords(first, second, 60), 1);
  assert.equal(first[0].matchStatus, "MATCH");
  assert.equal(first[0].timeDifference, 4);
  assert.equal(first[1].matchStatus, "UNMATCHED_PARENT1");
});
test("loco, direction and midnight guards", () => {
  const a = rec({ timestamp: t(23, 59, 58) });
  const b = rec({ timestamp: t(0, 0, 2), parent: "Parent 2" });
  const wd = rec({ direction: "DOWN", timestamp: b.timestamp, parent: "Parent 2" });
  const wl = rec({ verifiedId: "37999", timestamp: b.timestamp, parent: "Parent 2" });
  assert.equal(C.matchRecords([a], [b, wd, wl], 5), 1);
  assert.equal(a.timeDifference, 4);
  assert.equal(wd.matchStatus, "UNMATCHED_PARENT2");
  assert.equal(wl.matchStatus, "UNMATCHED_PARENT2");
});
test("folder id extraction and scanning", () => {
  assert.equal(C.extractLocoId("Loco 37248 trail"), "37248");
  assert.equal(C.extractLocoId("L12"), "12");
  assert.equal(C.extractLocoId("none"), null);
  const m = C.scanParent([
    { path: "P/37248/a.xlsx", file: 1 }, { path: "P/37248/sub/b.xlsm", file: 2 },
    { path: "P/37248/~$a.xlsx", file: 3 }, { path: "P/loose.xlsx", file: 4 }, { path: "P/notes/x.xlsx", file: 5 },
  ]);
  assert.deepEqual([...m.keys()], ["37248"]);
  assert.equal(m.get("37248")[0].files.length, 2);
});
test("read sheets: missing columns kept + reported", () => {
  const [tr] = C.readSheets([{ title: "S", rows: [["Event", "Time", "Desc"], ["keep", "bad-time", "x"]] }], "short.xlsx", "Parent 1", "37248");
  assert.equal(tr.records.length, 1);
  assert.equal(tr.records[0].values[0], "keep");
  assert.equal(tr.records[0].direction, "UNKNOWN_DIRECTION");
  assert.match(tr.errors[0], /missing required column/);
  assert.ok(tr.errors.some((e) => /invalid or blank time/.test(e)));
});
test("end to end plan: directions and unmatched", () => {
  const mkRow = (label, time, loco, dir) => { const r = Array(19).fill(null); r[0] = label; r[1] = time; r[10] = loco; r[18] = dir; return r; };
  const hdr = Array(19).fill(null); hdr[0] = "Train"; hdr[1] = "Time"; hdr[10] = "Loco"; hdr[18] = "Dir";
  const t1 = C.readSheets([{ title: "S", rows: [hdr, mkRow("a", "04:33:52", "37248", "UP"), mkRow("b", "05:00:00", "37248", "DOWN")] }], "a.xlsx", "Parent 1", "37248");
  const t2 = C.readSheets([{ title: "S", rows: [hdr, mkRow("c", "04:33:56", "37248", "UP")] }], "b.xlsx", "Parent 2", "37248");
  const r1 = t1.flatMap((x) => x.records), r2 = t2.flatMap((x) => x.records);
  assert.equal(C.matchRecords(r1, r2, 10), 1);
  const [ordered, desc, roll] = C.orderTrails(t1, t2);
  const plan = C.planOutputs("37248", ordered, r1, r2, desc, roll);
  assert.deepEqual(plan.map((p) => p.direction), ["DOWN", "UP"]);
  assert.equal(plan[1].records.length, 2);
  assert.equal(plan[0].records[0].matchStatus, "UNMATCHED_PARENT1");
});
test("unique names", () => {
  const used = new Set();
  assert.equal(C.uniqueName(used, "37248", "UP"), "37248_UP.xlsx");
  assert.equal(C.uniqueName(used, "37248", "UP"), "37248_UP_2.xlsx");
});
test("header layout aligns same-named columns", () => {
  const a = { width: 3, headers: ["Time", "Event", null] }, b = { width: 3, headers: ["Event", "Time", "Extra"] };
  const { headers, mappings } = C.headerLayout([a, b]);
  assert.deepEqual(headers, ["Time", "Event", "Column C", "Extra"]);
  assert.deepEqual(mappings[1], [1, 0, 3]);
});
