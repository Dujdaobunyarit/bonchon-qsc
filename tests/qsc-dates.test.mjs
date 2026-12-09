import assert from "node:assert/strict";
import test from "node:test";
import { dateKey, dateVal, inDateRange } from "../app/qsc-dates.js";

test("keeps Excel serial dates on the intended calendar day", () => {
  assert.equal(dateKey(dateVal(46266)), "2026-09-01");
  assert.equal(dateKey(dateVal(46279)), "2026-09-14");
});

test("accepts Thai Buddhist and Christian date text", () => {
  assert.equal(dateKey(dateVal("14/09/2569")), "2026-09-14");
  assert.equal(dateKey(dateVal("14/09/2026")), "2026-09-14");
  assert.equal(dateKey(dateVal("2026-09-14 00:00:00")), "2026-09-14");
});

test("includes both ends of the selected date range", () => {
  assert.equal(inDateRange(dateVal("01/09/2569"), "2026-09-01", "2026-09-15"), true);
  assert.equal(inDateRange(dateVal("14/09/2569"), "2026-09-01", "2026-09-15"), true);
  assert.equal(inDateRange(dateVal("14/08/2569"), "2026-09-01", "2026-09-15"), false);
});
