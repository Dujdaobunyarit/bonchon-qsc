import assert from "node:assert/strict";
import test from "node:test";
import {
  auditExportBlocker,
  omAcLayout,
  qscReportFileName,
  usesExternalWorkbook,
} from "../app/qsc-report-export.js";

test("names the Q.S.C. Report after the selected month, not August", () => {
  assert.equal(
    qscReportFileName("2026-11-01", "2026-11-13"),
    "Report-11_2026_1. QSC Form_1-13 Nov 26.xlsx",
  );
  assert.equal(
    qscReportFileName("2026-12-01", "2026-12-04"),
    "Report-12_2026_1. QSC Form_1-4 Dec 26.xlsx",
  );
  assert.equal(
    qscReportFileName("2026-08-01", "2026-08-14"),
    "Report-8_2026_1. QSC Form_1-14 Aug 26.xlsx",
  );
});

test("labels single days and ranges that cross a month or year", () => {
  assert.equal(qscReportFileName("2026-12-04", "2026-12-04"), "Report-12_2026_1. QSC Form_4 Dec 26.xlsx");
  assert.equal(qscReportFileName("2026-11-28", "2026-12-03"), "Report-11_2026_1. QSC Form_28 Nov-3 Dec 26.xlsx");
  assert.equal(qscReportFileName("2026-12-28", "2027-01-03"), "Report-12_2026_1. QSC Form_28 Dec 26-3 Jan 27.xlsx");
});

test("keeps the template's OM & AC rows and moves OM down when there are many Area Coaches", () => {
  assert.deepEqual(omAcLayout(9, 3), {
    acHeader: 3, acFirst: 4, acTotal: 13, omHeader: 18, omFirst: 19, omTotal: 22,
  });
  assert.deepEqual(omAcLayout(4, 2), {
    acHeader: 3, acFirst: 4, acTotal: 8, omHeader: 18, omFirst: 19, omTotal: 21,
  });
  const many = omAcLayout(13, 3);
  assert.equal(many.acTotal, 17);
  assert.equal(many.omHeader, 22);
  assert.equal(many.omTotal, 26);
});

test("explains why Score Audit Excel cannot be exported", () => {
  assert.match(auditExportBlocker("OM", 0, 138), /ยังไม่มีผลตรวจของ OM/);
  assert.match(auditExportBlocker("OM", 0, 138), /04 Report OM/);
  assert.doesNotMatch(auditExportBlocker("OM", 0, 138), /Organization/);
  assert.match(auditExportBlocker("QC", 0, 138), /ยังไม่มีผลตรวจของ QC/);
  assert.match(auditExportBlocker("OM+QC", 0, 138), /ยังไม่มีผลตรวจ/);
  assert.match(auditExportBlocker("QC", 12, 0), /03 Organization/);
  assert.equal(auditExportBlocker("OM", 5, 138), "");
  assert.equal(auditExportBlocker("OM+QC", 12, 138), "");
});

test("spots formulas that point at another workbook", () => {
  assert.equal(usesExternalWorkbook([`<c r="D5"><f>_xlfn.XLOOKUP(C:C,'[1]Data1.8.2026'!$D:$D,'[1]Data1.8.2026'!$G:$G)</f></c>`]), true);
  assert.equal(usesExternalWorkbook([`<c r="A1"><v>1</v></c>`, `<c r="B1"><f>SUM(A1:A3)</f></c>`]), false);
  assert.equal(usesExternalWorkbook([`<c r="A1" t="inlineStr"><is><t>[1] note</t></is></c>`]), false);
});
