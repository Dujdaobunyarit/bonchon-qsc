const MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];

const parts = (iso) => {
  const [y, m, d] = String(iso).slice(0, 10).split("-").map(Number);
  return { y, m, d };
};

/** Name of the Q.S.C. Report export, e.g. "Report-11_2026_1. QSC Form_1-13 Nov 26.xlsx". */
export function qscReportFileName(start, end) {
  const s = parts(start),
    e = parts(end),
    yy = (y) => String(y).slice(-2);
  let label;
  if (s.y === e.y && s.m === e.m)
    label = s.d === e.d
      ? `${s.d} ${MONTHS[s.m - 1]} ${yy(s.y)}`
      : `${s.d}-${e.d} ${MONTHS[s.m - 1]} ${yy(s.y)}`;
  else if (s.y === e.y)
    label = `${s.d} ${MONTHS[s.m - 1]}-${e.d} ${MONTHS[e.m - 1]} ${yy(e.y)}`;
  else
    label = `${s.d} ${MONTHS[s.m - 1]} ${yy(s.y)}-${e.d} ${MONTHS[e.m - 1]} ${yy(e.y)}`;
  return `Report-${s.m}_${s.y}_1. QSC Form_${label}.xlsx`;
}

/**
 * Row positions for the "OM & AC" sheet. Keeps the template's positions
 * (AC header on row 3, OM header on row 18) and pushes the OM table down
 * when there are more Area Coaches than the template has room for.
 */
export function omAcLayout(acCount, omCount) {
  const acHeader = 3,
    acFirst = acHeader + 1,
    acTotal = acFirst + Math.max(acCount, 1),
    omHeader = Math.max(18, acTotal + 5),
    omFirst = omHeader + 1,
    omTotal = omFirst + Math.max(omCount, 1);
  return { acHeader, acFirst, acTotal, omHeader, omFirst, omTotal };
}

/** Message shown instead of exporting Score Audit Excel, or "" when export can go ahead. */
export function auditExportBlocker(scope, auditCount, orgCount) {
  if (!auditCount) {
    if (scope === "OM")
      return "ยังไม่มีผลตรวจของ OM · กรุณาอัปโหลดไฟล์ในช่อง 04 Report OM ก่อน หรือเลือก QC / OM + QC";
    if (scope === "QC")
      return "ยังไม่มีผลตรวจของ QC · กรุณาอัปโหลดไฟล์ในช่อง 01 Report รวม QC + OM ก่อน";
    return "ยังไม่มีผลตรวจ · กรุณาอัปโหลดไฟล์ในช่อง 01 Report รวม QC + OM หรือ 04 Report OM ก่อน";
  }
  if (!orgCount) return "กรุณาอัปโหลดไฟล์ในช่อง 03 Organization ก่อน Export Excel";
  return "";
}

/** True when any cell formula points at an external workbook ([1], [2], …). */
export function usesExternalWorkbook(sheetXmls) {
  return sheetXmls.some((xml) => /<f\b[^>]*>[^<]*\[\d+\]/.test(xml));
}
