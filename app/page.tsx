"use client";
/* eslint-disable @typescript-eslint/no-explicit-any, @typescript-eslint/no-unused-vars, react-hooks/refs */
import { FormEvent, useEffect, useMemo, useRef, useState } from "react";
import * as XLSX from "xlsx";
import JSZip from "jszip";
import { formatReportDates } from "./qsc-date-format.js";
import { expandAcChartSlots } from "./qsc-ppt-layout.js";
import { applyOrganizationToReport } from "./qsc-org-export.js";
import { canonicalOm } from "./qsc-people.js";
import { restrictSectionsToMaster, restrictReportSource } from "./qsc-master.js";
import { combineReports, reportKind, splitReportByKind } from "./qsc-combined.js";
import { dateKey, dateVal, inDateRange } from "./qsc-dates";
import { monthlyScores, monthlyOmScores, monthlyCombinedScores, BASELINE_AS_OF } from "./qsc-monthly.js";
import { auditExportBlocker, omAcLayout, qscReportFileName, usesExternalWorkbook } from "./qsc-report-export.js";
import { checkSignedIn, listDatasets, loadDataset, loadSiteFile, saveDataset, saveFile, signIn, signOut, usesBuiltInLogin } from "./qsc-platform";
type Row = Record<string, unknown>;
type Audit = {
  storeId: string;
  store: string;
  date: Date;
  ac: string;
  om: string;
  a: number;
  b: number;
  c: number;
  score: number;
};
type Org = {
  storeId: string;
  code: string;
  store: string;
  type: string;
  ac: string;
  om: string;
  province: string;
};
type SectionFailure = {
  section: "A" | "B" | "C";
  question: string;
  storeId: string;
  store: string;
  date: Date;
};
type CommentColumn = {
  index: number;
  question: string;
  section: "A" | "B" | "C";
};
type CommentData = {
  headers: string[];
  rows: unknown[][];
  dateColumn: number;
  columns: CommentColumn[];
};
type CommentFinding = {
  q: string;
  count: number;
  insight: string;
  section: "A" | "B" | "C";
  comments: string[];
};
type ActionPlan = {
  id: string;
  storeId: string;
  store: string;
  issue: string;
  owner: string;
  due: string;
  status: "open" | "working" | "done";
};
function rankedPowerPointFindings(findings: CommentFinding[]) {
  const ranked = (section: "A" | "B" | "C") =>
    findings
      .filter((x) => x.section === section)
      .sort((a, b) => b.count - a.count || a.q.localeCompare(b.q));
  const a = ranked("A"),
    b = ranked("B"),
    c = ranked("C");
  return [a[0], a[1], b[0], c[0], c[1]];
}
const RED = "#e7192d",
  GREEN = "#16a05d",
  YELLOW = "#f5d000";
const norm = (v: unknown) => String(v ?? "").trim();
const key = (v: unknown) =>
  norm(v)
    .toLowerCase()
    .replace(/[^a-z0-9ก-๙]/g, "");
const storeKey = (v: unknown) =>
  (norm(v).match(/BC\d+/i)?.[0] || norm(v)).toUpperCase();
const num = (v: unknown) => {
  const n = Number(String(v ?? "").replace("%", ""));
  return Number.isFinite(n) ? (n <= 1 ? n * 100 : n) : 0;
};
const avg = (xs: number[]) =>
  xs.length ? xs.reduce((a, b) => a + b, 0) / xs.length : 0;
const pct = (n: number) => `${n.toFixed(1)}%`;
const get = (r: Row, ...names: string[]) => {
  for (const n of names) {
    const k = Object.keys(r).find((x) => key(x) === key(n));
    if (k) return r[k];
  }
  return "";
};
async function book(file: File) {
  const source = await file.arrayBuffer();
  return {
    source,
    // Keep Excel dates as serial numbers. Converting them to JavaScript Date
    // inside SheetJS can move midnight records to the previous month because
    // of the browser timezone (for example 1 Sep became 31 Aug).
    workbook: XLSX.read(source, { type: "array", cellDates: false }),
  };
}
function rows(wb: XLSX.WorkBook, s: string, r: number) {
  if (!wb.Sheets[s]) throw Error(`ไม่พบชีต ${s}`);
  return XLSX.utils.sheet_to_json<Row>(wb.Sheets[s], { range: r, defval: "" });
}
function parseReport(wb: XLSX.WorkBook): Audit[] {
  const sheetName = wb.SheetNames.find(
      (name) => key(name) === key("1. QSC Form_Mar2026_ v.3.4_"),
    ),
    sheet = sheetName ? wb.Sheets[sheetName] : undefined;
  if (!sheet) throw Error("ไม่พบชีต 1. QSC Form_Mar2026_ v.3.4_");
  const matrix = XLSX.utils.sheet_to_json<unknown[]>(sheet, {
      header: 1,
      defval: "",
    }),
    headerIndex = matrix.findIndex(
      (row) =>
        row.some((value) => key(value) === key("Store Id")) &&
        row.some((value) => key(value) === key("Submit Date")) &&
        row.some((value) => key(value) === key("Form Score%")),
    );
  if (headerIndex < 0)
    throw Error("ไม่พบหัวตาราง Store Id, Submit Date และ Form Score% ในไฟล์ Report");
  const reportRows = XLSX.utils.sheet_to_json<Row>(sheet, {
    range: headerIndex,
    defval: "",
  });
  return reportRows
    .filter((r) => get(r, "Store Id"))
    .map((r) => ({
      storeId: storeKey(get(r, "Store Id")),
      store: norm(get(r, "Store Name")),
      date: dateVal(get(r, "Submit Date")),
      ac: norm(get(r, "Area Coach")),
      om: canonicalOm(get(r, "OM")),
      a: num(get(r, "SECTION A : คุณภาพอาหาร")),
      b: num(get(r, "SECTION B: พื้นที่บริการ และการบริการ")),
      c: num(get(r, "SECTION C: ความสะอาด และความปลอดภัย")),
      score: num(get(r, "Form Score%")),
    }))
    .filter((x) => x.date.getTime() > 0);
}
function parseSectionFailures(wb: XLSX.WorkBook): SectionFailure[] {
  restrictSectionsToMaster(wb);
  const configs: ["A" | "B" | "C", string][] = [
      ["A", "SECTION A _ คุณภาพอาหาร"],
      ["B", "SECTION B_ พื้นที่บริการ และกา"],
      ["C", "SECTION C_ ความสะอาด และความปล"],
    ],
    out: SectionFailure[] = [];
  configs.forEach(([section, sheet]) => {
    if (!wb.Sheets[sheet]) return;
    const matrix = XLSX.utils.sheet_to_json<unknown[]>(wb.Sheets[sheet], {
        header: 1,
        defval: "",
      }),
      headerIndex = matrix.findIndex(
        (r) => r.some((v) => key(v) === key("Store Id")) && r.some((v) => key(v) === key("Submit Date")),
      );
    if (headerIndex < 1) return;
    const header = matrix[headerIndex],
      questions = matrix[headerIndex - 1] || [],
      column = (name: string) => header.findIndex((v) => key(v) === key(name)),
      storeIdColumn = column("Store Id"),
      storeColumn = column("Store Name"),
      dateColumn = column("Submit Date");
    matrix.slice(headerIndex + 1).forEach((r) => {
      const date = dateVal(r[dateColumn]),
        storeId = storeKey(r[storeIdColumn]),
        store = norm(r[storeColumn]);
      if (!storeId || date.getTime() <= 0) return;
      for (let i = 10; i < questions.length; i++) {
        const question = norm(questions[i]),
          value = r[i];
        if (
          /^\d+\.\d+\./.test(question) &&
          norm(value) !== "" &&
          Number(value) === 0
        ) {
          out.push({ section, question, storeId, store, date });
        }
      }
    });
  });
  return out;
}
function parseOrg(wb: XLSX.WorkBook): Org[] {
  const s =
    wb.SheetNames.find((n) => n.startsWith("Data")) || wb.SheetNames.at(-1)!;
  return rows(wb, s, 1)
    .filter((r) => get(r, "STORE"))
    .map((r) => ({
      storeId: storeKey(get(r, "STORE")),
      code: `BC${norm(get(r, "Code")).replace(/\D/g, "")}`,
      store: norm(get(r, "STORE")),
      type: norm(get(r, "Type")),
      ac: norm(get(r, "AC")),
      om: canonicalOm(get(r, "OM")),
      province: norm(get(r, "Province", "จังหวัด")),
    }));
}
function parseComments(wb: XLSX.WorkBook): CommentData {
  const m = XLSX.utils.sheet_to_json<unknown[]>(wb.Sheets[wb.SheetNames[0]], {
    header: 1,
    defval: "",
  }),
    headerIndex = m.findIndex(
      (r) => r.some((v) => key(v) === key("Submit Date")) || r.some((v) => key(v) === key("SubmitDate")),
    );
  if (headerIndex < 0) throw Error("ไม่พบคอลัมน์ Submit Date ในไฟล์ Comment");
  const headers = (m[headerIndex] || []).map(norm),
    sectionRow = m[headerIndex - 1] || [],
    dateColumn = headers.findIndex(
      (v) => key(v) === key("Submit Date") || key(v) === key("SubmitDate"),
    ),
    columns: CommentColumn[] = [];
  let current: "A" | "B" | "C" | null = null;
  headers.forEach((question, index) => {
    const sectionLabel = norm(sectionRow[index]).toUpperCase();
    if (/SECTION\s*A/.test(sectionLabel)) current = "A";
    if (/SECTION\s*B/.test(sectionLabel)) current = "B";
    if (/SECTION\s*C/.test(sectionLabel)) current = "C";
    if (current && /^\d+\.\d+\./.test(question))
      columns.push({ index, question, section: current });
  });
  return { headers, rows: m.slice(headerIndex + 1), dateColumn, columns };
}
function insight(cs: string[]) {
  const t = cs.join(" ");
  const g: [RegExp, string][] = [
    [/P\.?U\.?D/i, "ส่วนใหญ่เกี่ยวกับการเขียนหรือควบคุม P.U.D. ไม่ถูกต้อง"],
    [/หมดอายุ/i, "ส่วนใหญ่พบสินค้าหมดอายุหรือยืนยันวันหมดอายุไม่ได้"],
    [
      /ไม่สะอาด|คราบ|ฝุ่น|สกปรก/i,
      "ส่วนใหญ่เกี่ยวข้องกับคราบสะสมและการทำความสะอาด",
    ],
    [/จับเวลา|นาที|เวลา/i, "ส่วนใหญ่พบการควบคุมเวลาไม่เป็นไปตามมาตรฐาน"],
    [/ลูกค้า|Rider|ไหว้/i, "ส่วนใหญ่เกี่ยวข้องกับขั้นตอนบริการและการสื่อสาร"],
    [/ชำรุด|เสีย|แตก/i, "ส่วนใหญ่พบอุปกรณ์ชำรุดหรือไม่พร้อมใช้งาน"],
  ];
  return (
    g.sort(
      (a, b) => (t.match(b[0]) || []).length - (t.match(a[0]) || []).length,
    )[0]?.[1] || "ควรตรวจรายละเอียดรายสาขาเพิ่มเติม"
  );
}
function commentDetail(cs: string[]) {
  const cleaned = cs
      .map((x) => x.replace(/\s+/g, " ").trim())
      .filter(Boolean),
    counts = new Map<string, { text: string; count: number }>();
  cleaned.forEach((text) => {
    const k = key(text), old = counts.get(k);
    counts.set(k, { text: old?.text || text, count: (old?.count || 0) + 1 });
  });
  const examples = [...counts.values()]
    .sort((a, b) => b.count - a.count || a.text.localeCompare(b.text))
    .slice(0, 2)
    .map((x) => `• ${x.text.slice(0, 150)}${x.text.length > 150 ? "…" : ""}${x.count > 1 ? ` (${x.count} ร้าน)` : ""}`);
  return cleaned.length
    ? [`สรุป: ${insight(cleaned)}`, ...examples].join("\n")
    : "ไม่พบรายละเอียดในไฟล์ Comment";
}
function donutSvg(parts: { value: number; color: string }[], center: string) {
  const total = Math.max(
    1,
    parts.reduce((s, p) => s + p.value, 0),
  );
  let off = 0;
  const circles = parts
    .map((p) => {
      const len = (p.value / total) * 100;
      const x = `<circle cx="60" cy="60" r="44" fill="none" stroke="${p.color}" stroke-width="18" pathLength="100" stroke-dasharray="${len} ${100 - len}" stroke-dashoffset="${-off}"/>`;
      off += len;
      return x;
    })
    .join("");
  return `data:image/svg+xml;charset=utf-8,${encodeURIComponent(`<svg xmlns="http://www.w3.org/2000/svg" width="120" height="120"><g transform="rotate(-90 60 60)">${circles}</g><circle cx="60" cy="60" r="31" fill="white"/><text x="60" y="58" text-anchor="middle" font-family="Arial" font-weight="700" font-size="18">${center}</text><text x="60" y="73" text-anchor="middle" font-family="Arial" font-size="8" fill="#777">stores</text></svg>`)}`;
}
const xmlEsc = (s: string) =>
  s.replace(
    /[&<>"']/g,
    (c) =>
      ({
        "&": "&amp;",
        "<": "&lt;",
        ">": "&gt;",
        '"': "&quot;",
        "'": "&apos;",
      })[c]!,
  );
function applyExportFonts(xml: string) {
  const setTypeface = (tag: string, typeface: string) =>
    /\stypeface="[^"]*"/.test(tag)
      ? tag.replace(/\stypeface="[^"]*"/, ` typeface="${typeface}"`)
      : tag.replace(/\/>$/, ` typeface="${typeface}"/>`);
  return xml
    .replace(/<a:latin\b[^>]*\/>/g, (tag) => setTypeface(tag, "Aptos (Body)"))
    .replace(/<a:ea\b[^>]*\/>/g, (tag) => setTypeface(tag, "Browallia New"))
    .replace(/<a:cs\b[^>]*\/>/g, (tag) => setTypeface(tag, "Browallia New"))
    .replace(/<a:font\b[^>]*script="Thai"[^>]*\/>/g, (tag) =>
      setTypeface(tag, "Browallia New"),
    );
}
function setShapeText(xml: string, id: string, value: string) {
  const doc = new DOMParser().parseFromString(xml, "application/xml"),
    nodes = [...doc.getElementsByTagName("p:cNvPr")],
    marker = nodes.find((n) => n.getAttribute("id") === id);
  if (!marker) return xml;
  let box: Element | null = marker.parentElement;
  while (box && !["p:sp", "p:graphicFrame"].includes(box.tagName))
    box = box.parentElement;
  if (!box) return xml;
  const ts = [...box.getElementsByTagName("a:t")];
  if (ts[0]) ts[0].textContent = value;
  ts.slice(1).forEach((t) => (t.textContent = ""));
  return new XMLSerializer().serializeToString(doc);
}
function setTable(xml: string, id: string, cells: string[]) {
  const doc = new DOMParser().parseFromString(xml, "application/xml"),
    marker = [...doc.getElementsByTagName("p:cNvPr")].find(
      (n) => n.getAttribute("id") === id,
    );
  let box: Element | null = marker?.parentElement || null;
  while (box && box.tagName !== "p:graphicFrame") box = box.parentElement;
  if (!box || !box.getElementsByTagName("a:tbl").length) {
    box =
      [...doc.getElementsByTagName("p:graphicFrame")].find(
        (frame) => frame.getElementsByTagName("a:tbl").length > 0,
      ) || null;
  }
  if (!box) return xml;
  [...box.getElementsByTagName("a:tc")].forEach((tc, i) => {
    [...tc.getElementsByTagName("a:rPr"),...tc.getElementsByTagName("a:defRPr"),...tc.getElementsByTagName("a:endParaRPr")].forEach(p=>p.setAttribute("sz",i<3?"1400":"1200"));
    [...tc.getElementsByTagName("a:tcPr")].forEach(p=>{p.setAttribute("marT","30000");p.setAttribute("marB","30000");});
    const ts = [...tc.getElementsByTagName("a:t")];
    if (ts[0]) ts[0].textContent = cells[i] || "";
    ts.slice(1).forEach((t) => (t.textContent = ""));
  });
  return new XMLSerializer().serializeToString(doc);
}
function setChartXml(
  xml: string,
  title: string,
  cats: string[],
  vals: number[],
  formatCode = "0",
  colorByThreshold = false,
  pointColors: string[] = [],
) {
  const points = (xs: (string | number)[]) =>
    xs
      .map((v, i) => `<c:pt idx="${i}"><c:v>${xmlEsc(String(v))}</c:v></c:pt>`)
      .join("");
  const str = `<c:strCache><c:ptCount val="${cats.length}"/>${points(cats)}</c:strCache>`,
    numc = `<c:numCache><c:formatCode>${formatCode}</c:formatCode><c:ptCount val="${vals.length}"/>${points(vals)}</c:numCache>`;
  xml = xml
    // Update the category/value caches, not the series-name cache. Pivot-chart
    // templates contain a strCache in c:tx before the actual category cache.
    .replace(
      /(<c:cat>[\s\S]*?<c:strRef>[\s\S]*?)<c:strCache>[\s\S]*?<\/c:strCache>/,
      `$1${str}`,
    )
    .replace(
      /(<c:val>[\s\S]*?<c:numRef>[\s\S]*?)<c:numCache>[\s\S]*?<\/c:numCache>/,
      `$1${numc}`,
    )
    .replace(
      /<c:numFmt\s+formatCode="[^"]*"([^>]*)\/>/g,
      `<c:numFmt formatCode="${formatCode}"$1/>`,
    )
    .replace(/<c:externalData[\s\S]*?<\/c:externalData>/g, "");
  const a = xml.indexOf("<c:title>"),
    b = xml.indexOf("</c:title>", a);
  if (a >= 0 && b > a) {
    let first = true;
    const block = xml.slice(a, b + 10).replace(/<a:t>[\s\S]*?<\/a:t>/g, () => {
      if (first) {
        first = false;
        return `<a:t>${xmlEsc(title)}</a:t>`;
      }
      return "<a:t></a:t>";
    });
    xml = xml.slice(0, a) + block + xml.slice(b + 10);
  }
  if (colorByThreshold) {
    const serStart = xml.indexOf("<c:ser>"),
      serEnd = xml.indexOf("</c:ser>", serStart);
    if (serStart >= 0 && serEnd > serStart) {
      const dataPoints = vals
        .map((value, index) => {
          const color = value >= 0.85 ? "4EA72E" : "FF0000";
          return `<c:dPt><c:idx val="${index}"/><c:invertIfNegative val="0"/><c:bubble3D val="0"/><c:spPr><a:solidFill><a:srgbClr val="${color}"/></a:solidFill><a:ln><a:noFill/></a:ln><a:effectLst/></c:spPr></c:dPt>`;
        })
        .join("");
      let series = xml
        .slice(serStart, serEnd + 8)
        .replace(/<c:dPt>[\s\S]*?<\/c:dPt>/g, "");
      series = series.replace(
        /<c:invertIfNegative[^>]*\/>/,
        (match) => match + dataPoints,
      );
      xml = xml.slice(0, serStart) + series + xml.slice(serEnd + 8);
    }
  } else if (pointColors.length) {
    // Convert the template's pivot formatting to explicit point formatting.
    // Otherwise PowerPoint may reuse the pivot palette and render multiple
    // categories red even when the cached values/categories are correct.
    xml = xml
      .replace(/<c:pivotSource>[\s\S]*?<\/c:pivotSource>/g, "")
      .replace(/<c:pivotFmts>[\s\S]*?<\/c:pivotFmts>/g, "")
      .replace(/<c:varyColors[^>]*\/>/g, '<c:varyColors val="1"/>');
    const serStart = xml.indexOf("<c:ser>"),
      serEnd = xml.indexOf("</c:ser>", serStart);
    if (serStart >= 0 && serEnd > serStart) {
      const dataPoints = pointColors
        .map((color, index) => {
          return `<c:dPt><c:idx val="${index}"/><c:invertIfNegative val="0"/><c:bubble3D val="0"/><c:spPr><a:solidFill><a:srgbClr val="${color}"/></a:solidFill><a:ln><a:noFill/></a:ln><a:effectLst/></c:spPr></c:dPt>`;
        })
        .join("");
      let series = xml
        .slice(serStart, serEnd + 8)
        .replace(/<c:dPt>[\s\S]*?<\/c:dPt>/g, "");
      const before = series;
      series = series.replace(/<c:invertIfNegative[^>]*\/>/, (match) =>
        match + dataPoints,
      );
      if (series === before) {
        series = series.replace(/<c:dLbls>/, `${dataPoints}<c:dLbls>`);
      }
      xml = xml.slice(0, serStart) + series + xml.slice(serEnd + 8);
    }
  }
  return xml;
}
type ExportArgs = {
  unique: Audit[];
  m: {
    a: number;
    b: number;
    c: number;
    score: number;
    pass: number;
    fail: number;
    ok: number;
    great: number;
  };
  findings: CommentFinding[];
  leaders: {
    name: string;
    stores: number;
    score: number;
    acs: {
      name: string;
      stores: number;
      score: number;
      pass: number;
      fail: number;
    }[];
  }[];
  start: string;
  end: string;
  total: number;
  setNotice: (s: string) => void;
};
async function exportTemplate(x: ExportArgs) {
  if (!x.unique.length) {
    x.setNotice("กรุณาอัปโหลด Report และเลือกช่วงวันที่ที่มีข้อมูล");
    return;
  }
  x.setNotice("กำลังใส่ข้อมูลลงใน PowerPoint Template…");
  const zip = await JSZip.loadAsync(
      await loadSiteFile("qsc-template.pptx"),
    ),
    powerPointFindings = rankedPowerPointFindings(x.findings),
    dateLabel = `${x.start.split("-").reverse().join("/")} – ${x.end.split("-").reverse().join("/")}`,
    dateUpper = `${x.start.slice(8,10)}/${x.start.slice(5,7)}–${x.end.slice(8,10)}/${x.end.slice(5,7)}/${x.end.slice(0,4)}`;
  const read = async (p: string) => zip.file(p)?.async("string") || "";
  const write = (p: string, s: string) => zip.file(p, s);
  for (let i = 1; i <= 10; i++) {
    const p = `ppt/slides/slide${i}.xml`;
    let xml = await read(p);
    if (!xml) continue;
    if (i === 1) xml = setShapeText(xml, "2", `Q.S.C.\n${dateUpper}`);
    if (i === 2) {
      xml = setShapeText(xml, "24", `Q.S.C. MTD ${dateUpper}`);
      xml = setShapeText(
        xml,
        "14",
        `QC + OM\n${dateLabel} = ${x.unique.length} Stores`,
      );
      const cells = [
        "หัวข้อ",
        "จำนวน",
        "รายละเอียด",
        ...Array.from({ length: 5 }, (_, n) => {
          const f = powerPointFindings[n];
          return f
            ? [f.q, String(f.count), f.insight]
            : ["-", "0", "ไม่พบข้อมูล"];
        }).flat(),
      ];
      xml = setTable(xml, "6", cells);
    }
    if (i === 3) {
      xml = setShapeText(xml, "3", `Q.S.C. [${dateUpper}]`);
      xml = setShapeText(xml, "14", `${x.total} Store`);
      xml = setShapeText(xml, "8", `${x.unique.length} Store`);
    }
    if (i >= 4 && i <= 9)
      xml = setShapeText(xml, "2", `Q.S.C. for OM / AC [${dateUpper}]`);
    write(p, xml);
  }
  const chart = async (
    n: number,
    title: string,
    cats: string[],
    vals: number[],
    formatCode = "0",
    colorByThreshold = false,
    pointColors: string[] = [],
  ) => {
    const p = `ppt/charts/chart${n}.xml`;
    write(
      p,
      setChartXml(
        await read(p),
        title,
        cats,
        vals,
        formatCode,
        colorByThreshold,
        pointColors,
      ),
    );
  };
  await chart(
    1,
    `% Q.S.C. as of ${dateLabel}`,
    ["Total", "Product", "Service", "Cleanliness"],
    [x.m.score / 100, x.m.a / 100, x.m.b / 100, x.m.c / 100],
    "0.00%",
  );
  await chart(
    2,
    `Pass Number of Store as of ${dateLabel}`,
    ["Pass", "Fail"],
    [x.m.pass, x.m.fail],
  );
  await chart(
    3,
    "สัดส่วนการตรวจ",
    ["เข้าตรวจ", "ไม่ได้เข้าตรวจ"],
    [x.unique.length, Math.max(0, x.total - x.unique.length)],
  );
  await chart(
    4,
    "สัดส่วนคะแนน",
    ["ตก", "ผ่าน", "ดีมาก"],
    [x.m.fail, x.m.ok, x.m.great],
    "0",
    false,
    ["FF0000", "FFFF00", "00B050"],
  );
  if (x.leaders.length > 3) throw Error("พบ OM มากกว่า 3 กลุ่ม กรุณาตรวจชื่อ OM/Organization ก่อน Export เพื่อไม่ให้ข้อมูลหาย");
  const omOrder = ["narongchai", "kanjana", "matapon", "pattarawan"],
    ordered = [...x.leaders].sort((a, b) => {
      const ai = omOrder.findIndex((k) => a.name.toLowerCase().includes(k)),
        bi = omOrder.findIndex((k) => b.name.toLowerCase().includes(k));
      return (ai < 0 ? 99 : ai) - (bi < 0 ? 99 : bi);
    }),
    groups = [
      { bar: [5, 6, 7, 8], pie: [11, 10, 12, 13] },
      { bar: [14, 15, 16, 17], pie: [19, 20, 21, 22] },
      { bar: [23, 24, 25, 26], pie: [27, 28, 29, 30] },
    ];
  for (let g = 0; g < 3; g++) {
    const om = ordered[g] || { name: "ไม่มีข้อมูลในช่วงวันที่เลือก", stores: 0, acs: [] },
      maps = groups[g];
    await expandAcChartSlots(zip, g, maps, om.acs.length);
    const all = x.unique.filter((r) => r.om === om.name),
      sections = (rs: Audit[]) => [
        avg(rs.map((r) => r.score)) / 100,
        avg(rs.map((r) => r.a)) / 100,
        avg(rs.map((r) => r.b)) / 100,
        avg(rs.map((r) => r.c)) / 100,
      ];
    await chart(
      maps.bar[0],
      `OM ${om.name}`,
      ["Total", "P", "S", "C"],
      sections(all),
      "0.00%",
      true,
    );
    await chart(
      maps.pie[0],
      `${om.name} ${om.stores}`,
      ["ตก", "ผ่าน", "ดีมาก"],
      [
        all.filter((r) => r.score < 85).length,
        all.filter((r) => r.score >= 85 && r.score < 90).length,
        all.filter((r) => r.score >= 90).length,
      ],
      "0",
      false,
      ["FF0000", "FFFF00", "00B050"],
    );
    for (let j = 0; j < Math.max(3, om.acs.length); j++) {
      const ac = om.acs[j],
        rs = ac ? all.filter((r) => r.ac === ac.name) : [];
      await chart(
        maps.bar[j + 1],
        ac ? `AC ${ac.name}` : "AC -",
        ["Total", "P", "S", "C"],
        ac ? sections(rs) : [0, 0, 0, 0],
        "0.00%",
        true,
      );
      await chart(
        maps.pie[j + 1],
        ac ? `${ac.name} ${ac.stores}` : "AC -",
        ["ตก", "ผ่าน", "ดีมาก"],
        ac
          ? [
              ac.fail,
              ac.stores - ac.fail - rs.filter((r) => r.score >= 90).length,
              rs.filter((r) => r.score >= 90).length,
            ]
          : [0, 0, 0],
        "0",
        false,
        ["FF0000", "FFFF00", "00B050"],
      );
    }
  }
  await chart(9, "", [], []);
  await chart(18, "", [], []);
  const fontParts = Object.keys(zip.files).filter(
    (path) =>
      /^ppt\/(slides|charts|slideLayouts|slideMasters|theme)\//.test(path) &&
      path.endsWith(".xml"),
  );
  for (const path of fontParts) {
    const xml = await read(path);
    if (xml) write(path, applyExportFonts(xml));
  }
  const blob = await zip.generateAsync({
      type: "blob",
      mimeType:
        "application/vnd.openxmlformats-officedocument.presentationml.presentation",
      compression: "DEFLATE",
    });
  if (!(await saveFile(`Chart Summary Q.S.C. ${x.start}_${x.end}.pptx`, blob))) {
    x.setNotice("ยกเลิกการดาวน์โหลด PowerPoint");
    return;
  }
  x.setNotice("Export ด้วย PowerPoint Template สำเร็จ");
}

const colName = (n: number) => {
  let s = "";
  while (n) {
    n--;
    s = String.fromCharCode(65 + (n % 26)) + s;
    n = Math.floor(n / 26);
  }
  return s;
};

async function exportAuditExcel(
  audits: Audit[],
  org: Org[],
  setNotice: (s: string) => void,
  asOf: string,
  scope: "QC" | "OM" | "OM+QC" = "QC",
  qcOnly: Audit[] = audits,
  omOnly: Audit[] = [],
) {
  if (scope !== "OM" && asOf < BASELINE_AS_OF) throw Error(`ไฟล์สะสมมีข้อมูลถึง ${BASELINE_AS_OF} กรุณาเลือกวันสิ้นสุดตั้งแต่วันนี้ขึ้นไป`);
  const blocker = auditExportBlocker(scope, audits.length, org.length);
  if (blocker) {
    setNotice(blocker);
    return;
  }
  setNotice("กำลังอัปเดตไฟล์ Score Audit Accumulate…");
  const source = await loadSiteFile("score-audit-template.xlsx");
  const sourceBook = XLSX.read(source, { type: "array", cellDates: true }),
    sourceRows = XLSX.utils.sheet_to_json<unknown[]>(
      sourceBook.Sheets["Q.S.C.2026"],
      { header: 1, defval: "" },
    ),
    templateRow = new Map<string, number>();
  sourceRows.forEach((r, i) => {
    const k = storeKey(r[5] || r[4]);
    if (/^BC\d+$/.test(k)) templateRow.set(k, i + 1);
  });
  const exportOrgMap = new Map(org.map((o) => [o.storeId, o]));
  sourceRows.forEach((r) => {
    const store = norm(r[4]);
    if (!/^BC\d+$/.test(storeKey(r[5]))) return;
    const storeId = storeKey(r[5] || store);
    if (!storeId || exportOrgMap.has(storeId)) return;
    exportOrgMap.set(storeId, {
      storeId,
      code: norm(r[5]) || storeId,
      store,
      type: norm(r[6]) || "RBD",
      ac: norm(r[2]),
      om: canonicalOm(r[1]),
      province: "",
    });
  });
  audits.forEach((audit) => {
    if (exportOrgMap.has(audit.storeId)) return;
    exportOrgMap.set(audit.storeId, {
      storeId: audit.storeId,
      code: audit.storeId,
      store: audit.store,
      type: "RBD",
      ac: audit.ac,
      om: canonicalOm(audit.om),
      province: "",
    });
  });
  const exportOrgs = [...exportOrgMap.values()];

  const scores = scope === "OM+QC" ? monthlyCombinedScores(sourceRows, qcOnly, omOnly, asOf) : scope === "QC" ? monthlyScores(sourceRows, audits, asOf) : monthlyOmScores(audits, asOf);
  const zip = await JSZip.loadAsync(source);
  const workbookDoc = new DOMParser().parseFromString(await zip.file("xl/workbook.xml")!.async("string"), "application/xml");
  const relationships = new DOMParser().parseFromString(await zip.file("xl/_rels/workbook.xml.rels")!.async("string"), "application/xml");
  const targetSheet = [...workbookDoc.getElementsByTagName("sheet")].find(s => s.getAttribute("name") === "Q.S.C.2026");
  const relationId = targetSheet?.getAttribute("r:id");
  const target = [...relationships.getElementsByTagName("Relationship")].find(r => r.getAttribute("Id") === relationId)?.getAttribute("Target");
  if (!target) throw Error("ไม่พบชีต Q.S.C.2026 สำหรับ Export");
  const path = target.startsWith("/") ? target.slice(1) : `xl/${target}`,

    xml = await zip.file(path)!.async("string"),
    doc = new DOMParser().parseFromString(xml, "application/xml"),
    ns = doc.documentElement.namespaceURI ||
      "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    sheetData = doc.getElementsByTagName("sheetData")[0],
    original = [...sheetData.getElementsByTagName("row")],
    byRow = new Map(
      original.map((r) => [Number(r.getAttribute("r")), r] as const),
    ),
    base = byRow.get(2)!;

  const cell = (row: Element, col: number) => {
    const letter = colName(col);
    let c = [...row.getElementsByTagName("c")].find(
      (x) => x.getAttribute("r")?.replace(/\d+/g, "") === letter,
    );
    if (!c) {
      c = doc.createElementNS(ns, "c");
      row.appendChild(c);
    }
    c.setAttribute("r", `${letter}${row.getAttribute("r")}`);
    return c;
  };
  const clearCell = (c: Element) => {
    c.removeAttribute("t");
    while (c.firstChild) c.removeChild(c.firstChild);
  };
  const setCell = (
    row: Element,
    col: number,
    value: string | number | null,
    formula?: string,
  ) => {
    const c = cell(row, col);
    clearCell(c);
    if (formula) {
      const f = doc.createElementNS(ns, "f");
      f.textContent = formula;
      c.appendChild(f);
      if (typeof value === "number") {
        const v = doc.createElementNS(ns, "v");
        v.textContent = String(value);
        c.appendChild(v);
      }
    } else if (typeof value === "number") {
      const v = doc.createElementNS(ns, "v");
      v.textContent = String(value);
      c.appendChild(v);
    } else if (value) {
      c.setAttribute("t", "inlineStr");
      const is = doc.createElementNS(ns, "is"),
        t = doc.createElementNS(ns, "t");
      t.setAttributeNS(
        "http://www.w3.org/XML/1998/namespace",
        "xml:space",
        "preserve",
      );
      t.textContent = value;
      is.appendChild(t);
      c.appendChild(is);
    }
  };
  const moveRow = (row: Element, n: number) => {
    row.setAttribute("r", String(n));
    [...row.getElementsByTagName("c")].forEach((c) => {
      const letter = c.getAttribute("r")?.replace(/\d+/g, "") || "A";
      c.setAttribute("r", `${letter}${n}`);
    });
  };

  const output: Element[] = [byRow.get(1)!.cloneNode(true) as Element];
  exportOrgs.forEach((o, i) => {
    const oldRowNo = templateRow.get(o.storeId),
      row = (oldRowNo ? byRow.get(oldRowNo) : base)!.cloneNode(
        true,
      ) as Element,
      rowNo = i + 2;
    moveRow(row, rowNo);
    if (!oldRowNo) for (let c = 8; c <= 20; c++) setCell(row, c, null);
    setCell(row, 1, i + 1);
    setCell(row, 2, o.om);
    setCell(row, 3, o.ac);
    if (!oldRowNo) setCell(row, 4, null);
    setCell(row, 5, o.store);
    setCell(row, 6, o.code);
    setCell(row, 7, o.type || "RBD");
    for (let month = 1; month <= 12; month++) {
      const score = scores.get(`${o.storeId}-${month}`);
      setCell(row, 7 + month, score === undefined ? null : score);
    }
    output.push(row);
  });

  const dataEnd = exportOrgs.length + 1,
    summaryStart = dataEnd + 1;
  ["Avg.", "Passed", "Failed", "Total", "% Pass"].forEach((label, i) => {
    const row = byRow.get(sourceRows.findIndex(r => norm(r[6]) === label) + 1)!.cloneNode(true) as Element,
      rowNo = summaryStart + i;
    moveRow(row, rowNo);
    for (let c = 1; c <= 20; c++) setCell(row, c, null);
    setCell(row, 7, label);
    for (let c = 8; c <= 19; c++) {
      const letter = colName(c),
        formula =
          i === 0
            ? `IFERROR(AVERAGE(${letter}2:${letter}${dataEnd}),0)`
            : i === 1
              ? `COUNTIF(${letter}2:${letter}${dataEnd},\">=85%\")`
              : i === 2
                ? `COUNT(${letter}2:${letter}${dataEnd})-${letter}${summaryStart + 1}`
                : i === 3
                  ? `SUM(${letter}${summaryStart + 1}:${letter}${summaryStart + 2})`
                  : `IFERROR(${letter}${summaryStart + 1}/${letter}${summaryStart + 3},0)`;
      const values = output.slice(1, dataEnd).map(r => cell(r, c)).map(c => Number(c.getElementsByTagName("v")[0]?.textContent ?? NaN)).filter(Number.isFinite);
      const passed = values.filter(v => v >= 0.85).length;
      const cached = i === 0 ? (values.length ? values.reduce((a,b) => a+b,0)/values.length : 0) : i === 1 ? passed : i === 2 ? values.length-passed : i === 3 ? values.length : (values.length ? passed/values.length : 0);
      setCell(row, c, cached, formula);
    }
    output.push(row);
  });
  for (const row of output) {
    const cells = [...row.getElementsByTagName("c")];
    cells.sort((a,b) => XLSX.utils.decode_cell(a.getAttribute("r")!).c - XLSX.utils.decode_cell(b.getAttribute("r")!).c);
    for (const c of cells) row.appendChild(c);
  }
  sheetData.replaceChildren(...output);
  const dimension = doc.getElementsByTagName("dimension")[0];
  dimension?.setAttribute("ref", `A1:T${summaryStart + 4}`);
  [...doc.getElementsByTagName("autoFilter")].forEach((x) =>
    x.setAttribute("ref", `A1:T${dataEnd}`),
  );
  // Keep conditional formatting on store rows only. The template's original
  // summary was lower down; after shortening the store list those old ranges
  // can overlap the new Failed row and override its red fill with green.
  [...doc.getElementsByTagName("conditionalFormatting")].forEach((cf) => {
    const clipped = (cf.getAttribute("sqref") || "")
      .split(/\s+/)
      .map((ref) => {
        const m = ref.match(/^\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$/);
        if (!m) return ref;
        const startRow = Number(m[2]),
          endRow = Number(m[4] || m[2]);
        if (startRow > dataEnd) return "";
        const end = Math.min(endRow, dataEnd),
          start = `${m[1]}${startRow}`;
        return m[3] || end !== startRow ? `${start}:${m[3] || m[1]}${end}` : start;
      })
      .filter(Boolean)
      .join(" ");
    if (clipped) cf.setAttribute("sqref", clipped);
    else cf.parentNode?.removeChild(cf);
  });
  for (let month = 1; month <= 12; month++) {
    const expected = [...scores.keys()].filter(k => k.endsWith(`-${month}`)).length;
    
    const actual = output.slice(1, dataEnd).filter(r => cell(r, 7 + month).getElementsByTagName("v").length).length;
    if (actual !== expected) throw Error(`เดือน ${month}: Export ได้ ${actual} ร้าน แต่ข้อมูลสะสมที่รวมแล้วมี ${expected} ร้าน`);
  }
  zip.file(path, new XMLSerializer().serializeToString(doc));

  zip.remove("xl/calcChain.xml");
  const relPath = "xl/_rels/workbook.xml.rels",
    typesPath = "[Content_Types].xml",
    workbookPath = "xl/workbook.xml";
  zip.file(
    relPath,
    (await zip.file(relPath)!.async("string")).replace(
      /<Relationship[^>]+calcChain[^>]+\/>/g,
      "",
    ),
  );
  zip.file(
    typesPath,
    (await zip.file(typesPath)!.async("string")).replace(
      /<Override[^>]+calcChain[^>]+\/>/g,
      "",
    ),
  );
  let workbookXml = await zip.file(workbookPath)!.async("string");
  workbookXml = /<calcPr\b/.test(workbookXml)
    ? workbookXml.replace(
        /<calcPr\b[^>]*\/>/,
        '<calcPr calcMode="auto" fullCalcOnLoad="1" forceFullCalc="1"/>',
      )
    : workbookXml.replace(
        /<\/workbook>/,
        '<calcPr calcMode="auto" fullCalcOnLoad="1" forceFullCalc="1"/></workbook>',
      );
  workbookXml = workbookXml.replace(
    /('Q\.S\.C\.2026'!\$A\$1:\$T\$)\d+/,
    `$1${dataEnd}`,
  );
  zip.file(workbookPath, workbookXml);

  const blob = await zip.generateAsync({
      type: "blob",
      mimeType:
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      compression: "DEFLATE",
    }),
    latestDate = asOf;
  if (!(await saveFile(`Score_Audit_Accumulate_${scope}_as_of_${latestDate}.xlsx`, blob))) {
    setNotice("ยกเลิกการดาวน์โหลด Excel");
    return;
  }
  setNotice(
    `Export Excel สำเร็จ · ${exportOrgs.length} ร้าน (รวม MQT, NIM) · อัปเดต ${scores.size} คะแนนสะสม ${scope} · ${scope !== "OM" ? `เก็บฐานที่ยืนยันถึง ${BASELINE_AS_OF}` : "จาก Report OM ที่บันทึกไว้"}`,
  );
}

async function cleanReportTemplateMetadata(zip: JSZip) {
  // The template still links to the August 2026 Organization file on OneDrive.
  // Drop that link unless a copied sheet really has a formula that needs it.
  const sheetXmls = await Promise.all(
      Object.keys(zip.files)
        .filter((path) => /^xl\/worksheets\/sheet\d+\.xml$/.test(path))
        .map((path) => zip.file(path)!.async("string")),
    ),
    keepExternal = usesExternalWorkbook(sheetXmls),
    discarded = keepExternal
      ? /(?:calcChain|pivotTables|pivotCache)/i
      : /(?:calcChain|pivotTables|pivotCache|externalLink)/i,
    discardedElements = keepExternal
      ? ["pivotCaches", "pivotTableParts", "pivotTablePart"]
      : ["pivotCaches", "pivotTableParts", "pivotTablePart", "externalReferences"];
  for (const path of Object.keys(zip.files)) {
    if (discarded.test(path)) {
      zip.remove(path);
      continue;
    }
    if (!path.endsWith(".rels") && path !== "[Content_Types].xml" &&
        path !== "xl/workbook.xml" && !/^xl\/worksheets\/sheet\d+\.xml$/.test(path)) continue;
    const xml = await zip.file(path)?.async("string");
    if (!xml) continue;
    const doc = new DOMParser().parseFromString(xml, "application/xml");
    let changed = false;
    for (const node of [...doc.getElementsByTagName("*")]) {
      const reference = node.getAttribute("Target") || node.getAttribute("PartName") || "";
      if (discarded.test(reference) || discardedElements.includes(node.localName)) {
        node.remove();
        changed = true;
      }
    }
    if (changed) zip.file(path, new XMLSerializer().serializeToString(doc));
  }
}

async function exportDetailedQscReport(
  unique: Audit[],
  failures: SectionFailure[],
  commentSummary: Map<string, string>,
  org: Org[],
  reportSource: ArrayBuffer | null,
  start: string,
  end: string,
  setNotice: (s: string) => void,
) {
  if (!unique.length || !reportSource) {
    setNotice("กรุณาอัปโหลด Report และ Organization ก่อน Export Q.S.C. Report");
    return;
  }
  setNotice("กำลังสร้าง Excel Q.S.C. Report…");
  const startDate = new Date(`${start}T00:00:00`),
    endDate = new Date(`${end}T23:59:59`),
    selectedFailures = failures.filter(
      (x) => x.date >= startDate && x.date <= endDate,
    ),
    top = (section: "A" | "B" | "C") => {
      const grouped = new Map<string, SectionFailure[]>();
      selectedFailures
        .filter((x) => x.section === section)
        .forEach((x) => {
          const records = grouped.get(x.question) || [];
          records.push(x);
          grouped.set(x.question, records);
        });
      return [...grouped]
        .map(([question, records]) => {
          const stores = [
            ...new Map(
              records.map((x) => [x.storeId, { storeId: x.storeId, store: x.store }]),
            ).values(),
          ];
          return { question, records, stores, count: records.length };
        })
        .sort((a, b) => b.count - a.count || a.question.localeCompare(b.question))
        .slice(0, 5);
    },
    groupMetrics = (field: "ac" | "om") => {
      const groups = new Map<string, Audit[]>();
      unique.forEach((a) => {
        const name = a[field] || `ไม่พบ ${field.toUpperCase()}`,
          list = groups.get(name) || [];
        list.push(a);
        groups.set(name, list);
      });
      return [...groups]
        .map(([name, list]) => metrics(name, list))
        .sort((a, b) => a.name.localeCompare(b.name));
    },
    sum = (values: number[]) => values.reduce((total, value) => total + value, 0),
    metrics = (name: string, list: Audit[]) => ({
      name,
      a: avg(list.map((x) => x.a)) / 100,
      b: avg(list.map((x) => x.b)) / 100,
      c: avg(list.map((x) => x.c)) / 100,
      score: avg(list.map((x) => x.score)) / 100,
      sumA: sum(list.map((x) => x.a / 100)),
      sumB: sum(list.map((x) => x.b / 100)),
      sumC: sum(list.map((x) => x.c / 100)),
    }),
    overall = metrics("Grand Total", unique),
    acs = groupMetrics("ac"),
    oms = groupMetrics("om"),
    source = await loadSiteFile("qsc-report-template.xlsx"),
    zip = await JSZip.loadAsync(source),
    orgByStore = new Map(org.map((x) => [x.storeId, x]));

  const sourceZip = await JSZip.loadAsync(reportSource),
    sharedStringsXml = await sourceZip.file("xl/sharedStrings.xml")?.async("string"),
    sharedStrings = sharedStringsXml
      ? [
          ...new DOMParser()
            .parseFromString(sharedStringsXml, "application/xml")
            .getElementsByTagName("si"),
        ].map((si) =>
          [...si.getElementsByTagName("t")].map((t) => t.textContent || "").join(""),
        )
      : [],
    sourceWorkbookXml = await sourceZip.file("xl/workbook.xml")!.async("string"),
    sourceWorkbookRelsXml = await sourceZip
      .file("xl/_rels/workbook.xml.rels")!
      .async("string"),
    templateWorkbookXml = await zip.file("xl/workbook.xml")!.async("string"),
    templateWorkbookRelsXml = await zip
      .file("xl/_rels/workbook.xml.rels")!
      .async("string"),
    sourceWorkbookDoc = new DOMParser().parseFromString(
      sourceWorkbookXml,
      "application/xml",
    ),
    sourceWorkbookRelsDoc = new DOMParser().parseFromString(
      sourceWorkbookRelsXml,
      "application/xml",
    ),
    templateWorkbookDoc = new DOMParser().parseFromString(
      templateWorkbookXml,
      "application/xml",
    ),
    templateWorkbookRelsDoc = new DOMParser().parseFromString(
      templateWorkbookRelsXml,
      "application/xml",
    ),
    workbookSheetPaths = (workbookDoc: Document, relsDoc: Document) => {
      const targets = new Map(
        [...relsDoc.getElementsByTagName("Relationship")].map((rel) => [
          rel.getAttribute("Id") || "",
          rel.getAttribute("Target") || "",
        ]),
      );
      return new Map(
        [...workbookDoc.getElementsByTagName("sheet")].map((sheet) => {
          const relationshipId =
              sheet.getAttributeNS(
                "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
                "id",
              ) || sheet.getAttribute("r:id") || "",
            target = targets.get(relationshipId) || "",
            path = target.startsWith("/")
              ? target.slice(1)
              : target.startsWith("xl/")
                ? target
                : `xl/${target.replace(/^\.\//, "")}`;
          return [sheet.getAttribute("name") || "", path];
        }),
      );
    },
    sourceSheetPaths = workbookSheetPaths(
      sourceWorkbookDoc,
      sourceWorkbookRelsDoc,
    ),
    templateSheetPaths = workbookSheetPaths(
      templateWorkbookDoc,
      templateWorkbookRelsDoc,
    ),
    sheetPath = (paths: Map<string, string>, name: string) =>
      paths.get(name) ||
      [...paths].find(([candidate]) => key(candidate) === key(name))?.[1];

  const stylesDoc = new DOMParser().parseFromString(await zip.file("xl/styles.xml")!.async("string"), "application/xml");
  const xfs = stylesDoc.getElementsByTagName("cellXfs")[0];
  const dateStyle = xfs.children.length;
  const dateXf = xfs.children[0].cloneNode(true) as Element;
  dateXf.setAttribute("numFmtId", "14");dateXf.setAttribute("applyNumberFormat", "1");
  xfs.appendChild(dateXf);xfs.setAttribute("count",String(xfs.children.length));
  zip.file("xl/styles.xml",new XMLSerializer().serializeToString(stylesDoc));
  const syncSourceSheet = async (sheetName: string) => {
    const sourcePath = sheetPath(sourceSheetPaths, sheetName),
      targetPath = sheetPath(templateSheetPaths, sheetName),
      sourceFile = sourcePath ? sourceZip.file(sourcePath) : null;
    if (!sourceFile)
      throw Error(`ไม่พบชีต ${sheetName} ในไฟล์ Report ที่อัปโหลด`);
    if (!targetPath || !zip.file(targetPath))
      throw Error(`ไม่พบชีต ${sheetName} ใน Template สำหรับ Export`);
    const xml = await sourceFile.async("string"),
      doc = new DOMParser().parseFromString(xml, "application/xml"),
      ns =
        doc.documentElement.namespaceURI ||
        "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
      rows = [...doc.getElementsByTagName("row")];

    [...doc.getElementsByTagName("c")].forEach((cell) => {
      if (cell.getAttribute("t") !== "s") return;
      const index = Number(cell.getElementsByTagName("v")[0]?.textContent || -1),
        value = sharedStrings[index] || "";
      while (cell.firstChild) cell.removeChild(cell.firstChild);
      cell.setAttribute("t", "inlineStr");
      const inline = doc.createElementNS(ns, "is"),
        text = doc.createElementNS(ns, "t");
      text.setAttributeNS(
        "http://www.w3.org/XML/1998/namespace",
        "xml:space",
        "preserve",
      );
      text.textContent = value;
      inline.appendChild(text);
      cell.appendChild(inline);
    });

    const cellText = (cell?: Element) => {
        if (!cell) return "";
        return cell.getAttribute("t") === "inlineStr"
          ? [...cell.getElementsByTagName("t")]
              .map((t) => t.textContent || "")
              .join("")
          : cell.getElementsByTagName("v")[0]?.textContent || "";
      },
      headerRow = rows.find((row) =>
        [...row.getElementsByTagName("c")].some(
          (cell) => key(cellText(cell)) === key("Submit Date"),
        ),
      ),
      headerNumber = Number(headerRow?.getAttribute("r") || 0),
      dateCell = headerRow
        ? [...headerRow.getElementsByTagName("c")].find(
            (cell) => key(cellText(cell)) === key("Submit Date"),
          )
        : undefined,
      dateColumn = dateCell?.getAttribute("r")?.replace(/\d+/g, "") || "G",
      headerCells = headerRow ? [...headerRow.getElementsByTagName("c")] : [],
      storeIdColumn = headerCells
        .find((cell) => key(cellText(cell)) === key("Store Id"))
        ?.getAttribute("r")
        ?.replace(/\d+/g, ""),
      provinceColumn = headerCells
        .find((cell) => [key("Province"), key("จังหวัด")].includes(key(cellText(cell))))
        ?.getAttribute("r")
        ?.replace(/\d+/g, "");

    rows
      .filter((row) => Number(row.getAttribute("r")) > headerNumber)
      .forEach((row) => {
        const rowNumber = Number(row.getAttribute("r")),
          cell = [...row.getElementsByTagName("c")].find(
            (c) => c.getAttribute("r") === `${dateColumn}${rowNumber}`,
          ),
          raw = cellText(cell),
          numeric = Number(raw),
          parsed = Number.isFinite(numeric) && raw !== ""
            ? XLSX.SSF.parse_date_code(numeric)
            : null,
          date = parsed
            ? new Date(parsed.y, parsed.m - 1, parsed.d)
            : dateVal(raw);
        if (date < startDate || date > endDate) row.parentNode?.removeChild(row);
      });

    const dataRows = [...doc.getElementsByTagName("row")].filter(
      (row) => Number(row.getAttribute("r")) > headerNumber,
    );
    dataRows.forEach((row, index) => {
      const rowNumber = headerNumber + 1 + index;
      row.setAttribute("r", String(rowNumber));
      [...row.getElementsByTagName("c")].forEach((cell) => {
        const column = cell.getAttribute("r")?.replace(/\d+/g, "") || "";
        if (column) cell.setAttribute("r", `${column}${rowNumber}`);
        if (column === "A") {
          const value = cell.getElementsByTagName("v")[0];
          if (value && Number.isFinite(Number(value.textContent)))
            value.textContent = String(index + 1);
        }
      });
      if (storeIdColumn) {
        const cells = [...row.getElementsByTagName("c")];
        const storeCell = cells.find(c=>c.getAttribute("r") === `${storeIdColumn}${rowNumber}`);
        const organization = orgByStore.get(storeKey(cellText(storeCell)));
        for (const field of ["OM", "Area Coach"]) {
          const column = headerCells.find(c=>key(cellText(c))===key(field))?.getAttribute("r")?.replace(/\d+/g,"");
          const target = cells.find(c=>c.getAttribute("r")===`${column}${rowNumber}`);
          if (!target) continue;
          const value = field === "OM" ? canonicalOm(organization?.om) || canonicalOm(cellText(target)) : organization?.ac || cellText(target);
          target.replaceChildren();target.setAttribute("t","inlineStr");
          const inline=doc.createElementNS(ns,"is"), text=doc.createElementNS(ns,"t");text.textContent=value;inline.appendChild(text);target.appendChild(inline);
        }
      }
      if (storeIdColumn && provinceColumn) {
        const cells = [...row.getElementsByTagName("c")],
          storeCell = cells.find(
            (cell) => cell.getAttribute("r") === `${storeIdColumn}${rowNumber}`,
          ),
          provinceCell = cells.find(
            (cell) => cell.getAttribute("r") === `${provinceColumn}${rowNumber}`,
          ),
          province = orgByStore.get(storeKey(cellText(storeCell)))?.province;
        if (province && provinceCell) {
          while (provinceCell.firstChild) provinceCell.removeChild(provinceCell.firstChild);
          provinceCell.setAttribute("t", "inlineStr");
          const inline = doc.createElementNS(ns, "is"),
            text = doc.createElementNS(ns, "t");
          text.textContent = province;
          inline.appendChild(text);
          provinceCell.appendChild(inline);
        }
      }
    });

    const dateColumns = headerCells.filter(c => [key("Submit Date"),key("Sign Date")].includes(key(cellText(c)))).map(c=>c.getAttribute("r")?.replace(/\d+/g,""));
    dataRows.forEach(row => [...row.getElementsByTagName("c")].forEach(c => {
      const col=c.getAttribute("r")?.replace(/\d+/g,"");
      c.removeAttribute("s");
      if(dateColumns.includes(col) && c.getElementsByTagName("v").length)c.setAttribute("s",String(dateStyle));
    }));
    const remainingRows = [...doc.getElementsByTagName("row")],
      lastRow = Math.max(
        1,
        ...remainingRows.map((row) => Number(row.getAttribute("r") || 0)),
      ),
      dimension = doc.getElementsByTagName("dimension")[0];
    if (dimension) {
      const current = dimension.getAttribute("ref") || "A1:A1",
        lastColumn = current.split(":").at(-1)?.replace(/\d+/g, "") || "A";
      dimension.setAttribute("ref", `A1:${lastColumn}${lastRow}`);
    }
    zip.file(targetPath, new XMLSerializer().serializeToString(doc));
    const storeIds = new Set(
      dataRows
        .map((row) => {
          const rowNumber = Number(row.getAttribute("r")),
            cell = [...row.getElementsByTagName("c")].find(
              (item) => item.getAttribute("r") === `${storeIdColumn}${rowNumber}`,
            );
          return storeKey(cellText(cell));
        })
        .filter(Boolean),
    );
    return { rows: dataRows.length, storeIds };
  };

  const [mainSheet] = await Promise.all([
    syncSourceSheet("1. QSC Form_Mar2026_ v.3.4_"),
    syncSourceSheet("SECTION A _ คุณภาพอาหาร"),
    syncSourceSheet("SECTION B_ พื้นที่บริการ และกา"),
    syncSourceSheet("SECTION C_ ความสะอาด และความปล"),
  ]);
  if (mainSheet.storeIds.size !== unique.length)
    throw Error(
      `หยุด Export: พบ ${unique.length} ร้านบนหน้าจอ แต่ข้อมูลใน Excel มี ${mainSheet.storeIds.size} ร้าน กรุณาตรวจช่วงวันที่หรือไฟล์ต้นทาง`,
    );

  const editSheet = async (
    path: string,
    edit: (helpers: {
      doc: Document;
      ns: string;
      set: (
        row: number,
        col: number,
        value: string | number | null,
        style?: number,
      ) => void;
    }) => void,
  ) => {
    const xml = await zip.file(path)!.async("string"),
      doc = new DOMParser().parseFromString(xml, "application/xml"),
      ns =
        doc.documentElement.namespaceURI ||
        "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
      sheetData = doc.getElementsByTagName("sheetData")[0];
    const rowEl = (row: number) => {
        let r = [...sheetData.getElementsByTagName("row")].find(
          (x) => Number(x.getAttribute("r")) === row,
        );
        if (!r) {
          r = doc.createElementNS(ns, "row");
          r.setAttribute("r", String(row));
          // Excel needs rows in ascending order.
          const next = [...sheetData.getElementsByTagName("row")].find(
            (x) => Number(x.getAttribute("r")) > row,
          );
          if (next) sheetData.insertBefore(r, next);
          else sheetData.appendChild(r);
        }
        return r;
      },
      set = (
        row: number,
        col: number,
        value: string | number | null,
        style?: number,
      ) => {
        const r = rowEl(row),
          letter = colName(col);
        let c = [...r.getElementsByTagName("c")].find(
          (x) => x.getAttribute("r")?.replace(/\d+/g, "") === letter,
        );
        if (!c) {
          c = doc.createElementNS(ns, "c");
          const colNumber = (ref: string) =>
              ref
                .replace(/[^A-Z]/g, "")
                .split("")
                .reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0),
            next = [...r.getElementsByTagName("c")].find(
              (x) => colNumber(x.getAttribute("r") || "") > col,
            );
          if (next) r.insertBefore(c, next);
          else r.appendChild(c);
        }
        c.setAttribute("r", `${letter}${row}`);
        if (style !== undefined) c.setAttribute("s", String(style));
        c.removeAttribute("t");
        while (c.firstChild) c.removeChild(c.firstChild);
        if (typeof value === "number") {
          const v = doc.createElementNS(ns, "v");
          v.textContent = String(value);
          c.appendChild(v);
        } else if (value) {
          c.setAttribute("t", "inlineStr");
          const is = doc.createElementNS(ns, "is"),
            t = doc.createElementNS(ns, "t");
          t.setAttributeNS(
            "http://www.w3.org/XML/1998/namespace",
            "xml:space",
            "preserve",
          );
          t.textContent = value;
          is.appendChild(t);
          c.appendChild(is);
        }
      };
    edit({ doc, ns, set });
    zip.file(path, new XMLSerializer().serializeToString(doc));
  };

  const auditByStore = new Map(unique.map((x) => [x.storeId, x]));
  const detail = (
    section: "A" | "B" | "C",
    item?: {
      question: string;
      count: number;
      stores: { storeId: string; store: string }[];
    },
  ) => {
    if (!item)
      return `ไม่พบค่าเลข 0\nในหัวข้อ Section ${section} ตามช่วงวันที่เลือก\nจำนวน 0 ร้าน`;
    const comment = commentSummary.get(key(item.question));
    if (comment) return comment;
    const names = item.stores.slice(0, 6).map((x) => {
        const branch = x.store.replace(/^BC\d+-/i, "").trim();
        return `${x.storeId}-${branch.split("-")[0].trim()}`;
      }),
      more = item.count > names.length ? ` และอีก ${item.count - names.length} ร้าน` : "",
      most = (field: "om" | "ac") => {
        const counts = new Map<string, number>();
        item.stores.forEach((x) => {
          const name = auditByStore.get(x.storeId)?.[field] || "ไม่พบข้อมูล";
          counts.set(name, (counts.get(name) || 0) + 1);
        });
        return [...counts].sort((a, b) => b[1] - a[1])[0] || ["ไม่พบข้อมูล", 0];
      },
      [om, omCount] = most("om"),
      [ac, acCount] = most("ac");
    return `พบเลข 0 จำนวน ${item.count} ร้าน\nสาขา: ${names.join(", ")}${more}\nพบมากสุด: OM ${om} ${omCount} ร้าน / AC ${ac} ${acCount} ร้าน`;
  };

  await editSheet("xl/worksheets/sheet1.xml", ({ set }) => {
    (["A", "B", "C"] as const).forEach((section, s) => {
      const headerRow = 2 + s * 6,
        items = top(section);
      set(headerRow, 2, `หัวข้อ Part ${section}:`);
      set(headerRow, 3, "จำนวนที่ไม่ได้คะแนน");
      set(headerRow, 4, "รายละเอียด");
      for (let i = 0; i < 5; i++) {
        const item = items[i],
          row = headerRow + 1 + i;
        set(row, 2, item?.question || "-");
        set(row, 3, item?.count || 0);
        set(row, 4, detail(section, item));
      }
    });
  });

  const sheetFor = (name: string, fallback: string) =>
      sheetPath(templateSheetPaths, name) || fallback,
    clearRowsFrom = (doc: Document, firstRow: number) => {
      [...doc.getElementsByTagName("row")]
        .filter((row) => Number(row.getAttribute("r")) >= firstRow)
        .forEach((row) => row.parentNode?.removeChild(row));
    },
    sectionNames = [
      "SECTION A : คุณภาพอาหาร",
      "SECTION B: พื้นที่บริการ และการบริการ",
      "SECTION C: ความสะอาด และความปลอดภัย",
    ],
    layout = omAcLayout(acs.length, oms.length),
    pivotWidth = Math.max(acs.length, oms.length) + 1;

  await editSheet(sheetFor("OM & AC", "xl/worksheets/sheet3.xml"), ({ doc, ns, set }) => {
    // Rebuild the whole sheet from this export's data. The template still
    // carried old pivot values (August 2026) in rows 3–22 and hidden F–O.
    clearRowsFrom(doc, 1);
    const fillTable = (
      headerRow: number,
      groups: typeof acs,
      label: string,
    ) => {
      [label, "Average Section A", "Average Section B", "Average Section C", "Average Form Score%"].forEach(
        (v, i) => set(headerRow, i + 1, v, i === 0 ? 22 : 0),
      );
      [...groups, overall].forEach((g, i) => {
        const row = headerRow + 1 + i;
        set(row, 1, g.name, 23);
        [g.a, g.b, g.c, g.score].forEach((v, j) => set(row, j + 2, v, 24));
      });
    };
    // Same numbers turned sideways in the hidden columns F onward
    // (names across, Section A/B/C down), as the template had them.
    const fillSideways = (topRow: number, groups: typeof acs) => {
      [...groups, overall].forEach((g, i) => {
        const col = 6 + i,
          isTotal = i === groups.length;
        set(topRow, col, g.name, isTotal ? 25 : 23);
        [g.a, g.b, g.c].forEach((v, j) => set(topRow + 1 + j, col, v, isTotal ? 26 : 27));
      });
    };
    fillTable(layout.acHeader, acs, "Area Coach");
    fillTable(layout.omHeader, oms, "OM");
    fillSideways(layout.acHeader + 2, acs);
    fillSideways(layout.omHeader + 1, oms);

    const lastColumn = 5 + Math.max(pivotWidth, 10);
    [...doc.getElementsByTagName("col")]
      .filter((col) => col.getAttribute("hidden") === "1")
      .forEach((col) => col.setAttribute("max", String(lastColumn)));
    doc
      .getElementsByTagName("dimension")[0]
      ?.setAttribute(
        "ref",
        `A${layout.acHeader}:${colName(5 + pivotWidth)}${Math.max(layout.omTotal, layout.omHeader + 4)}`,
      );

    [...doc.getElementsByTagName("conditionalFormatting")].forEach((x) =>
      x.parentNode?.removeChild(x),
    );
    const cf = doc.createElementNS(ns, "conditionalFormatting");
    cf.setAttribute(
      "sqref",
      `E${layout.acFirst}:E${layout.acTotal} E${layout.omFirst}:E${layout.omTotal}`,
    );
    const addRule = (
      dxfId: string,
      priority: string,
      operator: string,
      formulaText: string,
    ) => {
      const rule = doc.createElementNS(ns, "cfRule"),
        formula = doc.createElementNS(ns, "formula");
      rule.setAttribute("type", "cellIs");
      rule.setAttribute("dxfId", dxfId);
      rule.setAttribute("priority", priority);
      rule.setAttribute("operator", operator);
      formula.textContent = formulaText;
      rule.appendChild(formula);
      cf.appendChild(rule);
    };
    addRule("0", "1", "greaterThanOrEqual", "0.85");
    addRule("1", "2", "lessThan", "0.85");
    const pageMargins = doc.getElementsByTagName("pageMargins")[0];
    pageMargins?.parentNode?.insertBefore(cf, pageMargins);
  });

  // Hidden helper sheets left over from the template's pivot tables.
  // Refill them with this export's OM figures instead of August 2026 values.
  const fillOmHelper = (kind: "Sum" | "Average") => ({ doc, set }: { doc: Document; set: (row: number, col: number, value: string | number | null, style?: number) => void }) => {
    clearRowsFrom(doc, 1);
    set(3, 1, "Row Labels", 22);
    sectionNames.forEach((name, i) => set(3, i + 2, `${kind} of ${name}`));
    [...oms, overall].forEach((g, i) => {
      const row = 4 + i,
        values = kind === "Sum" ? [g.sumA, g.sumB, g.sumC] : [g.a, g.b, g.c];
      set(row, 1, g.name, 23);
      values.forEach((v, j) => set(row, j + 2, v, kind === "Sum" ? 0 : 24));
    });
    doc.getElementsByTagName("dimension")[0]?.setAttribute("ref", `A3:D${4 + oms.length}`);
  };
  await editSheet(sheetFor("Sheet2", "xl/worksheets/sheet2.xml"), fillOmHelper("Sum"));
  await editSheet(sheetFor("Sheet3", "xl/worksheets/sheet4.xml"), fillOmHelper("Average"));

  await cleanReportTemplateMetadata(zip);
  const blob = await zip.generateAsync({
      type: "blob",
      mimeType:
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      compression: "DEFLATE",
    });
  if (!(await saveFile(qscReportFileName(start, end), blob))) {
    setNotice("ยกเลิกการดาวน์โหลด Q.S.C. Report");
    return;
  }
  setNotice(
    `Export Q.S.C. Report สำเร็จ · ${unique.length} ร้าน · ${acs.length} Area Coach · ${oms.length} OM`,
  );
}
export default function Home() {
  const [auth, setAuth] = useState<"checking" | "signedOut" | "signedIn">(
      usesBuiltInLogin ? "checking" : "signedIn",
    ),
    [error, setError] = useState("");

  useEffect(() => {
    // On Claude, access is controlled by who the page is shared with.
    if (!usesBuiltInLogin) return;
    checkSignedIn()
      .then((signedIn) => setAuth(signedIn ? "signedIn" : "signedOut"))
      .catch(() => setAuth("signedOut"));
    // The platform fires this when a saved sign-in has expired.
    const ended = () => setAuth("signedOut");
    window.addEventListener("qsc-signed-out", ended);
    return () => window.removeEventListener("qsc-signed-out", ended);
  }, []);

  const login = async (event: FormEvent<HTMLFormElement>) => {
    event.preventDefault();
    setError("");
    const form = new FormData(event.currentTarget);
    try {
      const message = await signIn(String(form.get("email") || ""), String(form.get("password") || ""));
      if (message) {
        setError(message);
        return;
      }
      setAuth("signedIn");
    } catch (e) {
      setError(e instanceof Error ? e.message : "เข้าสู่ระบบไม่สำเร็จ");
    }
  };

  const logout = async () => {
    await signOut().catch(() => undefined);
    setAuth("signedOut");
  };

  if (auth === "checking")
    return <main className="login-shell"><p>กำลังตรวจสอบบัญชี…</p></main>;
  if (auth === "signedOut")
    return (
      <main className="login-shell">
        <form className="login-card" onSubmit={login}>
          <span className="brandmark">Bon<br />chon</span>
          <p>Q.S.C. INSIGHT</p>
          <h1>เข้าสู่ระบบ</h1>
          <label htmlFor="login-email">อีเมล / ชื่อผู้ใช้</label>
          <input id="login-email" name="email" type="text" autoComplete="username" required />
          <label htmlFor="login-password">รหัสผ่าน</label>
          <input id="login-password" name="password" type="password" autoComplete="current-password" required />
          {error && <div className="login-error">{error}</div>}
          <button type="submit">เข้าสู่ระบบ</button>
        </form>
      </main>
    );

  return <Dashboard onLogout={usesBuiltInLogin ? logout : undefined} />;
}

function Dashboard({ onLogout }: { onLogout?: () => void }) {
  const [qcAudits, setAudits] = useState<Audit[]>([]),
    [omAudits, setOmAudits] = useState<Audit[]>([]),
    [omDetailCount, setOmDetailCount] = useState(0),
    [omSource, setOmSource] = useState<ArrayBuffer | null>(null),
    [qcFailures, setSectionFailures] = useState<SectionFailure[]>([]),
    [qcSource, setReportSource] = useState<ArrayBuffer | null>(null),
    [uploading, setUploading] = useState(false),
    [monthlyRows, setMonthlyRows] = useState<unknown[][]>([]),
    [monthlyScope, setMonthlyScope] = useState<"QC" | "OM" | "OM+QC">("OM+QC"),
    [org, setOrg] = useState<Org[]>([]),
    [comments, setComments] = useState<CommentData | null>(null),
    [start, setStart] = useState(() => {
      const today = new Date();
      return dateKey(new Date(today.getFullYear(), today.getMonth(), 1, 12));
    }),
    [end, setEnd] = useState(() => dateKey(new Date())),
    [total, setTotal] = useState(128),
    [notice, setNotice] = useState("อัปโหลดไฟล์ 3 ชุดเพื่อเริ่มวิเคราะห์"),
    [actionPlans, setActionPlans] = useState<ActionPlan[]>([]);
  useEffect(() => {
    loadSiteFile('score-audit-template.xlsx').then(source => {
      const wb = XLSX.read(source, { type: 'array' });
      setMonthlyRows(XLSX.utils.sheet_to_json(wb.Sheets['Q.S.C.2026'], { header: 1, defval: '' }));
    }).catch(e => setNotice(e.message));
  }, []);
  const audits = useMemo(() => [...qcAudits, ...omAudits].sort((a,b)=>a.date.getTime()-b.date.getTime()), [qcAudits,omAudits]);
  const reportSource = useMemo(() => combineReports(qcSource,omSource), [qcSource,omSource]);
  const sectionFailures = useMemo(() => [...qcFailures,...(omSource ? parseSectionFailures(XLSX.read(omSource,{type:'array'})) : [])], [qcFailures,omSource]);
  const accumulated = useMemo(() => monthlyScope === "OM+QC" ? monthlyCombinedScores(monthlyRows, qcAudits, omAudits, end) : monthlyScope === "QC" ? monthlyScores(monthlyRows, qcAudits, end) : monthlyOmScores(omAudits, end), [monthlyRows, qcAudits, omAudits, end, monthlyScope]);
  const rr = useRef<HTMLInputElement>(null),
    cr = useRef<HTMLInputElement>(null),
    or = useRef<HTMLInputElement>(null),
    omr = useRef<HTMLInputElement>(null);
  useEffect(() => {
    try {
      const saved = localStorage.getItem("qsc-action-plans");
      if (saved) setActionPlans(JSON.parse(saved));
    } catch {}
  }, []);
  useEffect(() => {
    try {
      localStorage.setItem("qsc-action-plans", JSON.stringify(actionPlans));
    } catch {}
  }, [actionPlans]);
  const hydrateDataset = async (
    t: "r" | "c" | "o" | "m",
    source: ArrayBuffer,
    filename: string,
    quiet = false,
  ) => {
      if (t === "r" || t === "m") source = restrictReportSource(source);
      const wb = XLSX.read(source, { type: "array", cellDates: false });
      if (t === "r") {
        const parsed = parseReport(wb);
        setAudits(parsed);
        setSectionFailures(parseSectionFailures(wb));
        setReportSource(source);
        const dates = parsed.map((x) => dateKey(x.date)).filter(Boolean).sort();
        if (dates.length) {
          setStart(`${dates[dates.length - 1].slice(0, 7)}-01`);
          setEnd(dates[dates.length - 1]);
        }
        if (!quiet)
          setNotice(
            `อ่าน ${filename} สำเร็จ · ${parsed.length} รายการ · ${new Set(parsed.map((x) => x.storeId)).size} ร้าน${dates.length ? ` · วันที่ ${dates[0].split("-").reverse().join("/")}–${dates[dates.length - 1].split("-").reverse().join("/")}` : ""}`,
          );
      }
      if (t === "m") {
        const parsedOm=parseReport(wb);
        setOmAudits(parsedOm);
        const latestOm=parsedOm.map(a=>dateKey(a.date)).filter(Boolean).sort().at(-1);
        if(latestOm) setEnd(current=>latestOm>current?latestOm:current);
        setOmSource(source);
        const sheet = wb.Sheets["SECTION A _ คุณภาพอาหาร"];
        const matrix = sheet ? XLSX.utils.sheet_to_json<unknown[]>(sheet, {header:1,defval:""}) : [];
        const h = matrix.findIndex(r => r.some(v=>key(v)===key("Store Id")) && r.some(v=>key(v)===key("Submit Date")));
        const col = h >= 0 ? matrix[h].findIndex(v=>key(v)===key("Store Id")) : -1;
        setOmDetailCount(h>=0 ? matrix.slice(h+1).filter(r=>r[col]).length : 0);
      }
      if (t === "c") setComments(parseComments(wb));
      if (t === "o") {
        const parsed = parseOrg(wb);
        setOrg(parsed);
        setTotal(parsed.length);
      }
      if (t !== "r" && !quiet) setNotice(`อ่าน ${filename} สำเร็จ`);
  };
  useEffect(() => {
    let active = true;
    const restore = async () => {
      try {
        setNotice("กำลังโหลดข้อมูล Q.S.C. ล่าสุดที่บันทึกไว้…");
        const datasets = await listDatasets(),
          configs: ["r" | "c" | "o" | "m", "report" | "comment" | "organization" | "om"][] = [
            ["r", "report"], ["c", "comment"], ["o", "organization"], ["m", "om"],
          ];
        let loaded = 0;
        for (const [shortType, type] of configs) {
          if (!active || !datasets[type]) continue;
          const source = await loadDataset(type);
          if (!source) continue;
          await hydrateDataset(shortType, source, datasets[type]!.filename, true);
          loaded++;
        }
        if (active)
          setNotice(loaded
            ? `โหลดข้อมูลล่าสุดที่บันทึกไว้สำเร็จ ${loaded} ชุด · อัปโหลดเพิ่มได้ โดยเก็บประวัติเดือนเดิมไว้`
            : "ยังไม่มีข้อมูลที่บันทึกไว้ · อัปโหลดไฟล์ 3 ชุดเพื่อเริ่มวิเคราะห์");
      } catch (error) {
        if (active) setNotice(error instanceof Error ? error.message : "โหลดข้อมูลที่บันทึกไว้ไม่สำเร็จ");
      }
    };
    restore();
    return () => { active = false; };
  }, []);
  const upload = async (t: "r" | "c" | "o" | "m", f?: File) => {
    if (!f) return;
    try {
      const source = await f.arrayBuffer();
      
      setNotice(`กำลังบันทึก ${f.name} และรวมประวัติผลตรวจ…`);
      const type = t === "r" ? "report" : t === "c" ? "comment" : t === "m" ? "om" : "organization",
        combined = await saveDataset(type, source, f.name);
      await hydrateDataset(t, combined, f.name, true);
      setNotice(`บันทึก ${f.name} สำเร็จ · เก็บประวัติเดือนอื่นไว้ · อัปเดตผลตรวจสาขาและวันเดียวกัน`);
      return true;
    } catch (e) {
      setNotice(e instanceof Error ? e.message : "อ่านไฟล์ไม่สำเร็จ");
      return false;
    }
  };
  const uploadReports = async (files: File[], fallback: "r" | "m") => {
    if (uploading || !files.length) return;
    setUploading(true);
    let saved = 0;
    const failed: string[] = [];
    for (const file of files) {
      try {
        const parts=splitReportByKind(await file.arrayBuffer());
        if(parts) {
          let ok=true;
          for(const part of parts) { if(!await upload(part.kind === 'QC' ? 'r' : 'm',new File([part.source],`${file.name.replace(/\.xlsx$/i,'')} ${part.kind}.xlsx`,{type:file.type}))) ok=false; }
          if(ok) saved++;else failed.push(file.name);
        } else {
          const ok = await upload(reportKind(file.name, fallback), file);
          if (ok) saved++; else failed.push(file.name);
        }
      } catch(e) {failed.push(file.name);setNotice(e instanceof Error?e.message:'อ่าน Report ไม่สำเร็จ');}
    }
    setUploading(false);
    setNotice(`บันทึก Report สำเร็จ ${saved}/${files.length} ไฟล์ · รวม QC + OM ใน Report เดียว${failed.length ? ` · ไม่สำเร็จ: ${failed.join(", ")}` : " · เก็บประวัติเดิมไว้"}`);
  };
  const filtered = useMemo(() => {
    const map = new Map(org.map((x) => [x.storeId, x]));
    return audits
      .filter((x) => inDateRange(x.date, start, end))
      .map((x) => {
        const o = map.get(x.storeId);
        return {
          ...x,
          store: o?.store || x.store,
          ac: o?.ac || x.ac,
          om: canonicalOm(o?.om) || canonicalOm(x.om),
        };
      });
  }, [audits, org, start, end]);
  const unique = useMemo(
    () => [...new Map(filtered.map((x) => [x.storeId, x])).values()],
    [filtered],
  );
  const m = useMemo(
    () => ({
      a: avg(unique.map((x) => x.a)),
      b: avg(unique.map((x) => x.b)),
      c: avg(unique.map((x) => x.c)),
      score: avg(unique.map((x) => x.score)),
      pass: unique.filter((x) => x.score >= 85).length,
      fail: unique.filter((x) => x.score < 85).length,
      ok: unique.filter((x) => x.score >= 85 && x.score < 90).length,
      great: unique.filter((x) => x.score >= 90).length,
    }),
    [filtered, unique],
  );
  const findings = useMemo(() => {
    if (!comments) return [];
    const rs = comments.rows.filter((r) => {
        const d = dateVal(r[comments.dateColumn]);
        return inDateRange(d, start, end);
      });
    const all = comments.columns
      .map((column) => {
        const cs = rs.map((r) => norm(r[column.index])).filter(Boolean);
        return {
          q: column.question,
          count: cs.length,
          cs,
          section: column.section,
        };
      })
      .filter((x) => x.count)
      .sort((a, b) => b.count - a.count || a.q.localeCompare(b.q));
    const pick = (section: "A" | "B" | "C", limit: number) =>
      all
        .filter((x) => x.section === section)
        .slice(0, limit)
        .map((x) => ({
          q: x.q,
          count: x.count,
          insight: commentDetail(x.cs),
          section: x.section,
          comments: x.cs,
        }));
    return [...pick("A", 2), ...pick("B", 1), ...pick("C", 2)];
  }, [comments, start, end]);
  const commentSummary = useMemo(() => {
    const map = new Map<string, string>();
    if (!comments) return map;
    const rs = comments.rows.filter((r) => {
        const d = dateVal(r[comments.dateColumn]);
        return inDateRange(d, start, end);
      });
    comments.columns.forEach((column) => {
      const cs = rs.map((r) => norm(r[column.index])).filter(Boolean);
      if (cs.length) map.set(key(column.question), commentDetail(cs));
    });
    return map;
  }, [comments, start, end]);
  const coverPageFindings = useMemo(() => {
    const selected = sectionFailures.filter((x) => inDateRange(x.date, start, end)),
      ranked = (section: "A" | "B" | "C", limit: number) => {
        const grouped = new Map<string, SectionFailure[]>();
        selected
          .filter((x) => x.section === section)
          .forEach((x) => {
            const records = grouped.get(x.question) || [];
            records.push(x);
            grouped.set(x.question, records);
          });
        return [...grouped]
          .map(([q, records]) => ({
            q,
            count: records.length,
            insight:
              commentSummary.get(key(q)) ||
              `พบคะแนน 0 จำนวน ${records.length} ร้านในช่วงวันที่เลือก`,
            section,
            comments: [] as string[],
          }))
          .sort((a, b) => b.count - a.count || a.q.localeCompare(b.q))
          .slice(0, limit);
      };
    return [...ranked("A", 2), ...ranked("B", 1), ...ranked("C", 2)];
  }, [sectionFailures, commentSummary, start, end]);
  const leaders = useMemo(() => {
    const map = new Map<string, Map<string, Audit[]>>();
    unique.forEach((x) => {
      const om = x.om || "ไม่พบ OM",
        ac = x.ac || "ไม่พบ AC";
      if (!map.has(om)) map.set(om, new Map());
      const a = map.get(om)!.get(ac) || [];
      a.push(x);
      map.get(om)!.set(ac, a);
    });
    return [...map].map(([name, acs]) => ({
      name,
      stores: [...acs.values()].flat().length,
      score: avg([...acs.values()].flat().map((x) => x.score)),
      acs: [...acs].map(([name, r]) => ({
        name,
        stores: r.length,
        score: avg(r.map((x) => x.score)),
        pass: r.filter((x) => x.score >= 85).length,
        fail: r.filter((x) => x.score < 85).length,
      })),
    }));
  }, [unique]);
  const storeComparisons = useMemo(() => {
    const groups = new Map<string, Audit[]>();
    audits
      .filter((audit) => dateKey(audit.date) <= end)
      .forEach((audit) => {
        const list = groups.get(audit.storeId) || [];
        list.push(audit);
        groups.set(audit.storeId, list);
      });
    return [...groups]
      .map(([storeId, list]) => {
        const sorted = [...list].sort(
            (a, b) => a.date.getTime() - b.date.getTime(),
          ),
          latest = sorted.at(-1)!,
          previous = sorted.at(-2);
        return {
          storeId,
          store: latest.store,
          om: latest.om,
          ac: latest.ac,
          latest,
          previous,
          delta: previous ? latest.score - previous.score : null,
        };
      })
      .filter((item) => inDateRange(item.latest.date, start, end));
  }, [audits, start, end]);
  const repeatByStore = useMemo(() => {
    const grouped = new Map<string, Map<string, SectionFailure[]>>();
    sectionFailures
      .filter((finding) => dateKey(finding.date) <= end)
      .forEach((finding) => {
        if (!grouped.has(finding.storeId)) grouped.set(finding.storeId, new Map());
        const byQuestion = grouped.get(finding.storeId)!,
          list = byQuestion.get(finding.question) || [];
        list.push(finding);
        byQuestion.set(finding.question, list);
      });
    return new Map(
      [...grouped].map(([storeId, questions]) => [
        storeId,
        [...questions]
          .map(([question, records]) => ({
            question,
            count: new Set(records.map((record) => dateKey(record.date))).size,
          }))
          .filter((item) => item.count >= 2)
          .sort((a, b) => b.count - a.count),
      ]),
    );
  }, [sectionFailures, end]);
  const reinspection = useMemo(
    () =>
      storeComparisons
        .map((item) => {
          const repeats = repeatByStore.get(item.storeId) || [],
            reasons = [
              item.latest.score < 85 ? `คะแนน ${pct(item.latest.score)}` : "",
              item.delta !== null && item.delta <= -5
                ? `คะแนนลด ${Math.abs(item.delta).toFixed(1)} จุด`
                : "",
              repeats.length ? `ผิดซ้ำ ${repeats[0].count} รอบ` : "",
            ].filter(Boolean);
          return {
            ...item,
            repeats,
            reasons,
            priority:
              item.latest.score < 80 || repeats.some((repeat) => repeat.count >= 3)
                ? "สูง"
                : "กลาง",
          };
        })
        .filter((item) => item.reasons.length)
        .sort(
          (a, b) =>
            (a.priority === "สูง" ? -1 : 1) - (b.priority === "สูง" ? -1 : 1) ||
            a.latest.score - b.latest.score,
        ),
    [storeComparisons, repeatByStore],
  );
  const addActionPlan = (item: (typeof reinspection)[number]) => {
    if (actionPlans.some((plan) => plan.storeId === item.storeId && plan.status !== "done")) {
      setNotice(`มี Action Plan ของ ${item.store} ที่ยังไม่ปิดอยู่แล้ว`);
      return;
    }
    const due = new Date();
    due.setDate(due.getDate() + 14);
    setActionPlans((plans) => [
      ...plans,
      {
        id: `${item.storeId}-${Date.now()}`,
        storeId: item.storeId,
        store: item.store,
        issue: item.repeats[0]?.question || item.reasons.join(" · "),
        owner: item.ac || item.om || "",
        due: dateKey(due),
        status: "open",
      },
    ]);
    setNotice(`เพิ่ม Action Plan สำหรับ ${item.store} แล้ว`);
  };
  const updateActionPlan = (id: string, patch: Partial<ActionPlan>) =>
    setActionPlans((plans) =>
      plans.map((plan) => (plan.id === id ? { ...plan, ...patch } : plan)),
    );
  const label = `${start.split("-").reverse().join("/")} – ${end.split("-").reverse().join("/")}`;
  const week = (n: number) => {
    const b = new Date(start + "T00:00:00"),
      f = new Date(b.getFullYear(), b.getMonth(), 1 + (n - 1) * 7),
      l = new Date(
        b.getFullYear(),
        b.getMonth(),
        Math.min(
          n * 7,
          new Date(b.getFullYear(), b.getMonth() + 1, 0).getDate(),
        ),
      );
    setStart(dateKey(f));
    setEnd(dateKey(l));
  };
  const exportExact = async () => {
    try {
      await exportTemplate({
        unique,
        m,
        findings: coverPageFindings,
        leaders,
        start,
        end,
        total,
        setNotice,
      });
    } catch (error) {
      setNotice(error instanceof Error ? error.message : "Export PowerPoint ไม่สำเร็จ");
    }
  };
  const exportExcel = async () => { try { await exportAuditExcel(monthlyScope === "OM+QC" ? audits : monthlyScope === "QC" ? qcAudits : omAudits, org, setNotice, end, monthlyScope, qcAudits, omAudits); } catch (e) { setNotice(e instanceof Error ? e.message : "Export ไม่สำเร็จ"); } };
  const exportQscReport = async () => {
    try {
      await exportDetailedQscReport(
        unique,
        sectionFailures,
        commentSummary,
        org,
        reportSource,
        start,
        end,
        setNotice,
      );
    } catch (error) {
      setNotice(error instanceof Error ? error.message : "Export Q.S.C. Report ไม่สำเร็จ");
    }
  };
  const exportPpt = async () => {
    if (!unique.length) {
      setNotice("กรุณาอัปโหลด Report และเลือกช่วงวันที่ที่มีข้อมูล");
      return;
    }
    setNotice("กำลังสร้าง PowerPoint…");
    const Pptx = (await import("pptxgenjs")).default,
      p = new Pptx();
    p.layout = "LAYOUT_WIDE";
    p.author = "Q.S.C. Dashboard";
    p.title = `Q.S.C. ${label}`;
    const head = (s: any, t: string) => {
      s.addText(t, {
        x: 0.35,
        y: 0.16,
        w: 11.9,
        h: 0.3,
        fontSize: 16,
        bold: true,
        color: "666666",
        margin: 0,
      });
      s.addShape(p.ShapeType.line, {
        x: 0.35,
        y: 0.58,
        w: 12.15,
        h: 0,
        line: { color: RED, width: 2 },
      });
      s.addText("Bon\nchon", {
        x: 12.55,
        y: 0.06,
        w: 0.55,
        h: 0.55,
        fontSize: 11,
        bold: true,
        color: "FFFFFF",
        align: "center",
        valign: "mid",
        fill: { color: RED },
        margin: 0.02,
        rotate: 8,
      });
    };
    const bar = (
      s: any,
      n: string,
      v: number,
      x: number,
      y: number,
      w: number,
      c: string,
    ) => {
      s.addText(n, {
        x,
        y,
        w: 1.9,
        h: 0.22,
        fontSize: 9,
        color: "555555",
        margin: 0,
      });
      s.addShape(p.ShapeType.rect, {
        x: x + 1.9,
        y: y + 0.04,
        w,
        h: 0.14,
        fill: { color: "EEEEEE" },
        line: { color: "EEEEEE" },
      });
      s.addShape(p.ShapeType.rect, {
        x: x + 1.9,
        y: y + 0.04,
        w: (w * Math.min(v, 100)) / 100,
        h: 0.14,
        fill: { color: c },
        line: { color: c },
      });
      s.addText(pct(v), {
        x: x + 2 + w,
        y: y - 0.03,
        w: 0.6,
        h: 0.23,
        fontSize: 9,
        bold: true,
        margin: 0,
      });
    };
    let s = p.addSlide();
    head(s, `Q.S.C. MTD | ${label}`);
    s.addText("Q.S.C. Performance", {
      x: 0.5,
      y: 0.85,
      w: 4,
      h: 0.35,
      fontSize: 20,
      bold: true,
      margin: 0,
    });
    [
      ["SECTION A · Food Quality", m.a],
      ["SECTION B · Service", m.b],
      ["SECTION C · Cleanliness & Safety", m.c],
      ["FORM SCORE", m.score],
    ].forEach((v, i) =>
      bar(
        s,
        String(v[0]),
        Number(v[1]),
        0.55,
        1.45 + i * 0.55,
        4.2,
        i === 3 ? RED : "171717",
      ),
    );
    [
      [unique.length, "QC-Onsite Stores", RED],
      [m.pass, "Pass ≥ 85%", GREEN],
      [m.fail, "Fail < 85%", RED],
    ].forEach((v, i) => {
      s.addText(String(v[0]), {
        x: 6.15 + i * 2,
        y: 1.02,
        w: 1.3,
        h: 0.7,
        fontSize: 38,
        bold: true,
        color: String(v[2]),
        align: "center",
        margin: 0,
      });
      s.addText(String(v[1]), {
        x: 6 + i * 2,
        y: 1.73,
        w: 1.6,
        h: 0.3,
        fontSize: 11,
        align: "center",
        color: "666666",
        margin: 0,
      });
    });
    s.addText("TOP 5 RECURRING FINDINGS", {
      x: 0.55,
      y: 3.85,
      w: 4,
      h: 0.3,
      fontSize: 14,
      bold: true,
      margin: 0,
    });
    findings.forEach((f, i) => {
      const y = 4.35 + i * 0.55;
      s.addText(String(i + 1), {
        x: 0.55,
        y,
        w: 0.35,
        h: 0.32,
        fontSize: 12,
        bold: true,
        color: "FFFFFF",
        align: "center",
        fill: { color: i < 2 ? RED : "171717" },
        margin: 0,
      });
      s.addText(f.q, {
        x: 1.05,
        y,
        w: 7.1,
        h: 0.32,
        fontSize: 9,
        bold: i < 2,
        fit: "shrink",
        margin: 0,
      });
      s.addText(String(f.count), {
        x: 8.35,
        y,
        w: 0.55,
        h: 0.32,
        fontSize: 13,
        bold: true,
        color: RED,
        align: "center",
        margin: 0,
      });
      s.addText(f.insight, {
        x: 9.05,
        y,
        w: 3.45,
        h: 0.32,
        fontSize: 8,
        color: "666666",
        fit: "shrink",
        margin: 0,
      });
    });
    s = p.addSlide();
    head(s, `Q.S.C. COVERAGE & SCORE MIX | ${label}`);
    s.addText("สัดส่วนการเข้าตรวจ", {
      x: 0.6,
      y: 1,
      w: 5.8,
      h: 0.35,
      fontSize: 22,
      bold: true,
      align: "center",
      margin: 0,
    });
    s.addImage({
      data: donutSvg(
        [
          { value: unique.length, color: "#58bde4" },
          { value: Math.max(0, total - unique.length), color: "#f47a2a" },
        ],
        `${unique.length}/${total}`,
      ),
      x: 1.55,
      y: 1.6,
      w: 3.9,
      h: 3.9,
    });
    s.addText("สัดส่วนระดับคะแนน", {
      x: 6.8,
      y: 1,
      w: 5.8,
      h: 0.35,
      fontSize: 22,
      bold: true,
      align: "center",
      margin: 0,
    });
    s.addImage({
      data: donutSvg(
        [
          { value: m.fail, color: RED },
          { value: m.ok, color: YELLOW },
          { value: m.great, color: GREEN },
        ],
        String(unique.length),
      ),
      x: 7.75,
      y: 1.6,
      w: 3.9,
      h: 3.9,
    });
    leaders.forEach((om) => {
      s = p.addSlide();
      head(s, `Q.S.C. for OM / AC | ${label}`);
      s.addText(`OM ${om.name}`, {
        x: 0.55,
        y: 0.88,
        w: 7,
        h: 0.4,
        fontSize: 22,
        bold: true,
        margin: 0,
      });
      s.addText(`${om.stores} stores · Average ${pct(om.score)}`, {
        x: 0.55,
        y: 1.32,
        w: 6,
        h: 0.3,
        fontSize: 13,
        color: "666666",
        margin: 0,
      });
      om.acs.forEach((ac, i) => {
        const x = 0.55 + (i % 3) * 4.15,
          y = 2 + Math.floor(i / 3) * 1.55,
          c = ac.score >= 90 ? GREEN : ac.score >= 85 ? YELLOW : RED;
        s.addText(ac.name, {
          x,
          y,
          w: 3.7,
          h: 0.3,
          fontSize: 12,
          bold: true,
          fit: "shrink",
          margin: 0,
        });
        s.addShape(p.ShapeType.rect, {
          x,
          y: y + 0.42,
          w: 3.65,
          h: 0.44,
          fill: { color: "EEEEEE" },
          line: { color: "EEEEEE" },
        });
        s.addShape(p.ShapeType.rect, {
          x,
          y: y + 0.42,
          w: (3.65 * Math.min(ac.score, 100)) / 100,
          h: 0.44,
          fill: { color: c },
          line: { color: c },
        });
        s.addText(
          `${pct(ac.score)} · ${ac.stores} stores · ${ac.pass} pass / ${ac.fail} fail`,
          {
            x,
            y: y + 0.95,
            w: 3.7,
            h: 0.25,
            fontSize: 9,
            color: "666666",
            margin: 0,
          },
        );
      });
    });
    s = p.addSlide();
    head(s, `STORE DETAILS | ${label}`);
    s.addTable(
      [
        ["#", "Store", "OM", "Area Coach", "Score"],
        ...unique
          .slice(0, 32)
          .map((r, i) => [String(i + 1), r.store, r.om, r.ac, pct(r.score)]),
      ],
      {
        x: 0.45,
        y: 0.95,
        w: 12.4,
        h: 5.9,
        border: { type: "solid", color: "DDDDDD", pt: 0.6 },
        fontFace: "Arial",
        fontSize: 8,
        color: "171717",
        fill: "FFFFFF",
        margin: 0.05,
        rowH: 0.17,
        colW: [0.4, 4.5, 2.7, 2.7, 1],
      },
    );
    const deck = (await p.write({ outputType: "blob" })) as Blob;
    if (!(await saveFile(`QSC_Summary_${start}_${end}.pptx`, deck))) {
      setNotice("ยกเลิกการดาวน์โหลด PowerPoint");
      return;
    }
    setNotice("สร้าง PowerPoint สำเร็จ");
  };
  return (
    <main>
      <header className="topbar">
        <div className="brand">
          <span className="brandmark">
            Bon
            <br />
            chon
          </span>
          <div>
            <b>Q.S.C. INSIGHT</b>
            <small>Store Assessment Dashboard</small>
          </div>
        </div>
        <div className="export-actions">
          <button className="export report" onClick={exportQscReport}>
            Export QSC Report <span>↓</span>
          </button>
          <button className="export excel" onClick={exportExcel}>
            Export Excel <span>↓</span>
          </button>
          <button className="export" onClick={exportExact}>
            Export PowerPoint <span>↗</span>
          </button>
          {onLogout && (
            <button className="signout" onClick={onLogout}>
              ออกจากระบบ
            </button>
          )}
        </div>
      </header>
      <section className="hero">
        <div>
          <p className="eyebrow">QUALITY · SERVICE · CLEANLINESS</p>
          <h1>
            สรุปผลการประเมินร้าน
            <br />
            <em>เห็นจุดเสี่ยง ก่อนกลายเป็นปัญหา</em>
          </h1>
          <p className="sub">
            อัปโหลดไฟล์ เลือกช่วงเวลา และสร้างรายงานพร้อมนำเสนอได้ในไม่กี่คลิก
          </p>
        </div>
        <div className="hero-score">
          <span>FORM SCORE</span>
          <strong>{filtered.length ? pct(m.score) : "—"}</strong>
          <small>{label}</small>
        </div>
      </section>
      <section className="controls">
        <div className="datebox">
          <label>ช่วงวันที่</label>
          <input
            type="date"
            value={start}
            onChange={(e) => setStart(e.target.value)}
          />
          <span>→</span>
          <input
            type="date"
            value={end}
            onChange={(e) => setEnd(e.target.value)}
          />
        </div>
        <div className="weeks">
          <button onClick={() => { const latest = audits.map(a=>dateKey(a.date)).filter(Boolean).sort().at(-1); if(latest) {setStart(`${latest.slice(0,7)}-01`);setEnd(latest);} }}>เดือนล่าสุด</button>
          {[1, 2, 3, 4].map((n) => (
            <button key={n} onClick={() => week(n)}>
              W{n}
            </button>
          ))}
        </div>
        <div className="total">
          <label>ร้านทั้งหมด</label>
          <input
            type="number"
            value={total}
            onChange={(e) => setTotal(Number(e.target.value) || 0)}
          />
        </div>
      </section>
      <section className="uploads">
        <input ref={omr} hidden multiple disabled={uploading} type="file" accept=".xlsx,.xls" onChange={e=>{const files=Array.from(e.target.files||[]);e.target.value="";uploadReports(files,"m");}} />
        <input
          ref={rr}
          multiple
          disabled={uploading}
          hidden
          type="file"
          accept=".xlsx,.xls"
          onChange={e=>{const files=Array.from(e.target.files||[]);e.target.value="";uploadReports(files,"r");}}
        />
        <input
          ref={cr}
          hidden
          type="file"
          accept=".xlsx,.xls"
          onChange={(e) => upload("c", e.target.files?.[0])}
        />
        <input
          ref={or}
          hidden
          type="file"
          accept=".xlsx,.xls"
          onChange={(e) => upload("o", e.target.files?.[0])}
        />
        {[
          [
            "01",
            "Report รวม QC + OM (เลือกหลายไฟล์)",
            audits.length
              ? `${audits.length} records loaded`
              : "คะแนน SECTION A–C และ Form Score",
            () => rr.current?.click(),
            !!audits.length,
          ],
          [
            "02",
            "Comment Report",
            comments
              ? `${comments.rows.length} comments loaded`
              : "ประเด็นตรวจพบและรายละเอียด",
            () => cr.current?.click(),
            !!comments,
          ],
          [
            "03",
            "Organization",
            org.length
              ? `${org.length} stores mapped`
              : "จับคู่สาขา · OM · Area Coach",
            () => or.current?.click(),
            !!org.length,
          ],
          ["04", "Report OM", omAudits.length ? `${omAudits.length} records loaded` : "ผลตรวจ OM แยกจาก QC", () => omr.current?.click(), !!omAudits.length],
        ].map((x) => (
          <button
            key={String(x[0])}
            className={x[4] ? "loaded" : ""}
            onClick={x[3] as () => void}
          >
            <i>{x[0] as string}</i>
            <span>
              <b>{x[1] as string}</b>
              <small>{x[2] as string}</small>
            </span>
            <u>{x[4] ? "✓" : "+"}</u>
          </button>
        ))}
      </section>
      <div className="notice">● {notice}</div>
      <p style={{padding:"0 clamp(24px,4vw,68px)",fontSize:12,color:"#666"}}>สรุปช่วง {start.split("-").reverse().join("/")}–{end.split("-").reverse().join("/")} · เข้าตรวจ {unique.length} ร้าน · ยังไม่ตรวจ {Math.max(0,total-unique.length)} ร้าน · รวม {total} ร้าน · ใช้ผลตรวจล่าสุดต่อสาขาในช่วงวันที่เลือก</p>
      {omSource && <section style={{padding:'20px clamp(24px,4vw,68px)'}}>
        <h2>Report รวม QC + OM</h2>
        <p>QC {qcAudits.length} รายการ + OM {omAudits.length} รายการ = {audits.length} รายการรวม · Export QSC Report รวมทั้งสองชุด</p>
        <p>ยึดจำนวนร้านและคะแนนจากชีท 1. QSC Form_Mar2026_ v.3.4_ เป็นหลัก · รายละเอียด Section ที่ไม่มีจะไม่ลดจำนวนร้านในสรุป · หากไม่มี Submit Date ใช้ Sign Date จากชีทหลัก</p>
        <button onClick={async()=>{ try { const wb=applyOrganizationToReport(XLSX.read(omSource,{type:"array",cellNF:true}),org);wb.SheetNames.forEach(n=>formatReportDates(wb.Sheets[n]));await saveFile('QSC_OM_History.xlsx',new Blob([XLSX.write(wb,{type:"array",bookType:"xlsx"})])); } catch(e) { setNotice(e instanceof Error?e.message:'ดาวน์โหลดไม่สำเร็จ'); } }}>ดาวน์โหลดประวัติ OM</button>
      </section>}

      <section style={{padding:'20px clamp(24px,4vw,68px)',overflowX:'auto'}}>
        <h2>คะแนนสะสมรายเดือน 2026 ({monthlyScope})</h2>
        <label htmlFor="monthly-scope">ประเภทผลตรวจ </label>
        <select id="monthly-scope" value={monthlyScope} onChange={e=>setMonthlyScope(e.target.value as "QC"|"OM"|"OM+QC")} style={{padding:'8px 20px',border:'1px solid #ccc',background:'white',margin:'12px 0'}}><option value="OM+QC">OM + QC (รวมทั้งสองประเภท)</option><option value="QC">QC</option><option value="OM">OM</option></select>
        <span style={{marginLeft:16}}>Export Excel ตามประเภทที่เลือก</span>
        <p>{monthlyScope === "OM+QC" ? "รวมฐานคะแนน QC ที่ยืนยันและ Report QC/OM ถึงวันสิ้นสุดที่เลือก" : monthlyScope === "QC" ? "ฐาน QC ที่ยืนยันถึง 16 ต.ค. 2569 + Report QC หลังจากนั้นถึงวันสิ้นสุดที่เลือก" : "คะแนนจาก Report OM ที่บันทึกไว้ ถึงวันสิ้นสุดที่เลือก · เดือนที่ไม่มี Report แสดงว่ายังไม่มีข้อมูล"} · ใช้คะแนนล่าสุดของแต่ละสาขาในเดือนนั้น</p>
        <table className="monthly-table"><thead><tr><th>เดือน</th><th>สาขามีคะแนน</th><th>เฉลี่ย</th><th>ผ่าน ≥85%</th><th>ไม่ผ่าน</th></tr></thead><tbody>
          {Array.from({length:12},(_,i) => {
            const values = [...accumulated.entries()].filter(([k]) => k.endsWith(`-${i+1}`)).map(([,v])=>v as number);
            const passed = values.filter(v=>v>=0.85).length;
            return <tr key={i}><td>{i+1}/2026</td><td>{values.length}</td><td>{values.length ? pct(avg(values)*100) : '—'}</td><td>{passed}</td><td>{values.length-passed}</td></tr>;
          })}
        </tbody></table>
      </section>
      <section className="kpis">
        {[
          [
            "QC-ONSITE",
            unique.length,
            `จาก ${total} ร้าน · ${pct((unique.length / Math.max(1, total)) * 100)}`,
            "",
          ],
          [
            "PASS ≥ 85%",
            m.pass,
            `${unique.length ? pct((m.pass / unique.length) * 100) : "0.0%"} ของร้านที่ตรวจ`,
            "green",
          ],
          [
            "FAIL < 85%",
            m.fail,
            `${unique.length ? pct((m.fail / unique.length) * 100) : "0.0%"} ต้องติดตาม`,
            "red",
          ],
          [
            "VERY GOOD ≥ 90%",
            m.great,
            `${unique.length ? pct((m.great / unique.length) * 100) : "0.0%"} อยู่ในระดับดีมาก`,
            "",
          ],
        ].map((x) => (
          <article key={String(x[0])}>
            <small>{x[0]}</small>
            <strong className={String(x[3])}>{x[1]}</strong>
            <span>{x[2]}</span>
          </article>
        ))}
      </section>
      <section className="dashboard-grid">
        <article className="panel performance">
          <Title p="Q.S.C. PERFORMANCE" h="คะแนนเฉลี่ยราย Section" b={label} />
          {[
            ["SECTION A", "คุณภาพอาหาร", m.a],
            ["SECTION B", "พื้นที่บริการ และการบริการ", m.b],
            ["SECTION C", "ความสะอาด และความปลอดภัย", m.c],
            ["FORM SCORE", "คะแนนรวม", m.score],
          ].map((x, i) => (
            <div className="metric" key={String(x[0])}>
              <span>
                <b>{x[0]}</b>
                <small>{x[1]}</small>
              </span>
              <div>
                <i
                  style={{
                    width: `${Math.min(Number(x[2]), 100)}%`,
                    background: i === 3 ? RED : "#171717",
                  }}
                />
              </div>
              <strong>{pct(Number(x[2]))}</strong>
            </div>
          ))}
        </article>
        <article className="panel mix">
          <Title p="SCORE DISTRIBUTION" h="สัดส่วนระดับคะแนน" />
          <div className="donut-wrap">
            <div
              className="donut"
              style={{
                background: `conic-gradient(${RED} 0 ${unique.length ? (m.fail / unique.length) * 100 : 0}%,${YELLOW} 0 ${unique.length ? ((m.fail + m.ok) / unique.length) * 100 : 0}%,${GREEN} 0)`,
              }}
            >
              <span>
                <b>{unique.length}</b>
                <small>stores</small>
              </span>
            </div>
            <div className="legend">
              <p>
                <i style={{ background: RED }} />
                ตก ต่ำกว่า 85% <b>{m.fail}</b>
              </p>
              <p>
                <i style={{ background: YELLOW }} />
                ผ่าน 85–89% <b>{m.ok}</b>
              </p>
              <p>
                <i style={{ background: GREEN }} />
                ดีมาก 90%+ <b>{m.great}</b>
              </p>
            </div>
          </div>
        </article>
      </section>
      <section className="panel findings">
        <Title
          p="RECURRING FINDINGS"
          h="5 ประเด็นที่พบมากที่สุด"
          b="นับเฉพาะช่องที่มี Comment"
        />
        {findings.length ? (
          findings.map((f, i) => (
            <div className="finding" key={f.q}>
              <strong>{String(i + 1).padStart(2, "0")}</strong>
              <div>
                <b>{f.q}</b>
                <small>{f.insight}</small>
              </div>
              <em>
                {f.count}
                <small>ครั้ง</small>
              </em>
            </div>
          ))
        ) : (
          <div className="empty">
            อัปโหลด Comment Report เพื่อวิเคราะห์ Top 5
          </div>
        )}
      </section>
      <section className="panel leaders">
        <Title
          p="OM / AREA COACH"
          h="ผลคะแนนตามสายบังคับบัญชา"
          b={`${leaders.length} OM · ${leaders.reduce((s, o) => s + o.acs.length, 0)} AC`}
        />
        {leaders.length ? (
          <div className="leader-grid">
            {leaders.map((om) => (
              <article key={om.name}>
                <header>
                  <div>
                    <b>{om.name}</b>
                    <small>{om.stores} stores</small>
                  </div>
                  <strong>{pct(om.score)}</strong>
                </header>
                {om.acs.map((ac) => (
                  <div className="ac" key={ac.name}>
                    <span>
                      <b>{ac.name}</b>
                      <small>
                        {ac.pass} pass · {ac.fail} fail
                      </small>
                    </span>
                    <div>
                      <i
                        style={{
                          width: `${Math.min(ac.score, 100)}%`,
                          background:
                            ac.score >= 90
                              ? GREEN
                              : ac.score >= 85
                                ? YELLOW
                                : RED,
                        }}
                      />
                    </div>
                    <em>{pct(ac.score)}</em>
                  </div>
                ))}
              </article>
            ))}
          </div>
        ) : (
          <div className="empty">
            อัปโหลด Report และ Organization เพื่อดูผลแยก OM / AC
          </div>
        )}
      </section>
      <section className="panel intelligence">
        <Title p="STORE IMPROVEMENT" h="ร้านที่ควรเข้าตรวจซ้ำ" b={`${reinspection.length} ร้านต้องติดตาม`} />
        {reinspection.length ? (
          <div className="risk-table-wrap"><table className="risk-table">
            <thead><tr><th>Priority</th><th>Store</th><th>Latest</th><th>เทียบครั้งก่อน</th><th>เหตุผล</th><th></th></tr></thead>
            <tbody>{reinspection.slice(0, 12).map((item) => (
              <tr key={item.storeId}>
                <td><span className={`priority ${item.priority === "สูง" ? "high" : "medium"}`}>{item.priority}</span></td>
                <td><b>{item.store}</b><small>{item.ac || item.om}</small></td>
                <td className={item.latest.score < 85 ? "score-fail" : "score-pass"}>{pct(item.latest.score)}</td>
                <td>{item.delta === null ? "ยังไม่มีครั้งก่อน" : `${item.delta >= 0 ? "+" : ""}${item.delta.toFixed(1)} จุด`}</td>
                <td>{item.reasons.join(" · ")}</td>
                <td><button className="plan-button" onClick={() => addActionPlan(item)}>+ Action</button></td>
              </tr>
            ))}</tbody>
          </table></div>
        ) : <div className="empty">อัปโหลด Report ที่มีข้อมูลหลายครั้งเพื่อวิเคราะห์ร้านที่ควรตรวจซ้ำ</div>}
      </section>
      <section className="analysis-grid">
        <article className="panel">
          <Title p="REPEAT FINDING" h="ปัญหาที่เกิดซ้ำในร้านเดิม" b="อย่างน้อย 2 รอบตรวจ" />
          {[...repeatByStore].filter(([, items]) => items.length).sort((a, b) => b[1][0].count - a[1][0].count).slice(0, 8).map(([storeId, items]) => {
            const audit = audits.find((item) => item.storeId === storeId);
            return <div className="repeat-item" key={storeId}>
              <span><b>{audit?.store || storeId}</b><small>{items[0].question}</small></span>
              <strong>{items[0].count}<small> รอบ</small></strong>
            </div>;
          })}
          {!([...repeatByStore].some(([, items]) => items.length)) && <div className="empty">ยังไม่พบหัวข้อที่ได้ 0 ซ้ำตั้งแต่ 2 รอบขึ้นไป</div>}
        </article>
        <article className="panel">
          <Title p="SCORE MOVEMENT" h="คะแนนครั้งล่าสุดเทียบครั้งก่อน" b={`${storeComparisons.filter((item) => item.previous).length} ร้านมีข้อมูลเปรียบเทียบ`} />
          {storeComparisons.filter((item) => item.previous).sort((a, b) => (a.delta || 0) - (b.delta || 0)).slice(0, 8).map((item) => (
            <div className="movement" key={item.storeId}>
              <span><b>{item.store}</b><small>{pct(item.previous!.score)} → {pct(item.latest.score)}</small></span>
              <strong className={(item.delta || 0) >= 0 ? "up" : "down"}>{(item.delta || 0) >= 0 ? "+" : ""}{item.delta!.toFixed(1)}</strong>
            </div>
          ))}
          {!storeComparisons.some((item) => item.previous) && <div className="empty">ต้องมีผลตรวจร้านเดิมอย่างน้อย 2 ครั้งจึงจะเปรียบเทียบได้</div>}
        </article>
      </section>
      <section className="panel action-plans">
        <Title p="ACTION PLAN TRACKER" h="ติดตามการแก้ไขรายสาขา" b={`${actionPlans.filter((plan) => plan.status !== "done").length} รายการที่ยังไม่ปิด`} />
        {actionPlans.length ? <div className="risk-table-wrap"><table className="risk-table action-table">
          <thead><tr><th>Store</th><th>Issue</th><th>Owner</th><th>Due date</th><th>Status</th></tr></thead>
          <tbody>{actionPlans.map((plan) => <tr key={plan.id}>
            <td><b>{plan.store}</b></td>
            <td><input value={plan.issue} onChange={(event) => updateActionPlan(plan.id, { issue: event.target.value })} /></td>
            <td><input value={plan.owner} onChange={(event) => updateActionPlan(plan.id, { owner: event.target.value })} /></td>
            <td><input type="date" value={plan.due} onChange={(event) => updateActionPlan(plan.id, { due: event.target.value })} /></td>
            <td><select value={plan.status} onChange={(event) => updateActionPlan(plan.id, { status: event.target.value as ActionPlan["status"] })}><option value="open">ยังไม่เริ่ม</option><option value="working">กำลังแก้ไข</option><option value="done">เสร็จแล้ว</option></select></td>
          </tr>)}</tbody>
        </table></div> : <div className="empty">กด “+ Action” จากตารางร้านที่ควรตรวจซ้ำเพื่อเริ่มติดตาม</div>}
      </section>
      <footer>
        Q.S.C. Insight Dashboard <span>•</span> Data is processed in your
        browser
      </footer>
    </main>
  );
}
function Title({ p, h, b }: { p: string; h: string; b?: string }) {
  return (
    <div className="panel-title">
      <div>
        <p>{p}</p>
        <h2>{h}</h2>
      </div>
      {b && <b>{b}</b>}
    </div>
  );
}
