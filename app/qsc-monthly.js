// Monthly source contains totals only. Never invent audit dates or section scores.
export const BASELINE_AS_OF = '2026-10-16';
export function monthlyScores(rows, audits, asOf = '9999-12-31') {
  const result = new Map();
  for (const row of rows.slice(1)) {
    const id = String(row[5] || '').trim().toUpperCase();
    if (!/^BC\d+$/.test(id)) continue;
    for (let month = 1; month <= 12; month++) {
      const score = row[6 + month];
      if (typeof score === 'number' && Number.isFinite(score)) result.set(`${id}-${month}`, score);
    }
  }
  const latest = new Map();
  for (const a of audits) {
    const day = `${a.date.getFullYear()}-${String(a.date.getMonth()+1).padStart(2,'0')}-${String(a.date.getDate()).padStart(2,'0')}`;
    if (a.date.getFullYear() !== 2026 || day <= BASELINE_AS_OF || day > asOf) continue;
    const k = `${a.storeId}-${a.date.getMonth()+1}`;
    if (!latest.has(k) || a.date > latest.get(k).date) latest.set(k,a);
  }
  for (const [k,a] of latest) result.set(k,a.score/100);
  return result;
}

export function monthlyOmScores(audits, asOf = '9999-12-31') {
  const latest = new Map();
  for (const audit of audits) {
    const d = audit.date;
    const day = `${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}-${String(d.getDate()).padStart(2,'0')}`;
    if (d.getFullYear() !== 2026 || day > asOf) continue;
    const k = `${audit.storeId}-${d.getMonth()+1}`;
    if (!latest.has(k) || d > latest.get(k).date) latest.set(k,audit);
  }
  return new Map([...latest].map(([k,a]) => [k,a.score/100]));
}

export function monthlyCombinedScores(rows, qcAudits, omAudits, asOf = '9999-12-31') {
  const result = monthlyScores(rows, qcAudits, asOf);
  const qcLatest = monthlyOmScores(qcAudits, asOf);
  const allLatest = monthlyOmScores([...qcAudits, ...omAudits].sort((a,b)=>a.date-b.date), asOf);
  // Keep confirmed QC history where no detailed report exists; otherwise use the latest inspection.
  for (const [key, score] of allLatest) {
    if (!qcLatest.has(key) || score !== qcLatest.get(key) || !result.has(key)) result.set(key, score);
  }
  return result;
}
