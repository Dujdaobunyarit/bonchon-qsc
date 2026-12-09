import { restrictSectionsToMaster } from './qsc-master.js';
import * as XLSX from 'xlsx';
import { formatReportDates } from './qsc-date-format.js';
import { dateKey, dateVal } from './qsc-dates.js';
const key = v => String(v ?? '').toLowerCase().replace(/[\s_]/g, '');
function table(sheet) {
  const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' });
  const header = rows.findIndex(r => r.some(v => key(v) === 'submitdate'));
  if (header < 0) return null;
  const date = rows[header].findIndex(v => key(v) === 'submitdate');
  const store = rows[header].findIndex(v => ['storeid', 'storecode', 'store'].includes(key(v)));
  if (store < 0) throw Error('ไม่พบรหัสสาขาสำหรับรวมประวัติ กรุณาตรวจไฟล์');
  const identity = row => {
    const day = dateKey(dateVal(row[date]));
    const id = key(row[store]);
    if (!day || !id) throw Error('พบวันที่หรือรหัสสาขาไม่ถูกต้อง จึงยังไม่บันทึกไฟล์');
    return `${id}|${day}`;
  };
  const data = rows.slice(header + 1).filter(r => String(r[store] ?? '').trim());
  data.forEach(identity);
  return { rows, header, data, identity };
}
export function mergeHistory(previous, incoming, report = false) {
  const next = XLSX.read(incoming, { type: 'array' });
  const old = previous ? XLSX.read(previous, { type: 'array' }) : null;
  if (report) { restrictSectionsToMaster(next); if (old) restrictSectionsToMaster(old); }
  let tables = 0;
  for (const name of next.SheetNames) {
    const current = table(next.Sheets[name]);
    if (!current) continue;
    tables++;
    const before = old?.Sheets[name] ? table(old.Sheets[name]) : null;
    if (!before) continue;
    // Question positions and section heading rows drive downstream analysis.
    // Refuse an incompatible layout instead of silently aligning the wrong scores.
    const signature = t => {
      const ignored=new Set(t.rows[t.header].flatMap((v,i)=>String(v).trim()==='ประเภทผู้ตรวจ'?[i]:[]));
      return JSON.stringify(t.rows.slice(Math.max(0,t.header-1),t.header+1).map(r=>{
        const fields=r.filter((_,i)=>!ignored.has(i)).map(key);
        while(fields.at(-1)==='')fields.pop();return fields;
      }));
    };
    const isMain = key(name) === key('1. QSC Form_Mar2026_ v.3.4_');
    if (!isMain && signature(current) !== signature(before)) throw Error('รูปแบบคอลัมน์เปลี่ยน ไม่สามารถรวมประวัติอย่างปลอดภัยได้ กรุณาใช้รูปแบบไฟล์เดิม');
    const replaced = new Set(current.data.map(current.identity));
    let retained = before.data.filter(r => !replaced.has(before.identity(r)));
    if(isMain) {
      const fields=before.rows[before.header].map(key);
      retained=retained.map(row=>current.rows[current.header].map(field=>{const i=fields.indexOf(key(field));return i<0?'':row[i];}));
    }
    next.Sheets[name] = XLSX.utils.aoa_to_sheet([...current.rows.slice(0, current.header + 1), ...retained, ...current.data]);
  }
  if (!tables) throw Error('ไม่พบตารางผลตรวจที่มี Submit Date');
  if (old) for (const name of old.SheetNames) {
    if (!next.Sheets[name]) { next.SheetNames.push(name); next.Sheets[name] = old.Sheets[name]; }
  }
  if (report) restrictSectionsToMaster(next);
  for (const name of next.SheetNames) formatReportDates(next.Sheets[name]);
  return XLSX.write(next, { type: 'array', bookType: 'xlsx' });
}
