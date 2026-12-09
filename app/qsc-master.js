import { normalizeReportOms } from './qsc-people.js';
import * as XLSX from 'xlsx';
import { dateKey, dateVal } from './qsc-dates.js';
import { formatReportDates } from './qsc-date-format.js';
const key = v => String(v ?? '').toLowerCase().replace(/[\s_]/g, '');
const storeKey = v => String(v ?? '').trim().toUpperCase();
export function restrictSectionsToMaster(book) {
  normalizeReportOms(book);
  const name = book.SheetNames.find(n => key(n) === key('1. QSC Form_Mar2026_ v.3.4_'));
  if (!name) throw Error('ไม่พบชีต 1. QSC Form_Mar2026_ v.3.4_ สำหรับอ้างอิงรายชื่อร้าน');
  const rows = XLSX.utils.sheet_to_json(book.Sheets[name], {header:1,defval:''});
  const h = rows.findIndex(r => r.some(v => key(v) === 'storeid') && r.some(v => key(v) === 'formscore%'));
  if (h >= 0 && !rows[h].some(v=>key(v)==='submitdate')) {
    const sign=rows[h].findIndex(v=>key(v)==='signdate');
    if(sign<0) throw Error('ชีทหลักไม่มี Submit Date หรือ Sign Date จึงยังระบุช่วงตรวจไม่ได้');
    const added=Math.max(...rows.map(r=>r.length));
    rows[h][added]='Submit Date';
    for(const row of rows.slice(h+1)) if(row[1]) { if(!dateKey(dateVal(row[sign]))) throw Error('พบร้านที่ไม่มีวันที่ในชีทหลัก กรุณาตรวจ Sign Date'); row[added]=row[sign]; }
    book.Sheets[name]=XLSX.utils.aoa_to_sheet(rows);formatReportDates(book.Sheets[name]);
  }
  if (h < 0) throw Error('ไม่พบคอลัมน์ Store Id ในชีตหลัก');
  // Raw report exports use percentage points (77), while monthly sheets use fractions (.77).
  // Match the dashboard's num() convention so mixed Excel formats remain consistent.
  const scoreColumns=rows[h].flatMap((value,c)=>/^(formscore%|section[abc])/.test(key(value))?[c]:[]);
  for(let r=h+1;r<rows.length;r++)for(const c of scoreColumns){
    const value=rows[r][c];if(typeof value!=='number'||!Number.isFinite(value))continue;
    const score=value>0&&value<=1?value*100:value;
    const address=XLSX.utils.encode_cell({r,c});
    book.Sheets[name][address]={...book.Sheets[name][address],t:'n',v:score,z:'0.00'};
    delete book.Sheets[name][address].w;rows[r][c]=score;
  }
  const col = rows[h].findIndex(v => key(v) === 'storeid');
  const dateCol = rows[h].findIndex(v => key(v) === 'submitdate');
  const identity = (r, id, date) => `${storeKey(r[id])}|${dateKey(dateVal(r[date]))}`;
  const allowed = new Set(rows.slice(h+1).filter(r => storeKey(r[col])).map(r => identity(r,col,dateCol)));
  const excluded = {};
  for (const section of book.SheetNames.filter(n => /^section[abc]/.test(key(n)))) {
    const data = XLSX.utils.sheet_to_json(book.Sheets[section], {header:1,defval:''});
    const header = data.findIndex(r => r.some(v => key(v) === 'storeid') && r.some(v => key(v) === 'submitdate'));
    if (header < 0) continue;
    const id = data[header].findIndex(v => key(v) === 'storeid');
    const date = data[header].findIndex(v => key(v) === 'submitdate');
    const selected = new Map();
    for (const row of data.slice(header+1)) {
      if (storeKey(row[id]) && allowed.has(identity(row,id,date))) selected.set(identity(row,id,date),row);
    }
    const kept = [...selected.values()];
    excluded[section] = data.slice(header+1).filter(r=>storeKey(r[id])).length - kept.length;
    if (excluded[section]) {
      book.Sheets[section] = XLSX.utils.aoa_to_sheet([...data.slice(0,header+1), ...kept]);
      formatReportDates(book.Sheets[section]);
    }
  }
  return {book, excluded};
}
export function restrictReportSource(source) {
  const {book} = restrictSectionsToMaster(XLSX.read(source,{type:'array',cellNF:true}));
  return XLSX.write(book,{type:'array',bookType:'xlsx'});
}
