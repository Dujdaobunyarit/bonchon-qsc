import { restrictReportSource } from './qsc-master.js';
import * as XLSX from 'xlsx';
import { formatReportDates } from './qsc-date-format.js';
const key=v=>String(v??'').toLowerCase().replace(/[\s_]/g,'');
export function reportKind(filename, fallback='r') {
  return /(?:^|[\s_])OM(?:[\s_(.]|$)/i.test(filename) ? 'm' : /(?:^|[\s_])QC(?:[\s_(.]|$)/i.test(filename) ? 'r' : fallback;
}
export function combineReports(qc, om) {
  if (qc) qc = restrictReportSource(qc);
  if (om) om = restrictReportSource(om);
  if (!qc) return om;
  if (!om) return qc;
  const left=XLSX.read(qc,{type:'array'}),right=XLSX.read(om,{type:'array'});
  const out=XLSX.utils.book_new();
  for(const name of new Set([...left.SheetNames,...right.SheetNames])) {
    const tables=[];
    for(const [book,kind] of [[left,'QC'],[right,'OM']]) {
      const sheet=book.Sheets[name];if(!sheet)continue;
      const rows=XLSX.utils.sheet_to_json(sheet,{header:1,defval:''});
      const h=rows.findIndex(r=>r.some(v=>key(v)==='storeid')&&r.some(v=>key(v)==='submitdate'));
      if(h<0)continue;
      const store=rows[h].findIndex(v=>key(v)==='storeid');
      const width=Math.max(...rows.slice(0,h+1).map(r=>r.length));
      const kindCol=rows[h].findIndex(v=>String(v).trim()==='ประเภทผู้ตรวจ');
      const prefix=rows.slice(0,h+1).map((r,i)=>{const x=[...r];while(x.length<width)x.push('');if(kindCol<0)x.push(i===h?'ประเภทผู้ตรวจ':'');return x;});
      const data=rows.slice(h+1).filter(r=>r[store]).map(r=>{const x=[...r];while(x.length<width)x.push('');x[kindCol<0?width:kindCol]=kind;return x;});
      tables.push({prefix,data});
    }
    if(!tables.length)continue;
    let output=[...tables[0].prefix,...tables.flatMap(t=>t.data)];
    if(key(name)===key('1. QSC Form_Mar2026_ v.3.4_')) {
      const headers=[];
      for(const t of tables)for(const field of t.prefix.at(-1))if(!headers.some(v=>key(v)===key(field)))headers.push(field);
      const prefix=tables[0].prefix.slice(0,-1).map(row=>{const r=[...row];while(r.length<headers.length)r.push('');return r;});
      const data=tables.flatMap(t=>{const original=t.prefix.at(-1).map(key);return t.data.map(row=>headers.map(field=>{const index=original.indexOf(key(field));return index<0?'':row[index];}));});
      output=[...prefix,headers,...data];
    }
    XLSX.utils.book_append_sheet(out,XLSX.utils.aoa_to_sheet(output),name);
  }
  for (const name of out.SheetNames) formatReportDates(out.Sheets[name]);
  return XLSX.write(out,{type:'array',bookType:'xlsx'});
}

export function splitReportByKind(source) {
  const cleaned=restrictReportSource(source), book=XLSX.read(cleaned,{type:'array'});
  const name=book.SheetNames.find(n=>key(n)===key('1. QSC Form_Mar2026_ v.3.4_'));
  const rows=XLSX.utils.sheet_to_json(book.Sheets[name],{header:1,defval:''});
  const h=rows.findIndex(r=>r.some(v=>key(v)==='storeid'));
  const col=rows[h].findIndex(v=>String(v).trim()==='ประเภทผู้ตรวจ');
  if(col<0)return null;
  const kinds=new Set(rows.slice(h+1).filter(r=>r[1]).map(r=>String(r[col]).trim().toUpperCase()));
  if(!kinds.has('QC')||!kinds.has('OM'))return null;
  if([...kinds].some(k=>!['QC','OM'].includes(k)))throw Error('พบประเภทผู้ตรวจที่ไม่ใช่ QC/OM กรุณาตรวจชีทหลัก');
  return ['QC','OM'].map(kind=>{
    const copy=XLSX.read(cleaned,{type:'array'});
    copy.Sheets[name]=XLSX.utils.aoa_to_sheet([...rows.slice(0,h+1),...rows.slice(h+1).filter(r=>String(r[col]).trim().toUpperCase()===kind)]);
    return {kind,source:restrictReportSource(XLSX.write(copy,{type:'array',bookType:'xlsx'}))};
  });
}
