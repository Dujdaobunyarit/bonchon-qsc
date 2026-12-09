import { test } from 'node:test';
import assert from 'node:assert/strict';
import * as XLSX from 'xlsx';
import { mergeHistory } from '../app/qsc-history.js';
const file = rows => { const w = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(w, XLSX.utils.aoa_to_sheet([['Store Id','Submit Date','Form Score%'], ...rows]), 'Report'); return XLSX.write(w,{type:'array',bookType:'xlsx'}); };
const rows = data => {const w=XLSX.read(data); return XLSX.utils.sheet_to_json(w.Sheets.Report,{header:1}).slice(1);};
test('August and September survive October; reupload updates only the same store and day',()=>{
 let data=mergeHistory(file([['01','01/08/2026',70],['01','01/09/2026',80]]),file([['01','01/10/2026',90]]));
 assert.equal(rows(data).length,3);
 data=mergeHistory(data,file([['01','01/09/2026',85]]));
 assert.equal(rows(data).length,3);
 assert.equal(rows(data).find(r=>r[1]==='01/09/2026')[2],85);
 assert.equal(rows(data).find(r=>r[1]==='01/08/2026')[2],70);
 assert.equal(rows(mergeHistory(data,file([['01','01/09/2026',85]]))).length,3);
});
test('invalid dates do not replace stored history',()=>assert.throws(()=>mergeHistory(null,file([['01','bad',80]]))));
