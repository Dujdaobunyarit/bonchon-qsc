import {test} from 'node:test';import assert from 'node:assert/strict';import * as X from 'xlsx';
import {splitReportByKind,combineReports} from '../app/qsc-combined.js';import {mergeHistory} from '../app/qsc-history.js';
const main='1. QSC Form_Mar2026_ v.3.4_';
function fixture(count,submit=false){const w=X.utils.book_new();const h=['No','Store Id','OM',submit?'Submit Date':'Sign Date','Form Score%','ประเภทผู้ตรวจ'];const r=Array.from({length:count},(_,i)=>[i+1,`BC${i+1}`,'Matapon',46324,90,i<38?'QC':'OM']);X.utils.book_append_sheet(w,X.utils.aoa_to_sheet([h,...r]),main);for(const section of ['A','B','C'])X.utils.book_append_sheet(w,X.utils.aoa_to_sheet([['Store Id','Submit Date'],...r.slice(0,49).map(r=>[r[1],r[3]])]),`SECTION ${section}`);return X.write(w,{type:'array',bookType:'xlsx'});}
test('60 master stores survive when all detail sheets contain only 49 and Submit Date is absent',()=>{
 const parts=splitReportByKind(fixture(60));assert.equal(parts.length,2);
 const merged=combineReports(parts[0].source,parts[1].source),w=X.read(merged);const rows=X.utils.sheet_to_json(w.Sheets[main]);assert.equal(rows.length,60);assert.equal(new Set(rows.map(r=>r['Store Id'])).size,60);assert.ok(rows.every(r=>r['Submit Date']===46324));assert.equal(rows.filter(r=>r['ประเภทผู้ตรวจ']==='OM').length,22);assert.equal(X.utils.sheet_to_json(w.Sheets['SECTION A']).length,49);
});
test('main column changes preserve prior months by header names',()=>{
 const old=fixture(49,true),next=fixture(60);const result=X.read(mergeHistory(old,next,true));assert.equal(X.utils.sheet_to_json(result.Sheets[main]).length,60);
});
