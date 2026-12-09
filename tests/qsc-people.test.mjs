import {test} from 'node:test';import assert from 'node:assert/strict';import {canonicalOm,normalizeReportOms} from '../app/qsc-people.js';import * as X from 'xlsx';
test('verified OM aliases collapse into three groups without dropping Kaew',()=>{
 const names=['Matapon (May)','Matapon','mataporn(may)','Narongchai (Note)','Narongchai Itsaranititham','Pattarawan (Kaew)','Pattarawan Pluemsumran'];
 const groups=new Map();for(const n of names){const k=canonicalOm(n);groups.set(k,(groups.get(k)||0)+1);}
 assert.equal(groups.size,3);assert.equal(groups.get('Pattarawan (Kaew)'),2);assert.equal(groups.get('Matapon (May)'),3);
 assert.equal(canonicalOm('OM'),'');assert.equal(canonicalOm('Other Person'),'Other Person');
});
test('raw report OM cells are normalized without changing scores',()=>{const w=X.utils.book_new();X.utils.book_append_sheet(w,X.utils.aoa_to_sheet([['OM','Score','Store Id'],['Pattarawan Pluemsumran',85,'BC1']]),'Data');normalizeReportOms(w);assert.equal(w.Sheets.Data.A2.v,'Pattarawan (Kaew)');assert.equal(w.Sheets.Data.B2.v,85);});
