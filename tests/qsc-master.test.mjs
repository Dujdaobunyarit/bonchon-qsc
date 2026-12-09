import {test} from 'node:test';import assert from 'node:assert/strict';import * as X from 'xlsx';
import {restrictSectionsToMaster} from '../app/qsc-master.js';import {combineReports} from '../app/qsc-combined.js';
const make=(id,extra)=>{const w=X.utils.book_new();for(const name of ['1. QSC Form_Mar2026_ v.3.4_','SECTION A _ คุณภาพอาหาร','SECTION B_ พื้นที่บริการ และกา','SECTION C_ ความสะอาด และความปล'])X.utils.book_append_sheet(w,X.utils.aoa_to_sheet([['Questions'],['Store Id','Submit Date','Form Score%'],[id,46000,85],...(name.startsWith('SECTION')?[[extra,46000,0]]:[])]),name);return w;};
test('all sections use main store list and leave main scores unchanged',()=>{
 const w=make('BC1','BC2');const {excluded}=restrictSectionsToMaster(w);assert.deepEqual(Object.values(excluded),[1,1,1]);
 for(const n of w.SheetNames){const r=X.utils.sheet_to_json(w.Sheets[n],{range:1});assert.equal(r.length,1);assert.equal(r[0]['Store Id'],'BC1');assert.equal(r[0]['Form Score%'],85);}
});
test('combined reports filter each source before union, including single source export',()=>{
 const write=w=>X.write(w,{type:'array',bookType:'xlsx'});
 for(const data of [combineReports(write(make('BC1','BC2')),write(make('BC2','BC1'))),combineReports(null,write(make('BC1','BC2')))]){
 const w=X.read(data);const main=X.utils.sheet_to_json(w.Sheets[w.SheetNames[0]],{range:1});
 for(const n of w.SheetNames.slice(1)){const r=X.utils.sheet_to_json(w.Sheets[n],{range:1});assert.equal(r.length,main.length);assert.deepEqual(r.map(x=>x['Store Id']),main.map(x=>x['Store Id']));}
 }
});
