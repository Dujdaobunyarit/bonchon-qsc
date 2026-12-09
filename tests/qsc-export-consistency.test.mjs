import {test} from 'node:test';import assert from 'node:assert/strict';import * as X from 'xlsx';
import {applyOrganizationToReport} from '../app/qsc-org-export.js';import {restrictSectionsToMaster} from '../app/qsc-master.js';
test('history export uses current organization without changing inspection dates or scores',()=>{const w=X.utils.book_new();X.utils.book_append_sheet(w,X.utils.aoa_to_sheet([['Store Id','Submit Date','OM','Area Coach','Province','Form Score%'],['BC1',46324,'Matapon','Old AC','Old province',77]]),'1. QSC Form_Mar2026_ v.3.4_');applyOrganizationToReport(w,[{storeId:'BC1',om:'Kanjana (Aor)',ac:'New AC',province:'Bangkok'}]);assert.deepEqual(X.utils.sheet_to_json(w.Sheets[w.SheetNames[0]])[0],{'Store Id':'BC1','Submit Date':46324,OM:'Kanjana (Aor)','Area Coach':'New AC',Province:'Bangkok','Form Score%':77});});
test('mixed decimal percentages match dashboard percentage points in raw exports',()=>{const w=X.utils.book_new();X.utils.book_append_sheet(w,X.utils.aoa_to_sheet([['Store Id','Submit Date','Form Score%','SECTION A'],['BC1',46324,.77,.85],['BC2',46324,90,95]]),'1. QSC Form_Mar2026_ v.3.4_');restrictSectionsToMaster(w);const rows=X.utils.sheet_to_json(w.Sheets[w.SheetNames[0]]);assert.equal(rows[0]['Form Score%'],77);assert.equal(rows[0]['SECTION A'],85);assert.equal(rows[1]['Form Score%'],90);});

test('QC and OM reordered main columns preserve both dates and scores in combined export',async()=>{
 const {combineReports}=await import('../app/qsc-combined.js');
 const make=(rows)=>{const w=X.utils.book_new();X.utils.book_append_sheet(w,X.utils.aoa_to_sheet(rows),'1. QSC Form_Mar2026_ v.3.4_');return X.write(w,{type:'array',bookType:'xlsx'});};
 const a=make([['Store Id','Sign Date','Form Score%'],['BC1',46324,90]]);
 const b=make([['Form Score%','Submit Date','Store Id'],[77,46324,'BC2']]);
 const w=X.read(combineReports(a,b));const rows=X.utils.sheet_to_json(w.Sheets[w.SheetNames[0]]);assert.equal(rows.length,2);assert.equal(rows[1]['Store Id'],'BC2');assert.equal(rows[1]['Submit Date'],46324);assert.equal(rows[1]['Form Score%'],77);assert.equal(rows[1]['ประเภทผู้ตรวจ'],'OM');
});
