import {test} from 'node:test';import assert from 'node:assert/strict';import fs from 'node:fs';import * as X from 'xlsx';import {monthlyScores} from '../app/qsc-monthly.js';
// The template holds company data and is not committed; it is stored in Supabase.
const tpl='public/score-audit-template.xlsx', hasTpl=fs.existsSync(tpl);
const opt={skip:!hasTpl&&'public/score-audit-template.xlsx not present'};
const rows=hasTpl?X.utils.sheet_to_json(X.read(fs.readFileSync(tpl)).Sheets['Q.S.C.2026'],{header:1,defval:''}):[];
test('confirmed monthly counts survive partial historical reports',opt,()=>{
 const scores=monthlyScores(rows,[{storeId:'BC52002',date:new Date(2026,7,3,12),score:1}]);
 for(const [m,n] of [[8,90],[9,62],[10,19]])assert.equal([...scores.keys()].filter(k=>k.endsWith('-'+m)).length,n);
 assert.equal(scores.get('BC52002-8'),rows.find(r=>r[5]==='BC52002')[14]);
});
test('only newer reports through selected cutoff update monthly totals',opt,()=>{
 const audits=[{storeId:'BC52002',date:new Date(2026,9,21,12),score:91}];
 assert.equal(monthlyScores(rows,audits,'2026-10-16').get('BC52002-10'),undefined);
 assert.equal(monthlyScores(rows,audits,'2026-10-21').get('BC52002-10'),.91);
});

test('OM monthly totals use OM reports and respect selected end date',opt,async()=>{
 const {monthlyOmScores}=await import('../app/qsc-monthly.js');
 const audits=[{storeId:'BC1',date:new Date(2026,9,1,12),score:70},{storeId:'BC1',date:new Date(2026,9,19,12),score:90},{storeId:'BC2',date:new Date(2026,9,2,12),score:80}];
 assert.equal(monthlyOmScores(audits,'2026-10-16').get('BC1-10'),.7);
 assert.equal(monthlyOmScores(audits,'2026-10-21').get('BC1-10'),.9);
 assert.equal(monthlyOmScores(audits,'2026-10-21').size,2);
});

test('combined scope keeps history, adds OM and chooses latest inspection per store',opt,async()=>{
 const {monthlyCombinedScores}=await import('../app/qsc-monthly.js');
 const qc=[{storeId:'BC1',date:new Date(2026,9,19,12),score:90}];
 const om=[{storeId:'BC1',date:new Date(2026,9,20,12),score:80},{storeId:'BC2',date:new Date(2026,9,2,12),score:70}];
 const combined=monthlyCombinedScores(rows,qc,om,'2026-10-21');
 assert.equal(combined.get('BC1-10'),.8);assert.equal(combined.get('BC2-10'),.7);
 assert.equal([...combined.keys()].filter(k=>k.endsWith('-8')).length,90);
 assert.equal(monthlyCombinedScores(rows,qc,om,'2026-10-19').get('BC1-10'),.9);
});
