import * as XLSX from 'xlsx';
export function formatReportDates(sheet) {
  if (!sheet?.['!ref']) return sheet;
  const range=XLSX.utils.decode_range(sheet['!ref']);
  for(let r=range.s.r;r<=Math.min(range.e.r,12);r++) for(let c=range.s.c;c<=range.e.c;c++) {
    const v=String(sheet[XLSX.utils.encode_cell({r,c})]?.v??'').toLowerCase().replace(/[\s_]/g,'');
    if(!['submitdate','signdate'].includes(v))continue;
    for(let i=r+1;i<=range.e.r;i++) {
      const cell=sheet[XLSX.utils.encode_cell({r:i,c})];
      if(cell && (cell.t==='n'||cell.t==='d'))cell.z='dd/mm/yyyy';
    }
  }
  return sheet;
}
