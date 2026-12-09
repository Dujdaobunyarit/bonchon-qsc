import * as XLSX from 'xlsx';
const key=v=>String(v??'').trim().toLowerCase().replace(/[\s_]/g,'');
export function applyOrganizationToReport(book, organization) {
  const stores=new Map(organization.map(o=>[String(o.storeId).toUpperCase(),o]));
  for(const name of book.SheetNames){
    const sheet=book.Sheets[name];const rows=XLSX.utils.sheet_to_json(sheet,{header:1,defval:''});
    const h=rows.findIndex(row=>row.some(v=>key(v)==='storeid'));
    if(h<0)continue;
    const id=rows[h].findIndex(v=>key(v)==='storeid');
    const fields=[['om','om'],['areacoach','ac'],['province','province']];
    rows.slice(h+1).forEach((row,index)=>{
      const org=stores.get(String(row[id]).trim().toUpperCase());if(!org)return;
      for(const [header,field] of fields){
        const c=rows[h].findIndex(v=>key(v)===header),value=org[field];if(c<0||!value)continue;
        const address=XLSX.utils.encode_cell({r:h+1+index,c});
        sheet[address]={...sheet[address],t:'s',v:value};delete sheet[address].w;delete sheet[address].f;
      }
    });
  }
  return book;
}
