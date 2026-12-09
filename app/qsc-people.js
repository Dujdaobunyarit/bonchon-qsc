// Only verified aliases are merged. Unknown names remain distinct.
export function canonicalOm(value) {
  const name = String(value ?? '').normalize('NFKC').trim().replace(/\s+/g,' ');
  if (!name || /^(om|[-–—])$/i.test(name)) return '';
  const first = name.toLowerCase().replace(/\([^)]*\)/g,'').trim().split(/\s+/)[0];
  if (['matapon','mataporn'].includes(first)) return 'Matapon (May)';
  if (first === 'narongchai') return 'Narongchai (Note)';
  if (first === 'pattarawan') return 'Pattarawan (Kaew)';
  return name;
}
export function normalizeReportOms(book) {
  for (const name of book.SheetNames) {
    const sheet=book.Sheets[name]; if(!sheet['!ref']) continue;
    // Find OM headers without rewriting layouts or formulas.
    const columns=[];
    for(const [address,cell] of Object.entries(sheet)) {
      if(address.startsWith('!') || String(cell?.v??'').trim().toLowerCase()!=='om') continue;
      const position=/^([A-Z]+)(\d+)$/.exec(address);
      if(position && Object.entries(sheet).some(([a,c])=>a.match(/\d+$/)?.[0]===position[2] && /^(store\s*id|store|area\s*coach)$/i.test(String(c?.v??'').trim())))columns.push([position[1],Number(position[2])]);
    }
    for(const [address,cell] of Object.entries(sheet)) {
      const p=/^([A-Z]+)(\d+)$/.exec(address);if(!p||!columns.some(([c,r])=>c===p[1]&&Number(p[2])>r))continue;
      if(cell.t==='s' && !cell.f) {cell.v=canonicalOm(cell.v);delete cell.w;}
    }
  }
  return book;
}
