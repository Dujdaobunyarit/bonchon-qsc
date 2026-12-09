// Grow the existing template's AC row while retaining its chart styles and slide layout.
export async function expandAcChartSlots(zip, group, maps, count) {
  if(count<=3)return;
  const ns={p:'http://schemas.openxmlformats.org/presentationml/2006/main',a:'http://schemas.openxmlformats.org/drawingml/2006/main',c:'http://schemas.openxmlformats.org/drawingml/2006/chart',r:'http://schemas.openxmlformats.org/officeDocument/2006/relationships'};
  const parse=s=>new DOMParser().parseFromString(s,'application/xml');
  const serialize=d=>new XMLSerializer().serializeToString(d);
  const elements=(d,n,k)=>[...d.getElementsByTagNameNS(n,k)];
  let next=Math.max(...Object.keys(zip.files).map(p=>Number(p.match(/^ppt\/charts\/chart(\d+)\.xml$/)?.[1]||0)))+1;
  const types=parse(await zip.file('[Content_Types].xml').async('string'));
  for(const [type,slide] of [['bar',4+group*2],['pie',5+group*2]]) {
    const path=`ppt/slides/slide${slide}.xml`,relPath=`ppt/slides/_rels/slide${slide}.xml.rels`;
    const doc=parse(await zip.file(path).async('string')), rel=parse(await zip.file(relPath).async('string'));
    const frames=maps[type].slice(1).map(number=>{
      const relation=elements(rel,'*','Relationship').find(r=>r.getAttribute('Target')?.endsWith(`/chart${number}.xml`));
      const id=relation?.getAttribute('Id');
      const frame=elements(doc,ns.p,'graphicFrame').find(f=>elements(f,ns.c,'chart')[0]?.getAttributeNS(ns.r,'id')===id);
      if(!frame)throw Error('ไม่พบช่อง AC ใน PowerPoint Template');return frame;
    });
    const original=frames[2], originalChart=maps[type][3];
    let shapeId=Math.max(...elements(doc,ns.p,'cNvPr').map(e=>Number(e.getAttribute('id')||0)))+1;
    for(let j=3;j<count;j++){
      const number=next++,id=`rIdExtraAC${number}`,frame=original.cloneNode(true);
      elements(frame,ns.p,'cNvPr')[0].setAttribute('id',String(shapeId++));
      elements(frame,ns.p,'cNvPr')[0].setAttribute('name',`AC Chart ${number}`);
      elements(frame,ns.c,'chart')[0].setAttributeNS(ns.r,'r:id',id);
      original.parentNode.appendChild(frame);frames.push(frame);maps[type].push(number);
      const relation=rel.createElementNS(rel.documentElement.namespaceURI,'Relationship');
      relation.setAttribute('Id',id);relation.setAttribute('Type',ns.r+'/chart');relation.setAttribute('Target',`../charts/chart${number}.xml`);rel.documentElement.appendChild(relation);
      zip.file(`ppt/charts/chart${number}.xml`,await zip.file(`ppt/charts/chart${originalChart}.xml`).async('string'));
      const oldRel=zip.file(`ppt/charts/_rels/chart${originalChart}.xml.rels`);if(oldRel)zip.file(`ppt/charts/_rels/chart${number}.xml.rels`,await oldRel.async('string'));
      const override=types.createElementNS(types.documentElement.namespaceURI,'Override');override.setAttribute('PartName',`/ppt/charts/chart${number}.xml`);override.setAttribute('ContentType','application/vnd.openxmlformats-officedocument.drawingml.chart+xml');types.documentElement.appendChild(override);
    }
    const transform=f=>elements(f,ns.p,'xfrm')[0];
    const x=f=>Number(elements(transform(f),ns.a,'off')[0].getAttribute('x'));
    const width=f=>Number(elements(transform(f),ns.a,'ext')[0].getAttribute('cx'));
    const left=Math.min(...frames.slice(0,3).map(x)),right=Math.max(...frames.slice(0,3).map(f=>x(f)+width(f)));
    const gap=100000,cell=Math.floor((right-left-gap*(count-1))/count);
    frames.forEach((frame,i)=>{elements(transform(frame),ns.a,'off')[0].setAttribute('x',String(left+i*(cell+gap)));elements(transform(frame),ns.a,'ext')[0].setAttribute('cx',String(cell));});
    zip.file(path,serialize(doc));zip.file(relPath,serialize(rel));
  }
  zip.file('[Content_Types].xml',serialize(types));
}
