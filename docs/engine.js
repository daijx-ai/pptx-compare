"use strict";
// Read only the parts used for comparison. No extraction or relationship fetching.
const MiB = 1048576;
function check(ok, message="invalid"){ if (!ok) throw new Error(message); }
function crc32(bytes) {
  let n = -1;
  for (const b of bytes) {
    n ^= b;
    for (let j=0;j<8;j++) n = (n>>>1)^((n&1)?0xedb88320:0);
  }
  return (n^-1)>>>0;
}
async function archive(file) {
  check(file.size<=64*MiB,"large");
  const view = new DataView(await file.arrayBuffer());
  const u16=i=>view.getUint16(i,true), u32=i=>view.getUint32(i,true);
  const bytes=(i,n)=>new Uint8Array(view.buffer,i,n);
  const decode=b=>new TextDecoder("utf-8",{fatal:true}).decode(b);
  let end=view.byteLength-22;
  while(end>=0 && end>=view.byteLength-65557 && u32(end)!==0x06054b50) end--;
  check(end>=0 && u32(end)===0x06054b50 && u16(end+10)<=5000);
  const entries=new Map();
  let i=u32(end+16), total=0;
  for(let j=0;j<u16(end+10);j++){
    check(u32(i)===0x02014b50 && !(u16(i+8)&1));
    const key=decode(bytes(i+46,u16(i+28))), p=u32(i+42), size=u32(i+24);
    check(!entries.has(key) && u32(p)===0x04034b50);
    check(!/vba|activeX|embeddings\//i.test(key),"unsafe");
    total+=size;
    check(total<=160*MiB && size<=24*MiB,"large");
    entries.set(key,{size,method:u16(i+10),crc:u32(i+16),
      data:bytes(p+30+u16(p+26)+u16(p+28),u32(i+20))});
    i+=46+u16(i+28)+u16(i+30)+u16(i+32);
  }
  async function read(key) {
    const e=entries.get(key);
    check(e && [0,8].includes(e.method));
    let result=e.data;
    if(e.method===8){
      check(typeof DecompressionStream!=="undefined","browser");
      const stream=new Blob([e.data]).stream().pipeThrough(new DecompressionStream("deflate-raw")).getReader();
      result=new Uint8Array(e.size);
      let offset=0;
      for(;;){
        const part=await stream.read();
        if(part.done) break;
        if(offset+part.value.length>e.size){await stream.cancel();throw new Error("large");}
        result.set(part.value,offset); offset+=part.value.length;
      }
      check(offset===e.size);
    }
    check(result.length===e.size && crc32(result)===e.crc);
    return result;
  }
  async function xml(key) {
    check(entries.has(key) && entries.get(key).size<=5*MiB);
    const text=decode(await read(key));
    check(!/<!DOCTYPE|<!ENTITY|<\?xml-stylesheet|macroEnabled/i.test(text),"unsafe");
    const doc=new DOMParser().parseFromString(text,"application/xml");
    check(!doc.querySelector("parsererror"));
    return doc.documentElement;
  }
  return {entries,read,xml};
}
const allTags=(node,tag)=>Array.from(node?.getElementsByTagNameNS("*",tag) || []);
const one=(node,tag)=>node?.getElementsByTagNameNS("*",tag)[0];
const attr=(el,key)=>el?.getAttribute(key)??"";
const relAttr=(el,key)=>Array.from(el?.attributes||[]).find(a=>a.localName===key && a.namespaceURI)?.value;
const rgb=node=>{const v=attr(one(node,"srgbClr"),"val");return /^[0-9a-f]{6}$/i.test(v)?"#"+v:"";};
function chartPoints(root){
  const points=new Map();
  function read(container){
    const entries=new Map();
    for(const point of allTags(container,"pt")){
      const index=attr(point,"idx"),value=one(point,"v")?.textContent;
      if(!index||!value||entries.has(index))return null;
      entries.set(index,value);
    }
    return entries.size && String(entries.size)===attr(one(container,"ptCount"),"val")?entries:null;
  }
  for(const series of allTags(root,"ser")){
    const id=attr(one(series,"idx"),"val"),title=one(one(series,"tx"),"v")?.textContent;
    const labels=read(one(series,"cat")),values=read(one(series,"val"));
    if(!id||!title||!labels||!values||labels.size!==values.size)return null;
    for(const [index,value] of values){
      const key=id+":"+index;
      if(!labels.has(index)||points.has(key))return null;
      points.set(key,[title,labels.get(index),value]);
    }
  }
  return points.size?points:null;
}
async function parseSlides(file) {
  const zip=await archive(file),rels=new Map(),media=new Map();
  await zip.xml("[Content_Types].xml");
  for(const path of zip.entries.keys()){
    if(!/\.rels$/i.test(path))continue;
    const folder=path.split("_rels/")[0], table=new Map();
    for(const e of (await zip.xml(path)).children){
      const v=decodeURIComponent(attr(e,"Target")),id=attr(e,"Id");
      check(!/^external$/i.test(attr(e,"TargetMode")) && !/[:\\]|^\/\//.test(v),"unsafe");
      check(!table.has(id) && v);
      table.set(id,new URL(v,"https://package.invalid/"+folder).pathname.slice(1).split("/").map(decodeURIComponent).join("/"));
    }
    rels.set(path.replace("_rels/","").slice(0,-5),table);
  }
  async function loadImage(path,warnings){
    if(!path||!zip.entries.get(path)?.size){warnings.add("broken");return null;}
    if(!media.has(path)){
      const bytes=await zip.read(path);
      const hash=Array.from(new Uint8Array(await crypto.subtle.digest("SHA-256",bytes))).join(".");
      const type=bytes[0]===137&&bytes[1]===80?"image/png":bytes[0]===255&&bytes[1]===216?"image/jpeg":"";
      media.set(path,{hash,blob:type?new Blob([bytes],{type}):null});
    }
    const m=media.get(path);
    if(!m.blob)warnings.add("complex");
    return m;
  }
  const main="ppt/presentation.xml", root=await zip.xml(main), size=one(root,"sldSz");
  const width=+attr(size,"cx"), height=+attr(size,"cy"), list=allTags(one(root,"sldIdLst"),"sldId");
  check(width>0 && height>0 && width/height<=8 && height/width<=8 && list.length);
  check(list.length<=120,"large");
  const slides=[],ids=new Set(),files=new Set();
  for(const entry of list) {
    const id=attr(entry,"id"), part=rels.get(main)?.get(relAttr(entry,"id"));
    check(id && !ids.has(id) && part && !files.has(part));
    ids.add(id); files.add(part);
    const slide=await zip.xml(part), tree=one(slide,"spTree"), parts=new Map(), warnings=new Set();
    check(tree && slide.localName==="sld");
    if(one(slide,"timing"))warnings.add("animation");
    for(const item of tree.children){
      const kind=item.localName;
      if(["nvGrpSpPr","grpSpPr","extLst"].includes(kind))continue;
      if(!["sp","pic","cxnSp","graphicFrame"].includes(kind)){warnings.add("complex");continue;}
      let chart=null;
      if(kind==="graphicFrame"){
        const link=one(item,"chart");
        if(!link)warnings.add("complex");
        else{
          const target=rels.get(part)?.get(relAttr(link,"id"));
          if(target?.startsWith("ppt/charts/")&&zip.entries.has(target))chart=chartPoints(await zip.xml(target));
          if(!chart)warnings.add("noCache");
        }
      }
      const label=one(item,"cNvPr"),key=attr(label,"id");
      check(key && !parts.has(key) && parts.size<1000);
      const transform=one(item,"xfrm"), off=one(transform,"off"),ext=one(transform,"ext");
      const box=off&&ext?[+attr(off,"x"),+attr(off,"y"),+attr(ext,"cx"),+attr(ext,"cy")]:null;
      if(!box || !box.every(Number.isFinite)){warnings.add("inherited");}
      const text=allTags(item,"p").map(p=>allTags(p,"t").map(t=>t.textContent).join("")).join("\n");
      const blip=one(item,"blip"), path=rels.get(part)?.get(relAttr(blip,"embed"));
      const m=blip||kind==="pic"?await loadImage(path,warnings):null;
      const image=m?.blob||null,digest=m?.hash||"";
      const heading=["title","ctrTitle","subTitle"].includes(attr(one(item,"ph"),"type"))||
        /^(?:标题|副标题|主标题|title|subtitle|heading|slide title)\s*\d*$/i.test(attr(label,"name"));
      const run=one(item,"rPr");
      const font=+attr(run,"sz")*127||height/24, bold=attr(run,"b")==="1";
      const ink=rgb(run), fill=rgb(one(one(item,"spPr"),"solidFill"));
      for(const t of allTags(item,"t"))t.textContent="";
      if(off) for(const k of ["x","y"])off.removeAttribute(k);
      if(ext) for(const k of ["cx","cy"])ext.removeAttribute(k);
      if(blip)for(const a of Array.from(blip.attributes))if(a.localName==="embed")blip.removeAttributeNode(a);
      parts.set(key,{kind,chart,heading,name:attr(label,"name")||key,box,text,image,digest,font,bold,ink,fill,
        style:new XMLSerializer().serializeToString(item)});
    }
    const bg=one(slide,"bg"), bgImages=[];
    for(const link of allTags(bg,"blip")){
      bgImages.push(await loadImage(rels.get(part)?.get(relAttr(link,"embed")),warnings));
    }
    if(bgImages.length>1)warnings.add("complex");
    slides.push({id,bgImage:bgImages[0]?.blob,bgHashes:bgImages.map(m=>m?.hash||""),n:slides.length+1,width,height,parts,warnings:[...warnings],bg:rgb(bg),
      backdrop:bg?new XMLSerializer().serializeToString(bg):"",hidden:["false","0"].includes(attr(slide,"show"))});
  }
  return slides;
}

function matchPages(left,right){
  const pairs=new Map(),used=new Set();
  function unique(items,key){
    const index=new Map();
    for(const s of items){const k=key(s);index.set(k,index.has(k)?null:s);}
    return index;
  }
  for(const key of [
    s=>JSON.stringify([...s.parts.values()].map(p=>[p.text,p.digest,p.box,p.kind])),
    s=>[...s.parts.values()].map(p=>p.text).filter(Boolean).join("\n"),s=>s.id
  ]){
    const a=unique(left,key),b=unique(right,key);
    for(const [k,x] of a){
      const y=b.get(k);
      if(k&&x&&y&&!pairs.has(x)&&!used.has(y)){pairs.set(x,y);used.add(y);}
    }
  }
  const rows=left.map(a=>({a,b:pairs.get(a),moved:false}));
  for(const row of rows)row.moved=!!row.b&&rows.some(r=>r.b&&(r.a.n-row.a.n)*(r.b.n-row.b.n)<0);
  for(const b of right)if(!used.has(b))rows.push({a:null,b,moved:false});
  return rows;
}

// Keep signs and separators. tests/quantities.json exercises both implementations.
function quantities(value){
  const pattern=/(?:(?:[+±−(–-]|(?:[¥$€£₩₹₽¢₫₺₿]|US\$|HK\$|USD|CNY|RMB|EUR|GBP|JPY|HKD|CAD|AUD|人民币|美元|欧元|港币|日元|英镑))\s*){0,3}(?:\p{Nd}+(?:[.,:\/]\p{Nd}+)*|[.,]\p{Nd}+)(?:[eE][+−-]?\p{Nd}+)?(?:\s*(?:[%‰‱]|个百分点|万亿|百万|千万|千|万|亿|[kmb](?![a-z])|元|块|(?:[¥$€£₩₹₽¢₫₺₿]|US\$|HK\$|USD|CNY|RMB|EUR|GBP|JPY|HKD|CAD|AUD|人民币|美元|欧元|港币|日元|英镑))){0,3}/giu;
  return (value.normalize("NFKC").match(pattern)||[]).map(s=>s.replace(/\s+/g,""));
}

const scopePattern=/单位|范围|口径|币种|时段|期间|地区|区域|统计对象|^\s*(?:[百千万亿]*元|美元|%|‰)\s*$|\b(?:units?|scope|range|currency|period|region)\b/i;
function comparePage({a,b,moved},expected){
  const changes=[];
  function add(type,detail="",key="",planned=false){changes.push({type,detail,key,planned});}
  if(!a||!b){add(a?"removed":"added");return changes;}
  if(moved)add("order",a.n+" → "+b.n);
  if(a.id!==b.id)add("identity");
  if(a.hidden!==b.hidden)add("hidden");
  if(a.width!==b.width||a.height!==b.height)add("canvas");
  if(JSON.stringify(a.bgHashes)!==JSON.stringify(b.bgHashes))add("bgImage");
  if(a.backdrop!==b.backdrop)add("background",a.bg&&b.bg?a.bg+" → "+b.bg:"");
  for(const type of new Set([...a.warnings,...b.warnings]))add(type);
  const order=(x,y)=>[...x.parts.keys()].filter(k=>y.parts.has(k)).join(",");
  if(order(a,b)!==order(b,a))add("layers");
  const mm=v=>+(v/36000).toFixed(2);
  for(const key of new Set([...a.parts.keys(),...b.parts.keys()])){
    const p=a.parts.get(key), q=b.parts.get(key);
    if(!p||!q){
      const o=p||q;
      add(o.kind==="pic"?(p?"lost":"newImage"):(p?"lostItem":"newItem"),o.text||o.name,key);continue;
    }
    if(p.chart||q.chart){
      const old=p.chart||new Map(),fresh=q.chart||new Map();
      for(const point of new Set([...old.keys(),...fresh.keys()])){
        const x=old.get(point),y=fresh.get(point);
        if(JSON.stringify(x)===JSON.stringify(y))continue;
        const detail=x&&y&&x[0]===y[0]&&x[1]===y[1]?x.join(" · ")+" → "+y[2]:
          (x?.join(" · ")||"—")+" → "+(y?.join(" · ")||"—");
        add("chart",detail,key);
      }
    }
    if(p.text!==q.text){
      const numeric=JSON.stringify(quantities(p.text))!==JSON.stringify(quantities(q.text));
      const scope=[p.name,q.name,p.text,q.text].some(v=>scopePattern.test(v));
      const allowed=expected.has(a.n+"#"+key)||(expected.has(a.n)&&!!p.heading&&!!q.heading);
      add(numeric?"number":scope?"scope":"text",p.text+" → "+q.text,key,
        !numeric&&!scope&&allowed&&p.kind==="sp"&&q.kind==="sp"&&!!p.text.trim()&&!!q.text.trim());
    }
    if(p.digest!==q.digest)add(!q.digest?"lost":!p.digest?"newImage":"image",p.name,key);
    if(p.box&&q.box){
      const d=q.box.map((n,i)=>n-p.box[i]);
      if(d[0]||d[1])add("move",p.name+" · Δx "+mm(d[0])+" / Δy "+mm(d[1])+" mm",key);
      if(d[2]||d[3])add("resize",p.box.slice(2).map(mm).join(" × ")+" → "+q.box.slice(2).map(mm).join(" × ")+" mm",key);
    }else if(p.box!==q.box)add("position",p.name,key);
    if(p.style!==q.style)add("style",p.name,key);
  }
  if([...expected].some(n=>n===a.n||String(n).startsWith(a.n+"#"))&&!changes.some(x=>x.planned||["number","scope"].includes(x.type)))add("noText");
  return changes;
}

function pixelDiff(before,after,mask,skip=new Uint8Array(0)){
  let changed=0,extra=0;
  for(let i=0;i<before.length;i+=4){
    const hit=Math.max(Math.abs(before[i]-after[i]),Math.abs(before[i+1]-after[i+1]),Math.abs(before[i+2]-after[i+2]))>32;
    if(hit){changed++; if(!skip[i/4])extra++;}
    const v=180+Math.round(after[i+1]*.28);
    mask[i]=hit?246:v;mask[i+1]=hit?72:v;mask[i+2]=hit?36:v;mask[i+3]=255;
  }
  return {changed,extra};
}
