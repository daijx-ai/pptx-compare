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
      if(kind==="graphicFrame")warnings.add("complex");
      const label=one(item,"cNvPr"),key=attr(label,"id");
      check(key && !parts.has(key) && parts.size<1000);
      const transform=one(item,"xfrm"), off=one(transform,"off"),ext=one(transform,"ext");
      const box=off&&ext?[+attr(off,"x"),+attr(off,"y"),+attr(ext,"cx"),+attr(ext,"cy")]:null;
      if(!box || !box.every(Number.isFinite)){warnings.add("inherited");}
      const text=allTags(item,"p").map(p=>allTags(p,"t").map(t=>t.textContent).join("")).join("\n");
      const blip=one(item,"blip"), path=rels.get(part)?.get(relAttr(blip,"embed"));
      let image=null,digest="";
      if(blip||kind==="pic"){
        if(!path || !zip.entries.get(path)?.size) warnings.add("broken");
        else{
          if(!media.has(path)){
            const bytes=await zip.read(path);
            const hash=Array.from(new Uint8Array(await crypto.subtle.digest("SHA-256",bytes))).join(".");
            const type=bytes[0]===137&&bytes[1]===80?"image/png":bytes[0]===255&&bytes[1]===216?"image/jpeg":"";
            media.set(path,{hash,blob:type?new Blob([bytes],{type}):null});
          }
          const m=media.get(path); digest=m.hash; image=m.blob;
          if(!image)warnings.add("complex");
        }
      }
      const run=one(item,"rPr");
      const font=+attr(run,"sz")*127||height/24, bold=attr(run,"b")==="1";
      const ink=rgb(run), fill=rgb(one(one(item,"spPr"),"solidFill"));
      for(const t of allTags(item,"t"))t.textContent="";
      if(off) for(const k of ["x","y"])off.removeAttribute(k);
      if(ext) for(const k of ["cx","cy"])ext.removeAttribute(k);
      if(blip)for(const a of Array.from(blip.attributes))if(a.localName==="embed")blip.removeAttributeNode(a);
      parts.set(key,{kind,name:attr(label,"name")||key,box,text,image,digest,font,bold,ink,fill,
        style:new XMLSerializer().serializeToString(item)});
    }
    const bg=one(slide,"bg");
    slides.push({id,n:slides.length+1,width,height,parts,warnings:[...warnings],bg:rgb(bg),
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

function comparePage({a,b,moved},expected){
  const changes=[];
  function add(type,detail="",key="",planned=false){changes.push({type,detail,key,planned});}
  if(!a||!b){add(a?"removed":"added");return changes;}
  if(moved)add("order",a.n+" → "+b.n);
  if(a.id!==b.id)add("identity");
  if(a.hidden!==b.hidden)add("hidden");
  if(a.width!==b.width||a.height!==b.height)add("canvas");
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
    if(p.text!==q.text){
      const numeric=JSON.stringify(quantities(p.text))!==JSON.stringify(quantities(q.text));
      add(numeric?"number":"text",p.text+" → "+q.text,key,
        !numeric&&expected.has(a.n)&&p.kind==="sp"&&q.kind==="sp"&&!!p.text.trim()&&!!q.text.trim());
    }
    if(p.digest!==q.digest)add(!q.digest?"lost":!p.digest?"newImage":"image",p.name,key);
    if(p.box&&q.box){
      const d=q.box.map((n,i)=>n-p.box[i]);
      if(d[0]||d[1])add("move",p.name+" · Δx "+mm(d[0])+" / Δy "+mm(d[1])+" mm",key);
      if(d[2]||d[3])add("resize",p.box.slice(2).map(mm).join(" × ")+" → "+q.box.slice(2).map(mm).join(" × ")+" mm",key);
    }else if(p.box!==q.box)add("position",p.name,key);
    if(p.style!==q.style)add("style",p.name,key);
  }
  if(expected.has(a.n)&&!changes.some(x=>x.planned||x.type==="number"))add("noText");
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
