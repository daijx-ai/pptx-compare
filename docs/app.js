"use strict";
/** @returns {any} */
function el(id){return document.getElementById(id);}
let en=navigator.language.toLowerCase().startsWith("en");
const t=(zh,english)=>en?english:zh;
const words={
  invalid:["无法读取，请选两份有效的 PPTX，或两张 PNG、JPEG、WebP 图片。","Choose two valid PPTX files or two PNG, JPEG or WebP images."],
  large:["文件太大或页数超限，请缩小文件后重试。","Size or page limit exceeded. Try smaller files."],
  unsafe:["不支持外链、宏或嵌入对象（含 Excel），已停止读取。","External links, macros or embedded objects including Excel are unsupported. Reading stopped."],
  browser:["请使用支持原生解压的新版浏览器。","Please use a current browser with native decompression."],
  pair:["请选择相同类型的两个文件，暂不支持 PDF。","Choose the same type on both sides. PDF is not supported."],
  pages:["请填写原页码或页码#对象编号，用逗号隔开。","Use a valid page or page#object ID, separated by commas."],
  photos:["每版导出图需覆盖所有页，文件名末尾从 1 连续编号。","Supply every page in each set. End file names with consecutive numbers from 1."],
  sizes:["图像尺寸不同，未做像素比较。","Different pixel dimensions. Pixel comparison skipped."],
  missing:["再选另一版即可开始对比。","Select the other version to compare."],
  blank:["拖入两份文件，或点击「试用示例」。","Drop a pair of files or try the demo."],
  busy:["正在本机比对…","Comparing locally…"],none:["所查项未见变化","No changes detected within scope"],
  order:["页序变化","Reordered"],removed:["缺页或未配对","Missing or unmatched"],added:["新增或未配对","New or unmatched"],
  identity:["页面 ID 变化，核对配对","Page ID changed, verify match"],hidden:["隐藏状态","Visibility"],
  canvas:["页面尺寸","Slide size"],background:["背景变化","Background"],animation:["动画需另查","Check animation"],
  complex:["复杂对象需另查","Check complex objects"],inherited:["坐标未解析","Unknown coordinates"],
  broken:["图片引用失效","Missing image data"],layers:["叠放顺序","Layer order"],lost:["图片丢失","Missing image"],
  newImage:["新增图片","New image"],lostItem:["元素移除","Removed element"],newItem:["新增元素","New element"],
  scope:["单位或范围","Unit or scope"],chart:["图表缓存","Chart cache"],
  bgImage:["背景图片内容或编码变化，未识别图中文字","Background image bytes changed · no OCR"],
  noCache:["图表缓存缺失或不完整，无法核对数据","Missing or incomplete chart cache"],
  number:["数字变化","Number"],text:["文字变化","Text"],image:["图片替换或重编码","Image or encoding"],
  move:["位置偏移","Moved"],resize:["尺寸变化","Resized"],style:["样式或属性","Style or attributes"],
  position:["坐标变化","Position"],noText:["未找到预计改字","Expected edits missing"],
  pixels:["画面变化","Pixel changes"],mismatch:["改字未反映在图片中","Text edit not visible in exports"],
  planned:["计划内改字","Expected edit"],render:["图片无法预览","Preview unavailable"],
  subpixel:["少量像素变化","Minor pixel changes"],filtered:["没有变动页，取消筛选即可查看全部。","No changes. Clear the filter to show all pages."]
};
const word=k=>words[k]?.[en?1:0]||words.invalid[en?1:0];
let files=[null,null], pictures=[[],[]], rows=[],selected=0, demoMode=false, mode="wipe", focusKey="",version=0,notice="",imageOnly=false;
const ctx=c=>c.getContext("2d",{willReadFrequently:true});
const titleOf=(r)=> (r.a?.n??"—")+" → "+(r.b?.n??"—");
const visible=()=>rows.map((r,i)=>i).filter(i=>!el("only").checked||rows[i].changes.length);
function message(key){
  notice=key;el("notice").hidden=!key;el("notice").textContent=key?word(key):"";
  el("review").hidden=!!key && key!=="filtered";
  if(key&&key!=="filtered")document.body.classList.remove("big");
}
function refresh(){
  document.documentElement.lang=en?"en":"zh-CN";
  for(const n of document.querySelectorAll("[data-zh]"))n.textContent=n.getAttribute(en?"data-en":"data-zh");
  el("lang").textContent=t("English","中文");
  el("demo").textContent=demoMode?t("示例中 · 重播","Demo · Replay"):t("试用示例","Try demo");
  for(const [i,id] of ["first","second"].entries()){
    el(id).querySelector("span").textContent=files[i]?.name||t("点击选择或拖入文件","Choose or drop a file");
    el(id).title=files[i]?.name||"";
    el(i?"addB":"addA").textContent=(i?t("改版导出图","After exports"):t("原版导出图","Before exports"))+" ("+pictures[i].length+")";
  }
  el("swap").disabled=!files.every(Boolean);
  el("options").hidden=imageOnly;
  if(notice)message(notice);
}
async function raster(blob){
  check(blob?.size && blob.size<=24*MiB,"large");
  const h=new Uint8Array(await blob.slice(0,12).arrayBuffer());
  check((h[0]===137&&h[1]===80)||(h[0]===255&&h[1]===216)||(h[0]===82&&h[8]===87&&h[9]===69));
  const bitmap=await createImageBitmap(blob);
  if(bitmap.width*bitmap.height>20000000){bitmap.close();throw new Error("large");}
  return bitmap;
}
function fit(width,height){
  const scale=Math.min(1440/width,960/height);
  return [Math.max(1,Math.round(width*scale)),Math.max(1,Math.round(height*scale))];
}
function surface(w,h){
  const c=document.createElement("canvas");c.width=w;c.height=h;return c;
}
async function draw(slide,photo,w,h){
  const c=surface(w,h),g=ctx(c);
  g.fillStyle=slide?.bg||"#fff";g.fillRect(0,0,w,h);
  if(!slide){g.fillStyle="#677";g.font="30px sans-serif";g.fillText("—",w/2,h/2);return c;}
  if(photo){
    const bitmap=await raster(photo);
    check(Math.abs((bitmap.width/bitmap.height)/(slide.width/slide.height)-1)<.015,"photos");
    g.drawImage(bitmap,0,0,w,h);bitmap.close();return c;
  }
  if(slide.bgImage){
    const bg=await raster(slide.bgImage);
    g.drawImage(bg,0,0,w,h);bg.close();
  }
  for(const p of slide.parts.values()){
    if(!p.box)continue;
    const [x,y,cx,cy]=p.box.map((n,i)=>n*(i%2?h/slide.height:w/slide.width));
    if(cx<=0||cy<=0)continue;
    g.save();g.beginPath();g.rect(x,y,cx,cy);g.clip();
    if(p.fill){g.fillStyle=p.fill;g.fillRect(x,y,cx,cy);}
    if(p.image){
      try{const b=await raster(p.image);g.drawImage(b,x,y,cx,cy);b.close();}
      catch{g.fillStyle="#dfdbd1";g.fillRect(x,y,cx,cy);p.failed=true;}
    }else if(!p.fill&&!p.text){g.fillStyle="#e0e8e8";g.fillRect(x,y,cx,cy);}
    if(p.chart){
      const lines=[...p.chart.values()].map(values=>values.join("    ·    "));
      const size=Math.max(12,Math.min(cx/24,cy/(lines.length+1)*.75,30));
      g.fillStyle="#213936";g.font=size+"px system-ui";
      lines.forEach((v,i)=>g.fillText(v,x+8,y+(i+1)*size*1.4,cx-16));
    }
    if(p.text){
      const lines=p.text.split("\n"),size=Math.max(9,Math.min(p.font*w/slide.width,cy/lines.length*.9));
      g.font=(p.bold?"700 ":"")+size+"px Arial, sans-serif";
      g.fillStyle=p.ink||"#243334";g.textBaseline="middle";
      lines.forEach((line,i)=>g.fillText(line,x,y+cy/2+(i-(lines.length-1)/2)*size*1.12,cx));
    }
    g.restore();
  }
  return c;
}
function mark(g,s,key,color,dashed=false){
  const box=s?.parts.get(key)?.box;if(!box)return;
  const [x,y,w,h]=box.map((n,i)=>n*(i%2?g.canvas.height/s.height:g.canvas.width/s.width));
  g.save();g.strokeStyle=color;g.fillStyle=color+"22";g.lineWidth=4;
  if(dashed)g.setLineDash([12,7]);
  g.fillRect(x,y,w,h);g.strokeRect(x+2,y+2,Math.max(1,w-4),Math.max(1,h-4));g.restore();
}
async function renderPair(r,measure=false){
  const a=r.a,b=r.b,primary=a||b;
  const [w,h]=fit(primary.width,primary.height);
  const [w2,h2]=b?fit(b.width,b.height):[w,h];
  const left=await draw(a,r.pa,w,h),right=await draw(b,r.pb,w2,h2),delta=surface(w,h);
  const g=ctx(delta);
  if(r.real&&a&&b&&!r.unequal){
    const mask=g.createImageData(w,h),skip=new Uint8Array(w*h);
    for(const c of r.changes.filter(c=>["text","number","scope"].includes(c.type))){
      const box=a.parts.get(c.key)?.box;
      if(box&&JSON.stringify(box)===JSON.stringify(b.parts.get(c.key)?.box)){
        const [x,y,dx,dy]=box.map((v,i)=>v*(i%2?h/a.height:w/a.width));
        for(let j=Math.max(0,Math.floor(y));j<Math.min(h,y+dy);j++)
          skip.fill(1,j*w+Math.min(w,Math.max(0,Math.floor(x))),j*w+Math.max(0,Math.min(w,Math.ceil(x+dx))));
      }
    }
    const {changed,extra}=pixelDiff(ctx(left).getImageData(0,0,w,h).data,ctx(right).getImageData(0,0,w,h).data,mask.data,skip);
    g.putImageData(mask,0,0);
    if(measure){
      r.percent=(changed*100/(w*h)).toFixed(2)+"%";
      if(extra>=Math.max(24,w*h*.0005))r.changes.push({type:"pixels",detail:(extra*100/(w*h)).toFixed(2)+"%"});
      else if(extra&&!r.changes.length)r.changes.push({type:"subpixel",detail:r.percent});
      if(!changed&&r.changes.some(c=>["text","number","scope"].includes(c.type)))r.changes.push({type:"mismatch"});
    }
  }else{
    g.globalAlpha=.58;g.drawImage(b?right:left,0,0);g.globalAlpha=1;
    for(const change of r.changes){
      const color=change.planned?"#07855c":"#ee472b";
      if(change.key){mark(g,a,change.key,color,true);mark(g,b,change.key,color);}
      else if(["background","bgImage","canvas","added","removed"].includes(change.type)){
        g.lineWidth=12;g.strokeStyle=color;g.strokeRect(0,0,w,h);
      }
    }
  }
  if(focusKey){mark(ctx(left),a,focusKey,"#fa5826");mark(ctx(right),b,focusKey,"#fa5826");}
  return [left,right,delta];
}
function indexImages(list,count){
  if(!list.length)return [];
  const out=[];
  for(const f of list){
    const n=Number(f.name.match(/(\d+)\.[^.]+$/)?.[1]);
    check(n>=1&&n<=count&&!out[n-1],"photos");out[n-1]=f;
  }
  check(list.length===count,"photos");return out;
}
async function pictureSlide(file){
  const pic=await raster(file),{width,height}=pic;pic.close();
  return {width,height,id:"1",n:1,parts:new Map(),warnings:[]};
}
async function compare(){
  const token=++version;
  el("details").replaceChildren();el("pages").replaceChildren();
  rows=[];focusKey="";el("workspace").hidden=false;el("only").checked=false;
  document.body.classList.remove("big");
  imageOnly=files.every(f=>f&&/\.(png|webp|jpe?g)$/i.test(f.name));
  refresh();
  if(!files.every(Boolean)){message(files.some(Boolean)?"missing":"blank");return;}
  message("busy");
  try{
    check(imageOnly||files.every(f=>/\.pptx$/i.test(f.name)),"pair");
    const originals=files.slice(),decks=[],sets=[];
    for(const [i,f] of originals.entries()){
      const slides=imageOnly?[await pictureSlide(f)]:await parseSlides(f);
      if(token!==version)return;
      decks.push(slides);sets.push(imageOnly?[f]:indexImages(pictures[i],slides.length));
    }
    check(!!sets[0].length===!!sets[1].length,"photos");
    const text=imageOnly?"":el("expect").value.trim();
    const expected=new Set();
    for(const raw of text?text.split(/[,，]/):[]){
      const spec=raw.trim();
      check(/^[1-9][0-9]*(?:#[0-9]+)?$/.test(spec),"pages");
      const [page,key]=spec.split("#"), slide=decks[0][+page-1];
      check(slide&&(!key||slide.parts.has(key)),"pages");
      expected.add(key?spec:Number(page));
    }
    const result=matchPages(decks[0],decks[1]);
    for(const r of /** @type {any[]} */ (result)){
      r.changes=comparePage(r,expected);
      r.pa=sets[0][r.a?.n-1];r.pb=sets[1][r.b?.n-1];r.real=!!(r.pa||r.pb);
      if(r.real){
        if(r.pa&&r.pb){
          const l=await raster(r.pa), rw=l.width,rh=l.height;l.close();
          const m=await raster(r.pb);r.unequal=rw!==m.width||rh!==m.height;m.close();
          if(r.unequal)r.changes.push({type:"sizes"});
        }
        await renderPair(r,true);
      }
      if(token!==version)return;
    }
    rows=result;selected=Math.max(0,rows.findIndex(r=>r.changes.some(c=>!c.planned)));
    if(demoMode&&rows.length===5&&el("expect").value==="1")selected=3;
    if(demoMode&&exampleKey==="unit")focusKey=rows[selected].changes.find(c=>c.type==="scope")?.key||"";
    message("");await show();revealPage();
  }catch(err){if(token===version)message(words[err.message]?err.message:"invalid");}
}
function rail(){
  const count=rows.filter(r=>r.changes.some(c=>!c.planned)).length;
  el("summary").textContent=t(count+" 组需复核",count+" to review");
  el("pages").replaceChildren();
  for(const i of visible()){
    const r=rows[i],btn=document.createElement("button"),sm=document.createElement("small"),label=document.createElement("strong"),tag=document.createElement("span");
    const c=r.changes.find(x=>["scope","number","chart","bgImage"].includes(x.type))||r.changes.find(x=>!x.planned&&x.type!=="order")||r.changes[0];
    btn.setAttribute("aria-current",String(selected===i));
    sm.textContent=t("页 ","Slide ")+titleOf(r);
    tag.textContent=r.moved&&c?.type!=="number"?word("order"):c?word(c.planned?"planned":c.type):"—";
    if(!c||c.planned)btn.className="planned";
    if(c&&!r.moved&&!c.planned&&!["text","number","scope"].includes(c.type))tag.textContent=t("待核对","Review");
    label.textContent=c?["text","number","scope","chart"].includes(c.type)?c.detail:
      [...new Set(r.changes.filter(x=>x.type!=="order"&&x.type!=="pixels").map(x=>word(x.type)))].join(" · ")||word(c.type):word("none");
    sm.append(tag);btn.append(sm,label);btn.onclick=()=>selectPage(i);el("pages").append(btn);
  }
  const nav=visible(),pos=nav.indexOf(selected);
  el("prev").disabled=pos<=0;el("next").disabled=pos<0||pos===nav.length-1;
  el("counter").textContent=(pos+1)+" / "+nav.length;
}
let painting=0;
async function show(){
  const turn=++painting,r=rows[selected];if(!r)return;
  rail();
  const box=el("details");box.replaceChildren();
  for(const c of r.changes){
    const btn=document.createElement("button"),label=document.createElement("b");
    label.textContent=word(c.planned?"planned":c.type);
    if(c.planned)btn.className="planned";
    if(["scope","number","chart","bgImage"].includes(c.type))btn.className="numeric";
    const id=c.key&&(!demoMode||exampleKey)&&r.a?.parts.has(c.key)?r.a.n+"#"+c.key+"  ":"";
    btn.append(label,document.createTextNode(id+(c.detail||"")));
    btn.disabled=!c.key;
    btn.setAttribute("aria-pressed",String(!!c.key&&focusKey===c.key));
    btn.onclick=()=>{focusKey=focusKey===c.key?"":c.key;setMode("side");show();};
    box.append(btn);
  }
  if(!r.changes.length)box.textContent=word("none");
  el("approx").hidden=r.real;
  el("approx").textContent=[r.a,r.b].some(s=>s&&[...s.parts.values()].some(p=>p.chart))?
    t("结构示意 · 图表仅列缓存值，未核实工作簿","Layout preview · cached values only, workbook unverified"):
    t("结构示意 · 非 PowerPoint 实际画面","Approximate layout · not a PowerPoint rendering");
  el("kind").textContent=r.real?t("图片预览","Image preview"):t("结构示意","Structure preview");
  el("source").textContent=(demoMode?t("合成示例 · ","Demo · "):"")+(r.real?
    imageOnly?t("原图对照","Image comparison"):t("导出图对照","Slide exports"):
    t("结构示意 · 非实际渲染","Structure preview · not a rendering"));
  el("ratio").textContent=r.percent?t("预览差异 ","Preview delta ")+r.percent:
    r.unequal?word("sizes"):t("按原版页码配对","Matched to the original");
  el("badgeA").textContent=t("原版 ","Before ")+(r.a?.n??"—");
  el("badgeB").textContent=t("改版 ","After ")+(r.b?.n??"—");
  const incompatible=r.unequal||!r.a||!r.b||r.a.width*r.b.height!==r.b.width*r.a.height;
  el("wipe").disabled=!!incompatible;
  el("diff").disabled=!!incompatible;
  setMode(incompatible?"side":mode);
  try{
    const canvases=await renderPair(r);
    if(turn!==painting||rows[selected]!==r)return;
    canvases.forEach((canvas,i)=>{
      const out=el(["left","right","delta"][i]);out.width=canvas.width;out.height=canvas.height;ctx(out).drawImage(canvas,0,0);
    });
    if([r.a,r.b].some(s=>s&&[...s.parts.values()].some(p=>p.failed)))box.append(word("render"));
  }catch{if(turn===painting)message("render");}
}
function setMode(key){
  mode=key;el("frames").className=key;
  for(const id of ["wipe","side","diff"])el(id).setAttribute("aria-pressed",String(id===key));
}
function selectPage(i){
  if(!rows[i])return;
  selected=i;focusKey="";show();
  revealPage();
}
function revealPage(){
  const active=el("pages").querySelector("[aria-current=true]");
  if(active){
    const rail=el("pages"),b=active.getBoundingClientRect(),p=rail.getBoundingClientRect();
    if(b.bottom>p.bottom||b.top<p.top)rail.scrollTop+=b.top-p.top;
    if(b.right>p.right||b.left<p.left)rail.scrollLeft+=b.left-p.left;
  }
}
function reset(){
  demoMode=false;files=[null,null];pictures=[[],[]];el("expect").value="";
  el("options").open=false;setMode("wipe");el("slider").value=50;el("frames").style.setProperty("--pos","50%");
  for(const id of ["left","right","delta"])el(id).width=1;
}
function demo(){
  reset();demoMode=true;el("slider").value=76;el("frames").style.setProperty("--pos","76%");
  const sample=(s,name)=>new File([Uint8Array.from(atob(s),c=>c.charCodeAt(0))],name);
  for(const [i,list] of exampleData.entries()){
    files[i]=sample(list[0],i?"after.pptx":"before.pptx");
    pictures[i]=list.slice(1).map((s,j)=>sample(s,"slide-"+(j+1)+".png"));
  }
  el("expect").value="1";compare();
}
function loadPair(input,i){
  if(!input.length)return;
  if(demoMode)reset();
  if(input.length>2){++version;rows=[];refresh();message("pair");return;}
  if(input.length===2)files=[...input];else files[i]=input[0];
  pictures=[[],[]];el("expect").value="";compare();
}
for(const [i,id] of ["first","second"].entries()){
  const btn=el(id),file=el(i?"fileB":"fileA"),pics=el(i?"picsB":"picsA");
  btn.onclick=()=>file.click();
  file.onchange=()=>{loadPair([...file.files],i);file.value="";};
  btn.ondragover=e=>{e.preventDefault();btn.classList.add("drag");};
  btn.ondragleave=()=>btn.classList.remove("drag");
  btn.ondrop=e=>{e.preventDefault();btn.classList.remove("drag");loadPair([...e.dataTransfer.files],i);};
  el(i?"addB":"addA").onclick=()=>pics.click();
  pics.onchange=()=>{if(!pics.files.length)return;pictures[i]=[...pics.files];pics.value="";demoMode=false;compare();};
}
document.addEventListener("dragover",e=>e.preventDefault());
document.addEventListener("drop",e=>{
  if(e.defaultPrevented)return;
  e.preventDefault();
  if(e.dataTransfer.files.length===2)loadPair([...e.dataTransfer.files],0);
});
el("detach").onclick=()=>{pictures=[[],[]];compare();};
el("apply").onclick=()=>compare();
el("expect").onkeydown=e=>{if(e.key==="Enter")compare();};
el("swap").onclick=()=>{files.reverse();pictures.reverse();el("expect").value="";demoMode=false;compare();};
el("clear").onclick=()=>{reset();compare();};
el("lang").onclick=()=>{en=!en;refresh();if(rows.length&&!notice)show();};
el("only").onchange=()=>{
  const list=visible();
  if(!list.length){message("filtered");el("workspace").hidden=true;rail();return;}
  message("");el("workspace").hidden=false;selectPage(list.includes(selected)?selected:list[0]);
};
for(const key of ["wipe","side","diff"])el(key).onclick=()=>setMode(key);
el("slider").oninput=e=>el("frames").style.setProperty("--pos",e.target.value+"%");
function dragWipe(e){
  const slider=el("slider"),rect=slider.getBoundingClientRect();
  slider.value=Math.round((e.clientX-rect.left)*100/rect.width);
  el("frames").style.setProperty("--pos",slider.value+"%");
}
el("slider").onpointerdown=e=>{
  e.preventDefault();el("slider").setPointerCapture(e.pointerId);dragWipe(e);
};
el("slider").onpointermove=e=>{if(el("slider").hasPointerCapture(e.pointerId))dragWipe(e);};
function step(direction){const list=visible();selectPage(list[list.indexOf(selected)+direction]);}
el("prev").onclick=()=>step(-1);el("next").onclick=()=>step(1);
el("expand").onclick=()=>document.body.classList.toggle("big");
document.onkeydown=e=>{
  if(e.key==="Escape")document.body.classList.remove("big");
  if(e.target instanceof HTMLInputElement||e.altKey||e.metaKey||e.ctrlKey)return;
  if(e.key==="ArrowLeft")step(-1);if(e.key==="ArrowRight")step(1);
};
const exampleKey=new URLSearchParams(location.search).get("case");
function startExample(){
if(["unit","background","cached"].includes(exampleKey)){
  reset();demoMode=true;
  files=[0,1].map(i=>new File([Uint8Array.from(atob(checkCases[exampleKey+i]),c=>c.charCodeAt(0))],exampleKey+i+".pptx"));
  if(exampleKey==="unit")el("expect").value="1";
  setMode("side");compare();
}else demo();
}
el("demo").onclick=startExample;
startExample();
