const assert=require("node:assert/strict");
const fs=require("node:fs");
const vm=require("node:vm");
const context=vm.createContext({TextDecoder,Blob,DecompressionStream,Uint8Array});
vm.runInContext(fs.readFileSync("docs/engine.js","utf8"),context);
const {archive,matchPages,comparePage,pixelDiff}=context;
const slide=(n,id,text,box=[1,2,3,4],img="pic",style="style")=>({n,id,parts:new Map([
  ["t",{text,kind:"sp",style:"font",box:[1,2,3,4]}],
  ...(img?[["p",{text:"",kind:"pic",digest:img,box,style}]]:[])
]),warnings:[]});
const before=[slide(1,1,"May"),slide(2,2,"128"),slide(3,3,"Sea"),slide(4,4,"Sun")];
const after=[slide(1,1,"June"),slide(2,2,"182"),slide(3,4,"Sun",undefined,null),slide(4,3,"Sea",[3,2,5,4])];
const expected=new Set([1]);
const pairs=matchPages(before,after);
const cases=pairs.map(r=>comparePage(r,expected));
assert.equal(cases[0].length,1);
assert(cases[0][0].planned);
assert(!cases[1][0].planned);
assert.equal(cases[1][0].type,"number");
assert.equal(cases[2].map(c=>c.type).join(),"order,move,resize");
assert.equal(cases[3].map(c=>c.type).join(),"order,lost");
assert.equal(comparePage({a:before[0],b:slide(1,1,"May",undefined,"pic","blue")},new Set())[0].type,"style");
assert.equal(comparePage(matchPages(before,after.slice(1))[0],new Set())[0].type,"removed");
assert.equal(comparePage(matchPages(before.slice(1),before).at(-1),new Set())[0].type,"added");
for(const row of matchPages(before,before))assert.equal(comparePage(row,new Set()).length,0);
assert.equal(pixelDiff([0,0,0,255],[255,0,0,255],[]).changed,1);
assert.equal(pixelDiff([0,0,0,255],[255,0,0,255],[],new Uint8Array([1])).extra,0);
(async()=>{
 for(const version of ["before","after"]){
   const zip=await archive(new Blob([fs.readFileSync("demo/"+version+".pptx")]));
   assert((await zip.read("ppt/presentation.xml")).length>300);
 }
 await assert.rejects(archive(new Blob(["invalid"])));
 console.log("Page alignment, intended edits, visual changes and archive tests passed.");
})().catch(e=>{console.error(e);process.exitCode=1;});

// Planned title edits must never exempt the KPI in a second text box.
const withKpi=(title,kpi)=>{
  const s=slide(1,1,title);
  s.parts.set("kpi",{...s.parts.get("t"),text:kpi});
  return s;
};
for(const [from,to,requiresReview] of JSON.parse(fs.readFileSync("tests/quantities.json","utf8"))){
  const edits=comparePage({a:withKpi("Survey sites",from),b:withKpi("Sites surveyed",to)},expected);
  assert.equal(edits.find(e=>e.key==="t").planned,true);
  assert.equal(edits.length,2);
  const kpi=edits.find(e=>e.key==="kpi");
  assert.equal(kpi.planned,!requiresReview,from+" → "+to);
  assert.equal(kpi.type,requiresReview?"number":"text");
}
const numberOnly=comparePage({a:slide(1,1,"+8%"),b:slide(1,1,"-8%")},expected);
assert.equal(numberOnly.length,1);
assert.equal(numberOnly[0].type,"number");
assert(!numberOnly[0].planned);
