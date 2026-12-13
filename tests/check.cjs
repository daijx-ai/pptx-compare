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
