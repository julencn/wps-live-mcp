import test from "node:test";
import assert from "node:assert/strict";
import { texToOmml } from "./tex.mjs";
import { TOOLS } from "./tools.mjs";
import { addEntry } from "./setup.mjs";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
test("TeX: unbraced parameters consume a single token",()=>{
  for(const [input,ref] of [["\\frac12 x","\\frac{1}{2}x"],["x^2 3","x^{2}3"],["x_12","x_{1}2"],["\\sqrt42","\\sqrt{4}2"]])
    assert.equal(texToOmml(input),texToOmml(ref));
  assert.notEqual(texToOmml("x^23"),texToOmml("x^{23}"));
});
test("Nested schema, one-line, colour and revision checks precede writes",async()=>{
 const {validate}=await import("./guard.mjs");
 for(const [name,args] of [
   ["insert",{items:[{}]}],["insert",{items:[{text:"ok"},{text:"a\nb"}]}],
   ["insert",{after:-1,items:[{text:"ok"}]}],["format",{paragraphs:[],match:"x"}],
   ["set_list",{paragraphs:[1,3],kind:"number"}],["resolve_revisions",{action:"accept",revisions:[1,1]}],
   ["sheet_rules",{sheet:"x",range:"A1",highlight:{when:"equal",value:1,fill:"oops"}}],
   ["sheet_write",{sheet:"x",start:"A1",values:[Array(101).fill(0)]}],
   ["slides_add_shape",{slide:1,kind:"text",color:"bad"}],
   ["slides_add",{slides:[{body:[{text:"ok",level:9}]}]}]
 ]) assert.throws(()=>validate("wps_"+name,TOOLS["wps_"+name].inputSchema,{document:"d",...args}),undefined,name);
 validate("wps_sheet_write",TOOLS.wps_sheet_write.inputSchema,{document:"d",sheet:"x",start:"A1",values:[[1,"A",false,null]]});
});
test("Exclusive output never overwrites an existing file",async()=>{
 const {publish}=await import("./guard.mjs"),dir=fs.mkdtempSync(path.join(os.tmpdir(),"wps-atomic-"));
 try {
  const src=path.join(dir,"new"),dest=path.join(dir,"dest");
  fs.writeFileSync(src,"NEW");fs.writeFileSync(dest,"OLD");
  assert.throws(()=>publish(src,dest,false));assert.equal(fs.readFileSync(dest,"utf8"),"OLD");
  publish(src,dest,true);assert.equal(fs.readFileSync(dest,"utf8"),"NEW");
  assert.equal(fs.readdirSync(dir).length,2);
 }finally{fs.rmSync(dir,{recursive:true,force:true})}
});
import { createBridge } from "./server.mjs";
import { validStatus } from "./setup.mjs";
import { once } from "node:events";
import { setTimeout as pause } from "node:timers/promises";
import {createHash} from "node:crypto";
import vm from "node:vm";
test("doctor requires all three status records and no error",()=>{
 const h={connected:false,seenMsAgo:null};
 assert.ok(validStatus({writer:h,et:h,wpp:h}));
 for(const v of [{error:"failed"},null,{writer:h},{writer:h,et:h,wpp:{}}])assert.ok(!validStatus(v));
});
async function isolated(fn) {
 const root=fs.mkdtempSync(path.join(os.tmpdir(),"wps-live-test-"));
 fs.cpSync(new URL("addin",import.meta.url),path.join(root,"addin"),{recursive:true});
 const srv=createBridge(root);
 srv.listen(0,"127.0.0.1");await once(srv,"listening");
 const headers={"X-Token":fs.readFileSync(path.join(root,".token"),"utf8")};
 const version=createHash("sha256").update(["core.js","index.html","writer.js"].map(n=>fs.readFileSync(path.join(root,"addin",n),"utf8")).join("\n")).digest("hex").slice(0,12);
 const post=async(route,body,signal)=>{
   const r=await fetch("http://127.0.0.1:"+srv.address().port+"/"+route,{headers,method:"POST",body:JSON.stringify(body),signal:signal||AbortSignal.timeout(4000)});
   return r.json();
 };
 try {await fn({post,poll:()=>post("poll",{version,component:"writer"}),call:(op,key,signal,expected)=>post("call",{op,requestId:key,expected,args:{document:"fixture"}},signal),reply:id=>post("result",{id,component:"writer",result:{ok:true}})});}
 finally {srv.closeAllConnections();srv.close();fs.rmSync(root,{recursive:true,force:true});}
}
test("disconnected queued work cannot run, active command is not redelivered",async()=>{
 await isolated(async({post,poll,call,reply})=>{
   const waiter=poll();await pause(25);
   const sent=call("insert","start"), first=await waiter;
   assert.equal(first.op,"insert");
   const ctrl=new AbortController();
   const gone=call("replace_text","abort",ctrl.signal).catch(e=>e.name);
   await pause(40);ctrl.abort();assert.equal(await gone,"AbortError");await pause(40);
   const next=poll(), live=call("read","keep");
   assert.match((await post("result",{id:first.id,component:"et"})).error,/unknown/);
   await reply(first.id);const version=(await sent).fileVersion;
   const got=await next;assert.equal(got.op,"read");await reply(got.id);
   assert.equal((await live).fileVersion,version);
   assert.match((await call("insert","start")).error,/duplicate/);
 });
});
test("restart isolates delayed results and stale clients", async()=>{
 let old;
 await isolated(async({poll,call,reply})=>{
   const w=poll();await pause(20);const pending=call("insert","first");old=(await w).id;
   await reply(old);assert.equal((await pending).fileVersion,old);
 });
 await isolated(async({post,poll,call,reply})=>{
   const w=poll();await pause(20);
   assert.match((await call("insert","stale",undefined,old)).error,/changed/);
   const pending=call("insert","second"), curr=(await w).id;
   assert.notEqual(old,curr);assert.match((await reply(old)).error,/unknown/);
   await reply(curr);assert.equal((await pending).fileVersion,curr);
 });
});
test("oversize reply returns a short, correlated error without dropping the poll loop",()=>{
 const packets=[];
 class XHR{
  open(method,route){this.route=route;}
  setRequestHeader(){}
  send(raw){packets.push([this.route,JSON.parse(raw)]);}
 }
 const window={WPS_LIVE:{version:"test",component:"writer"}};
 vm.runInNewContext(fs.readFileSync(new URL("addin/core.js",import.meta.url),"utf8"),{window,XMLHttpRequest:XHR});
 XHR.prototype.send=function(raw){
   if(this.route==="/poll"){this.status=200;this.responseText=JSON.stringify({op:"read",id:"q"});this.onload();}
   else packets.push([this.route,JSON.parse(raw)]);
 };
 window.wpsLive.start({read:()=>"a".repeat(15000001)});
 const [route,r]=packets.at(-1);
 assert.equal(route,"/result");assert.equal(r.id,"q");assert.match(r.error,/too large/);
});
