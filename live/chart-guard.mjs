// Exercise only supported calls. Do not invoke an embedded spreadsheet server.
import assert from "node:assert/strict";
import path from "node:path";
import fs from "node:fs";
import {execFileSync} from "node:child_process";
import {randomUUID} from "node:crypto";
import {TEST, ROOT, blank, session} from "./harness.mjs";
const id=randomUUID().slice(0,8), book=blank("独立工作簿测试-"+id+".xlsx");
const deck=path.join(TEST,"内嵌图表测试-"+id+".pptx"), png=path.join(TEST,"图表导出测试-"+id+".png");
execFileSync(process.env.PPTX_PYTHON || "python3", [path.join(ROOT,"live","chart_fixture.py"),deck]);
const names = new Set("open info slides_read slides_replace_text slides_set_text sheet_view sheet_write sheet_chart slides_insert_image save close".split(" ").map(n=>"wps_"+n));
const t=await session(deck,n=>names.has(n));
const w=(name,args={},ok=true)=>t.call(name,{document:deck,...args},ok);
const e=(name,args={})=>t.call(name,{document:book,...args},true);
const open=async file=>{
  await t.call("open",{path:file},true);
  const meta=(await t.call("info",{},true)).documents.find(d=>d.fullName===file);
  assert.ok(meta,"fixture did not open");
  return meta;
};
const read=async()=> (await w("slides_read")).slides[0].shapes;
try {
  const sheet=(await open(book)).activeSheet;
  await open(deck);
  const native=(await read()).find(h=>h.kind==="chart");
  assert.ok(native?.embeddedDataProtected,"native chart should expose only metadata");
  console.log("Native chart detected",native.shape);
  const blocked=await w("slides_set_text",{slide:1,shape:native.shape,expect:"",paragraphs:["blocked"]},false);
  assert.match(blocked.text,/Embedded chart data is protected/);
  await w("slides_replace_text",{find:"可编辑的普通文本",replace:"普通文本已修改"});
  await e("sheet_write",{sheet,start:"A1",values:[["组别","数量"],["甲",12],["乙",15]]});
  for (const freeze of ["B3","A2","none"]) {
    const result=await e("sheet_view",{sheet,freeze});
    assert.equal(result.frozenRows,freeze==="none"?0:freeze==="A2"?1:2);
    assert.ok((await read()).some(h=>h.kind==="chart" && h.embeddedDataProtected));
  }
  const {chart}=await e("sheet_chart",{sheet,action:"add",range:"A1:B3",type:"column",title:"独立工作簿"});
  await e("sheet_chart",{sheet,action:"export",chart,path:png});
  assert.ok(fs.statSync(png).size>1000);
  await w("slides_insert_image",{slide:1,path:png,xCm:13,yCm:3,widthCm:10});
  for(const doc of [book,deck]){
    const result=await t.call("save",{document:doc},true);
    assert.ok(result.saved);
    await t.call("close",{document:doc},true);
  }
  await open(deck);
  const after=await read();
  assert.ok(after.some(h=>h.kind==="chart" && h.embeddedDataProtected));
  assert.ok(after.some(h=>h.kind==="picture"));
  assert.ok(after.some(h=>h.text==="普通文本已修改"));
  await w("close");
  execFileSync(process.env.PPTX_PYTHON || "python3", [path.join(ROOT,"live","chart_fixture.py"),"--check",deck],{stdio:"inherit"});
  console.log("Native metadata, ordinary text and chart PNG verified after reopening",deck);
} catch(err) { t.check("chart test stopped",false,err.message);throw err; }
finally { t.end(); }
