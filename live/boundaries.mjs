// Use only new fixtures. Check what WPS actually saved, including the
// targets of annotations and the cell properties in a presentation.
import assert from "node:assert/strict";
import path from "node:path";
import {randomUUID} from "node:crypto";
import {execFileSync} from "node:child_process";
import {TEST,session,blank,ROOT} from "./harness.mjs";
const name="边界测试-"+randomUUID().slice(0,8);
const doc=path.join(TEST,name+".docx"), book=blank(name+".xlsx"), deck=blank(name+".pptx");
const rows=["今天要交稿。","甲方签字后，乙方存档。","正文有两处修改。","替换原始词语后保留。","前缀旧词间隔甲尾巴"];
execFileSync("python3",["-c","from docx import Document;import sys,json;d=Document();[d.add_paragraph(x)for x in json.loads(sys.argv[2])];d.save(sys.argv[1])",doc,JSON.stringify(rows)]);
const t=await session(doc,()=>false);
const open=async file=>{
  await t.call("open",{path:file},true);
  const state=(await t.call("info",{},true)).documents.find(x=>x.fullName===file);
  assert.ok(state); return state;
};
const on=file=>(op,args={},ok=true)=>t.call(op,{document:file,...args},ok);
const save=async f=>{assert.equal((await f("save")).saved,true);await f("close");};
const w=on(doc),s=on(deck),e=on(book);
try {
  await open(doc);
  const targets=[[1,"交稿"],[2,"签字"],[2,"存档"],[3,"两处"],[4,"原始词语"],[5,"旧词"],[5,"甲"]];
  for (const [i,match] of targets) await w("add_comment",{paragraph:i,expect:rows[i-1],match,text:"核对"+match});
  for (const [paragraph,find,replace] of [[1,rows[0],"明天要交稿。"],[2,rows[1],"甲方签字后，乙方留存备查。"],[3,"正文有两处修改","正文有三处修改"],[4,"原始","修订"],[5,"旧词间隔甲","甲乙丙丁"]])
    assert.equal((await w("replace_text",{paragraph,find,replace})).newlyUnhighlighted,0);
  await save(w);await open(doc);
  const current=["交稿","签字","留存备查","三处","修订词语","甲乙","丙丁"];
  const notes=(await w("list_review",{comparison:true})).notes;
  assert.deepEqual(notes.map(n=>n.current),current);
  assert.deepEqual(notes.map(n=>n.original),targets.map(x=>x[1]));
  for(const markup of [false,true]) {
    const pdf=doc+(markup ? ".review.pdf" : ".pdf");
    await w("export_pdf",{path:pdf,markup});
    const stats=JSON.parse(execFileSync("/usr/bin/osascript",["-l","JavaScript",path.join(ROOT,"render.js"),pdf,"inspect"],{encoding:"utf8"}));
    if(markup) assert.ok(stats.review>=targets.length);
    else assert.equal(stats.review,0);
  }
  await w("print",{pages:"0"},false);
  await w("print",{pages:"999",send:false},false);
  await w("preview",{from:2,to:1},false);
  await w("resolve_revisions",{action:"accept"});await save(w);await open(doc);
  assert.deepEqual((await w("list_review")).comments.map(c=>[c.text,c.on]),targets.map((x,i)=>["核对"+x[1],current[i]]));
  assert.deepEqual((await w("read")).paragraphs.map(p=>p.text),["明天要交稿。","甲方签字后，乙方留存备查。","正文有三处修改。","替换修订词语后保留。","前缀甲乙丙丁尾巴"]);
  await w("close");

  const {activeSheet:sheet}=await open(book);
  const x=(op,args,ok=true)=>e("sheet_"+op,{sheet,...args},ok);
  await x("format",{range:"B2:C2",merge:true});
  await x("write",{start:"A2",values:[["原","左",null]]});
  for (const args of [{start:"C2",values:[["右"]]},{start:"A2",values:[["甲","乙","丙"]],overwrite:true}])
    assert.match((await x("write",args,false)).text,/merged/);
  assert.match((await x("comment",{cell:"C2",text:"覆盖"},false)).text,/merged/);
  await x("write",{start:"XFD1",values:[[1,2]]},false);
  await x("read",{range:"XFE1"},false);
  await x("write",{start:"A5",values:[["2026-12-28","00123"]]});
  await x("write",{start:"A5",values:[[123]],overwrite:true});
  await x("format",{range:"C5",numberFormat:"yyyy-mm-dd"});
  await x("write",{start:"C5",values:[[1e14]]});
  await save(e);await open(book);
  assert.deepEqual((await x("read",{range:"A2:C2"})).values,[["原","左",null]]);
  const data=await x("read",{range:"A5:C5"});
  assert.equal(data.dateSerials.A5,123);
  assert.equal(data.values[0][2],1e14);
  assert.equal(data.values[0][1],"00123");
  await e("close");

  await open(deck);
  await s("slides_add",{slides:[{layout:"blank"}]});
  const slide=1,shape=(await s("slides_insert_table",{slide,rows:[["甲","乙"],["丙","丁"]]})).shape;
  await s("slides_format",{slide,shape,fill:"#C0FFEE"});
  await s("slides_format",{slide,shape,row:2,column:2,line:"#113366",lineWidth:2,valign:"bottom"});
  await s("slides_format",{slide,shape,match:"甲",fill:"#ACDDFE"});
  await s("slides_format",{slide,shape,match:"未找到",fill:"#EDCBA9"},false);
  await save(s);
  execFileSync("python3",["-c",[
    "from zipfile import ZipFile","import sys,xml.etree.ElementTree as ET",
    "xml=ZipFile(sys.argv[1]).read('ppt/slides/slide1.xml')",
    "cells=ET.fromstring(xml).findall('.//{*}tcPr')",
    "assert [c.find('{*}solidFill/{*}srgbClr').get('val').upper() for c in cells]==['ACDDFE','C0FFEE','C0FFEE','C0FFEE']",
    "assert cells[3].get('anchor')=='b',cells[3].attrib",
    "for side in ['L','R','T','B']:",
    " line=cells[3].find('{*}ln'+side)",
    " assert line.find('{*}solidFill/{*}srgbClr').get('val').upper()=='113366' and int(line.get('w'))==25400",
    "assert b'EDCBA9' not in xml.upper()"].join("\n"),deck],{stdio:"inherit"});
} finally {t.end();}
