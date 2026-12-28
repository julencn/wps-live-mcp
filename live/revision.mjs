// Full MCP round trips, with independent reads of the files WPS saved.
import assert from "node:assert/strict";
import path from "node:path";
import {randomUUID} from "node:crypto";
import {execFileSync} from "node:child_process";
import {ROOT,TEST,blank,session} from "./harness.mjs";
const name="修订保护测试-"+randomUUID().slice(0,8);
const book=blank(name+".xlsx"), doc=path.join(TEST,name+".docx"), deck=path.join(TEST,name+".pptx");
const fixture=(op,file)=>execFileSync(op==="slides" && process.env.PPTX_PYTHON || "python3",
  [path.join(ROOT,"live","revision_fixture.py"),op,file],{stdio:"inherit"});
fixture("writer",doc);fixture("slides",deck);
const client=await session(doc,()=>false), other=await session(doc,()=>false);
const open=async file=>{
  await client.call("open",{path:file},true);
  const d=(await client.call("info",{},true)).documents.find(v=>v.fullName===file);
  assert.ok(d);return d;
};
const on=(file,t=client)=>(op,args={},ok=true)=>t.call(op,{document:file,...args},ok);
const save=async f=>{assert.equal((await f("save")).saved,true);await f("close");};
const w=on(doc),b=on(doc,other),e=on(book),s=on(deck);
try {
  await open(doc);
  await w("replace_text",{paragraph:2,find:"乙方意见",replace:"乙方意见二"});
  const list=await w("list_review"), index=list.revisions.find(x=>x.type==="insert").i;
  await b("read");await b("resolve_revisions",{action:"reject"});
  await b("replace_text",{paragraph:1,find:"甲方意见",replace:"甲方意见一"});
  assert.equal((await b("list_review")).totalRevisions,list.totalRevisions);
  const stale={action:"accept",revisions:[index],expectedTotal:list.totalRevisions};
  assert.match((await w("resolve_revisions",stale,false)).text,/another MCP session/);
  await w("read_layout");
  assert.match((await w("resolve_revisions",stale,false)).text,/list_review/);
  const latest=await w("list_review");
  assert.equal(latest.totalRevisions,list.totalRevisions);
  assert.equal(latest.revisions.find(x=>x.i===index).text,"甲方意见一");
  await w("resolve_revisions",{action:"reject",revisions:latest.revisions.map(x=>x.i)});
  const before=(await w("read")).paragraphs;
  assert.equal(before[0].text,"甲方意见");assert.equal(before[1].text,"乙方意见");
  const cases=[
    [3,"100","下月付120元。","120"],[4,"周五","请于周三上午交稿。","周三"],
    [5,"图2","看图20结果","图20"],[6,"单字","甲单字加长乙","单字加长"]
  ];
  await w("insert_table",{after:"end",track:false,rows:[["标题","说明"],["中间值","有批注"],["末行","无批注"]]});
  const row=(await w("read")).paragraphs.find(q=>q.text==="中间值");
  for(const [paragraph,match] of [...cases,[7,"12"],[8,"占位词"],[row.i,"中间值"]])
    await w("add_comment",{paragraph,match,expect:before[paragraph-1]?.text??row.text,text:"核对"+match});
  await save(w); await open(doc);
  for(const args of [{deleteRow:2},{deleteRow:2,track:false},{deleteRow:3}])
    await w("edit_table",{table:1,...args},false);
  assert.equal((await w("read_table",{table:1})).rows.length,3);
  assert.equal((await w("list_review")).comments.length,7);
  assert.equal((await w("edit_table",{table:1,deleteRow:3,track:false})).rows,2);
  for(const [paragraph,,replace] of cases)
    await w("replace_text",{paragraph,find:before[paragraph-1].text,replace});
  await w("insert_equation",{paragraph:8,match:"占位词",latex:"x^2"});
  const caption=await w("insert_caption",{paragraph:7,expect:before[6].text});
  const ref=await w("cross_reference",{paragraph:10,match:"[引用]",target:caption.target});
  assert.equal(ref.shows,"图1");assert.equal(ref.paragraph,"参见图1。");
  await save(w); await open(doc);
  const checkNotes=async()=>{
    const notes=(await w("list_review")).comments;
    const map=Object.fromEntries(notes.map(c=>[c.text,c.on]));
    assert.equal(notes.length,7);
    for(const [,match,,term] of cases) assert.equal(map["核对"+match],term);
    assert.equal(map["核对12"],"1");assert.equal(map["核对中间值"],"中间值");
    assert.match(map["核对占位词"],/[x𝑥].*2/u);
    const rows=(await w("read")).paragraphs;
    assert.match(rows[7].text,/^此处.+后接说明。$/);assert.equal(rows[8].text,"结尾段。");assert.equal(rows[9].text,"参见图1。");
  };
  await checkNotes();await w("resolve_revisions",{action:"accept"});
  await save(w);fixture("verify",doc);await open(doc);await checkNotes();await w("close");
  console.log("Writer: fresh revision identities, seven comments and row deletion verified");
  const {activeSheet:sheet}=await open(book);
  const x=(op,args)=>e("sheet_"+op,{sheet,...args});
  await x("write",{start:"A1",values:[[123,false,"00123","=A1+2","2026-12-28","'00123",{literal:"=1+1"},{literal:"2026-01-02"}]]});
  const readRow=async()=> {
    const r=await x("read",{range:"A1:H1"});
    assert.deepEqual(r.values[0],[123,false,"00123",125,"2026-12-28","'00123","=1+1","2026-01-02"]);
    assert.deepEqual(r.formulas,{D1:"=A1+2"});assert.deepEqual(r.dateSerials,{E1:46384});
  };
  await readRow();
  const previous=(await x("clear",{range:"A1:H1",what:"all"})).previous;
  await x("write",{start:"A1",values:previous.values});
  await readRow();
  await x("write",{start:"A3",values:[["=1/0","=NA()","=SQRT(-1)"]]});
  const errors=["#DIV/0!","#N/A","#NUM!"];
  for(const text of errors)assert.equal((await x("find",{text})).matches[0].value,text);
  await x("write",{start:"A5",values:[[1,59,60,61,1.5]]});
  await x("format",{range:"A5:D5",numberFormat:"yyyy-mm-dd"});
  await x("format",{range:"E5",numberFormat:"[h]:mm"});
  await save(e);fixture("verify",book);await open(book);await readRow();
  assert.deepEqual((await x("read",{range:"A5:E5"})).values[0],["1900-01-01","1900-02-28","1900-02-29","1900-03-01","36:00"]);
  assert.equal((await x("find",{text:"36:00"})).matches[0].cell,"E5");
  assert.deepEqual((await x("find",{text:"#"})).matches.map(m=>m.value),errors);
  await e("close");console.log("ET: restore, literals, errors, calendar and elapsed time verified");

  await open(deck);
  const table=async()=>(await s("slides_read")).slides[0].shapes.find(h=>h.rows);
  const tab=await table(),shape=tab.shape;
  assert.equal(tab.merged.length,2);
  await s("slides_format",{slide:1,shape,match:"合并内容",fill:"#BADA55"});
  await s("slides_format",{slide:1,shape,row:1,column:2,fill:"#D00000"},false);
  for(const [find,replace,all,count] of [["合并内容","新合并内容",true,1],["竖向合并","上下合并",false,1],["相同","独立重写",true,2]]) {
    const result=await s("slides_replace_text",{slide:1,find,replace,all});
    assert.equal(result.replaced,count);
  }
  const box=await s("slides_add_shape",{slide:1,kind:"rect"});
  await s("slides_delete_shape",{slide:1,shape:box.shape,expect:"错误预期"},false);
  await s("slides_delete_shape",{slide:1,shape:box.shape,expect:""});
  await s("slides_arrange",{slide:2,action:"hide"});
  const pdf=deck+".pdf", info=await s("export_pdf",{path:pdf});
  assert.equal(info.pages,2);assert.deepEqual(info.excludedSlides,[2]);
  const body=execFileSync("/usr/bin/osascript",["-l","JavaScript","-e",
    'ObjC.import("PDFKit");function run(a){return ObjC.unwrap($.PDFDocument.alloc.initWithURL($.NSURL.fileURLWithPath(a[0])).string)}',pdf],{encoding:"utf8"});
  assert.match(body,/VisibleAlpha/);assert.match(body,/VisibleBeta/);assert.doesNotMatch(body,/HiddenSecret/);
  await s("preview",{from:3},false);
  await s("print",{pages:"3",send:false},false);
  await save(s);fixture("verify",deck);await open(deck);
  assert.deepEqual((await table()).rows,[["新合并内容",null,""],["独立重写","","上下合并"],["独立重写","",null]]);
  assert.equal((await s("slides_read")).slides[1].hidden,true);
  await s("close");console.log("WPP: horizontal and vertical merges, independent duplicates, empty shapes and visible PDF verified",name);
} finally {client.end();other.end();}
