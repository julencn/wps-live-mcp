// Real MCP clients, synthetic fixtures only. Requires python-docx.
import assert from "node:assert/strict";
import path from "node:path";
import fs from "node:fs";
import {randomUUID} from "node:crypto";
import {execFileSync} from "node:child_process";
import {ROOT, TEST, session, blank} from "./harness.mjs";
const uid=randomUUID().slice(0,8), name="完整性测试-"+uid;
fs.mkdirSync(TEST,{recursive:true});
const doc=path.join(TEST,name+".docx"), rev=path.join(TEST,"分页"+name+".docx");
const book=blank(name+".xlsx"), deck=blank(name+".pptx");
const fixture=(op,file)=>execFileSync("python3",[path.join(ROOT,"live","integrity_fixture.py"),op,file],{stdio:"inherit"});
fixture("make",doc);fixture("reviews",rev);
const t=await session(doc,()=>false), second=await session(doc,()=>false);
const open=async file=>{
  await t.call("open",{path:file},true);
  const current=(await t.call("info",{},true)).documents.find(d=>d.fullName===file);
  assert.ok(current,"open "+file);
  return current;
};
const on=file=>(op,args={},ok=true)=>t.call(op,{document:file,...args},ok);
const save=async f=>{assert.equal((await f("save")).saved,true);await f("close");};
const w=on(doc),s=on(deck),e=on(book),v=on(rev);
try {
  await open(doc);
  const before=(await w("read")).paragraphs;
  await second.call("replace_text",{document:doc,find:"12345678",replace:"12345678追加内容",track:false},true);
  await w("export_review",{path:path.join(TEST,name+".html")});
  const edit={paragraph:5,expect:before[4].text,text:"旧内容"};
  assert.match((await w("replace_paragraph",edit,false)).text,/another MCP session/);
  await w("read");
  assert.match((await w("replace_paragraph",edit,false)).text,/expect/);
  await w("set_list",{paragraphs:[1,3],kind:"number"},false);
  await w("format",{paragraphs:[],match:"样式检查",bold:true},false);
  await w("set_style",{paragraphs:[6,999],style:"heading1"},false);
  await w("insert",{items:[{text:"不应写入"},{text:"x\ny"}]},false);
  await w("insert",{items:[{}]},false);
  assert.equal((await w("read")).paragraphs.length,before.length);
  assert.equal((await w("read")).paragraphs[5].style,before[5].style);
  await w("add_footnote",{paragraph:1,match:"甲乙",text:"保留脚注",track:false});
  await w("add_comment",{paragraph:3,expect:before[2].text,match:"批注",text:"保留批注"});
  await w("header_footer",{section:1,header:"第一节新页眉",replace:true});
  const rows=(await w("read")).paragraphs;
  for (const {i,text} of rows.slice(0,3)) {
    const r=await w("replace_paragraph",{paragraph:i,expect:text,text:"新"+text.slice(1,-1)+"文"});
    assert.equal(r.verified,true);
  }
  const expect=(await w("read_table",{table:1})).rows[0][0], cell={table:1,row:1,column:1,expect};
  await w("set_cell",{...cell,text:"删图"},false);
  assert.equal((await w("set_cell",{...cell,text:"新"+expect.slice(1,-1)+"文"})).verified,true);
  assert.equal((await w("replace_text",{find:"/",replace:"除以",all:true})).replaced,1);
  const total=(await w("list_review")).totalRevisions;
  assert.ok(total>1);
  await w("resolve_revisions",{action:"accept",revisions:[1,1]},false);
  assert.equal((await w("list_review")).totalRevisions,total);
  await w("resolve_revisions",{action:"accept",expectedTotal:total});
  for (const latex of ["\\frac12 x","\\frac{1}{2}x","x^2 3","x^{2}3"])
    await w("insert_equation",{latex,after:"end",track:false});
  await save(w);fixture("verify",doc);
  await open(doc);
  assert.equal((await w("list_review")).comments[0].on,"批注");
  assert.equal((await w("read_layout")).sections[1].header,"原始页眉");
  await save(w);fixture("verify",doc);
  const other=path.join(TEST,uid,path.basename(doc));
  fs.mkdirSync(path.dirname(other));fs.copyFileSync(doc,other);
  await open(other);
  const b=await t.call("replace_text",{document:path.basename(other),find:"第二节",replace:"新章节"},true);
  assert.match(b.backup,/backed up/);
  const files=fs.readdirSync(path.join(ROOT,"backups")).filter(n=>n.endsWith("_"+path.basename(doc)));
  assert.ok(files.length>=2);
  assert.ok(fs.readFileSync(b.backup.split("backed up to ")[1]).equals(fs.readFileSync(other)));
  await save(on(other));
  await open(rev);
  const first=await v("list_review");
  assert.equal(first.totalRevisions,205);assert.equal(first.next,201);
  const last=await v("list_review",{start:first.next});
  assert.equal(last.revisions.length,5);assert.equal(last.next,null);
  await v("resolve_revisions",{action:"accept"},false);
  await v("resolve_revisions",{action:"accept",expectedTotal:204},false);
  assert.equal((await v("resolve_revisions",{action:"accept",expectedTotal:205})).remaining,0);
  await save(v);
  console.log("Writer: two clients, strict full text, backups, revisions 200+5 verified");

  const meta=await open(book), sheet=meta.activeSheet;
  const et=(op,args={},ok=true)=>e("sheet_"+op,{sheet,...args},ok);
  const read=async range=>(await et("read",{range})).values;
  await et("write",{start:"A1",values:[["日期","计数","编号","公式"],["2026-12-28",125,"00123","=B2+1"]]});
  await et("format",{range:"B2",numberFormat:"0.00"});
  const rejected=await et("write",{start:"B2",values:[["=SUM(","=SUM(","=SUM("]],overwrite:true});
  assert.deepEqual(rejected.restored,["B2","C2","D2"]);assert.equal(rejected.writtenCount,0);
  assert.deepEqual(await read("B2:D2"),[[125,"00123",126]]);
  assert.equal((await et("format",{range:"B2"})).firstCell.numberFormat,"0.00");
  assert.equal((await et("read",{range:"D2"})).formulas.D2,"=B2+1");
  assert.equal((await et("find",{text:"2026-12-28"})).matches[0].cell,"A2");
  const tag=await et("write",{start:"A3",values:[['=IF(1=1,"#标签","ok")']]});
  assert.ok(!tag.formulaErrors);
  await et("view",{filter:"A1:D2"});
  await et("view",{filter:"invalid"},false);
  assert.equal((await et("view")).filter,true);
  await et("format",{range:"D5",bold:true,color:"bad"},false);
  assert.equal((await et("format",{range:"D5"})).firstCell.bold,false);
  await e("sheet_sheets",{action:"add",newName:"bad/name"},false);
  await et("sheets",{action:"copy",newName:sheet},false);
  const added=await e("sheet_sheets",{action:"add",newName:"备注"});
  assert.equal(added.sheets.length,meta.sheets.length+1);
  await e("sheet_comment",{sheet:"备注",cell:"B3:C4",text:"无效范围"},false);
  await e("sheet_comment",{sheet:"备注",cell:"B3",text:"待核实"});
  const workbookPdf=await e("export_pdf",{path:path.join(TEST,"工作簿"+name+".pdf")});
  assert.ok(Number.isInteger(workbookPdf.pages) && workbookPdf.pages>0);
  await e("sheet_sheets",{action:"delete",sheet:"备注"},false);
  await e("sheet_rows_columns",{sheet:"备注",which:"3:3",action:"delete"},false);
  await e("sheet_comment",{sheet:"备注",cell:"B3",text:"冲突"},false);
  await save(e);
  await open(book);assert.deepEqual(await read("B2:D2"),[[125,"00123",126]]);await save(e);
  console.log("Sheets: rejected overwrites restored number/text/formula, comments and filters preserved");

  await open(deck);
  await s("slides_add",{slides:[{layout:"blank"}]});
  await s("slides_add_shape",{slide:1,kind:"text",text:"不应写入",color:"bad"},false);
  assert.equal((await s("slides_read")).slides[0].shapes.length,0);
  const {shape}=await s("slides_insert_table",{slide:1,rows:[["甲","乙"],["丙","丁"]]});
  for(const incomplete of [{column:1},{row:1},{row:3,column:1}])
    await s("slides_format",{slide:1,shape,...incomplete,bold:true,color:"#FF0033"},false);
  await s("slides_format",{slide:1,shape,match:"甲",bold:true,color:"#FF0033"});
  const pdf=path.join(TEST,name+".pdf");
  const race=await Promise.allSettled([t,second].map(async client=>{
    // Both are legitimate attempts. Which process wins is unspecified.
    const result=await client.raw("export_pdf",{document:deck,path:pdf});
    if(result.isError) throw new Error(result.content[0].text);
    return result;
  }));
  assert.equal(race.filter(x=>x.status==="fulfilled").length,1);
  assert.match(race.find(x=>x.status==="rejected").reason.message,/file exists/);
  assert.ok(fs.statSync(pdf).size>100);
  await save(s);fixture("deck",deck);
  console.log("Exclusive PDF: one success and one refusal. Fixtures",uid);
} catch(error) {t.check("integrity regression",false,error.message);throw error;}
finally { t.end();second.end(); }
