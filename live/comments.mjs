// End-to-end using real WPS comments, native saves and two independent review decisions.
import fs from "node:fs";
import path from "node:path";
import assert from "node:assert/strict";
import {randomUUID} from "node:crypto";
import {execFileSync} from "node:child_process";
import {ROOT,TEST,session} from "./harness.mjs";
const name="批注测试-"+randomUUID().slice(0,8);
fs.mkdirSync(TEST,{recursive:true});
const file=op=>path.join(TEST,name+"-"+op+".docx");
const selections=[
  [1,"关键词"],[2],[3,"右边界"],[4,"左边界"],[5],[6,"双侧跨越"],
  [7,"局部改写"],[8,"整段词"],[10,"原词"],[12,"文献"],[13,"重重"],[14,"右边界"],
  [15,"甲"],[16,"原文"],[17,"第一处"],[17,"第二处"],[18,"示例😀"],[19]
];
const fixture=(op,p)=>execFileSync("python3",[path.join(ROOT,"live","comments_fixture.py"),op,p,String(selections.length)],{stdio:"inherit"});
fixture("build",file("tracked"));
const t=await session(file("tracked"),()=>false);
let active;
async function open(op) {
  const p=file(op);
  await t.call("open",{path:p},true);
  assert.ok((await t.call("info",{},true)).documents.some(d=>d.fullName===p));
  active=p;
}
const call=(op,args={},ok=true)=>t.call(op,{document:active,...args},ok);
const close=async(save=false)=>{
  if(save) assert.equal((await call("save")).saved,true);
  assert.ok((await call("close")).closed);
  active=null;
};
const read=async()=> (await call("read")).paragraphs.map(p=>p.text);
const notes=async()=>{
  const {comments}=await call("list_review");
  assert.equal(comments.length,selections.length);
  return Object.fromEntries(comments.map(c=>[c.text,c.on]));
};
const expectNotes=(values,stage)=>t.check(stage+" comment bodies and scopes",values.every((v,i)=>v===current["审阅-"+(i+1)]),current);
let current;
try {
  await open("tracked");
  const rows=await read();
  assert.equal(rows[11],"文献[38]待删");
  assert.equal(rows.at(-1),"结尾不变");
  await call("add_comment",{paragraph:9,expect:rows[8],text:"临时核验"});
  const temp=(await call("list_review")).comments[0];
  assert.equal(temp.text,"临时核验");
  await call("delete_comment",{comment:temp.i,expect:"不匹配"},false);
  assert.equal((await call("delete_comment",{comment:temp.i,expect:temp.text})).comments,0);
  for(const [i,[paragraph,match]] of selections.entries())
    await call("add_comment",{paragraph,match,expect:rows[paragraph-1],text:"审阅-"+(i+1)});
  const original=selections.map(([p,m])=>m||rows[p-1]);
  current=await notes();expectNotes(original,"initial");
  assert.equal((await call("save")).saved,true);
  fs.copyFileSync(active,file("original"));fixture("original",file("original"));
  const cell={table:1,row:1,column:1,expect:rows[9],text:"单元格新字末尾"};
  const paragraph=p=>({paragraph:p,expect:rows[p-1]});
  for(const [op,a] of [
    ["replace_text",{paragraph:8,find:"整段词",replace:"改写"}],
    ["replace_text",{paragraph:13,find:"重",replace:"换",all:true}],
    ["replace_paragraph",{...paragraph(2),text:"新完整段落"}],
    ["delete_paragraph",paragraph(5)],["delete_paragraph",paragraph(12)],["set_cell",cell]
  ]) await call(op,{...a,track:false},false);
  await call("replace_text",{find:"[38]",replace:"[55]"},false);
  // Two separated highlights cannot both attach to a single grapheme.
  for(const replacement of ["字","👩‍🔬","a\u0301"])
    assert.match((await call("replace_text",{paragraph:17,find:"留第一处和第二处结",replace:replacement},false)).text,/too few characters/);
  assert.deepEqual(await read(),rows);
  current=await notes();expectNotes(original,"refusals");
  assert.equal((await call("list_review")).totalRevisions,0);
  const replace=async(paragraph,find,replace,opts={})=>{
    const result=await call("replace_text",{paragraph,find,replace,...opts});
    assert.equal(result.replaced,1);assert.equal(result.commentsPreserved,selections.length);
    return result;
  };
  await replace(1,"关键词","新术语");
  await replace(3,"边界后","文字等");
  await replace(4,"跨左边","新的边");
  await replace(6,"段双侧跨越后","句子");
  await replace(7,"局部","部分",{track:false});
  await replace(14,"边界之","范围",{track:false});
  await replace(8,"无修订整段词","保留整段词",{track:false});
  assert.equal((await replace(15,"甲","新")).newlyUnhighlighted,0);
  await replace(16,"原文","新术语");await replace(16,"新术语","第二次");
  assert.equal((await replace(17,"留第一处和第二处结","新段文字")).newlyUnhighlighted,0);
  await replace(18,"示例😀","更新😁");
  assert.ok((await call("replace_paragraph",{...paragraph(19),text:"完整新段落",track:false})).verified);
  assert.ok((await call("replace_paragraph",{...paragraph(2),text:"新完整段落"})).verified);
  assert.ok((await call("set_cell",cell)).verified);
  for(const p of [12,5]) {
    const r=await call("delete_paragraph",paragraph(p));
    assert.deepEqual(r.commentsWithoutText,[p===12?10:5]);assert.equal(r.newlyUnhighlighted,1);assert.equal(r.deleted,p);assert.equal(r.commentsPreserved,selections.length);
  }
  const edited=["新术语","新完整段落","右文字等","新的边界","","句子","部分改写","整段词","新字","","重重","右范围","新","第二次","新段","文字","更新😁","完整新段落"];
  const rejected=original.slice();
  for(const i of [6,11,17]) rejected[i]=edited[i];
  const changed=["甲新术语乙","新完整段落","跨右文字等文","新的边界后文","前句子段","无修订部分改写","保留整段词","独立保留段","单元格新字末尾","批量重重","无修订右范围外","单字新乙","两次第二次改写","保新段文字尾","图标更新😁继续","完整新段落","结尾不变"];
  const restored=rows.slice();
  for(const i of [6,13,18]) restored[i]=rows[i].replace("局部","部分").replace("边界之","范围").replace("完整旧","完整新");
  restored[7]="保留整段词";
  current=await notes();expectNotes(edited,"before save");
  await close(true);fixture("tracked",file("tracked"));
  for(const op of ["tracked","accept","reject"]) {
    if(op!=="tracked") {
      fs.copyFileSync(file("tracked"),file(op));
      await open(op);
      const result=await call("resolve_revisions",{action:op});
      assert.equal(result.remaining,0);
      assert.equal(result.commentsPreserved,selections.length);
      assert.deepEqual(result.commentsWithoutText,op==="accept"?[5,10]:[]);
      await close(true);fixture(op,file(op));
    }
    await open(op);
    current=await notes();expectNotes(op==="reject"?rejected:edited,op+" reopened");
    const {notes:paired}=await call("list_review",{comparison:true});
    const pairs=Object.fromEntries(paired.map(x=>[x.body,[x.original,x.current]]));
    for(const [i,value] of rejected.entries())
      assert.deepEqual(pairs["审阅-"+(i+1)],[op==="accept"?edited[i]:value,op==="reject"?value:edited[i]]);
    const report=file(op)+".html";
    const result=await call("export_review",{path:report});
    assert.equal(result.comments,selections.length);
    const html=fs.readFileSync(report,"utf8");
    assert.equal(html.includes("<del>甲</del><ins>新</ins>"), op==="tracked");
    assert.equal(html.includes("第一处"),op!=="accept");
    assert.equal(html.includes("注释待删文字"),op!=="accept");
    const visible=(await read()).filter(Boolean);
    assert.deepEqual(visible,op==="reject"?restored.filter(Boolean):changed);
    assert.equal((await call("list_review")).totalRevisions>0,op==="tracked");
    await close();
  }
  console.log("Reopened all review states",name);
} catch(e) { t.check("comment regression",false,e.message);throw e; }
finally { t.end(); }
