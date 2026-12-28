// Run after the Writer add-in connects. Requires python-docx.
import { execFileSync } from "node:child_process";
import { randomUUID } from "node:crypto";
import fs from "node:fs";
import path from "node:path";
import { ROOT, TEST, session } from "./harness.mjs";
const file = path.join(TEST, "索引域测试-" + randomUUID().slice(0,8) + ".docx");
const fixture = action => execFileSync("python3", [path.join(ROOT,"live","xe_fixture.py"), action, file], {stdio:"inherit"});
fs.mkdirSync(TEST, {recursive:true});
fixture("build");
const names = new Set("open read replace_text format add_comment list_review add_footnote insert_caption cross_reference insert_equation save close".split(" ").map(n=>"wps_"+n));
const t = await session(file,n=>names.has(n));
const c = (name,args={},ok=true)=>t.call(name,{document:file,...args},ok);
const read = async ()=>(await c("read")).paragraphs;
async function open() {
  await t.call("open",{path:file},true);
  const rows = await read();
  if (!rows || rows.length < 9) throw new Error("fixture not open");
  return rows;
}
try {
  const initial=await open();
  t.check("hidden field detected",initial[0].hasFields,initial[0]);
  for (const [find,replace] of [["普通段落","正常段落"],["索引后文","右侧文字"],["索引前文","左侧文字"],["文献后文","文献右侧"],["链接后文","链接右侧"]]) {
    const r=await c("replace_text",{find,replace});
    t.check("editable next to fields "+find,r.replaced===1,r);
  }
  for (const find of ["[38]","链接正文","左侧文字右侧文字"]) {
    const err=await c("replace_text",{find,replace:"不应写入"},false);
    t.check("explicit protection "+find,err.text?.includes("protected field"),err);
  }
  await c("format",{paragraphs:[2],match:"测试格式",bold:true});
  await c("add_comment",{paragraph:3,expect:initial[2].text,match:"批注",text:"检查批注范围"});
  await c("add_footnote",{paragraph:4,match:"脚注",text:"索引域兼容性测试"});
  const cap=await c("insert_caption",{paragraph:9,expect:initial[8].text});
  await c("cross_reference",{paragraph:6,match:"[引用]",target:cap.target});
  await c("insert_equation",{paragraph:5,match:"[公式]",latex:"x^2"});
  const save=await c("save");
  t.check("saved",save.saved,save);
  await c("close");
  fixture("verify");
  const rows=await open();
  t.check("XE boundaries",rows[0].text==="左侧文字右侧文字",rows[0]);
  t.check("unrelated paragraph",rows[1].text.startsWith("正常段落"),rows[1]);
  t.check("footnote",rows[3].text.includes("\u0002"),rows[3]);
  t.check("equation",!!(rows[4].hasEquation||rows[4].hasFields),rows[4]);
  t.check("reference",/^参见图 ?1。$/.test(rows[5].text) && rows.length===initial.length,rows[5]);
  const review=await c("list_review");
  t.check("comment",review.comments?.[0]?.on==="批注",review.comments);
  await c("save");
  await c("close");
  fixture("verify");
  console.log("Fixture", file);
} catch(e) { t.check("XE test stopped",false,e.message); throw e; }
finally { t.end(); }
