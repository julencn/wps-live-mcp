import test from "node:test"; import assert from "node:assert"; import { createRequire } from "node:module"; import fs from "node:fs"; import vm from "node:vm";
const m = { exports: {} }, box = vm.createContext({ module: m });
for (const f of ["core", "writer", "et", "wpp"]) vm.runInContext(fs.readFileSync(new URL("addin/" + f + ".js", import.meta.url), "utf8"), box);
const { visibleMap, editPlan, matchesExpected } = m.exports;
const apply = (a, b) => { const e = editPlan(a, b); return e ? a.slice(0, e.from) + e.insert + a.slice(e.to) : a; };
test("edit plan rebuilds the target", () => { for (const [a, b] of [["", "x"], ["x", ""], ["aaa", "aa"], ["aa", "aaa"], ["样本量为30例", "样本量为36例"], ["😀a", "😁a"], ["a😀", "a😁"], ["abcabc", "abc"]]) assert.equal(apply(a, b), b); });
test("edit plan is minimal", () => { const e = editPlan("样本量为30例", "样本量为36例"); assert.deepEqual([e.from, e.to, e.insert], [5, 6, "6"]); assert.equal(editPlan("a", "a"), null); });
test("tracked deletions are skipped", () => { const v = visibleMap("abXcd\r", 10, 16, [[12, 13]]); assert.equal(v.text, "abcd"); assert.equal(v.pos.join(), "10,11,13,14"); });
test("cell end mark, deleted paragraph, fields", () => { assert.equal(visibleMap("ab\r\x07", 0, 3, []).text, "ab"); assert.equal(visibleMap("ab\r", 0, 3, [[0, 3]]).deleted, true); assert.equal(visibleMap("ab\r", 0, 9, []), null); });
test("expect guard", () => { assert.ok(matchesExpected("", "")); assert.ok(!matchesExpected("abc", "")); assert.ok(!matchesExpected("abcdef", "abc")); assert.ok(!matchesExpected("abcdefghij", "abcdefgh")); assert.ok(!matchesExpected("abc", undefined)); });
test("comment marks take a position but no text", () => { const v = visibleMap("abc\r", 5, 10, [], [7]); assert.equal(v.text, "abc"); assert.equal(v.pos.join(), "5,6,8"); assert.equal(visibleMap("abc\r", 5, 10, [], []), null); });
test("deleted text already left out of the raw text (WPS)", () => {
  const v = visibleMap("abcd\r", 10, 16, [[12, 13]]); assert.equal(v.text, "abcd"); assert.equal(v.pos.join(), "10,11,13,14");
  const w = visibleMap("", 160, 174, [[160, 174]]); assert.equal(w.text, ""); assert.equal(w.deleted, true);
  assert.equal(visibleMap("\r", 5, 6, []).deleted, false);
  const c = visibleMap("ab\r", 0, 6, [[1, 3]], [4]); assert.equal(c.text, "ab"); assert.equal(c.pos.join(), "0,3");
});
test("colours and object marks", () => { const { bgr, hex, marks } = m.exports; assert.equal(bgr("#C00000"), 0xc0); assert.equal(hex(bgr("#17365d")), "#17365d"); assert.equal(hex(-16777216), "auto"); assert.throws(() => bgr("red")); assert.equal(marks("a\u0002b"), "\u0002"); assert.equal(marks("普通文字"), ""); });
test("publish.xml keeps other add-ins", async () => {
  const { addEntry, removeEntry } = await import("./setup.mjs");
  const other = '<?xml version="1.0"?>\n<jsplugins>\n  <jspluginonline name="other" type="et" url="http://127.0.0.1:1/"/>\n</jsplugins>\n', both = addEntry(other);
  assert.ok(both.includes('name="other"') && both.includes('name="wps-live"')); assert.equal(addEntry(both), both); assert.equal(removeEntry(both), other);
  assert.ok(addEntry("").includes("wps-live")); assert.ok(addEntry("<jsplugins/>").includes("wps-live")); assert.throws(() => addEntry("garbage"));
});
test("typed captions", () => { const { parseCaption: c } = m.exports; assert.equal(c("图1 样本流程").title, "样本流程"); assert.equal(c("表 12：基线").number, 12); assert.equal(c("Fig. 3. Overview").title, "Overview"); assert.equal(c("图 2").title, ""); assert.equal(c("图12所示的结果"), null); assert.equal(c("图像处理"), null); const x = c("表 12：基线"); assert.equal("表 12：基线".substr(x.numberAt, x.numberLength), "12"); });
test("spreadsheet helpers", () => {
  const { isRange, column, isDateFormat, dateOf, serialOf } = m.exports;
  for (const r of ["A1", "A1:C5", "B:C", "2:4", "$A$1"]) assert.ok(isRange(r), r); for (const r of ["A1;B2", "Sheet!A1", "", "A1:B", "1A"]) assert.ok(!isRange(r), r);
  assert.deepEqual([1, 26, 27, 702, 703].map(column).join(), "A,Z,AA,ZZ,AAA");
  assert.ok(isDateFormat("yyyy-mm-dd") && isDateFormat("m/d/yyyy") && !isDateFormat("0.00") && !isDateFormat("General") && !isDateFormat('0"days"') && !isDateFormat("[Red]0.0"));
  assert.equal(serialOf("2026-12-28"), 46384); assert.equal(dateOf(46384), "2026-12-28"); assert.equal(dateOf(46384.5), "2026-12-28 12:00:00"); assert.equal(dateOf(serialOf("2026-03-01", true), true), "2026-03-01"); assert.equal(serialOf("2026-02-30"), null); assert.equal(serialOf("1-2"), null);
});
test("slide paragraphs", () => { const { slideParagraphs: f, LAYOUTS } = m.exports; assert.equal(JSON.stringify(f(["a", { text: "b", level: 2 }])), '[{"text":"a","level":1},{"text":"b","level":2}]'); assert.throws(() => f(["a\nb"])); assert.throws(() => f([{ text: "a", level: 9 }])); assert.ok(LAYOUTS.content.test("标题和内容") && LAYOUTS.content.test("Title and Content")); });
test("LaTeX becomes balanced OMML", async () => {
  const { texToOmml } = await import("./tex.mjs");
  const good = String.raw`E=mc^2|\frac{a}{b}|\sum_{i=1}^{n}x_i=1|\int_0^\infty e^{-x^2}\,dx|\begin{cases}x&x>0\\0&\text{其他}\end{cases}|\begin{aligned}a&=b\\&=c\end{aligned}|\begin{bmatrix}1&2\\3&4\end{bmatrix}|\hat{y}_i'|\left(\frac{a}{b}\right)^2|\sqrt[3]{x}|$a<b \& c$|\mathbb{E}_{q}[\log p]`.split("|");
  for (const g of good) { const open = []; for (const [, close, name, self] of texToOmml(g).matchAll(/<(\/?)([\w:]+)[^>]*?(\/?)>/g)) { if (self) continue; if (close) assert.equal(open.pop(), name, g); else open.push(name); } assert.equal(open.length, 0, g); }
  assert.match(texToOmml("a<b"), /&lt;/); assert.match(texToOmml(String.raw`\sum_{i}^{n} x`), /undOvr/);
  for (const b of [String.raw`\foo`, String.raw`\frac{a}`, "{a", "a}", "x^2^3", String.raw`\left(a`, String.raw`a\\b`, String.raw`x\tag{1}`, "", "$$", String.raw`\begin{bmatrix}a`]) assert.throws(() => texToOmml(b), undefined, b);
});
test("every tool has an operation in its add-in", async () => {
  const { TOOLS } = await import("./tools.mjs"), src = Object.fromEntries(["writer", "et", "wpp"].map((f) => [f, fs.readFileSync(new URL("addin/" + f + ".js", import.meta.url), "utf8")]));
  for (const [name, t] of Object.entries(TOOLS)) if (t.op) for (const f of t.on ? [t.on] : ["writer", "et", "wpp"]) assert.match(src[f], new RegExp("^    " + t.op + "\\(", "m"), name + " in " + f);
});

test("freeze targets are individual cells and checked before changing the pane", () => {
  const { freezeTarget: f } = m.exports;
  assert.equal(f("none"), null);
  assert.equal(f("A1"), null);
  assert.equal(f("$b$3").row, 2);
  assert.equal(f("AA2").col, 26);
  for (const x of ["A1:B2", "C:C", "XFE1", "B1048577", "A0", ""]) assert.throws(() => f(x));
});

// Use the actual handler with a fake WPS document. There is deliberately no
// native search object; touching one would regress the Mac crash fix.
function replaceFixture(raw, { fields = [], hidden = [], equations = [], deleted = [], refs = [], pictures = [], scopes = [] } = {}) {
  const writes = [], collection = (list) => ({ Count: list.length, Item: (i) => list[i-1] });
  const range = (a,b) => ({
    Start: a, End: b, Information:()=>false,
    get Text() { return raw.slice(a,b).split("").filter((_,i)=>!refs.includes(a+i)).join(""); },
    set Text(value) { assert.equal(a,b);writes.push(["expand",a,value]); },
    get Find() { throw new Error("native search invoked"); },
    InsertAfter(s) { writes.push(["insert",a,s]); }, Delete() { writes.push(["delete",a,b]); }
  });
  const doc = {
    TrackRevisions:false, Range:range, Paragraphs:collection([{Range:range(0,raw.length)}]),
    InlineShapes:collection(pictures.map(([a,b])=>({Range:range(a,b)}))),
    Fields:collection([
      ...fields.map(([a,b])=>({Code:{Start:a+1},Result:{End:b-1}})),
      ...hidden.map(([a,b])=>({Code:{Start:a+1, End:b-1},Result:null}))
    ]),
    OMaths:collection(equations.map(([a,b])=>({Range:range(a,b)}))),
    Revisions:collection(deleted.map(([a,b])=>({Type:2,Range:range(a,b)}))),
    Comments:collection(refs.map((k,i)=>({Reference:{Start:k},Scope:range(...(scopes[i]||[k,k])),Range:{Text:"note"+i}})))
  };
  let ops;
  const wpsLive = { app:()=>({}), pick:()=>doc, fail:(msg)=>{throw new Error(msg);}, start:(o)=>{ops=o;} };
  vm.runInNewContext(fs.readFileSync(new URL("addin/writer.js",import.meta.url),"utf8"), {window:{wpsLive},matchesExpected});
  return {writes, ops, doc, replace:(find, opts={})=>ops.replace_text({find,replace:"新",...opts})};
}
test("Writer: one literal match at paragraph end, no second native search", () => {
  const x = replaceFixture("😀文末^p。\r");
  assert.equal(x.replace("^p。",{paragraph:1}).replaced,1);
  assert.deepEqual(x.writes,[["insert",7,"新"],["delete",4,7]]);
});
test("Writer: duplicates, limits and protected text never cause partial edits", () => {
  const x = replaceFixture("甲甲甲\r");
  assert.throws(()=>x.replace("甲"),/3 matches/); assert.equal(x.writes.length,0);
  assert.equal(x.replace("甲",{all:true}).replaced,3);
  assert.deepEqual(x.writes.filter(w=>w[0]==="delete").map(w=>w[1]),[2,1,0]);
  const y = replaceFixture("甲".repeat(501)+"\r");
  assert.throws(()=>y.replace("甲",{all:true}),/500/); assert.equal(y.writes.length,0);
  const z = replaceFixture("A-B\r",{deleted:[[1,2]]});
  assert.throws(()=>z.replace("AB"),/revision/); assert.equal(z.writes.length,0);
  const q = replaceFixture("文献[1]公式x尾句\r",{fields:[[2,5]],equations:[[7,8]]});
  for(const find of ["[1]","x","献[1]","公式x"]) assert.throws(()=>q.replace(find),/protected field/);
  assert.equal(q.writes.length,0); assert.equal(q.replace("尾句").replaced,1);
});
test("Writer: no exposed path calls WPS native search",()=>{
  assert.doesNotMatch(fs.readFileSync(new URL("addin/writer.js",import.meta.url),"utf8"), /\.Find\s*[.(]/);
});
test("Writer: XE has no Result; skip code and end mark, keep both neighbours editable", () => {
  const left = "甲", xe = '\x13 XE "关键词" \x15', right = "乙";
  const after = left.length + xe.length;
  const x = replaceFixture(left+xe+right+"\r", {hidden:[[1,after]]});
  for (const part of ["关键词", "XE", "甲乙"]) assert.throws(()=>x.replace(part), /protected field|not found/);
  assert.equal(x.writes.length, 0);
  assert.equal(x.replace("乙",{paragraph:1}).replaced,1);
  assert.equal(x.replace("甲").replaced,1);
  assert.deepEqual(x.writes.filter(w=>w[0]==="delete"),[["delete",after,after+1],["delete",0,1]]);
  const plain = replaceFixture("普通段落\r", {hidden:[[50,62]]});
  assert.equal(plain.replace("段落").replaced,1);
});
test("Writer save confirmation waits for two stable observations, never forces a close", async () => {
  const { confirmWriterSave } = await import("./save-state.mjs");
  const check = async (states, initial) => confirmWriterSave({ fullName:"example", saved:initial }, async name => {
    assert.equal(name, "example");
    return states.shift();
  }, async () => {});
  assert.equal((await check([false,true,true],true)).saved,true);
  assert.equal((await check([true,true],false)).saved,true);
  assert.equal((await check([false,false,false,false,false],true)).saved,false);
  assert.equal((await check([undefined],true)).saved,false);
});
test("Mac: no embedded workbook entry point in the slide add-in or dev probe in the bridge", () => {
  const source = name => fs.readFileSync(new URL("addin/"+name+".js",import.meta.url),"utf8");
  assert.doesNotMatch(source("wpp"), /\b(?:ChartData|AddChart2?|SetSourceData|Workbook|Workbooks)\b|\.Chart\b/);
  for (const name of ["core","writer","wpp","et"]) assert.doesNotMatch(source(name), /\b(?:new\s+Function|eval)\s*\(|\bprobe\s*[:=(]/);
});
test("Writer pictures look like / but only the text slash is editable",()=>{
  const x=replaceFixture("a/b/c\r",{pictures:[[1,2]]});
  assert.equal(x.replace("/",{all:true}).replaced,1);
  assert.deepEqual(x.writes,[["insert",4,"新"],["delete",3,4]]);
});

test("Writer: cross a comment reference without deleting it; restore tracking",()=>{
  const x=replaceFixture("甲乙丙*丁戊\r",{refs:[3],scopes:[[1,3]]});
  assert.equal(x.replace("乙丙丁").commentsPreserved,1);
  // First remove the text after the reference. Expand the comment at 3.
  assert.deepEqual(x.writes,[["delete",4,5],["expand",3,"新"],["delete",1,3]]);
  assert.equal(x.doc.TrackRevisions,false);
  const y=replaceFixture("甲乙丙*丁戊\r",{refs:[3],scopes:[[1,3]]});
  assert.equal(y.replace("丙丁",{track:false}).replaced,1);
  assert.equal(y.replace("甲乙丙丁",{replace:"首乙丙末",track:false}).replaced,1);
});
test("Writer: untracked replacement preflights the entire batch",()=>{
  const x=replaceFixture("重重*重\r",{refs:[2],scopes:[[0,2]]});
  x.doc.TrackRevisions=true;
  assert.throws(()=>x.replace("重",{track:false,all:true}),/entire comment/);
  assert.throws(()=>x.ops.delete_paragraph({paragraph:1,expect:"重重重",track:false}),/entire comment/);
  assert.throws(()=>x.ops.replace_paragraph({paragraph:1,expect:"重重重",text:"变更",track:false}),/entire comment/);
  assert.deepEqual(x.writes,[]);assert.equal(x.doc.TrackRevisions,true);
  assert.equal(x.ops.delete_paragraph({paragraph:1,expect:"重重重"}).commentsPreserved,1);
  assert.deepEqual(x.writes,[["delete",3,5],["delete",0,2]]);
});
test("Writer: a pre-existing point comment is not an editable range",()=>{
  const x=replaceFixture("甲*乙\r",{refs:[1]});
  assert.equal(x.replace("甲乙",{track:false}).commentsPreserved,1);
  assert.deepEqual(x.writes,[["insert",3,"新"],["delete",2,3],["delete",0,1]]);
});
test("Writer: only a complete tracked citation can be deleted with its paragraph",()=>{
  const args={paragraph:1,expect:"正文[1]"};
  const x=replaceFixture("正文[1]\r",{fields:[[2,5]]});
  assert.throws(()=>x.ops.delete_paragraph({...args,track:false}),/untracked field/);
  assert.equal(x.writes.length,0);
  assert.equal(x.ops.delete_paragraph(args).deleted,1);
  const y=replaceFixture("正文[1]\r",{fields:[[2,10]]});
  assert.throws(()=>y.ops.delete_paragraph(args),/partial/);assert.deepEqual(y.writes,[]);
});
test("Writer: fail explicitly on lost comments or a refused tracking mode",()=>{
  const x=replaceFixture("甲乙*\r",{refs:[2],scopes:[[0,2]]});
  const range=x.doc.Range;
  x.doc.Range=(a,b)=>Object.assign(range(a,b),{Delete(){x.doc.Comments.Count=0;}});
  assert.throws(()=>x.replace("甲乙"),/comments changed/);
  assert.equal(x.doc.TrackRevisions,false);
  const y=replaceFixture("甲乙\r");
  Object.defineProperty(y.doc,"TrackRevisions",{get:()=>false,set:()=>{}});
  assert.throws(()=>y.replace("甲"),/tracking mode/);
  assert.deepEqual(y.writes,[]);
});
test("Sheets: require one valid comment cell",()=>{
  const cell=m.exports.singleCell;
  for(const bad of ["A0","A1:B2","XFE1","A1048577","A:A","none"]) assert.throws(()=>cell(bad,"comment"),/single cell/);
  assert.equal(cell("$XFD$1048576","comment").col,16384);
});
test("Writer: replacing one character grows its original comment before deletion",()=>{
  const x=replaceFixture("前甲*后\r",{refs:[2],scopes:[[1,2]]});
  assert.equal(x.replace("甲",{replace:"新"}).newlyUnhighlighted,0);
  assert.deepEqual(x.writes,[["expand",2,"新"],["delete",1,2]]);
});
test("Writer: two comments split by complete graphemes or refuse the entire batch",()=>{
  const x=replaceFixture("甲*乙*甲乙\r",{refs:[1,3],scopes:[[0,1],[2,3]]});
  for(const replace of ["字","👩‍🔬","e\u0301"]) {
    assert.throws(()=>x.replace("甲乙",{replace,all:true}),/too few characters/);
    assert.deepEqual(x.writes,[]);
  }
  assert.equal(x.replace("甲乙",{replace:"👩‍🔬e\u0301",all:true}).replaced,2);
  assert.deepEqual(x.writes.filter(w=>w[0]==="expand"),[["expand",3,"e\u0301"],["expand",1,"👩‍🔬"]]);
});
test("Writer: overlapping comments share one insertion position",()=>{
  const x=replaceFixture("甲乙*丙*\r",{refs:[2,4],scopes:[[0,2],[1,4]]});
  assert.equal(x.replace("甲乙丙").commentsPreserved,2);
  assert.deepEqual(x.writes.filter(w=>w[0]==="expand"),[["expand",2,"新"]]);
});
test("Writer: comparison escapes document text and never invents a deleted passage",async()=>{
  const {reviewHtml}=await import("./review.mjs");
  const html=reviewHtml({notes:[{i:1,original:null,current:"甲&乙",body:"<script>1</script>"}],totalRevisions:1},"</title><img>");
  assert.match(html,/&lt;script&gt;/);assert.match(html,/甲&amp;乙/);
  assert.doesNotMatch(html,/<script>|<img>|<del>/);assert.match(html,/原文范围不确定/);
});
test("Writer: keep search context outside a comment",()=>{
  const x=replaceFixture("今天要交稿*。\r",{refs:[5],scopes:[[3,5]]});
  x.replace("今天要交稿。",{replace:"明天要交稿。"});
  assert.deepEqual(x.writes,[["insert",1,"明"],["delete",0,1]]);
});
test("Writer: do not split a changed term at its common first letter",()=>{
  const x=replaceFixture("图片*和说明*\r",{refs:[2,6],scopes:[[0,2],[4,6]]});
  x.replace("图片和说明",{replace:"图表题注"});
  assert.deepEqual(x.writes.filter(w=>w[0]==="expand"),[["expand",6,"题注"],["expand",2,"图表"]]);
});
test("Writer: moving a common character must not erase a separate note",()=>{
  const x=replaceFixture("旧词*间隔甲*\r",{refs:[2,6],scopes:[[0,2],[5,6]]});
  x.replace("旧词间隔甲",{replace:"甲乙丙丁"});
  assert.deepEqual(x.writes.filter(w=>w[0]==="expand"),[["expand",6,"丙丁"],["expand",2,"甲乙"]]);
});
test("Writer: comparison uses normal black retained text",async()=>{
  const {reviewHtml}=await import("./review.mjs");
  const html=reviewHtml({notes:[{i:1,original:"原",current:"新",body:"备注"}],totalRevisions:2},"样稿");
  assert.match(html,/<del>原<\/del><ins>新<\/ins>/);
  assert.match(html,/ins\{color:#000;background:transparent;font-weight:400;text-decoration:none;border:0\}/);
});
test("Sheet: bound both ends of every range and preserve invalid date serials",()=>{
  const {isRange,dateOf}=m.exports;
  for(const s of ["XFD1048576","XFD:XFD","$1:$1048576","$A$1:$C$4"]) assert.ok(isRange(s),s);
  for(const s of ["XFE1","XFD1:XFE1","A1:A0","A0","$A$0","1:1048577","XFD:XFE","A1:","A0:9","1:A","A:1"]) assert.ok(!isRange(s),s);
  for(const n of [1e14,2958466,9876543]) assert.equal(dateOf(n),n);
  assert.equal(dateOf(2958465),"9999-12-31");
});
test("Tool guards reject invalid dimensions and page ranges before a write",async()=>{
  const {validate,checkPages}=await import("./guard.mjs"),{TOOLS}=await import("./tools.mjs");
  const send=(key,a)=>validate("wps_"+key,TOOLS["wps_"+key].inputSchema,{document:"测试",...a});
  for(const a of [{size:0},{lineSpacing:-1},{lineSpacingPt:0}]) assert.throws(()=>send("format",{paragraphs:[1],...a}),/positive/);
  assert.throws(()=>send("slides_format",{slide:1,shape:2,lineWidth:0}),/positive/);
  assert.throws(()=>send("sheet_format",{sheet:"s",range:"A1",columnWidth:-10}),/positive/);
  assert.throws(()=>send("preview",{from:3,to:1}),/last page/);
  for(const pages of ["0","3-2","1-","1,0","","2-99999999999999999999"]) assert.throws(()=>send("print",{pages}),/page/);
  checkPages("1-2,4",4);
  assert.throws(()=>checkPages("1-2,4",3),/page/);
});
test("Writer: simultaneous context changes stay outside a single annotation",()=>{
  const {alignTerm}=m.exports;
  for(const [old,word,next,expected] of [
    ["本月付100元。","100","下月付120元。","120"],
    ["请在周五下午交稿。","周五","请于周三上午交稿。","周三"],
    ["A旧词Z","旧词","B新词Y","新词"],["看图2结果","图2","看图20结果","图20"],
    ["甲单字乙","单字","甲单字加长乙","单字加长"]
  ]) {
    const at=old.indexOf(word),range=alignTerm(old,next,at,at+word.length);
    assert.equal(next.slice(...range),expected);
  }
  assert.equal(alignTerm("段双侧跨越后","句子",1,5),null);
});
test("Writer: a row without a native tracked deletion is not removed",()=>{
  const x=replaceFixture("正文\r");
  let deletes=0;
  x.doc.Tables={Count:1,Item:()=>({Columns:{Count:1},Rows:{Count:3,Item:()=>({Delete:()=>deletes++})}})};
  assert.throws(()=>x.ops.edit_table({table:1,deleteRow:2}),/cannot track/);
  assert.equal(deletes,0);assert.equal(x.doc.TrackRevisions,false);
});
test("Sheet: both date systems and elapsed time do not share a calendar",()=>{
  const {dateOf}=m.exports;
  for(const [n,want] of [[0,"1900-01-00"],[1,"1900-01-01"],[59,"1900-02-28"],[60,"1900-02-29"],[61,"1900-03-01"]])
    assert.equal(dateOf(n,false,"yyyy-mm-dd"),want);
  assert.equal(dateOf(0,true,"yyyy-mm-dd"),"1904-01-01");
  assert.equal(dateOf(1.5,false,"[h]:mm"),"36:00");
  assert.equal(dateOf(2.25,true,"[h]:mm:ss"),"54:00:00");
  assert.equal(dateOf(1.5,false,"[m]:ss"),"2160:00");
});
test("Sheet: typed restore cells reject unknown or incomplete objects",async()=>{
  const {validate}=await import("./guard.mjs"),{TOOLS}=await import("./tools.mjs");
  const check=v=>validate("wps_sheet_write",TOOLS.wps_sheet_write.inputSchema,
    {document:"测试",sheet:"测试",start:"A1",values:[[v]]});
  for(const x of [{literal:"=1+1"},{serial:123,numberFormat:"yyyy-mm-dd"},false,123,null]) check(x);
  for(const x of [{serial:123},{literal:false},{serial:"1",numberFormat:"m"},{literal:"x",extra:42}]) assert.throws(()=>check(x));
});
test("open: recover a dropped request, require full path and preserve already-open files",async()=>{
  const {confirmOpen}=await import("./guard.mjs");
  let n=0;const file="/test/exact/测试.pptx",other="/test/different/测试.pptx";
  const launch=()=>{ n++;return {stolenMs:7}; };
  const list=async()=>({documents:[{fullName:other},...(n===3?[{fullName:file}]:[])]});
  const r=await confirmOpen(file,list,launch,async()=>{});
  assert.equal(r.fullName,file);assert.equal(n,3);assert.equal(r.wpsInFrontMs,21);
  assert.ok((await confirmOpen(file,list,launch,async()=>{})).alreadyOpen);assert.equal(n,3);
});
test("open: missing target is an error and cancellation stops retries",async()=>{
  const {confirmOpen}=await import("./guard.mjs");
  let n=0;const args=["/test/exact/测试.pptx",async()=>({documents:[{fullName:"/test/other/测试.pptx"}]}),()=>{n++;return {stolenMs:0};}];
  await assert.rejects(confirmOpen(...args,async()=>{}),/did not confirm opening/);
  assert.equal(n,3);
  const ctl=new AbortController();
  await assert.rejects(confirmOpen(...args,async()=>ctl.abort(),ctl.signal),/abort/i);
  assert.equal(n,4);
});
