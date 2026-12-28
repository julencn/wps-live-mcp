// node live/writer.mjs <picture> [output folder]; needs python-docx for the sample document
import fs from "node:fs"; import path from "node:path"; import { execFileSync } from "node:child_process"; import { session, ROOT, TEST } from "./harness.mjs";
const img = path.resolve(process.argv[2] || path.join(TEST, "figure.png")), outDir = process.argv[3] || TEST, file = path.join(TEST, "文字测试.docx"); fs.mkdirSync(TEST, { recursive: true }); execFileSync("python3", [path.join(ROOT, "fixture.py"), file]);
const t0 = await session(file, (n) => !/^wps_(sheet|slides)_/.test(n)), { c, no, check, call, D } = t0;
const near = (a, b) => Math.abs(a - b) < 0.03, all = async () => (await c("read", { count: 200 })).paragraphs, idx = async (s) => (await all()).find((q) => q.text.startsWith(s))?.i;
let r, s, i;

await call("open", { path: file }, true); await call("open", { path: "/nope.docx" }, false);
const info = await call("info", {}, true); check("opened", info.documents?.some((d) => d.name === D), info);
await no("read", { document: "没有这个文档.docx" }); await no("page_setup", { topCm: "2" }); await no("read", { bogus: 1 });

// Page, styles, header and footer
r = await c("page_setup", { paper: "A4", topCm: 2.5, bottomCm: 2.5, leftCm: 3, rightCm: 2.5, headerCm: 1.5, footerCm: 1.75 });
s = r.after?.[0] || {}; check("A4 and margins", near(s.widthCm, 21) && near(s.heightCm, 29.7) && near(s.leftCm, 3) && near(s.footerCm, 1.75), s);
r = await c("edit_style", { style: "normal", font: "Times New Roman", fontEastAsia: "宋体", size: 12, firstLineChars: 2, lineSpacing: 1.5, spaceAfter: 0, align: "justify" });
check("body style", r.after?.size === 12 && r.after.fontEastAsia === "宋体" && r.after.firstLineChars === 2 && r.after.lineSpacing === 1.5 && r.after.spaceAfter === 0, r.after);
for (const [style, size] of [["heading1", 16], ["heading2", 14]]) { r = await c("edit_style", { style, font: "Times New Roman", fontEastAsia: "黑体", size, bold: true, color: "#000000", spaceBefore: 12, spaceAfter: 6 }); check(style, r.after?.size === size && r.after.firstLineChars === 0 && r.after.firstLineCm === 0 && r.after.color === "#000000", r.after); }
await c("edit_style", { style: "title", fontEastAsia: "黑体", font: "Times New Roman", size: 22, align: "center", color: "#000000" });
await c("header_footer", { header: "空间组学测试稿", pageNumber: "chinese" }); await no("header_footer", { header: "另一个页眉" });
r = await c("header_footer", { header: "空间组学方法研究", footer: "内部稿", pageNumber: "of-total", replace: true }); check("footer rebuilt", /^内部稿  \d+ \/ \d+$/.test(r.sections?.[0].footer), r);

// Text, formatting, lists
i = await idx("引言第1段"); await no("replace_paragraph", { paragraph: i, expect: "并不是这一段的内容", text: "x" });
await c("replace_paragraph", { paragraph: i, expect: (await all())[i-1].text, text: "引言第1段（已改写）。空间转录组技术使细胞状态研究进入原位分辨率[1]。" });
check("rewrite", (await all())[i - 1].text === "引言第1段（已改写）。空间转录组技术使细胞状态研究进入原位分辨率[1]。");
await c("format", { paragraphs: [i], match: "[1]", superscript: true }); await c("format", { paragraphs: [i], match: "原位分辨率", bold: true, underline: true, color: "#C00000", highlight: "yellow" });
await no("format", { paragraphs: [i], match: "不存在的文字", bold: true }); await no("format", { paragraphs: [i], color: "red" });
i = await idx("引言第2段"); await c("format", { paragraphs: [i], fontEastAsia: "楷体", size: 14, align: "left", lineSpacingPt: 22, leftIndentCm: 1, rightIndentCm: 1, firstLineChars: 0, spaceBefore: 6, spaceAfter: 6 });
r = (await c("read_format", { paragraphs: [i] })).paragraphs?.[0]; check("direct format", r?.size === 14 && r.fontEastAsia === "楷体" && r.lineSpacing === "22pt" && near(r.leftIndentCm, 1) && near(r.rightIndentCm, 1) && r.align === "left" && r.firstLineCm === 0, r);
await c("clear_format", { paragraphs: [i] }); r = (await c("read_format", { paragraphs: [i] })).paragraphs?.[0]; check("back to style", r?.size === 12 && r.lineSpacing === 1.5 && r.leftIndentCm === 0 && r.firstLineChars === 2, r);
i = await idx("引言小节"); r = await c("insert", { after: i, items: [{ text: "第一项内容" }, { text: "第二项内容" }, { text: "第三项内容" }] }); const li = r.inserted || [];
r = await c("set_list", { paragraphs: li, kind: "number" }); check("numbered", r.marks?.join() === "1.,2.,3.", r);
r = await c("set_list", { paragraphs: li, kind: "chinese" }); check("chinese numbers", r.marks?.join() === "一、,二、,三、", r);
r = await c("set_list", { paragraphs: li, kind: "bullet" }); check("bulleted", r.marks?.every((m) => m && !/\d/.test(m)), r);
r = await c("set_list", { paragraphs: li, kind: "none" }); check("list removed", r.marks?.every((m) => !m), r); await c("set_list", { paragraphs: li, kind: "number" });
r = await c("set_style", { paragraphs: [li[2]], style: "heading3" }); check("style", /3/.test(r.styles?.[0]), r); await c("set_style", { paragraphs: [li[2]], style: "normal" });
i = await idx("方法第1段"); await c("add_footnote", { paragraph: i, match: "方法第1段。", text: "数据来自公开数据库。" }); check("footnote keeps text readable", !(await all())[i - 1].hasFields, (await all())[i - 1]);
r = (await all())[i - 1].text; await no("replace_paragraph", { paragraph: i, expect: r, text: r.replace("\u0002", "") }); await c("replace_paragraph", { paragraph: i, expect: r, text: r.replace("方法第1段", "方法首段") }); check("footnote survives rewrite", (await all())[i - 1].text.startsWith("方法首段。\u0002")); await no("replace_text", { find: "Spatial transcriptomics", replace: "x" });
i = await idx("方法第2段"); await c("delete_paragraph", { paragraph: i, expect: (await all())[i-1].text }); check("deleted is marked", (await all())[i - 1].deleted === true);

// Table, picture, comment
i = await idx("结果第1段"); r = await c("insert", { after: i, items: [{ text: "表1 样本分组", style: "caption" }] }); await c("format", { paragraphs: r.inserted, align: "center", keepWithNext: true });
r = await c("insert_table", { after: r.inserted?.[0], rows: [["分组", "例数", "年龄（岁）"], ["对照", "18", "56.2"], ["实验", "20", "57.9"]] }); const t = r.table;
await c("set_cell", { table: t, row: 2, column: 2, expect: "18", text: "19" }); await no("set_cell", { table: t, row: 2, column: 2, expect: "18", text: "1" });
await c("edit_table", { table: t, addRows: [["合计", "39", "57.1"]], columnWidthsCm: [4, 4, 4], repeatHeader: true, size: 10.5 });
r = await c("read_table", { table: t }); check("table content", JSON.stringify(r.rows) === '[["分组","例数","年龄（岁）"],["对照","19","56.2"],["实验","20","57.9"],["合计","39","57.1"]]', r);
i = await idx("结果第2段"); r = await c("insert_image", { after: i, path: img, widthCm: 5 }); check("picture width", Math.abs(r.widthPt - 5 * 72 / 2.54) < 0.6, r); await c("insert", { after: r.paragraph, items: [{ text: "图1 测试图片", style: "caption" }] }); await c("edit_style", { style: "caption", align: "center", color: "#000000", size: 10.5 });
await no("insert_image", { path: "/nope.png" });
i = await idx("结果第3段"); await c("add_comment", { paragraph: i, expect: (await all())[i-1].text, match: "结果第3段", text: "请补充统计检验方法。" }).catch(() => {});
const review=path.join(outDir,"批注对照测试.html");
await c("export_review",{path:review,overwrite:true});
check("review contains note",fs.readFileSync(review,"utf8").includes("请补充统计检验方法。"));
await no("export_review",{path:review});
r = await c("list_review"); check("comment listed", r.comments?.length === 1 && r.totalRevisions > 0, r.comments);
await no("delete_comment", { comment: 1, expect: "另一条批注的内容" }); r = await c("delete_comment", { comment: 1, expect: "请补充统计检验方法。" }); check("comment gone", r.comments === 0, r);

// Numbered captions, references and equations; the deck of numbers must follow later insertions
i = await idx("图1 测试图片"); await no("insert_caption", { paragraph: i, expect: "并不是这个题注" }); r = await c("insert_caption", { paragraph: i, expect: "图1 测试图片" }); check("typed caption converted", /^图 ?1$/.test(r.number) && r.was === 1, r); const fig = r.target;
i = await idx("表1 样本分组"); r = await c("insert_caption", { paragraph: i, expect: "表1 样本分组" }); check("table caption converted", /^表 ?1$/.test(r.number), r);
i = await idx("结果第3段"); r = await c("insert", { after: i, items: [{ text: "流程如[图]所示，损失函数见式[式]，其中$L$为总损失。" }] }); i = r.inserted?.[0]; r = await c("cross_reference", { paragraph: i, match: "[图]", target: fig }); check("reference shows the number", /^图 ?1$/.test(r.shows), r); await no("cross_reference", { paragraph: i, match: "流程", target: "wl_999" });
r = await c("insert_equation", { after: i, latex: "\\mathcal{L}=\\frac{1}{N}\\sum_{i=1}^{N}\\left(y_i-\\hat{y}_i\\right)^2+\\lambda\\|\\theta\\|_2^2", numbered: true }); check("equation number", r.number === "(1)", r); await c("cross_reference", { paragraph: i, match: "[式]", target: r.target });
r = await c("insert_equation", { paragraph: i, match: "$L$", latex: "L=L_1+\\beta L_2" }); check("inline equation keeps the sentence", r.text?.includes("为总损失。") && r.text.includes("其中"), r); check("paragraph is flagged", (await all())[i - 1].hasEquation || (await all())[i - 1].hasFields, (await all())[i - 1]);
await no("insert_equation", { after: i, latex: "\\frac{a}" }); await no("insert_equation", { after: i, latex: "\\unknown{x}" }); await no("insert_equation", { paragraph: i, latex: "x" }); r = await c("insert_equation", { after: i - 1, latex: "a^2+b^2=c^2", numbered: true }); check("earlier equation takes number 1", r.number === "(1)", r);
i = await idx("引言第2段"); await c("insert_caption", { after: i, label: "图", text: "后加的图" }); r = await c("list_captions"); check("renumbered", r.captions?.map((x) => x.number.replace(" ", "")).join() === "图1,表1,图2,(1),(2)", r); r = await c("update_fields"); check("references follow", r.broken?.length === 0 && r.references === 2, r);
r = (await all()).find((q) => q.text.startsWith("流程如")); check("sentence after renumbering", /^流程如图 ?2所示，损失函数见式\(2\)/.test(r?.text), r);

// Contents, sections, landscape
r = await c("insert_toc", { after: 1, levels: 2 }); check("contents entries", r.entries >= 8, r); await no("insert_toc", { after: 1 });
i = (await all()).find((q) => q.level === 1 && q.text === "1 引言")?.i; await c("insert_break", { before: i, kind: "page" });
i = (await all()).find((q) => q.level === 1 && q.text === "4 讨论")?.i; r = await c("insert_break", { before: i, kind: "section" }); check("two sections", r.sections === 2, r);
r = await c("page_setup", { section: 2, orientation: "landscape", columns: 2 }); check("landscape", near(r.after?.[0].widthCm, 29.7) && near(r.after[0].heightCm, 21) && r.after[0].columns === 2, r.after);
r = await c("read_layout"); check("first section unchanged", r.sections?.[0].orientation === "portrait" && r.sections[0].columns === 1, r.sections); await no("page_setup", { section: 9, topCm: 2 });

// Review, output
r = await c("resolve_revisions", { action: "accept" }); check("all accepted", r.remaining === 0 && r.before > 0, r); check("deleted text gone", !(await all()).some((q) => q.deleted || q.text.startsWith("方法第2段")));
await c("replace_text", { find: "方法首段", replace: "临时文字" }); await c("resolve_revisions", { action: "reject" }); check("reject restores", !!(await idx("方法首段")));
r = await c("update_fields"); check("contents updated", r.tables_of_contents === 1, r);
const pdf = path.join(outDir || path.dirname(file), "MCP全功能测试.pdf"); r = await c("export_pdf", { path: pdf, overwrite: true }); check("pdf", fs.readFileSync(pdf).subarray(0, 4).toString() === "%PDF", r); await no("export_pdf", { path: pdf });
r = await c("preview", { from: 2, to: 5 }); check("preview images", r.content?.filter((x) => x.type === "image").length === 4, r.content?.[0]); t0.images(r, outDir, "p");
await no("preview", { from: 99 }); r = await c("print", { pages: "1-2", copies: 2, duplex: "long-edge" }); check("print only prepared", r.sent === false && r.job.copies === 2 && r.printers.length > 0, r); await no("print", { printer: "没有这台打印机" }); await no("print", { pages: "1; rm" });
await c("save"); r = await call("new", {}, true); await call("save", { document: r.name }, false);
await call("insert", { document: r.name, items: [{ text: "临时" }] }, true); await call("close", { document: r.name }, false); await call("close", { document: r.name, discardChanges: true }, true); await c("close"); check("both closed", !(await call("info", {}, true)).documents.some((d) => d.name === D || d.name === r.name));
t0.end();
