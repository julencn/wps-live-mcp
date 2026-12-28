// node live/sheets.mjs [output folder]
import path from "node:path"; import fs from "node:fs"; import { session, blank, TEST } from "./harness.mjs";
const out = process.argv[2] || TEST, file = blank("表格测试.xlsx"), t = await session(file, (n) => n.startsWith("wps_sheet_")), { c, no, check, call, D } = t, eq = (a, b) => JSON.stringify(a) === JSON.stringify(b);
await call("open", { path: file }, true); const S = { sheet: "Sheet1" }; let r = await call("info", {}, true); check("listed as workbook", r.documents?.some((d) => d.name === D && d.kind === "workbook"), r);
r = await c("sheet_read", S); check("blank", r.empty === true, r); await no("sheet_read", { sheet: "没有" }); await no("sheet_read", { ...S, range: "A1;B2" });

// Writing: numbers, text that looks like a number, dates, formulas
r = await c("sheet_write", { ...S, start: "A1", values: [["编号", "组别", "例数", "均值", "入组日期"], ["001", "对照", 18, 3.5, "2026-03-01"], ["002", "实验", 20, 4.25, "2026-04-15"], ["003", "实验", 15, 4.75, "2026-02-10"]] });
r = await c("sheet_read", { ...S, range: "A1:E4" }); check("read back", eq(r.values, [["编号", "组别", "例数", "均值", "入组日期"], ["001", "对照", 18, 3.5, "2026-03-01"], ["002", "实验", 20, 4.25, "2026-04-15"], ["003", "实验", 15, 4.75, "2026-02-10"]]), r);
r = await c("sheet_write", { ...S, start: "B5", values: [["合计", "=SUM(C2:C4)", "=AVERAGE(D2:D4)"]] }); r = await c("sheet_read", { ...S, range: "B5:D5" }); check("formulas", r.values?.[0][1] === 53 && r.formulas?.C5 === "=SUM(C2:C4)", r);
await no("sheet_write", { ...S, start: "C5", values: [[1]] }); r = await c("sheet_write", { ...S, start: "C2", values: [[19]], overwrite: true }); check("previous returned", r.previous?.values?.[0][0] === 18, r);
r = await c("sheet_read", { ...S, range: "C5" }); check("recalculated", r.values?.[0][0] === 54, r);
r = await c("sheet_write", { ...S, start: "G1", values: [["=1/0", "=SUM(", null, "1-2", "是"]] }); check("formula problems reported", r.formulaErrors?.[0].includes("#DIV/0!") && eq(r.rejectedFormulas, ["H1"]), r);
r = await c("sheet_read", { ...S, range: "G1:K1" }); check("error, text kept", r.values?.[0][0] === "#DIV/0!" && r.values[0][3] === "1-2" && r.values[0][4] === "是", r);
r = await c("sheet_clear", { ...S, range: "G1:K1", what: "all" }); check("cleared", r.previous?.values?.[0][0] === "=1/0", r);
await no("sheet_write", { ...S, start: "A1:B2", values: [[1]] }); r = await c("sheet_find", { text: "实验" }); check("find", eq(r.matches?.map((m) => m.cell), ["B3", "B4"]), r);

// Look
r = await c("sheet_format", { ...S, range: "A1:E1", font: "黑体", size: 12, bold: true, color: "#FFFFFF", fill: "#1F4E79", align: "center", valign: "middle", rowHeight: 24 }); check("header look", r.firstCell?.bold && r.firstCell.fill === "#1f4e79" && r.firstCell.color === "#ffffff" && r.firstCell.size === 12, r);
r = await c("sheet_format", { ...S, range: "D2:D5", numberFormat: "0.00" }); check("number format", r.firstCell?.text === "3.50", r);
await c("sheet_format", { ...S, range: "A1:E5", borders: "three-line", align: "center" }); await c("sheet_format", { ...S, range: "A:E", columnWidth: 14 }); await no("sheet_format", { ...S, range: "A1:B1", merge: true }); await c("sheet_format", { ...S, range: "A7:E7", merge: true, wrap: true }); await c("sheet_format", { ...S, range: "A7", merge: false });
await no("sheet_format", { ...S, range: "A1", color: "blue" });

// Structure
await c("sheet_rows_columns", { ...S, action: "insert", which: "2:3" }); r = await c("sheet_read", { ...S, range: "C7" }); check("formula follows inserted rows", r.formulas?.C7 === "=SUM(C4:C6)", r);
r = await c("sheet_rows_columns", { ...S, action: "delete", which: "2:3", discardContent: true }); await no("sheet_rows_columns", { ...S, action: "delete", which: "2:2" }); await c("sheet_rows_columns", { ...S, action: "hide", which: "E:E" }); await c("sheet_rows_columns", { ...S, action: "show", which: "E:E" });
r = await c("sheet_sort", { ...S, range: "A1:E4", by: [{ column: "D", descending: true }] }); r = await c("sheet_read", { ...S, range: "A2:A4" }); check("sorted", eq(r.values?.flat(), ["003", "002", "001"]), r); await no("sheet_sort", { ...S, range: "A1:E4", by: [{ column: "Z" }] });
r = await c("sheet_view", { ...S, freeze: "B2", filter: "A1:E4" }); check("frozen and filtered", r.frozenRows === 1 && r.frozenColumns === 1 && r.filter, r); r = await c("sheet_view", { ...S, freeze: "none", filter: "none" }); check("unfrozen", r.frozenRows === 0 && !r.filter, r); await c("sheet_view", { ...S, freeze: "A2" });
r = await c("sheet_rules", { ...S, range: "C2:C4", highlight: { when: "greater", value: 18, fill: "#FFE699", bold: true }, colorScale: "two" }); check("two rules", r.rules === 2, r); r = await c("sheet_rules", { ...S, range: "C2:C4", clear: true, highlight: { when: "greater", value: 18, fill: "#FFE699" } }); check("rules replaced", r.rules === 1, r); await c("sheet_rules", { ...S, range: "B8:B9", dropdown: ["对照", "实验"] });
await c("sheet_comment", { ...S, cell: "C2", text: "请核对例数" }); await no("sheet_comment", { ...S, cell: "C2", text: "另一条" }); r = await c("sheet_comment", { ...S, cell: "C2", text: "", replace: true }); check("comment removed", r.previous?.includes("请核对例数"), r);

// Sheets
r = await c("sheet_sheets", { action: "add", newName: "汇总" }); check("sheet added last", r.sheets?.at(-1) === "汇总", r); await no("sheet_sheets", { action: "add", newName: "汇总" });
r = await c("sheet_sheets", { action: "copy", sheet: "Sheet1", newName: "备份", after: "Sheet1" }); check("copied", r.sheets?.[1] === "备份", r); await no("sheet_sheets", { action: "delete", sheet: "备份" }); r = await c("sheet_sheets", { action: "delete", sheet: "备份", discardContent: true }); check("deleted", !r.sheets?.includes("备份"), r);
await c("sheet_sheets", { action: "rename", sheet: "汇总", newName: "汇总表" }); r = await c("sheet_sheets", { action: "move", sheet: "汇总表", after: "Sheet1" }); check("moved", r.sheets?.[1] === "汇总表", r); await no("sheet_sheets", { action: "rename", sheet: "汇总表", newName: "a/b" });
await c("sheet_write", { sheet: "汇总表", start: "A1", values: [["总例数", "=Sheet1!C5"]] }); r = await c("sheet_read", { sheet: "汇总表" }); check("formula across sheets", r.values?.[0][1] === 54, r);

// Chart, print setup, output
r = await c("sheet_chart", { ...S, action: "add", range: "B1:C4", type: "column", title: "各组例数", yTitle: "例数", at: "A9", dataLabels: true }); check("chart", eq(r.series, ["例数"]), r); const chart = r.chart, png = path.join(out, "图表测试.png");
await c("sheet_chart", { ...S, action: "export", chart, path: png, overwrite: true }); check("chart picture", fs.statSync(png).size > 1000); await no("sheet_chart", { ...S, action: "export", chart, path: png }); r = await c("sheet_chart", { ...S, action: "add", range: "B1:C4", type: "pie", title: "占比" }); await c("sheet_chart", { ...S, action: "delete", chart: r.chart }); await no("sheet_chart", { ...S, action: "delete", chart: "没有" });
r = await c("sheet_page", { ...S, paper: "A4", orientation: "landscape", leftCm: 2, rightCm: 2, fitPagesWide: 1, fitPagesTall: 0, titleRows: "1:1", footer: "第 &P 页", centerHorizontally: true }); check("print setup", r.paper === "A4" && r.orientation === "landscape" && Math.abs(r.leftCm - 2) < 0.03 && r.fitPagesWide === 1 && r.titleRows === "$1:$1", r);
r = await c("preview", S); t.images(r, out, "sheet"); check("preview", r.content?.some((x) => x.type === "image"), r); await no("replace_text", { find: "a", replace: "b" });
await c("save"); await call("close", { document: D }, true); r = JSON.stringify(await call("info", {}, true).catch(() => "")); check("closed", !r.includes(D)); t.end();
