// Run against a connected WPS instance. Only the fresh fixtures are edited.
import assert from "node:assert/strict";
import { randomUUID } from "node:crypto";
import path from "node:path";
import { execFileSync } from "node:child_process";
import { TEST, blank, session } from "./harness.mjs";

const id = randomUUID().slice(0, 8);

const book = blank("冻结窗格测试-" + id + ".xlsx");
const doc = path.join(TEST, "段尾修订测试-" + id + ".docx");
execFileSync("python3", ["-c", "from docx import Document; import sys; Document().save(sys.argv[1])", doc]);
const covered = new Set(["open", "info", "insert", "insert_table", "save", "close", "read",
  "replace_text", "read_table", "sheet_sheets", "sheet_view"].map(name => "wps_" + name));
const t = await session(doc, name => covered.has(name));
const send = (name, args, ok = true) => t.call(name, args, ok);
const writer = (op, args, ok) => send(op, { document: doc, ...args }, ok);
const sheets = (op, args, ok) => send(op, { document: book, ...args }, ok);
async function open(path) {
  await send("open", { path });
  const item = (await send("info", {})).documents.find(d => d.fullName === path);
  assert.ok(item, "WPS did not open the fresh fixture");
  return item;
}
try {
  await open(doc);
  const prefix = "只修改本段最后一句。";
  const end = i => "这里是第" + i + "次核对的段尾。";
  await writer("insert", { items: [{ text: "重复文字，重复文字。" }, { text: prefix + end(0) }], track: true });
  await writer("insert_table", { after: 1, rows: [["项目", "取值"], ["示例", "42"]] });
  assert.equal((await writer("save")).saved, true, "writer did not confirm save");
  await writer("close");
  const item = await open(doc);
  assert.ok(item.revisions > 0);
  const read = async () => (await writer("read", {})).paragraphs;
  const initial = await read(), paragraph = initial.find(p => p.text === prefix + end(0)).i;
  const other = ps => ps.filter(p => p.i !== paragraph).map(p => p.text);
  await writer("replace_text", { find: "重复文字", replace: "不应写入" }, false);
  for (let i = 0; i < 20; i++) {
    const result = await writer("replace_text", { paragraph, find: end(i), replace: end(i + 1), track: true });
    assert.equal(result.replaced, 1);
    const current = await read();
    assert.equal(current[paragraph - 1].text, prefix + end(i + 1));
    assert.deepEqual(other(current), other(initial));
  }
  assert.equal((await writer("save")).saved, true, "writer did not confirm save");
  await writer("close");
  await open(doc);
  assert.equal((await read())[paragraph - 1].text, prefix + end(20));
  assert.deepEqual((await writer("read_table", {table: 1})).rows, [["项目", "取值"], ["示例", "42"]]);
  console.log("20/20 tracked replacements at paragraph end, save and reopen passed");
  await writer("close");

  const first = (await open(book)).activeSheet;
  await sheets("sheet_sheets", {action: "add", newName: "第二张"});
  const active = async () => (await send("info", {})).documents.find(d => d.fullName === book).activeSheet;
  const original = await active();
  for (let i = 0; i < 5; i++) {
    const sheet = i % 2 ? "第二张" : first;
    for (const [freeze, row, col] of [["A2",1,0],["B3",2,1],["B3",2,1],["none",0,0]]) {
      const result = await sheets("sheet_view", { sheet, freeze });
      assert.deepEqual([result.frozenRows, result.frozenColumns], [row, col]);
      assert.equal(await active(), original);
    }
  }
  await sheets("sheet_view", { sheet: first, freeze: "B2" });
  await sheets("sheet_view", { sheet: first, freeze: "B2:C3" }, false);
  const after = await sheets("sheet_view", {sheet: first});
  assert.deepEqual([after.frozenRows, after.frozenColumns], [1,1]);
  await sheets("save");
  await sheets("close");
  console.log("20/20 pane checks across two sheets, invalid range refused without losing the split");
} catch (error) {
  t.check("crash regression stopped", false, error.message);
  throw error;
} finally { t.end(); }
