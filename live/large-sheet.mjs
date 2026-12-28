// Keep the test sparse. Check both continuation paths and a boundary inside a tile.
import {session,blank} from "./harness.mjs";
import {randomUUID} from "node:crypto";
import assert from "node:assert/strict";
const file=blank("大表测试-"+randomUUID().slice(0,8)+".xlsx");
const t=await session(file,n=>["wps_open","wps_info","wps_sheet_write","wps_sheet_read","wps_sheet_find","wps_save","wps_close"].includes(n));
const c=(op,a={})=>t.call(op,{document:file,...a},true);
try {
  await t.call("open",{path:file},true);
  const doc=(await t.call("info",{},true)).documents.find(d=>d.fullName===file);
  const [sheet,wide]=doc.sheets.map(s=>s.name);
  await c("sheet_write",{sheet,start:"A1",values:Array.from({length:203},(_,i)=>["匹配记录"+i])});
  await c("sheet_write",{sheet,start:"C100001",values:[["匹配记录末尾"]]});
  let cursor, pages=0, found=[];
  do {
    const r=await c("sheet_find",{sheet,text:"匹配记录",cursor});
    assert.ok(r.matches.length<=200 && pages++<40);
    found.push(...r.matches.map(o=>o.cell));cursor=r.next;
  } while(cursor);
  assert.deepEqual(found,[...Array.from({length:203},(_,i)=>"A"+(i+1)),"C100001"]);
  console.log("100001 x 3 sparse search, pages",pages,"matches",found.length);
  // 26*26*6 + 26*1 + 1 = 4083
  await c("sheet_write",{sheet:wide,start:"A1",values:[["左边界"]]});
  await c("sheet_write",{sheet:wide,start:"FAA2",values:[["右边界"]]});
  let range, cells=0, values=[],chunks=0;
  do {
    const out=await c("sheet_read",{sheet:wide,range});
    const flat=out.values.flat();
    assert.ok(flat.length<=4000 && chunks++<10);
    values.push(...flat.filter(Boolean));cells+=flat.length;range=out.next;
  } while(range);
  assert.equal(cells,8166);
  assert.deepEqual(values,["左边界","右边界"]);
  console.log("4083 columns, pages",chunks,"cells",cells);
  assert.equal((await c("save")).saved,true);await c("close");
} catch(error){ t.check("large sheet",false,error.message);throw error; }
finally{t.end();}
