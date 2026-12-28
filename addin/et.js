// Runs inside WPS Spreadsheets. WPS has no tracked changes here, so edits that replace or remove
// content are refused unless asked for, and return what was there before.
const EDGE = { left: 7, top: 8, bottom: 9, right: 10, insideV: 11, insideH: 12 };
function isRange(value) {
  if(typeof value!=="string") return false;
  const parts=value.split(":");
  if(parts.length>2) return false;
  const kind=part=>{
    const m=/^(?:\$?([A-Z]{1,3}))?(?:\$?([1-9]\d{0,6}))?$/i.exec(part);
    if(!m || !m[1] && !m[2]) return null;
    if(m[1] && columnIndex(m[1])>16384 || m[2] && Number(m[2])>1048576) return null;
    return m[1] ? m[2] ? "cell" : "column" : "row";
  };
  const first=kind(parts[0]);
  return parts.length===1 ? first==="cell" : !!first && first===kind(parts[1]);
}
const columnIndex=s=>[...s.toUpperCase()].reduce((n,c)=>n*26+c.charCodeAt(0)-64,0);
const column = (n) => { let s = ""; for (; n > 0; n = Math.floor((n - 1) / 26)) s = String.fromCharCode(65 + (n - 1) % 26) + s; return s; };
const isDateFormat=f=>/\[[hms]+\]/i.test(String(f)) ||
  /[ymdhs]/i.test(String(f).replace(/"[^"]*"|\[[^\]]*\]|\\.|General/gi,""));
// WPS follows Excel's 1900 calendar, including its fictitious day 60.
// Keep elapsed time separate from dates; do not wrap at 24 hours.
function dateOf(v, from1904, format="") {
  const day=v+(from1904 ? 1462 : 0);
  if(day<0 || day>=2958466) return v;
  const pad=n=>String(n).padStart(2,"0");
  const elapsed=/\[([hms])\1*\]/i.exec(format);
  if(elapsed) {
    const secs=Math.round(v*86400), unit=elapsed[1].toLowerCase();
    if(unit==="s") return String(secs);
    const minutes=/s/i.test(format) ? Math.floor(secs/60) : Math.round(v*1440);
    const result=unit==="m" ? String(minutes) : !/m/i.test(format) ? String(Math.round(v*24)) :
      Math.floor(minutes/60)+":"+pad(minutes%60);
    return result+(/s/i.test(format) ? ":"+pad(secs%60) : "");
  }
  const stamp=new Date(Math.round((day+(day<60 ? 1 : 0)-25569)*86400000)).toISOString();
  const date=day<1 ? "1900-01-00" : Math.floor(day)===60 ? "1900-02-29" : stamp.slice(0,10);
  const time=stamp.slice(11,19);
  if((!format && v>0 && v<1) || (/[hs]/i.test(format) && !/[yd]/i.test(format))) return time;
  return v%1 ? date+" "+time : date;
}
const serialOf = (s, from1904) => { const m = /^(\d{4})-(\d\d)-(\d\d)$/.exec(s), t = m && new Date(s + "T00:00:00Z"); return t && !isNaN(t) && t.toISOString().startsWith(s) && +m[1] >= 1901 ? t.getTime() / 86400000 + 25569 - (from1904 ? 1462 : 0) : null; };

function singleCell(value, label) {
  const m = /^\$?([A-Z]{1,3})\$?([1-9]\d{0,6})$/i.exec(value);
  const col = m && columnIndex(m[1]);
  if (!m || col > 16384 || Number(m[2]) > 1048576) throw new Error(label+" expects a single cell such as B2");
  return {row:Number(m[2]),col};
}
function freezeTarget(value) {
  if (value === "none") return null;
  const {row,col}=singleCell(value,"freeze");
  return col === 1 && row === 1 ? null : { row: row - 1, col: col - 1 };
}

if (typeof module !== "undefined") Object.assign(module.exports, { singleCell, freezeTarget, isRange, column, isDateFormat, dateOf, serialOf });
else (function () {
  const { app, fail, pick, start } = window.wpsLive, book = (a) => pick(app().Workbooks, a.document);
  const writable = (b) => (b.ReadOnly ? fail("workbook is read-only") : b);
  function sheet(b, name) {
    for (let i = 1; i <= b.Worksheets.Count; i++) if (b.Worksheets.Item(i).Name === name) return b.Worksheets.Item(i);
    return fail("no sheet " + name + "; sheets: " + names(b).join(", "));
  }
  const names = (b) => Array.from({ length: b.Worksheets.Count }, (_, i) => b.Worksheets.Item(i + 1).Name);
  const range = (s, r) => (isRange(r) ? s.Range(r) : fail("range must look like A1, A1:C5, B:B or 2:4"));
  const addr = (r) => r.Address(false, false);
  const grid = (v) => (Array.isArray(v) ? (Array.isArray(v[0]) ? v : [v]) : [[v]]);
  function checkMergedCell(c) {
    if(!c.MergeCells) return;
    const area=c.MergeArea;
    if(!area || area.Row!==c.Row || area.Column!==c.Column)
      fail("cell "+addr(c)+" belongs to a merged area; write only to its top-left cell");
  }
  const filled = (r) => app().WorksheetFunction.CountA(r);
  // Whole rows and columns are cut down to the part in use.
  const used = (s, r) => app().Intersect(r, s.UsedRange);
  const size = (r) => r.Rows.Count * r.Columns.Count;
  function edit(a, fn) {
    const b = writable(book(a)), s = sheet(b, a.sheet);
    if (s.ProtectContents) fail("sheet " + a.sheet + " is protected");
    return fn(s, b);
  }
  // Formula returns strings even for numbers and booleans on Mac.
  // Only use it for actual formulas. Preserve a formatted date as its
  // serial + format so even a clear-all round trip can restore the type.
  function snapshot(r) {
    if(!r) return null;
    if(size(r)>1000) return "more than 1000 cells; see the backup";
    const formulas=grid(r.Formula), common=r.NumberFormat;
    const values=grid(r.Value2).map((row,y)=>row.map((v,x)=>{
      const formula=formulas[y][x], c=r.Cells.Item(y+1,x+1);
      if(typeof formula==="string" && formula.startsWith("=") && c.HasFormula) return formula;
      if(typeof v==="number") {
        const fmt=common || c.NumberFormat;
        if(isDateFormat(fmt)) return {serial:v,numberFormat:fmt};
      }
      if(typeof v==="string" && (v.startsWith("=") || serialOf(v)!==null)) return {literal:v};
      return v??"";
    }));
    return {range:addr(r),values};
  }
  function values(r, from1904) {
    const v = grid(r.Value2), f = grid(r.Formula), common = r.NumberFormat, formulas = {}, dateSerials={}, top = r.Row, left = r.Column;
    const out = v.map((row, y) => row.map((x, k) => {
      const at = column(left + k) + (top + y), formula = typeof f[y][k] === "string" && f[y][k][0] === "=" && r.Cells.Item(y+1,k+1).HasFormula;
      if (formula) formulas[at] = f[y][k];
      if (x === null || x === undefined) return formula || f[y][k] ? r.Cells.Item(y + 1, k + 1).Text : null; // errors have no value
      if (typeof x === "number" && x >= 0 && common !== "General" && isDateFormat(common || r.Cells.Item(y + 1, k + 1).NumberFormat)) {
        dateSerials[at]=x;
        return dateOf(x,from1904,common || r.Cells.Item(y+1,k+1).NumberFormat);
      }
      return x;
    }));
    return { values: out, formulas, ...(Object.keys(dateSerials).length ? {dateSerials} : {}) };
  }
  // Bound the size of every native array, including a sheet wider than
  // one page. The offset is relative to the original rectangle.
  function tile(s,u,offset) {
    const w=u.Columns.Count, h=u.Rows.Count, x=offset%w, y=Math.floor(offset/w);
    if (!Number.isSafeInteger(offset) || offset<0 || y>=h) fail("invalid continuation; start again");
    const cols=Math.min(w-x,4000), rows=cols===w ? Math.min(h-y,Math.floor(4000/w)) : 1;
    return s.Cells.Item(u.Row+y,u.Column+x).Resize(rows,cols);
  }
  function writeLiteral(c,x) {
    c.NumberFormat="@";
    c.Value2=x.startsWith("'") ? "'"+x : x;
    if((c.Value2??"")!==x || c.HasFormula)
      fail("WPS could not preserve text at "+addr(c)+"; inspect before saving");
  }
  function tryFormula(c,formula) {
    const fmt=c.NumberFormat, oldFormula=c.HasFormula ? c.Formula : null, old=c.Value2;
    // Do not rely on exceptions: WPS can silently reject syntax. Never
    // confuse an unchanged old formula with a successful assignment.
    try {
      c.ClearContents();
      if (fmt==="@") c.NumberFormat="General";
      c.Formula=formula;
      if (c.HasFormula) return true;
    } catch (_) { /* restore below */ }
    try {
      c.ClearContents();
      if (oldFormula!==null) {
        c.NumberFormat="General";
        c.Formula=oldFormula;
      } else if (old!==null && old!==undefined) {
        c.NumberFormat=typeof old==="string" ? "@" : fmt;
        if(typeof old==="string") writeLiteral(c,old);
        else c.Value2=old;
      }
      c.NumberFormat=fmt;
      if (c.NumberFormat===fmt && (oldFormula!==null ? c.HasFormula && c.Formula===oldFormula :
          !c.HasFormula && (c.Value2===old || (c.Value2==null && old==null)))) return false;
    } catch (_) {}
    fail("could not confirm restoration of "+addr(c)+"; check this cell before saving");
  }
  const WEIGHT = { hair: 1, thin: 2, medium: -4138 }, line = (r, edge, w) => { const b = r.Borders.Item(EDGE[edge]); b.LineStyle = 1; b.Weight = WEIGHT[w]; };
  function borders(r, look) {
    r.Borders.LineStyle = -4142; if (look === "none") return;
    if (look === "three-line") { line(r, "top", "medium"); line(r, "bottom", "medium"); if (r.Rows.Count > 1) line(r.Rows.Item(1), "bottom", "thin"); return; }
    for (const e of ["left", "top", "bottom", "right"]) line(r, e, "thin");
    if (look === "all") { if (r.Columns.Count > 1) line(r, "insideV", "thin"); if (r.Rows.Count > 1) line(r, "insideH", "thin"); }
  }
  // While a cell is being typed in, WPS quietly refuses to create things and returns nothing.
  const made = (x) => x || fail("WPS refused; a cell may be in edit mode. Ask the user to press Esc in the workbook, then retry");
  const CHART = { column: 51, "stacked-column": 52, bar: 57, "stacked-bar": 58, line: 65, pie: 5, doughnut: -4120, scatter: -4169, area: 1 };
  const PAPER = { A3: 8, A4: 9, A5: 11, B5: 13, Letter: 1, Legal: 5 };
  const chartList = (s) => Array.from({ length: s.ChartObjects().Count }, (_, i) => { const c = s.ChartObjects(i + 1), h = c.Chart; return { chart: c.Name, type: Object.keys(CHART).find((k) => CHART[k] === h.ChartType) || h.ChartType, title: h.HasTitle ? h.ChartTitle.Text : null, at: addr(c.TopLeftCell), series: h.SeriesCollection().Count }; });
  const chart = (s, name) => { for (let i = 1; i <= s.ChartObjects().Count; i++) if (s.ChartObjects(i).Name === name) return s.ChartObjects(i); return fail("no chart " + name + " on this sheet"); };
  // Freezing, and titles of charts, only work on the sheet in front; the user's sheet comes back afterwards.
  function inFront(b, s, fn) {
    if (s.Visible !== -1 || !b.Windows.Count) fail("the worksheet needs a visible workbook window");
    const was = b.ActiveSheet, w = b.Windows.Item(1);
    if (!w.Visible) fail("the workbook window is hidden");
    if (was.Name === s.Name) return fn(w);
    s.Activate();
    try {
      if (b.ActiveSheet.Name !== s.Name) fail("WPS could not activate the requested sheet");
      return fn(w);
    } finally { was.Activate(); }
  }

  const OPS = {
    info() {
      const bs = app().Workbooks, out = [];
      for (let i = 1; i <= bs.Count; i++) { const b = bs.Item(i); out.push({ name: b.Name, fullName: b.FullName, saved: !!b.Saved, readOnly: !!b.ReadOnly, activeSheet: b.ActiveSheet && b.ActiveSheet.Name, sheets: names(b).map((n) => { const s = sheet(b, n), c = chartList(s); return { name: n, used: filled(s.Cells) ? addr(s.UsedRange) : null, ...(s.Visible === -1 ? {} : { hidden: true }), ...(c.length ? { charts: c } : {}) }; }) }); }
      return { documents: out };
    },
    sheet_read(a) {
      const b=book(a), s=sheet(b,a.sheet);
      const cursor=/^@([0-9]+):(.+)$/.exec(a.range || "");
      const requested=cursor ? cursor[2] : a.range;
      const u=requested ? used(s,range(s,requested)) : s.UsedRange;
      if (!u || !filled(u)) return {range:u ? addr(u) : requested,values:[],empty:true};
      if (cursor && addr(u)!==requested) fail("sheet bounds changed; restart the read");
      const offset=cursor ? Number(cursor[1]) : 0, part=tile(s,u,offset), end=offset+size(part);
      let next=null;
      if(end<size(u)) next=u.Columns.Count>4000 ? "@"+end+":"+addr(u) :
        column(u.Column)+(u.Row+end/u.Columns.Count)+":"+column(u.Column+u.Columns.Count-1)+(u.Row+u.Rows.Count-1);
      return {range:addr(part),...values(part,b.Date1904),...(part.MergeCells===false?{}:{hasMergedCells:true}),next};
    },
    sheet_find(a) {
      const b=book(a), out=[], text=a.text.toLowerCase(), sheets=a.sheet ? [a.sheet] : names(b);
      if (!text) fail("text is empty");
      const query=JSON.stringify([sheets,text,!!a.formulas]);
      let first=0, offset=0, bounds="", budget=32000;
      if(a.cursor) {
        const c=JSON.parse(a.cursor);
        if (c.query!==query || !Number.isInteger(c.i) || c.i<0 || c.i>=sheets.length || !Number.isSafeInteger(c.offset) || c.offset<0)
          fail("invalid continuation; repeat the original search");
        first=c.i; offset=c.offset; bounds=c.bounds;
      }
      const more=(i,offset,bounds)=>({matches:out,more:true,next:JSON.stringify({query,i,offset,bounds})});
      for(let i=first;i<sheets.length;i++,offset=0) {
        const n=sheets[i], s=sheet(b,n), u=s.UsedRange, area=addr(u);
        if(i===first && bounds && bounds!==area) fail("sheet bounds changed; restart the search");
        if(!filled(u)) continue;
        const total=size(u);
        while(offset<total) {
          if (budget<=0 || out.length>=200) return more(i,offset,area);
          const part=tile(s,u,offset), count=size(part);
          budget-=count;
          if (filled(part)) {
            const v=grid(part.Value2), formulas=grid(part.Formula), f=a.formulas ? formulas : null;
            const top=part.Row, left=part.Column, fmt=part.NumberFormat, mac=b.Date1904;
            for(let y=0;y<v.length;y++) for(let x=0;x<v[y].length;x++) {
              const raw=v[y][x];
              let shown=raw;
              if(typeof raw==="number" && raw>=0 && fmt!=="General") {
                const format=fmt || part.Cells.Item(y+1,x+1).NumberFormat;
                if(isDateFormat(format)) shown=dateOf(raw,mac,format);
              } else if(raw==null) {
                // Error cells have no Value2. Avoid one native call per
                // blank cell in a sparse region: first scan the formula grid.
                const expr=formulas[y][x];
                if(expr) shown=part.Cells.Item(y+1,x+1).Text;
              }
              if([raw,shown,f?.[y]?.[x]].some(t=>String(t??"").toLowerCase().includes(text))) {
                if(out.length===200) return more(i,offset+y*v[y].length+x,area);
                out.push({sheet:n,cell:column(left+x)+(top+y),value:shown});
              }
            }
          }
          offset+=count;
        }
      }
      return {matches:out,more:false,next:null};
    },
    sheet_write(a) {
      return edit(a, (s, b) => {
        const v = a.values, w = Math.max(...v.map((r) => r.length)); if (!w) fail("values is empty");
        const start=singleCell(a.start,"start");
        if(start.row+v.length-1>1048576 || start.col+w-1>16384) fail("write would extend beyond the worksheet");
        const r = s.Range(a.start).Resize(v.length, w), touched = [];
        v.forEach((row, y) => row.forEach((x, k) => { if (x !== null) touched.push([y, k, x, r.Cells.Item(y + 1, k + 1)]); }));
        // WPS silently drops writes to the covered cells of a merge.
        // Validate the entire batch, including overwrite mode, before writing.
        if(r.MergeCells!==false) for(const [, , , c] of touched) checkMergedCell(c);
        if (!a.overwrite) {
          const old = grid(r.Formula), busy = touched.filter(([y, k]) => old[y][k] !== "" && old[y][k] !== null);
          if (busy.length) fail(busy.length + " cells already have content, first " + addr(busy[0][3]) + " = " + String(old[busy[0][0]][busy[0][1]]).slice(0, 60) + "; pass overwrite=true to replace");
        }
        const previous = a.overwrite && filled(r) ? snapshot(r) : null, failed = [], errors = [];
        const plain = touched.length === v.length * w && !touched.some(([, , x]) => typeof x==="object" || typeof x === "string" && (x[0] === "=" || x[0] === "'" || serialOf(x) !== null));
        if (plain) r.Value2 = v;
        for (const [, , x, c] of touched) {
          if(typeof x==="object") {
            if(x.literal!==undefined) writeLiteral(c,x.literal);
            else {
              c.NumberFormat=x.numberFormat; c.Value2=x.serial;
              if(c.Value2!==x.serial || c.HasFormula) fail("cannot restore date at "+addr(c));
            }
            continue;
          }
          if(typeof x==="string" && x.startsWith("'")) {writeLiteral(c,x);continue;}
          const day = typeof x === "string" ? serialOf(x, b.Date1904) : null;
          if (typeof x === "string" && x[0] === "=" && x.length > 1) {
            if (!tryFormula(c,x)) failed.push(addr(c));
            else if (c.Value2==null && /^#/.test(c.Text) && !/^#+$/.test(c.Text)) errors.push(addr(c)+" "+c.Text);
          } else if (day !== null) { c.Value2 = day; if (!isDateFormat(c.NumberFormat)) c.NumberFormat = "yyyy-mm-dd"; }
          else {
            if (!plain) c.Value2 = x;
            // Text such as 00123 or 1-2 stays text instead of turning into a number or a date.
            if (typeof x === "string" && x !== "" && c.Value2 !== x) writeLiteral(c,x);
          }
        }
        return { written: failed.length ? undefined : addr(r), writtenCount:touched.length-failed.length, ...(failed.length ? { range:addr(r), partial:touched.length>failed.length, rejectedFormulas:failed, restored:failed } : {}), ...(errors.length ? { formulaErrors: errors } : {}), ...(previous ? { previous } : {}) };
      });
    },
    sheet_clear(a) {
      return edit(a, (s) => { const r = range(s, a.range), previous = a.what === "formats" ? null : snapshot(used(s, r)); if (a.what === "formats") r.ClearFormats(); else if (a.what === "all") r.Clear(); else r.ClearContents(); return { cleared: addr(r), previous }; });
    },
    sheet_format(a) {
      return edit(a, (s) => {
        const r = range(s, a.range), f = r.Font;
        if (a.merge && filled(r) > filled(r.Cells.Item(1,1))) fail("merging would drop content: only the first cell is kept; clear the others first");
        if (a.font) f.Name = a.font; if (a.size) f.Size = a.size; if (a.bold !== undefined) f.Bold = a.bold; if (a.italic !== undefined) f.Italic = a.italic; if (a.underline !== undefined) f.Underline = a.underline ? 2 : -4142;
        if (a.color) f.Color = bgr(a.color); if (a.fill === "none") r.Interior.Pattern = -4142; else if (a.fill) r.Interior.Color = bgr(a.fill);
        if (a.numberFormat) r.NumberFormat = a.numberFormat;
        if (a.align) r.HorizontalAlignment = { left: -4131, center: -4108, right: -4152, general: 1 }[a.align]; if (a.valign) r.VerticalAlignment = { top: -4160, middle: -4108, bottom: -4107 }[a.valign];
        if (a.wrap !== undefined) r.WrapText = a.wrap; if (a.merge !== undefined) { if (a.merge) r.Merge(); else r.UnMerge(); }
        if (a.borders) borders(/^\$?[A-Z]+:|^\$?\d+:/i.test(a.range) ? used(s, r) || fail("nothing in use there") : r, a.borders);
        if (a.columnWidth) r.EntireColumn.ColumnWidth = a.columnWidth; if (a.rowHeight) r.EntireRow.RowHeight = a.rowHeight; if (a.autofit) { r.EntireColumn.AutoFit(); r.EntireRow.AutoFit(); }
        const c = r.Cells.Item(1, 1);
        return { formatted: addr(r), firstCell: { text: c.Text, font: c.Font.Name, size: c.Font.Size, bold: !!c.Font.Bold, color: hex(c.Font.Color), fill: c.Interior.Pattern === -4142 ? "none" : hex(c.Interior.Color), numberFormat: c.NumberFormat, columnWidth: round(c.ColumnWidth, 1) } };
      });
    },
    sheet_rows_columns(a) {
      return edit(a, (s) => {
        if (!/^(\d+:\d+|[A-Z]{1,3}:[A-Z]{1,3})$/i.test(a.which)) fail("which must look like 3:5 for rows or B:C for columns");
        const r = range(s, a.which), u = used(s, r), n = u ? filled(u) : 0;
        if (a.action === "delete" && !a.discardContent) fail("deletion may remove notes and objects as well as "+n+" filled cells; confirm discardContent=true");
        const previous = a.action === "delete" && n ? snapshot(u) : undefined;
        if (a.action === "insert") r.Insert(); else if (a.action === "delete") r.Delete(); else r.Hidden = a.action === "hide";
        return { done: a.action + " " + a.which, used: addr(s.UsedRange), previous };
      });
    },
    sheet_sheets(a) {
      const b=writable(book(a)), n=b.Worksheets.Count,last=b.Worksheets.Item(n);
      if (a.newName!==undefined) {
        if(!a.newName.trim() || a.newName.length>31 || /[\\/?*[\]:\x00-\x1f]|^'|'$/.test(a.newName))
          fail("invalid worksheet name");
        if(names(b).some(x=>x.toLowerCase()===a.newName.toLowerCase() && !(a.action==="rename" && a.sheet===x)))
          fail("sheet name already in use");
      }
      if (a.action==="add" || a.action==="copy") {
        const after=a.after ? sheet(b,a.after) : last, idx=after.Index+1;
        if(a.action==="copy") sheet(b,a.sheet).Copy(undefined,after);
        else made(b.Worksheets.Add(undefined,after));
        made(b.Worksheets.Count===n+1);
        const created=b.Worksheets.Item(idx);
        if(a.newName) {
          try {
            created.Name=a.newName;
            if(created.Name!==a.newName) fail("WPS refused the worksheet name");
          } catch(e) {
            const alerts=app().DisplayAlerts;
            try {app().DisplayAlerts=false;created.Delete();} finally {app().DisplayAlerts=alerts;}
            throw e;
          }
        }
      } else {
        const s=sheet(b,a.sheet);
        if(a.action==="rename") {
          if(!a.newName) fail("newName is missing");
          s.Name=a.newName;
        }
        else if (a.action === "move") s.Move(undefined, a.after ? sheet(b, a.after) : last);
        else {
          if (n < 2) fail("a workbook needs at least one sheet"); const k = filled(s.Cells);
          if (!a.discardContent) fail("the sheet has "+k+" filled cells, "+s.Comments.Count+" comments and "+s.Shapes.Count+" shapes; confirm discardContent=true to delete it");
          const ask = app().DisplayAlerts; app().DisplayAlerts = false; try { s.Delete(); } finally { app().DisplayAlerts = ask; }
        }
      }
      return { sheets: names(b) };
    },
    sheet_sort(a) {
      return edit(a, (s) => {
        const r = range(s, a.range), head = a.header !== false, first = r.Row + (head ? 1 : 0), end = r.Row + r.Rows.Count - 1; if (r.MergeCells !== false) fail("the range has merged cells and cannot be sorted");
        const q = s.Sort; q.SortFields.Clear();
        for (const k of a.by) { const c = String(k.column).toUpperCase(), i = /^[A-Z]{1,3}$/.test(c) ? s.Range(c + "1").Column : 0; if (i < r.Column || i >= r.Column + r.Columns.Count) fail("column " + k.column + " is not in the range"); q.SortFields.Add(s.Range(c + first + ":" + c + end), 0, k.descending ? 2 : 1); }
        const previous = snapshot(r); q.SetRange(r); q.Header = head ? 1 : 2; q.Apply(); q.SortFields.Clear();
        return { sorted: addr(r), previous };
      });
    },
    sheet_view(a) {
      return edit(a, (s, b) => inFront(b, s, (w) => {
        // Avoid rebuilding pane views for a no-op. Validate the target before
        // touching the existing split, and keep selection changes local.
        const filter=a.filter && a.filter!=="none" ? range(s,a.filter) : null;
        if(filter && !filter.Rows.Count) fail("invalid filter range");
        if(filter && s.AutoFilterMode && addr(s.AutoFilter.Range)!==addr(filter))
          fail("remove the existing filter explicitly with filter=none before changing its range");
        if (a.freeze !== undefined) {
          const target = freezeTarget(a.freeze);
          const frozen = !!w.FreezePanes;
          const change = frozen ? !target || w.SplitRow !== target.row || w.SplitColumn !== target.col : !!target;
          if (change) {
            const cell = target && range(s, a.freeze);
            const sel = w.Selection;
            if (frozen) w.FreezePanes = false;
            if (w.Split) w.Split = false;
            if (cell) {
              try {
                if (w.ScrollRow !== 1) w.ScrollRow = 1;
                if (w.ScrollColumn !== 1) w.ScrollColumn = 1;
                cell.Select();
                w.FreezePanes = true;
              } finally { try { sel.Select(); } catch (e) {} }
              if (!w.FreezePanes || w.SplitRow !== target.row || w.SplitColumn !== target.col)
                fail("WPS did not apply the requested freeze; check the window before retrying");
            }
          }
        }
        if (a.filter==="none" && s.AutoFilterMode) s.AutoFilterMode=false;
        if (filter && !s.AutoFilterMode) filter.AutoFilter();
        if (a.gridlines !== undefined) w.DisplayGridlines = a.gridlines;
        return { frozenRows: w.FreezePanes ? w.SplitRow : 0, frozenColumns: w.FreezePanes ? w.SplitColumn : 0, filter: !!s.AutoFilterMode };
      }));
    },
    sheet_rules(a) {
      return edit(a, (s) => {
        const r = range(s, a.range), fc = r.FormatConditions;
        if (a.clear) { fc.Delete(); r.Validation.Delete(); }
        if (a.highlight) { const h = a.highlight, op = { between: 1, equal: 3, "not-equal": 4, greater: 5, less: 6, "greater-equal": 7, "less-equal": 8 }[h.when] || fail("highlight.when is unknown"), q = (v) => (typeof v === "string" && v[0] !== "=" ? '="' + v.replace(/"/g, '""') + '"' : "=" + String(v).replace(/^=/, "")); if (op === 1 && h.value2 === undefined) fail("between needs value2"); const c = op === 1 ? fc.Add(1, op, q(h.value), q(h.value2)) : fc.Add(1, op, q(h.value)); if (h.fill) c.Interior.Color = bgr(h.fill); if (h.color) c.Font.Color = bgr(h.color); if (h.bold) c.Font.Bold = true; }
        if (a.colorScale) fc.AddColorScale(a.colorScale === "three" ? 3 : 2);
        if (a.dropdown) { if (a.dropdown.some((x) => /,/.test(x)) || a.dropdown.join(",").length > 255) fail("dropdown choices must be without commas and at most 255 characters together"); r.Validation.Delete(); r.Validation.Add(3, 1, 1, a.dropdown.join(",")); }
        return { range: addr(r), rules: fc.Count };
      });
    },
    sheet_chart(a) {
      return edit(a, (s, b) => inFront(b, s, () => {
        if (a.action === "delete") { chart(s, a.chart).Delete(); return { charts: chartList(s) }; }
        if (a.action === "export") { const h = chart(s, a.chart).Chart; h.Export(a.file, "PNG"); return { exported: a.chart }; }
        const r = range(s, a.range || fail("range is missing")), type = CHART[a.type || "column"], u = s.UsedRange;
        const at = a.at ? range(s, a.at) : s.Cells.Item(u.Row, u.Column + u.Columns.Count + 1);
        const o = made(s.Shapes.AddChart2(201, type, at.Left, at.Top, (a.widthCm || 12) * CM, (a.heightCm || 7.5) * CM)), h = o.Chart;
        h.SetSourceData(r); h.HasTitle = !!a.title; if (a.title) h.ChartTitle.Text = a.title;
        const pie = /pie|doughnut/.test(a.type || ""), n = h.SeriesCollection().Count;
        for (const [k, text] of [[1, a.xTitle], [2, a.yTitle]]) if (text && !pie) { const x = h.Axes(k); x.HasTitle = true; x.AxisTitle.Text = text; }
        h.HasLegend = a.legend === undefined ? n > 1 || pie : a.legend; if (a.dataLabels) for (let i = 1; i <= n; i++) h.SeriesCollection(i).HasDataLabels = true;
        return { chart: o.Name, series: Array.from({ length: n }, (_, i) => h.SeriesCollection(i + 1).Name), at: addr(at) };
      }));
    },
    sheet_page(a) {
      return edit(a, (s) => {
        const p = s.PageSetup; if (a.paper) p.PaperSize = PAPER[a.paper]; if (a.orientation) p.Orientation = a.orientation === "landscape" ? 2 : 1;
        for (const [k, q] of [["topCm", "TopMargin"], ["bottomCm", "BottomMargin"], ["leftCm", "LeftMargin"], ["rightCm", "RightMargin"]]) if (a[k] !== undefined) p[q] = a[k] * CM;
        if (a.fitPagesWide !== undefined || a.fitPagesTall !== undefined) { p.Zoom = false; p.FitToPagesWide = a.fitPagesWide || false; p.FitToPagesTall = a.fitPagesTall || false; }
        if (a.printArea) p.PrintArea = a.printArea === "none" ? "" : addr(range(s, a.printArea)); if (a.titleRows) p.PrintTitleRows = a.titleRows === "none" ? "" : range(s, a.titleRows).Address();
        if (a.header !== undefined) p.CenterHeader = a.header; if (a.footer !== undefined) p.CenterFooter = a.footer; if (a.centerHorizontally !== undefined) p.CenterHorizontally = a.centerHorizontally; if (a.printGridlines !== undefined) p.PrintGridlines = a.printGridlines;
        return { paper: Object.keys(PAPER).find((k) => PAPER[k] === p.PaperSize) || p.PaperSize, orientation: p.Orientation === 2 ? "landscape" : "portrait", topCm: round(p.TopMargin / CM, 2), bottomCm: round(p.BottomMargin / CM, 2), leftCm: round(p.LeftMargin / CM, 2), rightCm: round(p.RightMargin / CM, 2), fitPagesWide: p.FitToPagesWide, fitPagesTall: p.FitToPagesTall, printArea: p.PrintArea, titleRows: p.PrintTitleRows, header: p.CenterHeader, footer: p.CenterFooter };
      });
    },
    sheet_comment(a) {
      return edit(a, (s) => {
        singleCell(a.cell,"comment");
        const c = range(s, a.cell);
        checkMergedCell(c);
        const old = c.Comment ? c.Comment.Text() : null;
        if (old !== null && !a.replace) fail("the cell already has a comment: " + old.slice(0, 120) + "; pass replace=true"); if (old !== null) c.Comment.Delete();
        if (a.text) c.AddComment(a.text);
        const actual=c.Comment ? c.Comment.Text() : null;
        if (actual!==(a.text || null)) fail("comment verification failed; check the cell before saving");
        return { cell: addr(c), comment: actual, previous: old };
      });
    },
    export_pdf(a) { const b = book(a), saved = b.Saved; (a.sheet ? sheet(b, a.sheet) : b).ExportAsFixedFormat(0, a.file); if (saved) b.Saved = true; return {}; },
    close(a) { const b = book(a); if (!b.Saved && !a.discardChanges) fail("the workbook has unsaved changes; save it first"); b.Close(false); return { closed: a.document }; },
    new_document() { const b = made(app().Workbooks.Add()); return { name: b.Name, fullName: b.FullName, sheets: names(b) }; },
    save(a) { const b = book(a); if (!b.Path) fail("never saved: ask the user to save it once in WPS (for example to the cloud), then retry"); b.Save(); return { saved: !!b.Saved, fullName: b.FullName }; },
  };
  start(OPS);
})();
