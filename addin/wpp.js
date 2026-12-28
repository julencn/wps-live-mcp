// Runs inside WPS Presentation. Shapes are addressed by id, which survives reordering. There are no
// tracked changes here, so replaced text is guarded by `expect` and returned.
const LAYOUTS = { title: /^(标题幻灯片|title slide)$/i, content: /^(标题和内容|title and content)$/i, section: /^(节标题|section header)$/i, "two-content": /^(两栏内容|two content)$/i, comparison: /^(比较|comparison)$/i, "title-only": /^(仅标题|title only)$/i, blank: /^(空白|blank)$/i };
// Accepts "text" or { text, level }.
const paragraphs = (list) => list.map((x) => { const p = typeof x === "string" ? { text: x } : x, level = p.level || 1; if (/[\r\n\v]/.test(p.text)) throw new Error("one item per paragraph, no line breaks"); if (!(level >= 1 && level <= 5)) throw new Error("level must be 1-5"); return { text: String(p.text), level }; });

if (typeof module !== "undefined") Object.assign(module.exports, { LAYOUTS, slideParagraphs: paragraphs });
else (function () {
  const { app, fail, pick, start } = window.wpsLive, deck = (a) => pick(app().Presentations, a.document);
  const writable = (p) => (p.ReadOnly ? fail("presentation is read-only") : p), on = (v) => (v ? -1 : 0), cm = (v) => round(v / CM, 2);
  const slide = (p, i) => (Number.isInteger(i) && i >= 1 && i <= p.Slides.Count ? p.Slides.Item(i) : fail("slide " + i + " is outside 1.." + p.Slides.Count));
  const each = (c) => Array.from({ length: c.Count }, (_, i) => c.Item(i + 1));
  const shape = (s, id) => each(s.Shapes).find((h) => h.Id === id) || fail("no shape " + id + " on this slide; read it again");
  const plain = (r) => String(r.Text || "").replace(/\r+$/, "");
  const holder = (h) => (h.Type === 14 ? { 1: "title", 3: "title", 5: "title", 2: "body", 4: "subtitle", 6: "body", 7: "body", 13: "slide-number", 15: "footer", 16: "date", 18: "picture-placeholder" }[h.PlaceholderFormat.Type] || "placeholder" : null);
  // On Mac, opening the data behind a native slide chart can launch an
  // unstable spreadsheet helper. Only use shape metadata, never data APIs.
  const isChart = h => h.Type === 3 || !!h.HasChart;
  const chartMessage = "Embedded chart data is protected. Use wps_sheet_chart to export PNG and wps_slides_insert_image to place it.";
  const kind = (h) => isChart(h) ? "chart" : holder(h) || (h.HasTable ? "table" : { 1: "shape", 6: "group", 9: "line", 13: "picture", 17: "text" }[h.Type] || "object");
  const titleOf = (s) => { const h = each(s.Shapes).find((x) => holder(x) === "title"); return h ? plain(h.TextFrame.TextRange).replace(/[\r\v]/g, " ") : ""; };
  // Merged cells have no stable ID on Mac. Their shape dimensions span
  // consecutive grid tracks, even at each of the covered coordinates.
  // Visit only top-left cells. Never deduplicate by the displayed text.
  function tableGrid(t) {
    const widths=each(t.Columns).map(c=>c.Width), heights=each(t.Rows).map(r=>r.Height);
    const rows=heights.map(()=>widths.map(()=>null)), entries=[], merged=[];
    const occupied=heights.map(()=>[]);
    function extent(tracks,at,length) {
      let sum=0;
      for(let i=at;i<tracks.length;i++) {
        if(!(tracks[i]>0)) break;
        sum+=tracks[i];
        if(Math.abs(sum-length)<0.25) return i-at+1;
        if(sum>length) break;
      }
      fail("cannot determine merged cells safely; check table dimensions");
    }
    for(let y=0;y<heights.length;y++) for(let x=0;x<widths.length;x++) {
      if(occupied[y][x]) continue;
      const c=t.Cell(y+1,x+1),g=c.Shape;
      const w=extent(widths,x,g.Width), h=extent(heights,y,g.Height);
      for(let i=y;i<y+h;i++) for(let j=x;j<x+w;j++) {
        if(occupied[i][j]) fail("inconsistent table cell spans");
        occupied[i][j]=true;
      }
      if(w>1 || h>1) merged.push({row:y+1,column:x+1,rows:h,columns:w});
      rows[y][x]=plain(g.TextFrame.TextRange);
      entries.push({c,g,y:y+1,x:x+1});
    }
    return {rows,entries,merged};
  }
  const cells=h=>tableGrid(h.Table).rows;
  function describe(p, h) {
    const o = { shape: h.Id, kind: kind(h), name: h.Name, xCm: cm(h.Left), yCm: cm(h.Top), widthCm: cm(h.Width), heightCm: cm(h.Height) };
    if (o.kind === "chart") o.embeddedDataProtected = true;
    else if (h.HasTable) {const grid=tableGrid(h.Table);o.rows=grid.rows;if(grid.merged.length)o.merged=grid.merged;}
    else if (h.HasTextFrame) {
      const r = h.TextFrame.TextRange, n = r.Text ? r.Paragraphs().Count : 0; o.text = plain(r);
      const levels = Array.from({ length: n }, (_, i) => r.Paragraphs(i + 1).IndentLevel); if (levels.some((l) => l > 1)) o.levels = levels;
      if (n) { o.size = r.Font.Size > 0 ? r.Font.Size : "mixed"; const q = r.ParagraphFormat; if (q.SpaceWithin > 0) o.lineSpacing = q.LineRuleWithin ? round(q.SpaceWithin, 2) : round(q.SpaceWithin, 1) + "pt"; if (r.BoundHeight > h.Height + 2) o.textOverflows = true; }
    }
    if (h.AlternativeText) o.alt = h.AlternativeText;
    if (h.Left < -1 || h.Top < -1 || h.Left + h.Width > p.PageSetup.SlideWidth + 1 || h.Top + h.Height > p.PageSetup.SlideHeight + 1) o.offSlide = true;
    return o;
  }
  function fill(h, list) {
    const ps = paragraphs(list), r = h.TextFrame.TextRange; r.Text = ps.map((x) => x.text).join("\r");
    ps.forEach((x, i) => { const q = r.Paragraphs(i + 1); if (x.text && q.IndentLevel !== x.level) q.IndentLevel = x.level; });
  }
  function notes(s, text) {
    const h = each(s.NotesPage.Shapes).find((x) => x.Type === 14 && x.PlaceholderFormat.Type === 2); if (!h) return text === undefined ? "" : fail("this slide has no notes area");
    if (text !== undefined) h.TextFrame.TextRange.Text = text; return plain(h.TextFrame.TextRange);
  }
  function layout(p, name) {
    const L = each(p.SlideMaster.CustomLayouts), re = Object.prototype.hasOwnProperty.call(LAYOUTS, name) && LAYOUTS[name];
    return L.find((x) => (re ? re.test(x.Name) : x.Name === name)) || fail("no layout " + name + "; this template has: " + L.map((x) => x.Name).join(", "));
  }
  function font(f, a) {
    if (a.font) { f.NameAscii = a.font; f.NameOther = a.font; } if (a.fontEastAsia) f.NameFarEast = a.fontEastAsia; if (a.size) f.Size = a.size; if (a.color) f.Color.RGB = bgr(a.color);
    if (a.bold !== undefined) f.Bold = on(a.bold); if (a.italic !== undefined) f.Italic = on(a.italic); if (a.underline !== undefined) f.Underline = on(a.underline);
  }
  // WPS stores the opposite of what is written to LineRuleWithin, so the result is read back.
  const rule = (q, k, want) => { if (!!q[k] !== want) q[k] = on(want); if (!!q[k] !== want) q[k] = on(!want); if (!!q[k] !== want) fail("WPS did not accept the spacing"); };
  function text(r, a) {
    font(r.Font, a); const q = r.ParagraphFormat; if (a.align) q.Alignment = { left: 1, center: 2, right: 3, justify: 4 }[a.align];
    if (a.lineSpacing) { rule(q, "LineRuleWithin", true); q.SpaceWithin = a.lineSpacing; } if (a.spaceBefore !== undefined) { rule(q, "LineRuleBefore", false); q.SpaceBefore = a.spaceBefore; } if (a.spaceAfter !== undefined) { rule(q, "LineRuleAfter", false); q.SpaceAfter = a.spaceAfter; }
    if (a.bullet !== undefined) q.Bullet.Visible = on(a.bullet);
  }
  function look(h, a) {
    if (a.fill === "none") h.Fill.Visible = 0; else if (a.fill) { h.Fill.Visible = -1; h.Fill.Solid(); h.Fill.ForeColor.RGB = bgr(a.fill); }
    if (a.line === "none") h.Line.Visible = 0; else if (a.line) { h.Line.Visible = -1; h.Line.ForeColor.RGB = bgr(a.line); } if (a.lineWidth) h.Line.Weight = a.lineWidth;
    if ((a.widthCm || a.heightCm) && h.Type === 13) { const k = a.widthCm ? a.widthCm * CM / h.Width : a.heightCm * CM / h.Height, w = h.Width * k, t = a.widthCm && a.heightCm ? a.heightCm * CM : h.Height * k; h.LockAspectRatio = 0; h.Width = w; h.Height = t; h.LockAspectRatio = -1; }
    else { if (a.widthCm) h.Width = a.widthCm * CM; if (a.heightCm) h.Height = a.heightCm * CM; }
    if (a.xCm !== undefined) h.Left = a.xCm * CM; if (a.yCm !== undefined) h.Top = a.yCm * CM; if (a.rotation !== undefined) h.Rotation = a.rotation; if (a.alt !== undefined) h.AlternativeText = a.alt;
    if (a.order) h.ZOrder(a.order === "front" ? 0 : 1); if (a.valign && !isChart(h) && h.HasTextFrame) h.TextFrame.VerticalAnchor = { top: 1, middle: 3, bottom: 4 }[a.valign];
  }
  const show = (p, i) => { try { p.Windows.Item(1).View.GotoSlide(i); } catch (e) {} }; // the deck's own window, so another file in front stays in front
  function edit(a, fn) { const p = writable(deck(a)); return fn(slide(p, a.slide), p); }
  // Text of a shape, or of one table cell when row and column are given.
  function frame(h, a) {
    if (isChart(h)) fail(chartMessage);
    if (h.HasTable) { const t = h.Table; if (!(a.row >= 1 && a.row <= t.Rows.Count && a.column >= 1 && a.column <= t.Columns.Count)) fail("this is a table: give row and column within " + t.Rows.Count + " x " + t.Columns.Count); const hit=tableGrid(t).entries.find(e=>e.y===a.row && e.x===a.column);
      if(!hit) fail("covered by a merged cell; select its top-left row and column");
      return hit.g; }
    if (a.row !== undefined || a.column !== undefined) fail("row and column require a table");
    return h.HasTextFrame ? h : fail("shape " + h.Id + " cannot hold text");
  }
  const SHAPE = { rect: 1, "round-rect": 5, oval: 9, diamond: 4, triangle: 7, "right-arrow": 33, chevron: 52 };
  const box = (p, a, w, h) => [(a.xCm === undefined ? (p.PageSetup.SlideWidth - w) / 2 : a.xCm * CM), (a.yCm === undefined ? (p.PageSetup.SlideHeight - h) / 2 : a.yCm * CM), w, h];

  const OPS = {
    info() { return { documents: each(app().Presentations).map((p) => ({ name: p.Name, fullName: p.FullName, saved: !!p.Saved, readOnly: !!p.ReadOnly, slides: p.Slides.Count, widthCm: cm(p.PageSetup.SlideWidth), heightCm: cm(p.PageSetup.SlideHeight), layouts: each(p.SlideMaster.CustomLayouts).map((l) => l.Name) })) }; },
    slides_read(a) {
      const p = deck(a), n = p.Slides.Count, from = a.start || 1, to = a.titlesOnly ? n : Math.min(n, from + (a.count || 10) - 1), out = [];
      for (let i = from; i <= to; i++) {
        const s = p.Slides.Item(i), o = { slide: i, layout: s.CustomLayout.Name, title: titleOf(s) }; if (s.SlideShowTransition.Hidden) o.hidden = true;
        if (!a.titlesOnly) { o.shapes = each(s.Shapes).map((h) => describe(p, h)); const t = notes(s); if (t) o.notes = t; const c = each(s.Comments).map((x) => ({ author: x.Author, text: x.Text })); if (c.length) o.comments = c; }
        out.push(o);
      }
      return { total: n, next: to < n ? to + 1 : null, slides: out };
    },
    slides_add(a) {
      const p = writable(deck(a)), n = p.Slides.Count; let at = a.after === undefined || a.after === "end" ? n : a.after; if (at < 0 || at > n) fail("after is outside 0.." + n);
      // Everything is checked before the first slide is made.
      const plan = a.slides.map((x) => ({ ...x, layout: layout(p, x.layout || (x.body2 ? "two-content" : x.body ? "content" : "title-only")) }));
      for (const x of plan) for (const k of ["body", "body2"]) if (x[k]) paragraphs(x[k]);
      const made = plan.map((x) => {
        const s = p.Slides.AddSlide(++at, x.layout), hs = each(s.Shapes), t = hs.find((h) => holder(h) === "title"), sub = hs.find((h) => holder(h) === "subtitle"), body = hs.filter((h) => holder(h) === "body"), left = [];
        if (x.title) if (t) t.TextFrame.TextRange.Text = x.title; else left.push("title");
        if (x.subtitle) { const h = sub || body.shift(); if (h) h.TextFrame.TextRange.Text = x.subtitle; else left.push("subtitle"); }
        for (const k of ["body", "body2"]) if (x[k]) { const h = body.shift(); if (h) fill(h, x[k]); else left.push(k); }
        if (x.notes) notes(s, x.notes); return { slide: at, layout: x.layout.Name, ...(left.length ? { noPlaceFor: left } : {}), shapes: each(s.Shapes).map((h) => describe(p, h)) };
      });
      show(p, at); return { added: made, total: p.Slides.Count };
    },
    slides_set_text(a) {
      return edit(a, (s, p) => {
        const h = shape(s, a.shape), g = frame(h, a), r = g.TextFrame.TextRange, was = plain(r); if (!matchesExpected(was, a.expect)) fail("the text no longer matches `expect`; it now reads: " + was.slice(0, 200));
        fill(g, a.paragraphs); show(p, a.slide); return { previous: was, now: describe(p, h) };
      });
    },
    slides_replace_text(a) {
      const p = writable(deck(a)), hits = [], checks=[], find = String(a.find); if (!find) fail("find is empty");
      for (const s of a.slide ? [slide(p, a.slide)] : each(p.Slides)) for (const h of each(s.Shapes)) {
        if (isChart(h)) continue;
        const frames = h.HasTable ? tableGrid(h.Table).entries.map(e=>e.g) : h.HasTextFrame ? [h] : [];
        for (const g of frames) { const t = String(g.TextFrame.TextRange.Text || ""); if(t.includes(find)) checks.push([g,t.split(find).join(a.replace)]);
          for (let k = t.indexOf(find); k >= 0; k = t.indexOf(find, k + find.length)) hits.push([g.TextFrame.TextRange, k + 1, s.SlideIndex]); }
      }
      if (!hits.length) fail("text not found"); if (hits.length > 1 && !a.all) fail(hits.length + " matches on slides " + [...new Set(hits.map((x) => x[2]))].join(", ") + "; pass all=true, a slide, or longer text");
      for (const [r, k] of hits.reverse()) { if (a.replace) r.Characters(k + find.length - 1, 1).InsertAfter(a.replace); r.Characters(k, find.length).Delete(); } // keeps the look of the old text
      for(const [g,want] of checks) if(String(g.TextFrame.TextRange.Text||"")!==want)
        fail("replacement verification failed; inspect the modified slide before saving");
      return { replaced: hits.length, slides: [...new Set(hits.map((x) => x[2]))].sort((x, y) => x - y) };
    },
    slides_format(a) {
      return edit(a, (s, p) => {
        const h = shape(s, a.shape), wantsText = ["font", "fontEastAsia", "size", "bold", "italic", "underline", "color", "align", "lineSpacing", "spaceBefore", "spaceAfter", "bullet"].some((k) => a[k] !== undefined);
        const table=h.HasTable ? h.Table : null;
        const cell = a.row !== undefined || a.column !== undefined ? frame(h,a) : null;
        const borders=a.line!==undefined || a.lineWidth!==undefined;
        const selected=[];
        if (wantsText || a.match || a.paragraph || (table && (a.fill || borders || a.valign))) {
          const targets=[];
          if(table) {
            for(const item of tableGrid(table).entries)
              if(!cell || item.y===a.row && item.x===a.column) targets.push(item);
          } else targets.push({g:frame(h,a)});
          // Resolve the complete selection before formatting any text or cell.
          for (const target of targets) {
            let r=target.g.TextFrame.TextRange;
            if (a.paragraph) {
              if (a.paragraph>r.Paragraphs().Count) fail("no paragraph "+a.paragraph);
              r=r.Paragraphs(a.paragraph);
            }
            if (a.match) {
              const t=r.Text || "", k=t.indexOf(a.match);
              if (k<0) continue;
              if (t.indexOf(a.match,k+1)>=0) fail("match must occur exactly once");
              r=r.Characters(k+1,a.match.length);
            }
            selected.push({...target,r});
          }
          if(a.match && selected.length!==1) fail("match must occur exactly once");
          for(const {r,g,c} of selected) {
            if(wantsText) text(r,a);
            if(c && (a.fill || a.valign)) look(g,{fill:a.fill,valign:a.valign});
            if(c && borders) {
              for(const side of [1,2,3,4]) {
                const edge=c.Borders.Item(side);
                if(a.line==="none") edge.Visible=0;
                else {edge.Visible=-1; if(a.line) edge.ForeColor.RGB=bgr(a.line); if(a.lineWidth) edge.Weight=a.lineWidth;}
              }
            }
          }
        }
        look(h, h.HasTable ? { ...a, fill: undefined, line: undefined, lineWidth:undefined, valign:undefined } : a); show(p, a.slide); return describe(p, h);
      });
    },
    slides_add_shape(a) {
      return edit(a, (s, p) => {
        if (!["line", "arrow", "text"].includes(a.kind) && !Object.prototype.hasOwnProperty.call(SHAPE, a.kind)) fail(chartMessage);
        const list = a.text === undefined ? null : [].concat(a.text), line = a.kind === "line" || a.kind === "arrow"; if (list) paragraphs(list); let h;
        try {
        if (line) { if ([a.xCm, a.yCm, a.toXCm, a.toYCm].some((v) => v === undefined)) fail("a line needs xCm, yCm, toXCm and toYCm"); h = s.Shapes.AddLine(a.xCm * CM, a.yCm * CM, a.toXCm * CM, a.toYCm * CM); if (a.kind === "arrow") h.Line.EndArrowheadStyle = 2; look(h, { line: a.line, lineWidth: a.lineWidth || 1.5 }); }
        else {
          const b = box(p, a, (a.widthCm || 6) * CM, (a.heightCm || (a.kind === "text" ? 1.2 : 2.5)) * CM); h = a.kind === "text" ? s.Shapes.AddTextbox(1, ...b) : s.Shapes.AddShape(SHAPE[a.kind], ...b);
          h.TextFrame.WordWrap = -1; if (list) { fill(h, list); text(h.TextFrame.TextRange, a); } look(h, { fill: a.fill, line: a.line, lineWidth: a.lineWidth, valign: a.valign });
        }
        show(p, a.slide); return describe(p, h);
        } catch(e) {
          if(h) h.Delete();
          throw e;
        }
      });
    },
    slides_insert_image(a) {
      return edit(a, (s, p) => {
        const h = s.Shapes.AddPicture(a.file, 0, -1, 0, 0), W = p.PageSetup.SlideWidth, H = p.PageSetup.SlideHeight; if (!h) fail("WPS did not insert the picture");
        const k = a.widthCm || a.heightCm ? Math.min(a.widthCm ? a.widthCm * CM / h.Width : Infinity, a.heightCm ? a.heightCm * CM / h.Height : Infinity) : Math.min(1, W * 0.8 / h.Width, H * 0.65 / h.Height), w = h.Width * k, t = h.Height * k;
        h.LockAspectRatio = 0; h.Width = w; h.Height = t; h.LockAspectRatio = -1; [h.Left, h.Top] = box(p, a, w, t); if (a.alt) h.AlternativeText = a.alt; show(p, a.slide); return describe(p, h);
      });
    },
    slides_insert_table(a) {
      return edit(a, (s, p) => {
        const rows = a.rows, cols = Math.max(...rows.map((r) => r.length)), size = a.size || 14, w = (a.widthCm ? a.widthCm * CM : p.PageSetup.SlideWidth * 0.86), b = box(p, a, w, rows.length * size * 1.9), h = s.Shapes.AddTable(rows.length, cols, ...b);
        rows.forEach((r, y) => r.forEach((v, x) => { h.Table.Cell(y + 1, x + 1).Shape.TextFrame.TextRange.Text = String(v); }));
        for (let y = 1; y <= rows.length; y++) for (let x = 1; x <= cols; x++) { const c = h.Table.Cell(y, x).Shape.TextFrame; text(c.TextRange, { size, font: a.font, fontEastAsia: a.fontEastAsia, align: a.align || "center" }); c.VerticalAnchor = 3; }
        show(p, a.slide); return describe(p, h);
      });
    },
    slides_delete_shape(a) {
      return edit(a, (s) => {
        const h = shape(s, a.shape), was = isChart(h) ? "" : h.HasTable ? JSON.stringify(cells(h)) : h.HasTextFrame ? plain(h.TextFrame.TextRange) : "";
        if ((was || a.expect!==undefined) && !matchesExpected(was, a.expect)) fail("give `expect`: the shape holds: " + was.slice(0, 200)); const k = kind(h); h.Delete(); return { deleted: k, previous: was };
      });
    },
    slides_arrange(a) {
      return edit(a, (s, p) => {
        const t = titleOf(s), n = p.Slides.Count;
        if (a.action === "move" || a.action === "duplicate") { if (a.to !== undefined && (a.to < 1 || a.to > n + (a.action === "duplicate" ? 1 : 0))) fail("to is outside the presentation"); if (a.action === "move" && !a.to) fail("to is missing"); }
        if (a.action === "move") s.MoveTo(a.to); else if (a.action === "duplicate") { s.Duplicate(); if (a.to) p.Slides.Item(a.slide + 1).MoveTo(a.to); }
        else if (a.action === "delete") { if (a.expect !== t && !matchesExpected(t, a.expect)) fail("give `expect`, the title of the slide: " + (t || "(empty, use \"\")")); s.Delete(); }
        else s.SlideShowTransition.Hidden = on(a.action === "hide");
        return { done: a.action, title: t, order: each(p.Slides).map(titleOf) };
      });
    },
    slides_notes(a) { return edit(a, (s) => { const was = notes(s); if (was && !a.replace) fail("the slide already has notes: " + was.slice(0, 200) + "; pass replace=true"); return { previous: was, notes: notes(s, a.text) }; }); },
    slides_design(a) {
      const p = writable(deck(a)), m = p.SlideMaster, of = (t) => each(m.Shapes).find((h) => h.Type === 14 && h.PlaceholderFormat.Type === t), read = () => { const f = (h) => { if (!h) return null; const r = h.TextFrame.TextRange.Paragraphs(1); return { font: r.Font.NameAscii, fontEastAsia: r.Font.NameFarEast, size: r.Font.Size, color: hex(r.Font.Color.RGB) }; }; return { title: f(of(1)), body: f(of(2)), background: hex(m.Background.Fill.ForeColor.RGB) }; }, before = read();
      if (a.title && of(1)) text(of(1).TextFrame.TextRange, a.title);
      if (a.body && of(2)) { // each outline level steps down by 2 pt
        const r = of(2).TextFrame.TextRange, { size, ...rest } = a.body; text(r, rest); if (size) for (let i = 1; i <= r.Paragraphs().Count; i++) r.Paragraphs(i).Font.Size = Math.max(10, size - 2 * (i - 1));
      }
      if (a.background) { m.Background.Fill.Solid(); m.Background.Fill.ForeColor.RGB = bgr(a.background); }
      const flags = a.footer !== undefined || a.slideNumbers !== undefined, effect = { none: 0, fade: 3849, wipe: 2819, push: 3853 }[a.transition];
      each(p.Slides).forEach((s, i) => {
        if (flags && !(i === 0 && a.skipFirst !== false)) { const f = s.HeadersFooters; if (a.footer !== undefined) { f.Footer.Visible = on(a.footer); if (a.footer) f.Footer.Text = a.footer; } if (a.slideNumbers !== undefined) f.SlideNumber.Visible = on(a.slideNumbers); }
        if (effect !== undefined) s.SlideShowTransition.EntryEffect = effect;
      });
      return { before, after: read() };
    },
    export_pdf(a) {
      const p=deck(a), saved=p.Saved, slides=each(p.Slides);
      const hidden=slides.filter(s=>s.SlideShowTransition.Hidden).map(s=>s.SlideIndex);
      if(hidden.length && !a.filterHidden) fail("reconnect the MCP client before exporting hidden slides");
      if(hidden.length===slides.length) fail("no visible slides to export");
      p.ExportAsFixedFormat(a.file,2);
      if(saved) p.Saved=-1;
      return {pages:slides.length,hidden};
    },
    close(a) { const p = deck(a); if (!p.Saved && !a.discardChanges) fail("the presentation has unsaved changes; save it first"); p.Saved = -1; p.Close(); return { closed: a.document }; },
    new_document() { const p = app().Presentations.Add(); return { name: p.Name, fullName: p.FullName, layouts: each(p.SlideMaster.CustomLayouts).map((l) => l.Name) }; },
    save(a) { const p = deck(a); if (!p.Path) fail("never saved: ask the user to save it once in WPS (for example to the cloud), then retry"); p.Save(); return { saved: !!p.Saved, fullName: p.FullName }; },
  };
  start(OPS);
})();
