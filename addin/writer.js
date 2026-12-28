// Runs inside WPS Writer; core.js brings the commands here. A fixed set of operations.
// Pure helpers are at the top so test.mjs can check them outside WPS.

// Visible characters of a paragraph with their document positions. Tracked deletions and comment
// marks (`anchors`) take positions; WPS leaves deleted text out of Range.Text, other views may
// keep it, so both are recognised by length. Returns null when neither lines up (citation fields,
// hidden codes): callers must then refuse a positional edit.
function visibleMap(raw, start, end, deletions, anchors) {
  if (/\r\x07$/.test(raw)) raw = raw.slice(0, -1);
  const gone = (p) => deletions.some((d) => p >= d[0] && p < d[1]);
  const all = []; for (let p = start; p < end; p++) if (!(anchors || []).includes(p)) all.push(p);
  let pos = all.filter((p) => !gone(p));
  if (raw.length === all.length) raw = all.map((p, i) => (gone(p) ? "" : raw[i])).join("");
  else if (raw.length !== pos.length) return null;
  const deleted = all.length > 0 && pos.length === 0;
  if (/[\r\x07\f]$/.test(raw)) { raw = raw.slice(0, -1); pos = pos.slice(0, -1); }
  return { text: raw, pos, start, deleted };
}
// Smallest single replacement that turns `a` into `b`, never splitting a surrogate pair.
function editPlan(a, b) {
  if (a === b) return null;
  const low = (s, i) => i > 0 && i < s.length && /[\uDC00-\uDFFF]/.test(s[i]);
  let p = 0; while (p < a.length && p < b.length && a[p] === b[p]) p++;
  while (low(a, p) || low(b, p)) p--;
  let s = 0; while (s < a.length - p && s < b.length - p && a[a.length - 1 - s] === b[b.length - 1 - s]) s++;
  while (s > 0 && (low(a, a.length - s) || low(b, b.length - s))) s--;
  return { from: p, to: a.length - s, insert: b.slice(p, b.length - s) };
}
// Map both edges of an annotated term across simultaneous edits in
// surrounding context. Work in graphemes, but return WPS UTF-16 offsets.
// A bounded minimum-edit alignment avoids moving changed neighbours
// into the note. Keep the existing multi-note planner for many-to-one edits.
function alignTerm(before,after,lo,hi) {
  if(!after || lo>=hi || (!lo && hi===before.length)) return null;
  const word=before.slice(lo,hi), tail=before.slice(hi);
  // An insertion at the right edge would otherwise land after the
  // invisible reference. A new suffix before unchanged context belongs
  // with the annotated term (e.g. 图2 -> 图20).
  if(after.length>before.length && after.startsWith(before.slice(0,hi)) && after.endsWith(tail)) {
    const added=after.slice(hi,after.length-tail.length);
    if(!/[\s，。！？；：,.!?;:]/.test(added)) return [lo,hi+added.length];
  }
  if(after.includes(word) || typeof Intl==="undefined" || !Intl.Segmenter) return null;
  const delta=editPlan(before,after);
  if(!delta || delta.to<=lo || delta.from>=hi ||
     (delta.from>=lo && delta.to<=hi) || !delta.insert) return null;
  const start=Math.min(lo,delta.from), stop=Math.max(hi,delta.to);
  const a=before.slice(start,stop), b=after.slice(start,after.length-(before.length-stop));
  if(a.length*b.length>250000) throw new Error("large rewrite around a comment; edit the annotated phrase separately");
  const segmenter=new Intl.Segmenter(undefined,{granularity:"grapheme"});
  const parts=t=>Array.from(segmenter.segment(t),x=>x.segment);
  const x=parts(a), y=parts(b), m=x.length, n=y.length;
  const common=new Set(x);
  if(m!==n && !y.some(ch=>common.has(ch))) return null;
  const edges=v=>{const out=[0];for(const part of v) out.push(out[out.length-1]+part.length);return out;};
  const X=edges(x), Y=edges(y), left=X.indexOf(lo-start), right=X.indexOf(hi-start);
  if(left<0 || right<0) return null;
  const d=Array.from({length:m+1},()=>new Uint32Array(n+1));
  for(let i=0;i<=m;i++) d[i][0]=i;
  for(let j=0;j<=n;j++) d[0][j]=j;
  for(let i=1;i<=m;i++) for(let j=1;j<=n;j++)
    d[i][j]=Math.min(d[i-1][j-1]+Number(x[i-1]!==y[j-1]),d[i-1][j]+1,d[i][j-1]+1);
  let i=m,j=n,first=n,last=0;
  while(i>0) {
    if(j && d[i][j]===d[i-1][j-1]+Number(x[i-1]!==y[j-1])) {
      if(i>left && i<=right) {first=j-1;last=Math.max(last,j);}
      i--; j--;
    } else if(d[i][j]===d[i-1][j]+1) i--;
    else j--;
  }
  // When no text aligns to the annotated region, do not turn a short
  // replacement shared with its context into an accidental deletion.
  if(last<=first) return null;
  return [lo===start ? start : start+Y[first],hi===stop ? start+b.length : start+Y[last]];
}
// Footnotes and some objects use control characters. Inline pictures also require position checks.
const marks = (s) => (s.match(/[\x00-\x08\x0e-\x1f\ufffc]/g) || []).join("");
// "图1 标题", "表 2-标题", "Figure 3. Title" -> label, typed number, title.
function parseCaption(text) {
  const m = /^\s*(图|表|公式|Figure|Fig\.|Table|Equation|Eq\.)\s*(\d+)(?=$|[\s.．:：、\-—])[\s.．:：、\-—]*(.*)$/i.exec(text);
  return m && { label: m[1], number: Number(m[2]), title: m[3], numberAt: m[0].search(/\d/), numberLength: m[2].length };
}
// An equation shows up as its letters separated by \r; people and models see it without them.
const shown = (s) => s.replace(/\r/g, "");
// Flat OPC: the single-file form of a Word document that Range.InsertXML accepts.
const wordXml = (body) => '<?xml version="1.0" standalone="yes"?><pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage"><pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml"><pkg:xmlData><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships></pkg:xmlData></pkg:part><pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"><pkg:xmlData><w:document xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>' + body + '</w:body></w:document></pkg:xmlData></pkg:part></pkg:package>';
const STYLES = { normal: -1, heading1: -2, heading2: -3, heading3: -4, heading4: -5, caption: -35, title: -63, subtitle: -75 };
const PAPER = { A3: [29.7, 42], A4: [21, 29.7], A5: [14.8, 21], B5: [17.6, 25], "16K": [18.4, 26], Letter: [21.59, 27.94], Legal: [21.59, 35.56] };
const HIGHLIGHT = { none: 0, yellow: 7, green: 4, cyan: 3, pink: 5, red: 6, gray: 16 };
const ALIGN = { left: 0, center: 1, right: 2, justify: 3 };

if (typeof module !== "undefined") Object.assign(module.exports, { visibleMap, editPlan, alignTerm, marks, parseCaption });
else (function () {
  const { app, fail, pick, start } = window.wpsLive, target = (name) => pick(app().Documents, name);

  function deletions(d) {
    const out = [], rs = d.Revisions;
    for (let i = 1; i <= rs.Count; i++) { const r = rs.Item(i); if (r.Type === 2) out.push([r.Range.Start, r.Range.End]); }
    return out;
  }
  function anchors(d) {
    const out = [], cs = d.Comments;
    for (let i = 1; i <= cs.Count; i++) out.push(cs.Item(i).Reference.Start);
    return out;
  }
  function para(d, i) {
    const n = d.Paragraphs.Count;
    if (!Number.isInteger(i) || i < 1 || i > n) fail("paragraph " + i + " is outside 1.." + n);
    return d.Paragraphs.Item(i);
  }
  const mapOf = (d, p, dels, marks) => { const r = p.Range; return visibleMap(r.Text, r.Start, r.End, dels || deletions(d), marks || anchors(d)); };
  function guarded(d, a) {
    const p = para(d, a.paragraph), m = mapOf(d, p), text = shown(m ? m.text : p.Range.Text.replace(/[\r\x07]+$/, ""));
    if (!matchesExpected(text, a.expect)) fail("paragraph " + a.paragraph + " no longer matches `expect`; it now reads: " + text.slice(0, 120));
    return { p, m, text };
  }
  // A picture can be reported as a literal slash in Range.Text. Only WPS
  // object coordinates distinguish the picture from punctuation.
  function protectedObjects(d) {
    const out = [];
    function keep(r, kind) {
      if (!r || !Number.isInteger(r.Start) || !Number.isInteger(r.End) || r.End < r.Start)
        fail("cannot safely locate " + kind);
      if (r.End > r.Start) out.push([r.Start, r.End]);
    }
    const shapes = d.InlineShapes;
    for (let i=1, n=shapes.Count; i<=n; i++) keep(shapes.Item(i).Range, "inline object");
    return out;
  }
  // Scope is editable text. Reference is an invisible, one-position anchor.
  // Never send a delete that includes the anchor, even with tracking enabled.
  function commentRanges(d) {
    const out=[], cs=d.Comments;
    for(let i=1,n=cs.Count;i<=n;i++) {
      const c=cs.Item(i), s=c.Scope, ref=c.Reference.Start;
      if(!s || !Number.isInteger(s.Start) || !Number.isInteger(s.End) || s.End<s.Start || !Number.isInteger(ref))
        fail("cannot locate comment "+i+" safely");
      out.push({start:s.Start,end:s.End,ref,body:c.Range.Text,highlighted:!!plain(s)});
    }
    return out;
  }
  const refGaps=(refs,start,end)=>refs.filter(p=>p>=start && p<end).length;
  function erasedScopes(d,comments,jobs) {
    const erased=new Set();
    if(!comments.length || !jobs.some(j=>j.start<j.end)) return erased;
    // Test the union of all removals, including replace-all, before any write.
    const holes=[...jobs.filter(j=>j.start<j.end).map(j=>[j.start,j.end]),
      ...comments.map(c=>[c.ref,c.ref+1]),...deletions(d)].sort((a,b)=>a[0]-b[0]);
    for(const c of comments) {
      if(!c.highlighted || c.start===c.end || !jobs.some(j=>j.start<j.end && j.start<c.end && j.end>c.start)) continue;
      let at=c.start;
      const hasText=(lo,hi)=>lo<hi && /[^\r\x07]/.test(d.Range(lo,hi).Text || "");
      for(const [lo,hi] of holes) {
        if(lo>=c.end) break;
        if(hi<=at) continue;
        if(hasText(at,lo)) break;
        at=Math.max(at,hi);
      }
      if(!hasText(at,c.end)) erased.add(c);
    }
    return erased;
  }
  // Plan minimal changes *between* anchors. Never turn a footnote, drawing
  // or comment into the character shown in its place.
  function rewrite(d, m, text, track, comments=commentRanges(d), spans=protectedObjects(d)) {
    if (m.text === text) return [];
    if (marks(text) !== marks(m.text) || m.text.includes("\r"))
      fail("retain the original object marks, or edit only the surrounding text");
    const refs=comments.map(c=>c.ref);
    const mask = m.pos.map((p,i) => !!marks(m.text[i]) || spans.some(([lo,hi]) => lo<=p && p<hi));
    // Prefer to retain unchanged annotated text between two edits. These
    // are optional split points, never a requirement on the new paragraph.
    const boundary=p=>{
      let lo=0, hi=m.pos.length;
      while(lo<hi) {
        const mid=(lo+hi)>>1;
        if(m.pos[mid]<p) lo=mid+1; else hi=mid;
      }
      return lo;
    };
    const stable=[];
    for(const c of comments) {
      const i=boundary(c.start), j=boundary(c.end);
      if(i===j) continue;
      const str=m.text.slice(i,j), k=text.indexOf(str);
      if(k>=0 && text.lastIndexOf(str)===k && m.text.indexOf(str)===i && m.text.lastIndexOf(str)===i)
        stable.push({i,j,k});
    }
    stable.sort((a,b)=>a.i-b.i || b.j-a.j);
    const jobs = [];
    let old=0, next=0;
    function plan(stop, until, whole=false) {
      const e=whole ? {from:0,to:stop-old,insert:text.slice(next,until)} : editPlan(m.text.slice(old,stop),text.slice(next,until));
      if (!e) return;
      let a=old+e.from, b=old+e.to;
      // A common first/last character can be just part of a rewritten
      // term. Include that fragment when sharing replacement text across
      // multiple notes ("图片和说明" -> "图表题注"). Keep context outside.
      if(track!==false && comments.length>1 && a<b && e.insert) {
        const changed=comments.filter(c=>c.highlighted && c.start<=m.pos[b-1] && c.end>m.pos[a]);
        if(changed.length>1) {
          for(const c of changed) {
            a=Math.min(a,Math.max(old,boundary(c.start)));
            b=Math.max(b,Math.min(stop,boundary(c.end)));
          }
          e.insert=text.slice(next+a-old,until-(stop-b));
        }
      }
      const start = a < m.pos.length ? m.pos[a] : a ? m.pos[a-1]+1 : m.start;
      const end = b>a ? m.pos[b-1]+1 : start;
      if (end-start-refGaps(refs,start,end)!==b-a || spans.some(([lo,hi]) => start<hi && end>lo))
        fail("edit crosses a revision or protected object; edit smaller text ranges");
      jobs.push({start,end,insert:e.insert});
    }
    function part(stop,until) {
      const from=old, dest=next, first=jobs.length;
      if(track!==false && stop>old) {
        const notes=comments.filter(c=>c.highlighted && c.start<=m.pos[stop-1] && c.end>m.pos[old]);
        if(notes.length===1) {
          const c=notes[0], i=boundary(c.start), j=boundary(c.end);
          if(i>=old && j<=stop && c.start===m.pos[i] && c.end===m.pos[j-1]+1) {
            const aligned=alignTerm(m.text.slice(old,stop),text.slice(next,until),i-old,j-old);
            if(aligned) {
              plan(i,dest+aligned[0]);
              old=i; next=dest+aligned[0];
              plan(j,dest+aligned[1],true);
              old=j; next=dest+aligned[1];
              plan(stop,until);
              return;
            }
          }
        }
      }
      for(const {i,j,k} of stable) {
        if(i<old || j>stop || k<next || k+j-i>until) continue;
        plan(i,k);
        old=j; next=k+j-i;
      }
      plan(stop,until);
      // A repeated word can move to the other end of the replacement.
      // Do not use that match as a split if it turns another annotated
      // replacement into a pure deletion. Never cross a protected object.
      if(old!==from && jobs.slice(first).some(job=>!job.insert &&
          comments.some(c=>c.highlighted && job.start<=c.start && c.end<=job.end)) &&
          editPlan(m.text.slice(from,stop),text.slice(dest,until))?.insert) {
        jobs.length=first;
        old=from; next=dest;
        plan(stop,until);
      }
    }
    for (let i=0;i<mask.length;) {
      if (!mask[i]) { i++; continue; }
      let j=i+1;
      while (mask[j]) j++;
      const anchor=m.text.slice(i,j), pos=text.indexOf(anchor,next);
      // Several identical marks are fine if all occurrences keep their order.
      const count = s => s.split(anchor).length-1;
      if (pos<0 || count(m.text)!==count(text))
        fail("the edit changes a protected picture or footnote; edit surrounding text only");
      const ordinal=count(m.text.slice(0,i));
      let k=-1;
      for(let z=0;z<=ordinal;z++) k=text.indexOf(anchor,z===0?0:k+anchor.length);
      if (k<next) fail("ambiguous protected object order");
      part(i,k); old=j; next=k+anchor.length; i=j;
    }
    part(m.text.length,text.length);
    return jobs.reverse();
  }
  // Use the rightmost common position for overlapping comments. On Mac
  // assigning Text to a collapsed Range at Scope.End expands the scope;
  // InsertAfter leaves the new text outside, notably for a single letter.
  function insertions(job, comments, erased) {
    const {start,end,insert}=job;
    if(!insert) return [];
    const touched=comments.filter(c=>c.highlighted && c.start<end && c.end>start);
    if(!touched.length) return [{at:end,text:insert}];
    const required=touched.filter(c=>erased.has(c));
    const targets=required.length ? required : touched.slice(0,1);
    const points=[];
    for(const c of targets.sort((a,b)=>a.end-b.end)) {
      const at=Math.min(c.end,end);
      if(!points.length || c.start>=points[points.length-1]) points.push(at);
    }
    if(points.length===1) return [{at:points[0],text:insert,expand:true}];
    // Do not split a surrogate, a combining sequence or a family emoji.
    if(typeof Intl==="undefined" || typeof Intl.Segmenter!=="function") fail("this WPS version needs one annotated phrase per replacement");
    const units=Array.from(new Intl.Segmenter(undefined,{granularity:"grapheme"}).segment(insert),x=>x.segment);
    if(units.length<points.length) fail("too few characters to keep all comment highlights; edit each annotated phrase separately");
    return points.map((at,i)=>({at,expand:true,text:units.slice(
      Math.round(i*units.length/points.length),Math.round((i+1)*units.length/points.length)).join("")}));
  }
  function sameComments(before,after) {
    const signature=list=>JSON.stringify(list.map(c=>c.body).sort());
    return signature(before)===signature(after);
  }
  function verifyAnnotationEdit(d,notes) {
    const after=commentRanges(d);
    if(!sameComments(notes,after) || after.filter(c=>c.highlighted).length<notes.filter(c=>c.highlighted).length)
      fail("comment changed during conversion; inspect the modified document before saving");
  }
  function revisionKey(r) {
    const span=r.Range;
    return JSON.stringify([r.Type,span.Start,span.End,r.Author,span.Text]);
  }
  function runEdits(d,jobs,track) {
    const comments=commentRanges(d), refs=[...new Set(comments.map(c=>c.ref))];
    const erased=erasedScopes(d,comments,jobs);
    if(track===false && erased.size) fail("untracked edit would remove an entire comment scope; enable tracked changes");
    // Plan all edits before the first write, including replace-all. Move
    // right to left so neither tracked nor physical deletions shift a target.
    const plans=jobs.map(job=>{
      const events=refs.filter(at=>job.start<=at && at<job.end).map(at=>({at,ref:true}));
      events.push(...insertions(job,comments,erased));
      events.sort((a,b)=>b.at-a.at || Number(!!b.ref)-Number(!!a.ref));
      return {...job,events};
    });
    const counts=()=>[d.InlineShapes.Count,d.Footnotes?.Count].join(",");
    const before=counts();
    for (const {start,end,events} of plans) {
      let right=end;
      for (const {at,ref,expand,text} of events) {
        const lo=at+(ref?1:0);
        if(lo<right) d.Range(lo,right).Delete();
        if(expand) d.Range(at,at).Text=text;
        else if(!ref) d.Range(at,at).InsertAfter(text);
        right=at;
      }
      if(start<right) d.Range(start,right).Delete();
    }
    if (before!==counts()) fail("object counts changed unexpectedly; inspect the current revision before saving");
    const after=commentRanges(d);
    if(!sameComments(comments,after)) fail("comments changed unexpectedly; inspect the document before saving");
    if(!comments.length) return {};
    const lost=after.flatMap((c,i)=>!c.highlighted && comments[i].highlighted ? [i+1] : []);
    const result={commentsPreserved:after.length,newlyUnhighlighted:lost.length};
    if(lost.length) {
      if(lost.some(i=>jobs.some(j=>j.insert && j.start<comments[i-1].end && j.end>comments[i-1].start)))
        fail("a replacement lost a comment highlight; inspect the revision before saving");
      result.commentsWithoutText=lost;
      result.notice="The annotated text was deleted. Comments remain at the deletion, without a visible text range. Reject the deletion to restore the original highlight.";
    }
    return result;
  }
  function tracked(d, a, fn) {
    if (d.ReadOnly) fail("document is read-only");
    const before = d.TrackRevisions; d.TrackRevisions = a.track !== false;
    try {
      if (!!d.TrackRevisions !== (a.track!==false)) fail("WPS refused the requested tracking mode");
      return fn();
    } finally { d.TrackRevisions = before; }
  }
  const styleArg = (s) => (Object.prototype.hasOwnProperty.call(STYLES, s) ? STYLES[s] : s);
  const oneLine = (s) => { s = String(s); if (/[\r\n]/.test(s)) fail("text must be a single paragraph"); return s; };
  // Adds an empty paragraph after index `after` ("end" for the end) and returns its index.
  function slot(d, after) {
    const n = d.Paragraphs.Count;
    if (after === undefined || after === "end") {
      const last = para(d, n), m = mapOf(d, last);
      if (m && !m.text && !m.deleted && last.Range.End - last.Range.Start === 1 && !last.Range.Information(12)) return n;
      d.Content.InsertParagraphAfter(); return d.Paragraphs.Count;
    }
    if (after === 0) { d.Range(0, 0).InsertBefore("\r"); return 1; }
    para(d, after).Range.InsertParagraphAfter(); return after + 1;
  }
  function fieldBounds(f) {
    const code=f.Code, result=f.Result;
    // XE and other hidden fields have no display result.
    const lo=code.Start-1, hi=(result || code).End+1;
    if(!Number.isInteger(lo) || !Number.isInteger(hi) || lo>=hi) fail("cannot determine field boundaries safely");
    return [lo,hi];
  }
  // A native Range.Find can terminate WPS (Mac 12.1.25201). Match only plain
  // text, outside field codes/results and equations, before starting any edit.
  function find(d, a) {
    const text = a.find;
    if (typeof text !== "string" || !text || text.length > 200 || /[\r\n\x07]/.test(text) || marks(text))
      fail("find must be 1-200 characters of plain text in one paragraph");
    const dels = deletions(d), refs = anchors(d), hits = [];
    const first = a.paragraph === undefined ? 1 : a.paragraph;
    const last = a.paragraph === undefined ? d.Paragraphs.Count : a.paragraph;
    if (a.paragraph !== undefined) para(d, first);
    // A field can span paragraphs (e.g. a TOC). Protect its full extent even
    // when the current paragraph contains just part of the displayed result.
    const protectedSpans = protectedObjects(d);
    const fields = d.Fields, equations = d.OMaths;
    for (let i = 1, n = fields.Count; i <= n; i++) {
      protectedSpans.push(fieldBounds(fields.Item(i)));
    }
    for (let i = 1, n = equations.Count; i <= n; i++) {
      const r = equations.Item(i).Range;
      protectedSpans.push([r.Start, r.End]);
    }
    protectedSpans.sort((a, b) => a[0] - b[0]);
    function scan(r, index) {
      const raw = r.Text || "";
      if (!raw.includes(text) && !dels.length) return;
      const m = visibleMap(raw, r.Start, r.End, dels, refs);
      if (!m) {
        if (raw.includes(text)) fail("cannot map text safely in paragraph " + index);
        return;
      }
      for (let at = m.text.indexOf(text); at !== -1; at = m.text.indexOf(text, at + text.length)) {
        const start = m.pos[at], end = m.pos[at + text.length - 1] + 1;
        if (end - start !== text.length + (a.replace!==undefined ? refGaps(refs,start,end) : 0) || d.Range(start, end).Text !== text)
          fail("match crosses a revision or object, or changed in paragraph " + index);
        if (hits.length >= 500) fail("more than 500 matches; limit the search to a paragraph or use longer text");
        hits.push([start, end]);
      }
    }
    let next = 0, protectedMatch = false;
    for (let i = first; i <= last; i++) {
      const r = d.Paragraphs.Item(i).Range, start = r.Start, end = r.End;
      let at = start;
      while (next < protectedSpans.length && protectedSpans[next][1] <= start) next++;
      for (let k = next; k < protectedSpans.length && protectedSpans[k][0] < end; k++) {
        const [lo, hi] = protectedSpans[k];
        if (at < lo) scan(d.Range(at, lo), i);
        at = Math.max(at, hi);
      }
      if (at < end) scan(at === start ? r : d.Range(at, end), i);
      if (!hits.length && at !== start && (r.Text || "").includes(text)) protectedMatch = true;
    }
    if (!hits.length && protectedMatch)
      fail("text is in or crosses a protected field (citation, hyperlink, index), picture or equation; edit the source, not its displayed text");
    return hits;
  }
  // `x` is a Range or a Style: both expose Font and ParagraphFormat.
  function applyFormat(x, a) {
    const f = x.Font, pf = x.ParagraphFormat, on = (v) => (v ? -1 : 0);
    if (a.font) { f.NameAscii = a.font; f.NameOther = a.font; }
    if (a.fontEastAsia) f.NameFarEast = a.fontEastAsia;
    if (a.size) f.Size = a.size;
    if (a.bold !== undefined) f.Bold = on(a.bold);
    if (a.italic !== undefined) f.Italic = on(a.italic);
    if (a.underline !== undefined) f.Underline = a.underline ? 1 : 0;
    if (a.strikethrough !== undefined) f.StrikeThrough = on(a.strikethrough);
    if (a.superscript !== undefined) f.Superscript = on(a.superscript);
    if (a.subscript !== undefined) f.Subscript = on(a.subscript);
    if (a.color) f.Color = bgr(a.color);
    if (a.highlight) x.HighlightColorIndex = HIGHLIGHT[a.highlight];
    if (a.align) pf.Alignment = ALIGN[a.align];
    // Character-unit indents win over point indents, so clear one before setting the other.
    if (a.firstLineChars !== undefined) { pf.CharacterUnitFirstLineIndent = 0; pf.FirstLineIndent = 0; if (a.firstLineChars) pf.CharacterUnitFirstLineIndent = a.firstLineChars; }
    if (a.leftIndentCm !== undefined) { pf.CharacterUnitLeftIndent = 0; pf.LeftIndent = a.leftIndentCm * CM; }
    if (a.rightIndentCm !== undefined) { pf.CharacterUnitRightIndent = 0; pf.RightIndent = a.rightIndentCm * CM; }
    if (a.hangingCm !== undefined) { pf.CharacterUnitFirstLineIndent = 0; pf.FirstLineIndent = -a.hangingCm * CM; }
    if (a.lineSpacing) { pf.LineSpacingRule = 5; pf.LineSpacing = 12 * a.lineSpacing; }
    if (a.lineSpacingPt) { pf.LineSpacingRule = 4; pf.LineSpacing = a.lineSpacingPt; }
    if (a.spaceBefore !== undefined) { pf.LineUnitBefore = 0; pf.SpaceBefore = a.spaceBefore; }
    if (a.spaceAfter !== undefined) { pf.LineUnitAfter = 0; pf.SpaceAfter = a.spaceAfter; }
    if (a.keepWithNext !== undefined) pf.KeepWithNext = on(a.keepWithNext);
    if (a.pageBreakBefore !== undefined) pf.PageBreakBefore = on(a.pageBreakBefore);
  }
  const num = (v) => (v === 9999999 || v === -9999999 ? "mixed" : Math.round(v * 100) / 100);
  const flag = (v) => (v === 9999999 ? "mixed" : !!v);
  function readFormat(x) {
    const f = x.Font, pf = x.ParagraphFormat, rule = pf.LineSpacingRule;
    return {
      font: f.NameAscii || "mixed", fontEastAsia: f.NameFarEast || "mixed", size: num(f.Size), bold: flag(f.Bold), italic: flag(f.Italic), underline: flag(f.Underline), color: hex(f.Color),
      align: Object.keys(ALIGN).find((k) => ALIGN[k] === pf.Alignment) || "mixed", firstLineChars: num(pf.CharacterUnitFirstLineIndent), firstLineCm: pf.CharacterUnitFirstLineIndent ? undefined : num(pf.FirstLineIndent / CM), leftIndentCm: num(pf.LeftIndent / CM), rightIndentCm: num(pf.RightIndent / CM),
      lineSpacing: rule === 3 || rule === 4 ? pf.LineSpacing + "pt" : num(pf.LineSpacing / 12), spaceBefore: num(pf.SpaceBefore), spaceAfter: num(pf.SpaceAfter), keepWithNext: flag(pf.KeepWithNext), pageBreakBefore: flag(pf.PageBreakBefore),
    };
  }
  function sections(d, a) {
    const n = d.Sections.Count;
    if (a.section) return a.section <= n ? [a.section] : fail("no section " + a.section + "; the document has " + n);
    return Array.from({ length: n }, (_, i) => i + 1);
  }
  const cm = (v) => round(v / CM, 2);
  function readPage(d, i) {
    const ps = d.Sections.Item(i).PageSetup;
    return { section: i, widthCm: cm(ps.PageWidth), heightCm: cm(ps.PageHeight), orientation: ps.Orientation === 1 ? "landscape" : "portrait", topCm: cm(ps.TopMargin), bottomCm: cm(ps.BottomMargin), leftCm: cm(ps.LeftMargin), rightCm: cm(ps.RightMargin), gutterCm: cm(ps.Gutter), headerCm: cm(ps.HeaderDistance), footerCm: cm(ps.FooterDistance), columns: ps.TextColumns.Count };
  }
  const plain = (r) => String(r.Text || "").replace(/[\r\x07]+$/, "");
  const writable = (d) => (d.ReadOnly ? fail("document is read-only") : d);
  const table = (d, i) => (i >= 1 && i <= d.Tables.Count ? d.Tables.Item(i) : fail("no table " + i));

  const LABEL = /^(图|表|公式|Figure|Fig\.|Table|Equation|Eq\.)$/i, MARK = "wl_";
  const code = (f) => String(f.Code.Text).trim();
  // Bookmarks stretch when text is inserted at their edge, so the exact "label number" span is
  // always derived from the number field inside the bookmark.
  function numberFields(d) {
    const out = [];
    for (let i = 1; i <= d.Fields.Count; i++) {
      const f = d.Fields.Item(i); if (!/^SEQ\s/i.test(code(f))) continue;
      const start = f.Code.Start - 1, head = d.Range(f.Result.Paragraphs.Item(1).Range.Start, start), m = /(\S+)\s*$/.exec(head.Text || "");
      let labelStart = start; // step back over the label; tracked deletions take a position but have no text
      for (let need = m ? m[0].length : 0; need > 0 && labelStart > head.Start;) { labelStart--; if (d.Range(labelStart, labelStart + 1).Text) need--; }
      const o = { start, end: f.Result.End + 1, labelStart, text: (m ? m[0] : "") + plain(f.Result) }, close = d.Range(o.end, o.end + 1).Text;
      if (/[(（]$/.test(o.text.slice(0, -plain(f.Result).length)) && /^[)）]$/.test(close)) { o.labelStart = start - 1; o.end++; o.text = head.Text.slice(-1) + plain(f.Result) + close; } // equation number: (1)
      out.push(o);
    }
    return out;
  }
  function captionText(r) { // for a numbered equation, the equation beside the number
    const own = plain(r.Paragraphs.Item(1).Range); if (!/^[(（]\d+[)）]$/.test(own) || !r.Information(12)) return own;
    return shown(plain(r.Tables.Item(1).Range.Cells.Item(2).Range));
  }
  function captions(d) {
    const seq = numberFields(d), out = [];
    for (let i = 1; i <= d.Bookmarks.Count; i++) {
      const b = d.Bookmarks.Item(i); if (!b.Name.startsWith(MARK)) continue;
      const f = seq.filter((x) => x.start >= b.Range.Start && x.start < b.Range.End).pop(); if (!f) continue;
      out.push({ target: b.Name, number: f.text, caption: captionText(d.Range(f.start, f.start)).slice(0, 120), span: [f.labelStart, f.end], exact: b.Range.Start === f.labelStart && b.Range.End === f.end });
    }
    return out.sort((x, y) => x.span[0] - y.span[0]);
  }
  const listed = (d) => captions(d).map(({ target: t, number, caption }) => ({ target: t, number, caption }));
  const anchor = (d) => { for (const c of captions(d)) if (!c.exact) d.Bookmarks.Add(c.target, d.Range(c.span[0], c.span[1])); };
  // Puts a self-updating number at a position and names "label number" so text can refer to it.
  function numberAt(d, labelStart, at, label) {
    anchor(d);
    const f = d.Fields.Add(d.Range(at, at), -1, "SEQ " + label.replace(/\.$/, "") + " \\* ARABIC", false); f.Update();
    let k = 1; while (d.Bookmarks.Exists(MARK + k)) k++;
    d.Bookmarks.Add(MARK + k, d.Range(labelStart, f.Result.End + 1));
    return MARK + k;
  }
  // Captions first, then the references that copy them.
  function refreshNumbers(d) {
    anchor(d);
    const seen = { captions: 0, references: 0, broken: [] };
    for (const [kind, re] of [["captions", /^SEQ\s/i], ["references", /^(REF|PAGEREF)\s/i]])
      for (let i = 1; i <= d.Fields.Count; i++) {
        const f = d.Fields.Item(i), c = code(f); if (!re.test(c)) continue;
        const name = c.split(/\s+/)[1];
        if (kind === "references" && !d.Bookmarks.Exists(name)) { seen.broken.push(plain(f.Result) + " -> " + name); continue; }
        f.Update(); seen[kind]++;
      }
    anchor(d); return seen;
  }
  function borders(t, look) {
    const line = (b, w) => { b.LineStyle = 1; b.LineWidth = w; };
    if (look === "grid") { t.Borders.Enable = 1; return; }
    t.Borders.Enable = 0; line(t.Borders.Item(-1), 12); line(t.Borders.Item(-3), 12); line(t.Rows.Item(1).Borders.Item(-3), 6);
  }

  // Read only the text inside each comment. The main story hides tracked
  // deletions, while Revision.Range.Text contains the deleted text itself.
  function comparison(d) {
    const revisions=[];
    for(let i=1,n=d.Revisions.Count;i<=n;i++) {
      const r=d.Revisions.Item(i), type=r.Type;
      if(type!==1 && type!==2) continue;
      const span=r.Range;
      revisions.push({i,type,start:span.Start,end:span.End,text:type===2 ? span.Text||"" : ""});
    }
    revisions.sort((a,b)=>a.start-b.start);
    const notes=[];
    for(let i=1,n=d.Comments.Count;i<=n;i++) {
      const c=d.Comments.Item(i), scope=c.Scope, start=scope.Start, end=scope.End;
      const current=shown(plain(scope)), changes=revisions.filter(r=>r.start<end && r.end>start);
      let at=start, original="", exact=true;
      for(const r of changes) {
        const lo=Math.max(start,r.start), hi=Math.min(end,r.end);
        if(lo<at) { exact=false;break; }
        if(at<lo) original+=d.Range(at,lo).Text || "";
        if(r.type===2) {
          if(lo===r.start && hi===r.end) original+=r.text;
          else if(r.end-r.start===r.text.length) original+=r.text.slice(lo-r.start,hi-r.start);
          else { exact=false;break; }
        }
        at=hi;
      }
      if(changes.length && exact && at<end) original+=d.Range(at,end).Text || "";
      notes.push({i,body:plain(c.Range),current,changes:changes.map(r=>r.i),
        original:!changes.length ? current : exact ? shown(plain({Text:original})) : null});
    }
    return {notes,totalRevisions:d.Revisions.Count};
  }

  const OPS = {
    info() {
      const docs = app().Documents, out = [];
      for (let i = 1; i <= docs.Count; i++) { const d = docs.Item(i); out.push({ name: d.Name, fullName: d.FullName, saved: !!d.Saved, readOnly: !!d.ReadOnly, tracking: !!d.TrackRevisions, paragraphs: d.Paragraphs.Count, tables: d.Tables.Count, revisions: d.Revisions.Count, comments: d.Comments.Count }); }
      return { build: app().Build, documents: out };
    },
    read(a) {
      const d = target(a.document), n = d.Paragraphs.Count, from = a.start || 1, to = a.headingsOnly ? n : Math.min(n, from + (a.count || 60) - 1), dels = deletions(d), marks = anchors(d), out = [];
      for (let i = from; i <= to; i++) {
        const p = d.Paragraphs.Item(i), m = mapOf(d, p, dels, marks), level = p.OutlineLevel;
        if (a.headingsOnly && level > 9) continue;
        const o = { i, style: p.Style && p.Style.NameLocal, text: shown(m ? m.text : p.Range.Text.replace(/[\r\x07]+$/, "")) };
        if (m && m.text.includes("\r")) o.hasEquation = true;
        if (level <= 9) o.level = level;
        if (!m) o.hasFields = true; else if (m.deleted) o.deleted = true;
        if (p.Range.Information(12)) o.inTable = true;
        out.push(o);
      }
      return { total: n, next: to < n ? to + 1 : null, paragraphs: out };
    },
    insert(a) {
      const d = target(a.document);
      for (const it of a.items) {
        oneLine(it.text);
        if (it.style && !d.Styles.Item(styleArg(it.style))) fail("unknown style "+it.style);
      }
      if (a.after && a.after!=="end") para(d,a.after);
      return tracked(d, a, () => {
        let at = a.after; const made = [];
        for (const it of a.items) {
          try {
            const text = oneLine(it.text), i = slot(d, at), p = para(d, i);
            if (it.style) p.Style = styleArg(it.style);
            else if (p.OutlineLevel <= 9) p.Style = STYLES.normal;
            d.Range(p.Range.Start, p.Range.Start).InsertAfter(text);
            made.push(i); at = i;
          } catch(e) {
            fail("completed paragraphs ["+made.join(",")+"]; inspect the current paragraph before retrying: "+e.message);
          }
        }
        return { inserted: made };
      });
    },
    replace_paragraph(a) {
      const d = target(a.document), text = oneLine(a.text), g = guarded(d, a);
      if (!g.m) fail("this paragraph contains fields (citations, cross-references); use replace_text so they are kept");
      if (g.m.text.includes("\r")) fail("this paragraph contains an equation; use replace_text so it is kept");
      if (marks(g.m.text) !== marks(text)) fail("this paragraph holds footnote marks or pictures (control characters such as \\u0002 in the text); keep them in the new text or use replace_text");
      const jobs = rewrite(d,g.m,text,a.track);
      if (!jobs.length) return {changed:false};
      return tracked(d, a, () => {
        const review=runEdits(d,jobs,a.track);
        const now = mapOf(d, para(d, a.paragraph));
        return { ...review, changed: true, text: now && now.text, verified: !!now && now.text === text };
      });
    },
    replace_text(a) {
      const d = target(a.document), text = oneLine(a.replace), hits = find(d, a);
      if (marks(text)) fail("replacement must be plain text");
      if (!hits.length) fail("text not found");
      if (hits.length > 1 && !a.all) fail(hits.length + " matches; pass all=true, a paragraph, or longer text");
      if(text===a.find) return {replaced:0};
      return tracked(d, a, () => {
        // A longer search string may just provide context for a shorter edit.
        // Keep surviving annotated text instead of deleting then recreating it.
        const comments=commentRanges(d), refs=comments.map(c=>c.ref);
        const jobs=hits.reverse().flatMap(([start,end])=>{
          const touched=comments.filter(c=>c.highlighted && c.start<end && c.end>start);
          // A whole annotated term may expand, e.g. "表" -> "表格".
          // A longer query often includes context that must not become part
          // of the comment. Trim unchanged context in both tracking modes.
          if(!touched.length || (a.track!==false && touched.every(c=>c.start===start && c.end===end)))
            return [{start,end,insert:text}];
          const m=visibleMap(a.find,start,end,[],refs);
          if(!m || m.text!==a.find) fail("cannot map the matched text safely");
          // find already excluded pictures and other inline objects.
          return rewrite(d,m,text,a.track,comments,[]);
        });
        const review=runEdits(d,jobs,a.track);
        return { ...review, replaced: hits.length };
      });
    },
    delete_paragraph(a) {
      const d=target(a.document), g=guarded(d,a), r=g.p.Range, start=r.Start, end=r.End;
      const overlaps=([lo,hi])=>lo<end && hi>start;
      if(marks(g.text) || g.m?.text.includes("\r") || protectedObjects(d).some(overlaps) || r.Information(12))
        fail("paragraph contains protected objects or is inside a table");
      for(let i=1,n=d.OMaths.Count;i<=n;i++) {
        const equation=d.OMaths.Item(i).Range;
        if(overlaps([equation.Start,equation.End])) fail("paragraph contains an equation");
      }
      let hasField=false;
      for(let i=1,n=d.Fields.Count;i<=n;i++) {
        const [lo,hi]=fieldBounds(d.Fields.Item(i));
        if(!overlaps([lo,hi])) continue;
        if(a.track===false || lo<start || hi>end) fail("cannot remove a partial or untracked field");
        hasField=true;
      }
      if(!g.m && !hasField) fail("cannot map paragraph safely");
      return tracked(d,a,()=>{
        const review=runEdits(d,[{start,end,insert:""}],a.track);
        return {...review,deleted:a.paragraph};
      });
    },
    set_style(a) {
      const d = target(a.document);
      for (const i of a.paragraphs) para(d,i);
      return tracked(d,a,()=>{
        const completed=[];
        for(const i of a.paragraphs) {
          try { para(d,i).Style=styleArg(a.style); completed.push(i); }
          catch(e) { fail("completed styles ["+completed.join(",")+"]; inspect paragraph "+i+" before retrying: "+e.message); }
        }
        return {styles:completed.map(i=>para(d,i).Style.NameLocal)};
      });
    },
    format(a) {
      const d = target(a.document);
      for (const i of a.paragraphs) para(d,i);
      return tracked(d, a, () => {
        if (a.match) { const h = find(d, { find: a.match, paragraph: a.paragraphs[0] }); if (h.length !== 1) fail("match found " + h.length + " times; need exactly one"); applyFormat(d.Range(h[0][0], h[0][1]), a); }
        else for (const i of a.paragraphs) applyFormat(para(d, i).Range, a);
        return { formatted: a.match || a.paragraphs };
      });
    },
    insert_table(a) {
      const d = target(a.document), rows = a.rows, cols = Math.max(...rows.map((r) => r.length));
      return tracked(d, a, () => {
        const i = slot(d, a.after), p = para(d, i); p.Style = STYLES.normal;
        const start = p.Range.Start, t = d.Tables.Add(d.Range(start, start), rows.length, cols);
        rows.forEach((r, y) => r.forEach((v, x) => { t.Cell(y + 1, x + 1).Range.Text = String(v); }));
        borders(t, a.look);
        applyFormat(t.Range, { firstLineChars: 0, align: "center", lineSpacing: 1, spaceBefore: 2, spaceAfter: 2 });
        t.Rows.Item(1).Range.Font.Bold = -1; t.Rows.Alignment = 1;
        let index = 0; for (let k = 1; k <= d.Tables.Count; k++) if (d.Tables.Item(k).Range.Start === t.Range.Start) index = k;
        return { table: index, rows: t.Rows.Count, columns: t.Columns.Count };
      });
    },
    read_table(a) {
      const d = target(a.document), cells = table(d, a.table).Range.Cells, out = [], dels = deletions(d), marks = anchors(d);
      for (let i = 1; i <= cells.Count; i++) {
        const c = cells.Item(i), r = c.Range, m = visibleMap(r.Text, r.Start, r.End, dels, marks), y = c.RowIndex - 1;
        (out[y] = out[y] || [])[c.ColumnIndex - 1] = m ? m.text : r.Text.replace(/[\r\x07]+$/, "");
      }
      return { rows: out };
    },
    set_cell(a) {
      const d = target(a.document), c = table(d, a.table).Cell(a.row, a.column), r = c.Range, m = visibleMap(r.Text, r.Start, r.End, deletions(d), anchors(d)), text = oneLine(a.text);
      if (!m) fail("this cell contains fields; use replace_text");
      if (!matchesExpected(m.text, a.expect)) fail("cell no longer matches `expect`; it now reads: " + m.text);
      const jobs = rewrite(d,m,text,a.track);
      if (!jobs.length) return {changed:false};
      return tracked(d,a,()=> {
        const review=runEdits(d,jobs,a.track);
        const now=table(d,a.table).Cell(a.row,a.column).Range;
        const after=visibleMap(now.Text,now.Start,now.End,deletions(d),anchors(d));
        return {...review,changed:true,verified:!!after && after.text===text};
      });
    },
    insert_image(a) {
      const d = target(a.document);
      return tracked(d, a, () => {
        const i = slot(d, a.after), p = para(d, i); p.Style = STYLES.normal; applyFormat(p.Range, { firstLineChars: 0, align: "center", lineSpacing: 1 });
        const s = d.InlineShapes.AddPicture(a.file, false, true, d.Range(p.Range.Start, p.Range.Start));
        if (!s) fail("WPS did not insert the picture");
        const ps = d.PageSetup, max = ps.PageWidth - ps.LeftMargin - ps.RightMargin, w = Math.min(a.widthCm ? a.widthCm * 28.3465 : s.Width, max), h = s.Height * w / s.Width;
        s.LockAspectRatio = 0; s.Width = w; s.Height = h;
        return { paragraph: i, widthPt: s.Width, heightPt: s.Height };
      });
    },
    add_comment(a) {
      const d = target(a.document), g = guarded(d, a); let r = g.p.Range;
      if (a.match) { const h = find(d, { find: a.match, paragraph: a.paragraph }); if (h.length !== 1) fail("match found " + h.length + " times; need exactly one"); r = d.Range(h[0][0], h[0][1]); }
      d.Comments.Add(r, String(a.text)); return { comments: d.Comments.Count };
    },
    list_review(a) {
      const d = target(a.document), cs = [], rs = [], total=d.Revisions.Count;
      if(a.comparison) return comparison(d);
      const start=a.start || 1, n=Math.min(total,start+(a.count || 200)-1);
      for (let i = 1; i <= d.Comments.Count; i++) { const c = d.Comments.Item(i); cs.push({ i, author: c.Author, on: shown(c.Scope.Text || "").slice(0, 80), text: plain(c.Range) }); }
      for (let i = start; i <= n; i++) { const r = d.Revisions.Item(i); rs.push({ i, ...(a.captureKeys ? {_key:revisionKey(r)} : {}), type: { 1: "insert", 2: "delete" }[r.Type] || "format:" + r.Type, author: r.Author, text: (r.Range.Text || "").slice(0, 120) }); }
      return { comments: cs, revisions: rs, totalRevisions: total, next: n<total ? n+1 : null };
    },
    read_format(a) {
      const d = target(a.document);
      if (a.style) return { style: a.style, format: readFormat(d.Styles.Item(styleArg(a.style))) };
      return { paragraphs: (a.paragraphs || fail("give paragraphs or style")).map((i) => { const p = para(d, i); return { i, style: p.Style && p.Style.NameLocal, list: p.Range.ListFormat.ListString || undefined, ...readFormat(p.Range) }; }) };
    },
    edit_style(a) {
      const d = writable(target(a.document)), s = d.Styles.Item(styleArg(a.style)), before = readFormat(s);
      // Headings, captions, headers and contents entries are based on the body style. Body indents
      // must not leak into them, so their own indents are restored.
      const keep = [];
      if (s.NameLocal === d.Styles.Item(-1).NameLocal && ["firstLineChars", "hangingCm", "leftIndentCm", "rightIndentCm"].some((k) => a[k] !== undefined))
        for (const id of [-2, -3, -4, -5, -6, -7, -63, -75, -35, -32, -33, -20, -21, -22, -23]) {
          try { const t = d.Styles.Item(id), p = t.ParagraphFormat; keep.push([t, p.CharacterUnitFirstLineIndent, p.FirstLineIndent, p.LeftIndent, p.RightIndent]); } catch (e) {}
        }
      applyFormat(s, a);
      for (const [t, chars, first, left, right] of keep) { const p = t.ParagraphFormat; p.CharacterUnitFirstLineIndent = chars; if (!chars) p.FirstLineIndent = first; p.LeftIndent = left; p.RightIndent = right; }
      return { style: s.NameLocal, before, after: readFormat(s), indentsKeptFor: keep.length ? keep.map((k) => k[0].NameLocal) : undefined };
    },
    clear_format(a) {
      const d = target(a.document);
      for (const i of a.paragraphs) para(d,i);
      return tracked(d, a, () => { // Range.Font.Reset() falls back to WPS factory fonts, so use the selection commands and
        // put the user's selection back.
        const sel = d.ActiveWindow.Selection, at = [sel.Start, sel.End];
        try { for (const i of a.paragraphs) { para(d, i).Range.Select(); sel.ClearCharacterDirectFormatting(); sel.ClearParagraphDirectFormatting(); } }
        finally { d.Range(at[0], at[1]).Select(); }
        return { cleared: a.paragraphs };
      });
    },
    set_list(a) {
      const d = target(a.document), ps = a.paragraphs;
      if (!ps.length || ps.some((k,i)=>k!==ps[0]+i)) fail("expected consecutive paragraphs");
      return tracked(d, a, () => {
        const r = d.Range(para(d, ps[0]).Range.Start, para(d, ps[ps.length - 1]).Range.End), lf = r.ListFormat;
        if (lf.ListType !== 0) lf.RemoveNumbers();
        if (a.kind === "bullet") lf.ApplyBulletDefault();
        else if (a.kind !== "none") lf.ApplyListTemplate(app().ListGalleries.Item(2).ListTemplates.Item({ number: 3, "number-paren": 4, chinese: 1 }[a.kind]), false, 0);
        return { marks: ps.map((i) => para(d, i).Range.ListFormat.ListString) };
      });
    },
    read_layout(a) {
      const d = target(a.document), out = [];
      for (const i of sections(d, a)) {
        const s = d.Sections.Item(i), o = readPage(d, i);
        o.differentFirstPage = !!s.PageSetup.DifferentFirstPageHeaderFooter; o.header = plain(s.Headers.Item(1).Range); o.footer = plain(s.Footers.Item(1).Range); out.push(o);
      }
      return { pages: d.ComputeStatistics(2), words: d.ComputeStatistics(0), characters: d.ComputeStatistics(3), sections: out };
    },
    page_setup(a) {
      const d = writable(target(a.document)), list = sections(d, a), before = list.map((i) => readPage(d, i));
      for (const i of list) {
        const ps = d.Sections.Item(i).PageSetup;
        let land = a.orientation ? a.orientation === "landscape" : ps.Orientation === 1;
        if (a.orientation) ps.Orientation = land ? 1 : 0;
        const size = a.paper ? PAPER[a.paper] : a.widthCm && a.heightCm ? [Math.min(a.widthCm, a.heightCm), Math.max(a.widthCm, a.heightCm)] : null;
        if (size) { ps.PageWidth = size[land ? 1 : 0] * CM; ps.PageHeight = size[land ? 0 : 1] * CM; }
        const set = { topCm: "TopMargin", bottomCm: "BottomMargin", leftCm: "LeftMargin", rightCm: "RightMargin", gutterCm: "Gutter", headerCm: "HeaderDistance", footerCm: "FooterDistance" };
        for (const k in set) if (a[k] !== undefined) ps[set[k]] = a[k] * CM;
        if (a.columns) ps.TextColumns.SetCount(a.columns);
      }
      return { before, after: list.map((i) => readPage(d, i)), pages: d.ComputeStatistics(2) };
    },
    header_footer(a) {
      const d = writable(target(a.document)), out = [];
      const list = sections(d, a);
      if (!a.replace) for (const i of list) {
        const s = d.Sections.Item(i), h = plain(s.Headers.Item(1).Range), f = plain(s.Footers.Item(1).Range);
        if ((a.header !== undefined && h) || ((a.footer !== undefined || a.pageNumber) && f)) fail("section " + i + " already has header \"" + h + "\" / footer \"" + f + "\"; pass replace=true to overwrite");
      }
      if (a.header!==undefined) oneLine(a.header);
      if (a.footer!==undefined) oneLine(a.footer);
      // Snapshot the following section by unlinking it *before* mutating
      // this section. Following linked sections inherit that untouched copy.
      if (a.section && a.section<d.Sections.Count) {
        const next=d.Sections.Item(a.section+1);
        function isolate(hf) {
          if (hf.LinkToPrevious) hf.LinkToPrevious=false;
          if (hf.LinkToPrevious) fail("cannot isolate following section");
        }
        if (a.header!==undefined) isolate(next.Headers.Item(1));
        if (a.footer!==undefined || a.pageNumber) isolate(next.Footers.Item(1));
      }
      for (const i of list) {
        const s = d.Sections.Item(i), was = { header: plain(s.Headers.Item(1).Range), footer: plain(s.Footers.Item(1).Range) };
        const write = (hf, parts, align) => {
          if (i > 1) hf.LinkToPrevious = false;
          hf.Range.Text = "";
          for (const p of parts) {
            const e = hf.Range.End - 1, r = hf.Range; r.SetRange(e, e);
            if (typeof p === "number") r.Fields.Add(r, p); else if (p) r.InsertAfter(p);
          }
          applyFormat(hf.Range, { firstLineChars: 0, align: align || "center" });
        };
        if (a.differentFirstPage !== undefined) s.PageSetup.DifferentFirstPageHeaderFooter = a.differentFirstPage ? -1 : 0;
        if (a.header !== undefined) write(s.Headers.Item(1), [oneLine(a.header)], a.headerAlign);
        const PAGE = 33, TOTAL = 26, forms = { plain: [PAGE], "of-total": [PAGE, " / ", TOTAL], chinese: ["第 ", PAGE, " 页 共 ", TOTAL, " 页"] };
        if (a.footer !== undefined || a.pageNumber) write(s.Footers.Item(1), [a.footer ? oneLine(a.footer) + (a.pageNumber ? "  " : "") : ""].concat(a.pageNumber ? forms[a.pageNumber] : []), a.footerAlign);
        if (a.startAt !== undefined) { const pn = s.Footers.Item(1).PageNumbers; pn.RestartNumberingAtSection = true; pn.StartingNumber = a.startAt; }
        out.push({ section: i, before: was, header: plain(s.Headers.Item(1).Range), footer: plain(s.Footers.Item(1).Range) });
      }
      return { sections: out };
    },
    insert_break(a) {
      const d = target(a.document);
      return tracked(d, a, () => { const p = para(d, a.before).Range.Start; d.Range(p, p).InsertBreak(a.kind === "section" ? 2 : 7); return { sections: d.Sections.Count, pages: d.ComputeStatistics(2) }; });
    },
    insert_toc(a) {
      const d = target(a.document);
      if (d.TablesOfContents.Count) fail("the document already has a table of contents; use wps_update_fields");
      return tracked(d, a, () => {
        const i = slot(d, a.after), p = para(d, i); p.Style = STYLES.normal; applyFormat(p.Range, { firstLineChars: 0 });
        const t = d.TablesOfContents.Add(d.Range(p.Range.Start, p.Range.Start), true, 1, a.levels || 3);
        t.Update(); return { entries: plain(t.Range).split("\r").length };
      });
    },
    insert_caption(a) {
      const d = target(a.document);
      if (a.paragraph) {
        const g = guarded(d, a), c = parseCaption(g.text);
        if (!g.m) fail("this caption already contains a field");
        if (!c) fail("not a caption such as 图1 标题");
        return tracked(d, a, () => {
          const from = g.m.pos[c.numberAt], to = g.m.pos[c.numberAt + c.numberLength - 1] + 1;
          if(to-from!==c.numberLength) fail("caption digits contain a revision or comment boundary");
          const notes=commentRanges(d);
          // Keep old digits outside the target bookmark where possible. If
          // the comment starts at the digits, a field inserted on their left
          // would not be in its scope, so use their right edge instead.
          const inside=notes.some(x=>x.start>=from && x.start<to && x.end>=to);
          const n=numberAt(d,g.m.pos[g.text.indexOf(c.label)],inside?to:from,c.label);
          const old=inside?from:d.Bookmarks.Item(n).Range.End;
          d.Range(old,old+c.numberLength).Delete(); refreshNumbers(d);
          verifyAnnotationEdit(d,notes);
          return { target: n, was: c.number, ...listed(d).find((x) => x.target === n) };
        });
      }
      if (!LABEL.test(a.label || "")) fail("label must be 图, 表, 公式, Figure, Fig., Table, Equation or Eq.");
      const title = oneLine(a.text || "");
      return tracked(d, a, () => {
        const i = slot(d, a.after), p = para(d, i); p.Style = STYLES.caption;
        const s = p.Range.Start; d.Range(s, s).InsertAfter(a.label + " " + (title ? "  " + title : ""));
        const n = numberAt(d, s, s + a.label.length + 1, a.label);
        applyFormat(para(d, i).Range, { align: "center", firstLineChars: 0, keepWithNext: /^(表|Table)$/i.test(a.label) });
        refreshNumbers(d);
        return { paragraph: i, ...listed(d).find((x) => x.target === n) };
      });
    },
    insert_equation(a) {
      const d = target(a.document), one = (r) => { // inserts at the start of an empty paragraph and removes the paragraph InsertXML adds
        const at = r.Start, count = d.OMaths.Count; r.InsertXML(wordXml(a.inline ? "<w:p>" + a.omml + "</w:p>" : "<w:p><m:oMathPara>" + a.omml + "</m:oMathPara></w:p>"));
        if (d.OMaths.Count !== count + 1) fail("WPS did not accept the equation");
        const text = () => d.Range(at, at).Paragraphs.Item(1).Range.Text, before = text(), end = d.Range(at, at).Paragraphs.Item(1).Range.End;
        d.Range(end - 1, end).Delete(); // only the added paragraph mark; the equation itself must stay whole
        if (!text().startsWith(before.replace(/\r+$/, ""))) fail("the equation was damaged while inserting; undo in WPS");
      };
      if (a.inline) {
        const h = find(d, { find: a.match, paragraph: a.paragraph }); if (h.length !== 1) fail("match found " + h.length + " times; need exactly one");
        // Joined paragraphs keep the look of the first, so the paragraph is split before the insertion.
        return tracked(d, a, () => {
          const at=h[0][1], notes=commentRanges(d), count=d.Paragraphs.Count;
          // InsertAfter at Scope.End steps over a comment reference. Assign
          // Text to stay inside the scope and keep the temporary break at the intended position.
          if(notes.some(c=>c.end===at)) d.Range(at,at).Text="\r";
          else d.Range(at,at).InsertAfter("\r");
          one(d.Range(at+1,at+1));
          d.Range(at,at+1).Delete();
          d.Range(h[0][0],at).Delete();
          verifyAnnotationEdit(d,notes);
          if(notes.length && d.Paragraphs.Count!==count)
            fail("inline conversion changed paragraph count; inspect the modified document before saving");
          return { paragraph: a.paragraph, text: shown(plain(para(d, a.paragraph).Range)).slice(0, 200) };
        });
      }
      return tracked(d, a, () => {
        if (!a.numbered) {
          const i = slot(d, a.after), p = para(d, i); p.Style = STYLES.normal; applyFormat(p.Range, { firstLineChars: 0, align: "center" });
          one(d.Range(p.Range.Start, p.Range.Start)); return { paragraph: i, equation: shown(plain(para(d, i).Range)) };
        }
        // Borderless one-row table: the only layout that keeps full-size fractions beside a number.
        const n = d.Paragraphs.Count, k = a.after === undefined || a.after === "end" ? n : a.after, direct = k < n && !para(d, k + 1).Range.Information(12) && !(k && para(d, k).Range.Information(12));
        const s = direct ? para(d, k + 1).Range.Start : para(d, slot(d, a.after)).Range.Start, t = d.Tables.Add(d.Range(s, s), 1, 3);
        const ps = t.Range.PageSetup, w = ps.TextColumns.Count > 1 ? ps.TextColumns.Item(1).Width : ps.PageWidth - ps.LeftMargin - ps.RightMargin;
        t.Borders.Enable = 0; t.LeftPadding = 0; t.RightPadding = 0; t.Range.Style = STYLES.normal; applyFormat(t.Range, { firstLineChars: 0, align: "center" });
        [0.1, 0.8, 0.1].forEach((x, c) => { t.Columns.Item(c + 1).Width = w * x; t.Cell(1, c + 1).VerticalAlignment = 1; });
        const right = t.Cell(1, 3).Range; right.Text = "()"; applyFormat(t.Cell(1, 3).Range, { align: "right" });
        const q = t.Cell(1, 2).Range.Start; one(d.Range(q, q));
        const at = t.Cell(1, 3).Range.Start, id = numberAt(d, at, at + 1, "公式"); refreshNumbers(d);
        return listed(d).find((x) => x.target === id);
      });
    },
    list_captions(a) { return { captions: listed(target(a.document)) }; },
    cross_reference(a) {
      const d = target(a.document);
      if (!String(a.target).startsWith(MARK) || !d.Bookmarks.Exists(a.target)) fail("no caption " + a.target + "; see wps_list_captions");
      const h = find(d, { find: a.match, paragraph: a.paragraph }); if (h.length !== 1) fail("match found " + h.length + " times; need exactly one");
      anchor(d);
      return tracked(d, a, () => {
        let target=a.target, prefix="";
        const b=d.Bookmarks.Item(target).Range;
        // A REF containing a pending deletion between the label and SEQ
        // gets a real paragraph break in Mac WPS. Refer only to the live
        // number in this case and put the visible label before the REF.
        if(!a.page && deletions(d).some(([lo,hi])=>lo<b.End && hi>b.Start)) {
          const seq=numberFields(d).find(v=>v.start>=b.Start && v.end<=b.End);
          if(!seq) fail("review the caption revisions before inserting a reference");
          prefix=plain(d.Range(b.Start,seq.start));
          if(!/^[^\s\d]+\s*$/.test(prefix)) fail("review the caption label before inserting a reference");
          let k=1;
          while(d.Bookmarks.Exists("wlNum"+k)) k++;
          target="wlNum"+k;
          d.Bookmarks.Add(target,d.Range(seq.start,seq.end));
        }
        const at=h[0][1], count=d.Paragraphs.Count;
        if(prefix) d.Range(at,at).Text=prefix;
        const pos=at+prefix.length;
        const f=d.Fields.Add(d.Range(pos,pos),-1,(a.page?"PAGEREF ":"REF ")+target+" \\h",false); f.Update();
        const text=prefix+plain(f.Result);
        d.Range(h[0][0],at).Delete();
        if(d.Paragraphs.Count!==count || /[\r\n]/.test(text)) fail("reference changed paragraph count; inspect the modified document before saving");
        return { shows: text, paragraph: plain(para(d, a.paragraph).Range).slice(0, 200) };
      });
    },
    update_fields(a) {
      const d = writable(target(a.document)), numbers = refreshNumbers(d); let tocs = 0;
      for (let i = 1; i <= d.TablesOfContents.Count; i++) { d.TablesOfContents.Item(i).Update(); tocs++; }
      return { tables_of_contents: tocs, ...numbers };
    },
    add_footnote(a) {
      const d = target(a.document), h = find(d, { find: a.match, paragraph: a.paragraph });
      if (h.length !== 1) fail("match found " + h.length + " times; need exactly one");
      return tracked(d, a, () => { d.Footnotes.Add(d.Range(h[0][1], h[0][1]), undefined, oneLine(a.text)); return { footnotes: d.Footnotes.Count }; });
    },
    edit_table(a) {
      const d = target(a.document), t = table(d, a.table);
      return tracked(d, a, () => {
        const cols=t.Columns.Count;
        if ((a.addRows||[]).some(row=>row.length>cols) || (a.columnWidthsCm||[]).length>cols)
          fail("too many columns for this table");
        if(a.deleteRow) {
          // On Mac Row.Delete silently bypasses TrackRevisions. Range.Delete
          // only clears the cells and drops their notes on acceptance.
          if(a.track!==false) fail("WPS cannot track row deletion. Nothing changed. For a deliberate permanent deletion of an unannotated row use track=false");
          if(a.deleteRow>t.Rows.Count || t.Rows.Count===1) fail("invalid or last table row");
          const row=t.Rows.Item(a.deleteRow), r=row.Range, before=t.Rows.Count;
          const comments=commentRanges(d);
          if(comments.some(c=>(c.ref>=r.Start && c.ref<r.End) || (c.start<r.End && c.end>r.Start)))
            fail("row has comments; nothing deleted");
          if(r.Fields.Count || r.InlineShapes.Count || r.OMaths.Count || r.Revisions.Count || r.Footnotes.Count)
            fail("row contains embedded content or revisions; nothing deleted");
          row.Delete();
          if(t.Rows.Count!==before-1 || !sameComments(comments,commentRanges(d)))
            fail("row deletion could not be verified; inspect the document before saving");
        }
        for (const v of a.addRows || []) { t.Rows.Add(); const y = t.Rows.Count; v.forEach((x, k) => { t.Cell(y, k + 1).Range.Text = String(x); }); if (a.look === undefined) t.Rows.Item(y).Range.Font.Bold = 0; }
        if (a.look) borders(t, a.look);
        if (a.columnWidthsCm) a.columnWidthsCm.forEach((w, k) => { t.Columns.Item(k + 1).Width = w * CM; });
        if (a.repeatHeader !== undefined) t.Rows.Item(1).HeadingFormat = a.repeatHeader ? -1 : 0;
        if (a.align || a.size || a.font || a.fontEastAsia) applyFormat(t.Range, { align: a.align, size: a.size, font: a.font, fontEastAsia: a.fontEastAsia });
        return { rows: t.Rows.Count, columns: t.Columns.Count };
      });
    },
    resolve_revisions(a) {
      const d = writable(target(a.document)), comments=commentRanges(d), rs = d.Revisions, total = rs.Count, ids = a.revisions || Array.from({ length: total }, (_, i) => i + 1);
      if (a.expectedTotal !== undefined && a.expectedTotal !== total) fail("revision count changed; list again");
      if (total>200 && !a.revisions && a.expectedTotal===undefined)
        fail("review all pages, then confirm expectedTotal="+total+" before resolving all revisions");
      if (new Set(ids).size!==ids.length) fail("duplicate revision indices");
      if (ids.some((i) => !Number.isInteger(i) || i<1 || i > total)) fail("only " + total + " revisions; list them again");
      if(a.revisions && !a.checkedRevisions)
        fail("reconnect the MCP client and list revisions again before selecting indices");
      if(a.checkedRevisions && (a.checkedRevisions.total!==total ||
        ids.some(i=>a.checkedRevisions.keys[i]!==revisionKey(rs.Item(i)))))
        fail("revision identity changed; list revisions again");
      const resolve = r => { if(a.action==="accept") r.Accept(); else r.Reject(); };
      if (!a.revisions) {
        // WPS can resolve grouped changes together, or keep a formatting
        // revision until its related entry has also been resolved.
        for(let i=total;i>=1;i--) if(i<=rs.Count) resolve(rs.Item(i));
        if(d.Revisions.Count) fail("WPS left unresolved changes; list remaining revisions before continuing");
      } else {
        let left=total;
        for (const i of [...ids].sort((x,y)=>y-x)) {
          if (rs.Count!==left) fail("related revisions changed together; list again before continuing");
          resolve(rs.Item(i));
          left--;
        }
      }
      const result={before:total,remaining:d.Revisions.Count};
      if(comments.length) {
        const after=commentRanges(d);
        if(!sameComments(comments,after)) fail("comments changed during review; document already modified, "+d.Revisions.Count+" revisions remain; inspect before saving");
        result.commentsPreserved=after.length;
        result.commentsWithoutText=after.flatMap((c,i)=>!c.highlighted ? [i+1] : []);
      }
      return result;
    },
    delete_comment(a) {
      const d = writable(target(a.document)), c = a.comment <= d.Comments.Count ? d.Comments.Item(a.comment) : fail("no comment " + a.comment);
      if (!matchesExpected(plain(c.Range), a.expect) && !matchesExpected(c.Range.Text, a.expect)) fail("comment text differs: " + plain(c.Range));
      c.Delete(); return { comments: d.Comments.Count };
    },
    export_pdf(a) {
      // WPS exports what the window shows and ignores the "without markup" argument, so the view
      // is switched to the final text for the export and then put back.
      const d = target(a.document), saved = d.Saved, v = d.ActiveWindow.View, was = [v.ShowRevisionsAndComments, v.RevisionsView];
      try {
        v.RevisionsView = 0; v.ShowRevisionsAndComments = !!a.markup;
        d.ExportAsFixedFormat(a.file, 17, false, 0, 0, 1, 1, a.markup ? 7 : 0);
        return { pages: d.ComputeStatistics(2), savedFlagKept: d.Saved === saved, revisions: d.Revisions.Count };
      } finally { v.RevisionsView = was[1]; v.ShowRevisionsAndComments = was[0]; }
    },
    close(a) {
      const d = target(a.document);
      if (!d.Saved && !a.discardChanges) fail("the document has unsaved changes; save it first");
      d.Close(0); return { closed: a.document };
    },
    new_document() { const d = app().Documents.Add(); return { name: d.Name, fullName: d.FullName }; },
    save(a) {
      const d = target(a.document); if (!d.Path) fail("never saved: ask the user to save it once in WPS (for example to the cloud), then retry");
      d.Save(); return { saved: !!d.Saved, fullName: d.FullName };
    },
  };

  start(OPS);
})();
