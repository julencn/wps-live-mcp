// LaTeX math -> OMML, the equation format of Word and WPS. Anything it does not know is an error,
// so an equation is never inserted with a part missing.
const esc = (s) => s.replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" })[c]);
const words = (s) => Object.fromEntries(s.trim().split(/\s+/).map((x) => { const i = x.indexOf("="); return [x.slice(0, i), x.slice(i + 1)]; }));
const SYMBOL = words(`alpha=α beta=β gamma=γ delta=δ epsilon=ϵ varepsilon=ε zeta=ζ eta=η theta=θ vartheta=ϑ iota=ι kappa=κ lambda=λ mu=μ nu=ν xi=ξ pi=π varpi=ϖ rho=ρ varrho=ϱ sigma=σ varsigma=ς tau=τ upsilon=υ phi=ϕ varphi=φ chi=χ psi=ψ omega=ω
 Gamma=Γ Delta=Δ Theta=Θ Lambda=Λ Xi=Ξ Pi=Π Sigma=Σ Upsilon=Υ Phi=Φ Psi=Ψ Omega=Ω
 partial=∂ nabla=∇ infty=∞ ell=ℓ hbar=ℏ Re=ℜ Im=ℑ aleph=ℵ emptyset=∅ varnothing=∅ forall=∀ exists=∃ nexists=∄ neg=¬ lnot=¬ top=⊤ bot=⊥ angle=∠ triangle=△ prime=′ dagger=† ddagger=‡ degree=°
 ldots=… dots=… cdots=⋯ vdots=⋮ ddots=⋱ dotsc=… dotsb=⋯ backslash=\\ lbrace={ rbrace=} langle=⟨ rangle=⟩ lceil=⌈ rceil=⌉ lfloor=⌊ rfloor=⌋ vert=| lvert=| rvert=| Vert=‖ lVert=‖ rVert=‖ colon=:`);
const OPERATOR = words(`pm=± mp=∓ times=× div=÷ cdot=⋅ ast=∗ star=⋆ circ=∘ bullet=∙ oplus=⊕ ominus=⊖ otimes=⊗ odot=⊙ cap=∩ cup=∪ setminus=∖ wedge=∧ land=∧ vee=∨ lor=∨ sqcup=⊔ sqcap=⊓`);
const RELATION = words(`le=≤ leq=≤ leqslant=⩽ ge=≥ geq=≥ geqslant=⩾ ne=≠ neq=≠ equiv=≡ approx=≈ sim=∼ simeq=≃ cong=≅ propto=∝ ll=≪ gg=≫ coloneqq=≔ in=∈ notin=∉ ni=∋ subset=⊂ subseteq=⊆ supset=⊃ supseteq=⊇ perp=⊥ parallel=∥ mid=∣ nmid=∤ models=⊨ vdash=⊢ prec=≺ succ=≻ preceq=⪯ succeq=⪰
 to=→ rightarrow=→ leftarrow=← gets=← leftrightarrow=↔ Rightarrow=⇒ Leftarrow=⇐ Leftrightarrow=⇔ implies=⟹ iff=⟺ longrightarrow=⟶ longleftarrow=⟵ mapsto=↦ uparrow=↑ downarrow=↓ hookrightarrow=↪ rightharpoonup=⇀ rightleftharpoons=⇌`);
const NARY = words(`sum=∑ prod=∏ coprod=∐ int=∫ iint=∬ iiint=∭ oint=∮ bigcup=⋃ bigcap=⋂ bigoplus=⨁ bigotimes=⨂ bigvee=⋁ bigwedge=⋀`);
const FUNCTION = new Set("sin cos tan cot sec csc arcsin arccos arctan sinh cosh tanh log ln lg exp det dim ker deg arg gcd Pr lim limsup liminf max min sup inf argmax argmin".split(" "));
const UNDER = new Set("lim limsup liminf max min sup inf argmax argmin det gcd Pr".split(" "));
const ACCENT = { hat: "\u0302", widehat: "\u0302", tilde: "\u0303", widetilde: "\u0303", bar: "\u0304", vec: "\u20d7", dot: "\u0307", ddot: "\u0308", check: "\u030c", breve: "\u0306", acute: "\u0301", grave: "\u0300" };
const FONT = { mathrm: "p", mathbf: "b", boldsymbol: "bi", bm: "bi", mathit: "i", mathcal: "script", mathscr: "script", mathbb: "double-struck", mathfrak: "fraktur", mathsf: "sans-serif", mathtt: "monospace" };
const SPACE = { ",": "\u2009", ":": "\u2005", ";": "\u2004", " ": " ", "!": "", quad: "\u2003", qquad: "\u2003\u2003", enspace: "\u2002" };
const DELIM = { "(": "(", ")": ")", "[": "[", "]": "]", "|": "|", "/": "/", ".": "", "<": "⟨", ">": "⟩", "\\{": "{", "\\}": "}", "\\|": "‖" };
const MATRIX = { matrix: ["", ""], smallmatrix: ["", ""], pmatrix: ["(", ")"], bmatrix: ["[", "]"], Bmatrix: ["{", "}"], vmatrix: ["|", "|"], Vmatrix: ["‖", "‖"] };
const LINES = new Set(["aligned", "align", "align*", "split", "gathered", "gather", "gather*", "equation", "equation*"]);

// Upright parts name a text font: without Cambria Math (Mac), WPS would show them in a sans-serif.
const face = (n) => `<w:rPr><w:rFonts w:ascii="${n}" w:hAnsi="${n}"/></w:rPr>`, FACE = face("Cambria Math"), ROMAN = face("Times New Roman");
const style = (f) => (!f ? "" : f === "text" ? "<m:rPr><m:nor/></m:rPr>" : /^(p|b|bi|i)$/.test(f) ? `<m:rPr><m:sty m:val="${f}"/></m:rPr>` : `<m:rPr><m:scr m:val="${f}"/><m:sty m:val="p"/></m:rPr>`);
const run = (s, f) => (s ? `<m:r>${style(f)}${f === "text" || f === "p" ? ROMAN : FACE}<m:t xml:space="preserve">${esc(s)}</m:t></m:r>` : "");
const e = (x, tag = "e") => `<m:${tag}>${x}</m:${tag}>`;
const fence = (l, r, rows) => `<m:d><m:dPr><m:begChr m:val="${esc(l)}"/><m:endChr m:val="${esc(r)}"/></m:dPr>${e(rows)}</m:d>`;
const bar = (x, pos) => `<m:bar><m:barPr><m:pos m:val="${pos}"/></m:barPr>${e(x)}</m:bar>`;
const brace = (x, top) => `<m:groupChr><m:groupChrPr><m:chr m:val="${top ? "⏞" : "⏟"}"/><m:pos m:val="${top ? "top" : "bot"}"/><m:vertJc m:val="${top ? "bot" : "top"}"/></m:groupChrPr>${e(x)}</m:groupChr>`;

function tokens(src) {
  const out = [], re = /\\([A-Za-z]+\*?|[\s\S])|(\s+)|%[^\n]*|([\s\S])/gu;
  for (let m; (m = re.exec(src));) {
    if (m[1] !== undefined) {
      // A star belongs to the name only for \operatorname*; elsewhere it is a multiplication sign.
      let n = m[1]; if (n.length > 1 && n.endsWith("*") && n !== "operatorname*") { n = n.slice(0, -1); re.lastIndex--; }
      out.push({ cmd: n, at: m.index, end: re.lastIndex });
    } else if (m[3] !== undefined) out.push({ ch: m[3], at: m.index, end: re.lastIndex });
  }
  return out;
}

export function texToOmml(source) {
  let src = String(source).trim();
  for (const [a, b] of [["$$", "$$"], ["\\[", "\\]"], ["\\(", "\\)"], ["$", "$"]]) if (src.length > a.length + b.length && src.startsWith(a) && src.endsWith(b)) { src = src.slice(a.length, -b.length).trim(); break; }
  if (!src) throw new Error("the equation is empty");
  const T = tokens(src); let i = 0;
  const bad = (m) => { const t = T[Math.min(i, T.length - 1)]; throw new Error("LaTeX: " + m + (t ? " near `" + src.slice(Math.max(0, t.at - 10), t.at + 15) + "`" : "")); };
  const peek = () => T[i], ch = (c) => peek()?.ch === c, cmd = (c) => peek()?.cmd === c;
  // {...} exactly as typed: names and \text keep their spaces.
  function raw() {
    if (!ch("{")) bad("expected {"); const from = T[i].end; let depth = 0;
    for (; i < T.length; i++) { if (ch("{")) depth++; else if (ch("}") && !--depth) { const s = src.slice(from, T[i].at); i++; return s; } }
    bad("missing }");
  }
  const arg = (f) => { if (!peek()) bad("missing argument"); if (ch("{")) { i++; const x = seq(f, () => ch("}")); if (!ch("}")) bad("missing }"); i++; return x; } const a = atom(f, true); if (!a.xml) bad("use braces around this argument"); return a.xml; };
  function delimiter() {
    const t = T[i++]; if (!t) bad("missing delimiter");
    const k = t.cmd ? "\\" + t.cmd : t.ch; if (k in DELIM) return DELIM[k];
    if (t.cmd && /^(langle|rangle|lceil|rceil|lfloor|rfloor|[lr]?vert|[lr]?Vert|lbrace|rbrace|uparrow|downarrow)$/.test(t.cmd)) return SYMBOL[t.cmd] || RELATION[t.cmd];
    i--; bad("unknown delimiter");
  }
  function grid(f, end) { // rows of cells up to \end{name}
    const rows = [[]]; const stop = () => ch("&") || cmd("\\") || cmd("end");
    for (;;) {
      rows.at(-1).push(seq(f, stop));
      if (ch("&")) { i++; continue; }
      if (cmd("\\")) { i++; if (ch("[")) { while (peek() && !ch("]")) i++; i++; } rows.push([]); continue; }
      if (!cmd("end")) bad("missing \\end{" + end + "}");
      i++; if (raw() !== end) bad("\\end does not match \\begin{" + end + "}");
      if (rows.length > 1 && rows.at(-1).length === 1 && !rows.at(-1)[0]) rows.pop();
      return rows;
    }
  }
  const matrix = (rows, jc = "center", gap = "") => { const n = Math.max(...rows.map((r) => r.length)), a = [].concat(jc); return `<m:m><m:mPr>${gap}<m:mcs>${Array.from({ length: n }, (_, k) => `<m:mc><m:mcPr><m:count m:val="1"/><m:mcJc m:val="${a[k] || a.at(-1)}"/></m:mcPr></m:mc>`).join("")}</m:mcs></m:mPr>${rows.map((r) => e(Array.from({ length: n }, (_, k) => e(r[k] || "")).join(""), "mr")).join("")}</m:m>`; };
  function environment(f) {
    const name = raw();
    if (MATRIX[name]) { const x = matrix(grid(f, name)), [l, r] = MATRIX[name]; return l ? fence(l, r, x) : x; }
    if (name === "cases") return fence("{", "", matrix(grid(f, name), "left"));
    if (name === "array") { const jc = [...raw()].filter((c) => "lcr".includes(c)).map((c) => ({ l: "left", c: "center", r: "right" })[c]); return matrix(grid(f, name), jc); }
    if (LINES.has(name)) {
      const rows = grid(f, name); if (rows.length === 1) return rows[0].join("");
      // Lines are aligned by columns: right, left, right, left ...
      return /^(gather|equation)/.test(name) ? matrix(rows) : matrix(rows, rows[0].map((_, k) => (k % 2 ? "left" : "right")), '<m:cGpRule m:val="3"/><m:cGp m:val="80"/>');
    }
    bad("unsupported environment " + name);
  }
  // One item without its scripts. `nary` and `under` tell the caller how scripts attach.
  function atom(f, single = false) {
    const t = T[i++];
    if (t.ch) {
      if (t.ch === "{") { i--; return { xml: arg(f) }; }
      if ("}&^_$#".includes(t.ch)) { i--; bad("unexpected " + t.ch); }
      if (/\d/.test(t.ch)) { let s = t.ch; while (!single && peek()?.ch && /[\d.]/.test(peek().ch) && (peek().ch !== "." || /\d/.test(T[i + 1]?.ch || ""))) s += T[i++].ch; return { xml: run(s, f || "p") }; }
      if (/[=<>]/.test(t.ch)) return { xml: run(t.ch, f), stop: true };
      if (/[+\-,;]/.test(t.ch)) return { xml: run(t.ch === "-" ? "−" : t.ch, f), stop: true };
      if (t.ch === "~") return { xml: run(" ", "text") };
      return { xml: run(t.ch === "*" ? "∗" : t.ch, /[\u3000-\u9fff\uff00-\uffef]/.test(t.ch) ? "text" : f) };
    }
    const c = t.cmd;
    if (Object.hasOwn(SYMBOL, c)) return { xml: run(SYMBOL[c], f) };
    if (Object.hasOwn(OPERATOR, c)) return { xml: run(OPERATOR[c], f) };
    if (Object.hasOwn(RELATION, c)) return { xml: run(RELATION[c], f), stop: true };
    if (Object.hasOwn(NARY, c)) return { nary: NARY[c], limits: !/int$/.test(c) };
    if (FUNCTION.has(c)) return { xml: run({ argmax: "arg max", argmin: "arg min", limsup: "lim sup", liminf: "lim inf" }[c] || c, "p"), under: UNDER.has(c), fn: true };
    if (Object.hasOwn(SPACE, c)) return { xml: run(SPACE[c], "text") };
    if ("{}%$#&_".includes(c)) return { xml: run(c, f) };
    if (c === "|") return { xml: run("‖", f) };
    if (Object.hasOwn(ACCENT, c)) return { xml: `<m:acc><m:accPr><m:chr m:val="${ACCENT[c]}"/></m:accPr>${e(arg(f))}</m:acc>` };
    if (Object.hasOwn(FONT, c)) return { xml: arg(FONT[c]) };
    if (c === "text" || c === "textrm" || c === "mbox") return { xml: run(raw(), "text") };
    if (c === "textbf") return { xml: run(raw(), "b") };
    if (c === "operatorname" || c === "operatorname*") return { xml: run(raw().replace(/\\[,;! ]/g, " "), "p"), under: c.endsWith("*"), fn: true };
    if (/^[dtc]?frac$/.test(c)) return { xml: `<m:f>${e(arg(f), "num")}${e(arg(f), "den")}</m:f>` };
    if (/^[dt]?binom$/.test(c)) return { xml: fence("(", ")", `<m:f><m:fPr><m:type m:val="noBar"/></m:fPr>${e(arg(f), "num")}${e(arg(f), "den")}</m:f>`) };
    if (c === "sqrt") { let deg = ""; if (ch("[")) { i++; deg = seq(f, () => ch("]")); if (!ch("]")) bad("missing ]"); i++; } return { xml: `<m:rad><m:radPr><m:degHide m:val="${deg ? 0 : 1}"/></m:radPr>${e(deg, "deg")}${e(arg(f))}</m:rad>` }; }
    if (c === "overline") return { xml: bar(arg(f), "top") };
    if (c === "underline") return { xml: bar(arg(f), "bot") };
    if (c === "overbrace" || c === "underbrace") return { xml: brace(arg(f), c === "overbrace"), over: c === "overbrace", under: c === "underbrace" };
    if (c === "overset" || c === "stackrel") { const top = arg(f); return { xml: `<m:limUpp>${e(arg(f))}${e(top, "lim")}</m:limUpp>`, stop: true }; }
    if (c === "underset") { const low = arg(f); return { xml: `<m:limLow>${e(arg(f))}${e(low, "lim")}</m:limLow>` }; }
    if (c === "not") { const n = T[i++], k = n && (n.ch || RELATION[n.cmd]); if (!k) bad("\\not needs a relation"); return { xml: run((k + "\u0338").normalize("NFC"), f), stop: true }; }
    if (c === "left") {
      const l = delimiter(), parts = [""]; // \middle splits the content into cells with one separator
      let sep = null;
      for (;;) { parts[parts.length - 1] += seq(f, () => cmd("right") || cmd("middle")); if (!cmd("middle")) break; i++; const s = delimiter(); if (sep !== null && s !== sep) bad("different \\middle delimiters"); sep = s; parts.push(""); }
      if (!cmd("right")) bad("missing \\right"); i++; const r = delimiter();
      return { xml: `<m:d><m:dPr><m:begChr m:val="${esc(l)}"/>${sep === null ? "" : `<m:sepChr m:val="${esc(sep)}"/>`}<m:endChr m:val="${esc(r)}"/></m:dPr>${parts.map((x) => e(x)).join("")}</m:d>` };
    }
    if (/^[bB]igg?[lrm]?$/.test(c)) return { xml: run(delimiter(), f) };
    if (c === "begin") return { xml: environment(f) };
    if (/^(displaystyle|textstyle|scriptstyle|limits|nolimits|nonumber|notag)$/.test(c)) return { xml: "" };
    i--; bad(c === "tag" || c === "label" ? "\\" + c + " is not supported; use numbered=true" : c === "\\" ? "line breaks need an aligned environment" : "unknown command \\" + c);
  }
  // An item with its scripts. A sum or integral also takes what it applies to, up to the next relation or sign.
  function item(f, stop) {
    const a = ch("^") || ch("_") ? { xml: run("\u200b") } : atom(f); let sub = "", sup = "", limits = a.limits;
    for (;;) {
      if (cmd("limits") || cmd("nolimits")) { limits = cmd("limits"); i++; }
      else if (ch("_")) { if (sub) bad("double subscript"); i++; sub = arg(f); }
      else if (ch("^")) { if (sup && !/>′+<\/m:t><\/m:r>$/.test(sup)) bad("double superscript"); i++; sup += arg(f); }
      else if (ch("'")) { let s = ""; while (ch("'")) { s += "′"; i++; } sup += run(s, "text"); }
      else break;
    }
    if (a.nary) {
      let body = ""; while (peek() && !stop()) { const at = i, x = item(f, stop); if (x.stop && body) { i = at; break; } body += x.xml; }
      return { xml: `<m:nary><m:naryPr><m:chr m:val="${a.nary}"/><m:limLoc m:val="${limits ? "undOvr" : "subSup"}"/><m:subHide m:val="${sub ? 0 : 1}"/><m:supHide m:val="${sup ? 0 : 1}"/></m:naryPr>${e(sub, "sub")}${e(sup, "sup")}${e(body || run("\u200b"))}</m:nary>` };
    }
    let xml = a.xml;
    if (sub && a.under) { xml = `<m:limLow>${e(xml)}${e(sub, "lim")}</m:limLow>`; sub = ""; }
    if (sup && a.over) { xml = `<m:limUpp>${e(xml)}${e(sup, "lim")}</m:limUpp>`; sup = ""; }
    if (sub && sup) xml = `<m:sSubSup>${e(xml)}${e(sub, "sub")}${e(sup, "sup")}</m:sSubSup>`;
    else if (sub) xml = `<m:sSub>${e(xml)}${e(sub, "sub")}</m:sSub>`;
    else if (sup) xml = `<m:sSup>${e(xml)}${e(sup, "sup")}</m:sSup>`;
    // log x, but log(x): a name is set apart from a following letter or symbol only.
    if (a.fn && peek() && !stop() && (peek().cmd ? !/^(left|big|Big|,|;|:|quad)/.test(peek().cmd) : /[\p{L}\d{]/u.test(peek().ch))) xml += run("\u2009", "text");
    return { xml, stop: a.stop && !sub && !sup };
  }
  function seq(f, stop) { let x = ""; while (peek() && !stop()) x += item(f, stop).xml; return x; }
  const xml = seq("", () => false);
  if (!xml) throw new Error("the equation is empty");
  return "<m:oMath>" + xml + "</m:oMath>";
}
