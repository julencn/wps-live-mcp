#!/usr/bin/env node
// MCP server (stdio, newline-delimited JSON-RPC) for live editing in WPS Writer, Spreadsheets and Presentation.
import { exportReview } from "./review.mjs";
import { validate, publish, checkPages, confirmOpen } from "./guard.mjs";
import { confirmWriterSave } from "./save-state.mjs";
import fs from "node:fs"; import os from "node:os"; import path from "node:path"; import crypto from "node:crypto";
import readline from "node:readline"; import { execFileSync } from "node:child_process"; import { fileURLToPath } from "node:url"; import { texToOmml } from "./tex.mjs"; import { TOOLS } from "./tools.mjs";

const ROOT = path.dirname(fileURLToPath(import.meta.url));
const VERSION = JSON.parse(fs.readFileSync(path.join(ROOT, "package.json"), "utf8")).version;
const SANDBOX_TMP = path.join(os.homedir(), "Library/Containers/com.kingsoft.wpsoffice.mac/Data/tmp");
const PARTS = { writer: "document", et: "workbook", wpp: "presentation" };
const reviewed=new Map(), versions=new Map(), controllers=new Map(), sessionId=crypto.randomUUID();
let active;
async function post(route, body) {
  let r;
  try { r = await fetch("http://127.0.0.1:38917/" + route, { method: "POST", signal:active?.signal, headers: { "X-Token": fs.readFileSync(path.join(ROOT, ".token"), "utf8").trim() }, body: JSON.stringify(body || {}) }); }
  catch (e) { if (active?.signal.aborted) throw new Error("cancelled; check document state before retrying"); throw new Error("Local bridge is not running. Start it with: launchctl kickstart gui/$(id -u)/local.wps-live.bridge"); }
  const reply=await r.json();
  if (route==="status" && (!r.ok || reply?.error)) throw new Error("local bridge status unavailable; run node setup.mjs doctor");
  return reply;
}
async function bridge(component, op, args, {observe=true}={}) {
  const file=args.document;
  const b=await post("call",{component,op,args,expected:versions.get(file),requestId:active?.key});
  if (observe && file && b.fileVersion && op!=="export_pdf" && !(op==="sheet_chart" && args.action==="export")) {
    if (op==="close" && !b.error) versions.delete(file);
    else if (!b.error || versions.get(file)!==undefined && b.id===b.fileVersion) versions.set(file,b.fileVersion);
  }
  if (b.error) throw new Error(/not connected/.test(b.error) ? b.error + ". Open a " + PARTS[component] + " in WPS; if one is already open, restart WPS." : b.error);
  return b.result;
}
// Each component loads its add-in with its first file, so only those that answer are asked.
async function listAll() {
  const live = Object.entries(await post("status")).filter(([, s]) => s.connected || (s.seenMsAgo !== null && s.seenMsAgo < 45000)).map(([c]) => c);
  if (!live.length) throw new Error("WPS is not connected. Open a file in WPS; if one is already open, restart WPS.");
  const got = await Promise.all(live.map((c) => bridge(c, "info", {}).then((r) => r.documents.map((d) => ({ kind: PARTS[c], ...d })), (e) => ({ kind: PARTS[c], error: e.message }))));
  return { documents: got.filter(Array.isArray).flat(), ...(got.some((x) => !Array.isArray(x)) ? { notAnswering: got.filter((x) => !Array.isArray(x)) } : {}) };
}
async function locate(name) {
  const { documents } = await listAll();
  const candidates = documents.filter(x => x.fullName === name || x.name === name);
  if (candidates.length > 1) throw new Error("ambiguous document; use the absolute fullName");
  const d = candidates[0];
  if (!d) throw new Error("document not open: " + name); return { ...d, component: Object.keys(PARTS).find((c) => PARTS[c] === d.kind) };
}
// One copy per document and session, taken from disk before the first edit.
const backups = new Set();
function backup(d) {
  const file = d.fullName;
  if (backups.has(file)) return null;
  if (!path.isAbsolute(file) || !fs.existsSync(file)) return "no backup: the document has no readable file on disk";
  const dir = path.join(ROOT, "backups");
  fs.mkdirSync(dir, { recursive: true, mode: 0o700 });
  const to = path.join(dir, new Date().toISOString().replace(/[:.]/g, "-") + "_" + crypto.randomUUID() + "_" + path.basename(file));
  fs.copyFileSync(file, to, fs.constants.COPYFILE_EXCL);
  backups.add(file);
  return "last saved version backed up to " + to;
}
async function openQuietly(file) {
  const launch=()=>JSON.parse(execFileSync("/usr/bin/osascript", ["-l", "JavaScript", path.join(ROOT, "quiet-open.js"), file, "2.5"], { encoding: "utf8", timeout: 15000 }));
  return confirmOpen(file, listAll, launch, ms=>new Promise(r=>setTimeout(r,ms)), active?.signal);
}
async function withPdf(args, use, countPages=false) {
  const file = path.join(SANDBOX_TMP, "wps-live-" + crypto.randomUUID() + ".pdf"), finalFile=file+".final.pdf";
  try {
    const { component, fullName } = await locate(args.document); if (args.sheet && component !== "et") throw new Error("sheet is only for workbooks");
    const info = await bridge(component, "export_pdf", { document: fullName, sheet: args.sheet, file, markup: !!args.markup, filterHidden:component==="wpp" });
    if (!fs.existsSync(file) || !fs.statSync(file).size) throw new Error("WPS did not produce a PDF");
    // Check before any preview, publication or print. Never fall back to
    // publishing the annotated file when final-view cleanup fails.
    let output=file;
    const clean=component==="writer" && !args.markup;
    if(component==="wpp" && !Array.isArray(info.hidden)) throw new Error("cannot verify hidden slides; reconnect WPS");
    const filterSlides=component==="wpp" && info.hidden.length>0;
    if(filterSlides) {
      const stats=JSON.parse(execFileSync("/usr/bin/osascript",["-l","JavaScript",path.join(ROOT,"render.js"),file,"slides",finalFile,JSON.stringify(info)],{encoding:"utf8",timeout:30000}));
      if(stats.total!==info.pages-info.hidden.length) throw new Error("visible slide count mismatch");
      info.pages=stats.total;
      output=finalFile;
    } else if (clean || countPages || (!info.pages && component === "et")) {
      const data=JSON.parse(execFileSync("/usr/bin/osascript",["-l","JavaScript",path.join(ROOT,"render.js"),file,...(clean ? ["final",finalFile] : [])],{encoding:"utf8",timeout:30000}));
      if(clean && !Number.isSafeInteger(data.review)) throw new Error("cannot verify PDF annotations");
      if(clean && data.review) output=finalFile;
      info.pages=Number(data.total);
      if (!Number.isSafeInteger(info.pages) || info.pages < 1) throw new Error("cannot determine PDF page count");
    }
    return await use(output, info);
  } finally {
    fs.rmSync(file,{force:true});
    fs.rmSync(finalFile,{force:true});
  }
}
const exportPdf = (args) => {
  const to = args.path;
  if (!path.isAbsolute(to) || !/\.pdf$/i.test(to)) throw new Error("path must be absolute and end in .pdf");
  if (fs.existsSync(to) && !args.overwrite) throw new Error("file exists; pass overwrite=true to replace it: " + to);
  return withPdf(args, (file, info) => { publish(file, to, args.overwrite); return { path: to, pages: info.pages, ...(info.hidden?.length ? {excludedSlides:info.hidden} : {}), bytes: fs.statSync(to).size }; });
};
const preview = (args) => withPdf(args, (file) => {
  const from = args.from || 1, to = Math.min(args.to || from, from + 3), dir = fs.mkdtempSync(path.join(os.tmpdir(), "wps-live-"));
  try {
    const r = JSON.parse(execFileSync("/usr/bin/osascript", ["-l", "JavaScript", path.join(ROOT, "render.js"), file, dir, String(from), String(to), "900"], { encoding: "utf8", timeout: 30000 }));
    if (!r.files.length) throw new Error("the document has only " + r.total + " pages");
    return { content: [{ type: "text", text: "Pages " + from + "-" + (from + r.files.length - 1) + " of " + r.total }, ...r.files.map((f) => ({ type: "image", mimeType: "image/png", data: fs.readFileSync(f).toString("base64") }))] };
  } finally { fs.rmSync(dir, { recursive: true, force: true }); }
});
const print = (args) => {
  const run = (cmd, a) => execFileSync(cmd, a, { encoding: "utf8", timeout: 15000, env: { ...process.env, LC_ALL: "C" } });
  const printers = run("/usr/bin/lpstat", ["-e"]).split("\n").map((l) => l.trim()).filter(Boolean);
  let printer = args.printer; if (!printer) try { printer = run("/usr/bin/lpstat", ["-d"]).split(/[:：]\s*/)[1]?.trim(); } catch {}
  if (!printer || !printers.includes(printer)) throw new Error("printer not found: " + printer + "; available: " + printers.join(", "));
  return withPdf(args, (file, info) => {
    checkPages(args.pages,info.pages);
    const opts = ["-d", printer, "-n", String(args.copies || 1), "-t", args.document, "-o", "sides=" + { none: "one-sided", "long-edge": "two-sided-long-edge", "short-edge": "two-sided-short-edge" }[args.duplex || "none"], ...(args.pages ? ["-P", args.pages] : [])];
    const job = { printer, pages: args.pages || "1-" + info.pages, copies: args.copies || 1, duplex: args.duplex || "none", trackedChanges: info.revisions ? (args.markup ? "printed" : "hidden, final text printed") : "none" };
    if (!args.send) return { sent: false, job, printers, next: "confirm with the user, then repeat with send=true" };
    return { sent: true, job, result: run("/usr/bin/lp", [...opts, file]).trim() }; // lp copies the file into the spool
  },true);
};
async function call(name, args) {
  const t = Object.hasOwn(TOOLS,name) && TOOLS[name];
  if (!t) throw new Error("unknown tool " + name);
  validate(name,t.inputSchema,args);
  if (name === "wps_open") {
    if (!path.isAbsolute(args.path) || !fs.existsSync(args.path)) throw new Error("file not found: " + args.path);
    if (!/\.(docx?|wps|rtf|xlsx?|xlsm|et|csv|pptx?|dps)$/i.test(args.path)) throw new Error("not a WPS document, workbook or presentation");
    return openQuietly(args.path);
  }
  if (name === "wps_info") return listAll();
  if (name === "wps_new") return bridge(Object.keys(PARTS).find((c) => PARTS[c] === (args.kind || "document")), "new_document", {});
  if (name === "wps_preview") return preview(args);
  if (name === "wps_export_pdf") return exportPdf(args);
  if (name === "wps_print") return print(args);
  if (name === "wps_insert_equation") {
    const inline = args.paragraph !== undefined || args.match !== undefined, { latex, ...rest } = args;
    if (inline && (args.paragraph === undefined || args.match === undefined || args.after !== undefined || args.numbered)) throw new Error("inside a sentence give paragraph and match, without after and numbered");
    args = { ...rest, inline, omml: texToOmml(latex) };
  }
  const d = await locate(args.document);
  if (t.on && d.component !== t.on) throw new Error("wrong file type for "+name);
  args = { ...args, document: d.fullName };
  // Close the lookup-to-first-write race as well. An earlier content read
  // always takes precedence over the implicit info lookup.
  if (!versions.has(d.fullName) && d.bridgeVersion) versions.set(d.fullName,d.bridgeVersion);
  // A content read and a revision list answer different questions.
  // Bind selected indices to the list actually delivered to this client.
  if(name==="wps_list_review" && !args.comparison) args.captureKeys=true;
  if(name==="wps_resolve_revisions" && args.revisions) {
    const seen=reviewed.get(d.fullName);
    if(!seen || seen.version!==versions.get(d.fullName) || args.revisions.some(i=>!seen.keys.has(i)))
      throw new Error("revision list missing or changed in another MCP session; use wps_list_review again before selecting indices");
    args.checkedRevisions={total:seen.total,keys:Object.fromEntries(args.revisions.map(i=>[i,seen.keys.get(i)]))};
  }
  const note = t.edits ? backup(d) : null; let copy;
  try {
    if (/insert_image$/.test(name)) {
      const ext = path.extname(args.path).toLowerCase();
      if (![".png", ".jpg", ".jpeg", ".gif", ".bmp"].includes(ext)) throw new Error("unsupported picture type");
      copy = path.join(SANDBOX_TMP, "wps-live-" + crypto.randomUUID() + ext); // WPS may only read its own container
      fs.copyFileSync(args.path, copy); const { path: _, ...rest } = args; args = { ...rest, file: copy };
    }
    if (name === "wps_sheet_chart" && args.action === "export") {
      const to = args.path || ""; if (!path.isAbsolute(to) || !/\.png$/i.test(to)) throw new Error("path must be absolute and end in .png");
      if (fs.existsSync(to) && !args.overwrite) throw new Error("file exists; pass overwrite=true to replace it: " + to);
      copy = path.join(SANDBOX_TMP, "wps-live-" + crypto.randomUUID() + ".png"); await bridge("et", t.op, { ...args, file: copy });
      if (!fs.existsSync(copy) || !fs.statSync(copy).size) throw new Error("WPS did not produce a picture"); publish(copy, to, args.overwrite); return { path: to, bytes: fs.statSync(to).size };
    }
    const component = d.component;
    if(name==="wps_export_review") {
      // The export returns a path. It does not refresh the client's view of the document.
      const snapshot=await bridge(component,"list_review",{document:d.fullName,comparison:true},{observe:false});
      return exportReview(snapshot,d.name,args);
    }
    const r = await bridge(component, t.op, args);
    if(name==="wps_list_review" && args.captureKeys) {
      const version=versions.get(d.fullName), old=reviewed.get(d.fullName);
      const keys=old && old.version===version && old.total===r.totalRevisions ? old.keys : new Map();
      for(const row of r.revisions) {
        if(row._key) keys.set(row.i,row._key);
        delete row._key;
      }
      reviewed.set(d.fullName,{version,total:r.totalRevisions,keys});
    }
    if(name==="wps_close" || name==="wps_resolve_revisions") reviewed.delete(d.fullName);
    if (name === "wps_save" && component === "writer") {
      return confirmWriterSave(r, async fullName => {
        const status = await bridge("writer", "info", {});
        return status.documents.find(d => d.fullName === fullName)?.saved;
      });
    }
    if (name === "wps_close") backups.delete(d.fullName);
    return note ? { ...r, backup: note } : r;
  } finally { if (copy) fs.rmSync(copy, { force: true }); }
}

const out = (m) => process.stdout.write(JSON.stringify({ jsonrpc: "2.0", ...m }) + "\n");
let chain = Promise.resolve(); // edits run strictly in order
async function handle(m) {
  if (m.id === undefined) return;
  if (m.method === "initialize") return out({ id: m.id, result: { protocolVersion: m.params?.protocolVersion || "2025-06-18", capabilities: { tools: {} }, serverInfo: { name: "wps-live", version: VERSION }, instructions: "Edits files that are open in WPS while the user watches: documents (most wps_ tools), workbooks (wps_sheet_), presentations (wps_slides_). Start with wps_info, then read. Document edits are tracked changes by default; workbook and presentation edits are not tracked, so keep the returned previous content. Use exact full text for expect. Read before each edit group. On a conflict read the affected document again, never blindly retry. After layout changes, look at the pages with wps_preview. Never print without a clear yes. Save with wps_save when a group of edits is done." } });
  if (m.method === "ping") return out({ id: m.id, result: {} });
  if (m.method === "tools/list") return out({ id: m.id, result: { tools: Object.entries(TOOLS).map(([name, t]) => ({ name, description: t.description, inputSchema: t.inputSchema, annotations: { readOnlyHint: /^wps_(info|read.*|list_.*|preview|sheet_read|sheet_find|slides_read)$/.test(name) } })) } });
  if (m.method === "tools/call") {
    try { const r = await call(m.params.name, m.params.arguments || {}); out({ id: m.id, result: r.content ? r : { content: [{ type: "text", text: JSON.stringify(r) }] } }); }
    catch (e) { out({ id: m.id, result: { isError: true, content: [{ type: "text", text: e.message }] } }); }
    return;
  }
  out({ id: m.id, error: { code: -32601, message: "method not found" } });
}
readline.createInterface({ input: process.stdin }).on("line", (l) => {
  if (!l.trim()) return; let m; try { m = JSON.parse(l); } catch { return out({ id: null, error: { code: -32700, message: "parse error" } }); }
  if (m?.method==="notifications/cancelled") {
    controllers.get(m.params?.requestId)?.abort();
    return;
  }
  if (!m || m.id===undefined) return;
  const ctrl=new AbortController();
  ctrl.key=sessionId+"/"+JSON.stringify(m.id);
  controllers.set(m.id,ctrl);
  chain=chain.then(async()=>{
    active=ctrl;
    try { if(!ctrl.signal.aborted) await handle(m); }
    finally { active=undefined; controllers.delete(m.id); }
  }).catch(e=>console.error(e));
});
