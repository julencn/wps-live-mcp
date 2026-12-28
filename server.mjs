// Local bridge between a client on this machine and the WPS add-ins (Writer, Spreadsheets, Presentation).
// Loopback only. Clients need the token; the add-in page gets it injected.
import http from "node:http";
import fs from "node:fs";
import path from "node:path";
import crypto from "node:crypto";
import { fileURLToPath } from "node:url";

const PORT=38917;
export function createBridge(ROOT) {
  // One channel per WPS component. The path is the add-in URL registered in publish.xml. Writer stays at
  // the root: WPS asks the user to approve an add-in again when its address changes.
  const COMPONENTS = { writer: "/", et: "/et/", wpp: "/wpp/" };
  const FILES = { "": "index.html", "index.html": "index.html", "core.js": "core.js", "ops.js": null, "ribbon.xml": "ribbon.xml", "manifest.xml": "manifest.xml" };
  const TYPES = { ".html": "text/html", ".js": "text/javascript", ".xml": "text/xml" };
  // Kept across restarts so an add-in that is already loaded can reconnect.
  const TOKEN_FILE = path.join(ROOT, ".token");
  if (!fs.existsSync(TOKEN_FILE)) fs.writeFileSync(TOKEN_FILE, crypto.randomBytes(24).toString("hex"), { mode: 0o600 });
  const TOKEN = fs.readFileSync(TOKEN_FILE, "utf8").trim();
  const addin = (f) => path.join(ROOT, "addin", f);
  const version = (c) => crypto.createHash("sha256").update(["core.js", "index.html", c + ".js"].map((f) => fs.readFileSync(addin(f), "utf8")).join("\n")).digest("hex").slice(0, 12);

  const pending = new Map();
  // `waiters` holds one open request per WPS window that loaded the add-in.
  const channels = Object.fromEntries(Object.keys(COMPONENTS).map((c) => [c, { queue: [], waiters: [], lastSeen: 0 }]));
  const epoch = crypto.randomUUID();
  const fileVersions = new Map(), recent = new Map();
  const current = key => fileVersions.get(key) || epoch;
  // One native request at a time per component, even with multiple pollers.
  function finish(id, status, value) {
    const p=pending.get(id);
    if (!p) return;
    pending.delete(id);
    clearTimeout(p.timer);
    const h=channels[p.c], i=h.queue.findIndex(q=>q.id===id);
    if (i>=0) h.queue.splice(i,1);
    if (h.active===id) h.active=null;
    if (!p.res.destroyed && !p.res.writableEnded) json(p.res,status,value);
    queueMicrotask(()=>pump(p.c));
  }
  function duplicate(key) {
    const now=Date.now();
    for (const [k,t] of recent) {
      if(t>now && recent.size<4096) break;
      recent.delete(k);
    }
    if (recent.has(key)) return true;
    recent.set(key,now+300000);
    return false;
  }

  const log = (...a) => console.log(new Date().toISOString(), ...a);
  const json = (res, code, body) => { res.writeHead(code, { "Content-Type": "application/json; charset=utf-8", "Cache-Control": "no-store" }); res.end(JSON.stringify(body)); };
  const body = (req) => new Promise((ok, no) => {
    let s = ""; req.setEncoding("utf8");
    let tooLarge=false;
    req.on("error",no);
    req.on("data", (c) => {
      if (tooLarge) return;
      s+=c;
      if(s.length>16e6){ tooLarge=true; s=""; no(new Error("request too large; reduce page size")); }
    });
    req.on("end", () => { try { ok(JSON.parse(s || "{}")); } catch (e) { no(e); } });
  });
  function pump(c) {
    const { waiters, queue } = channels[c];
    const channel=channels[c];
    while (!channel.active && waiters.length && queue.length) {
      const cmd=queue[0], p=pending.get(cmd.id);
      if (!p) { queue.shift(); continue; }
      if (p.res.destroyed) { finish(cmd.id,499,{}); continue; }
      if (p.expected !== undefined && current(p.key)!==p.expected) {
        finish(cmd.id,409,{error:"document changed in another MCP session or bridge restarted; read it again before editing"});
        continue;
      }
      const w=waiters.pop(); clearTimeout(w.timer);
      if (w.res.destroyed) continue;
      if (w.version!==version(c)) { json(w.res,200,{reload:true}); continue; }
      channel.active=cmd.id;
      if (p.write && p.key) fileVersions.set(p.key,cmd.id);
      json(w.res,200,queue.shift());
    }
  }

  return http.createServer(async (req, res) => {
    try {
      const port=req.socket.localPort;
      const url = new URL(req.url, `http://127.0.0.1:${port}`);
      const origin = req.headers.origin;
      if (req.headers.host !== `127.0.0.1:${port}` || (origin && origin !== `http://127.0.0.1:${port}`)) return json(res, 403, { error: "forbidden" });
      const cut = url.pathname.lastIndexOf("/") + 1, file = url.pathname.slice(cut), page = Object.keys(COMPONENTS).find((c) => COMPONENTS[c] === url.pathname.slice(0, cut));
      if (req.method === "GET" && page && Object.hasOwn(FILES, file)) {
        const f = FILES[file] || page + ".js";
        res.writeHead(200, { "Content-Type": TYPES[path.extname(f)] + "; charset=utf-8", "Cache-Control": "no-store" });
        return res.end(fs.readFileSync(addin(f), "utf8").replace("__TOKEN__", TOKEN).replace("__VERSION__", version(page)).replace("__COMPONENT__", page));
      }
      if (req.headers["x-token"] !== TOKEN) return json(res, 401, { error: "bad token" });
      if (url.pathname === "/status") return json(res, 200, Object.fromEntries(Object.entries(channels).map(([c, h]) => [c, { connected: h.waiters.length > 0, seenMsAgo: h.lastSeen ? Date.now() - h.lastSeen : null }])));
      if (url.pathname === "/log") { log("ADDIN", JSON.stringify(await body(req))); return json(res, 200, {}); }
      if (url.pathname === "/poll") {
        const { version: v, component: c } = await body(req), h = Object.hasOwn(channels, c) && channels[c];
        if (!h) return json(res, 400, { error: "unknown component" });
        h.lastSeen = Date.now();
        if (v !== version(c)) return json(res, 200, { reload: true });
        const w = { res, version: v };
        const drop = () => { const i = h.waiters.indexOf(w); if (i >= 0) h.waiters.splice(i, 1); clearTimeout(w.timer); return i >= 0; };
        w.timer = setTimeout(() => { if (drop()) json(res, 200, {}); }, 20000);
        h.waiters.push(w); res.on("close", drop);
        return pump(c);
      }
      if (url.pathname === "/result") {
        const r = await body(req);
        const p=pending.get(r.id);
        if (!p || p.c!==r.component || channels[p.c].active!==r.id)
          return json(res,409,{error:"unknown or expired delivery"});
        if (p.op==="info" && Array.isArray(r.result?.documents)) {
          for(const d of r.result.documents) d.bridgeVersion=current(p.c+"|"+d.fullName);
        }
        finish(r.id,200,{...r,fileVersion:p.key ? current(p.key) : undefined});
        return json(res, 200, {});
      }
      if (url.pathname === "/call") {
        const { op, args, component: c = "writer", requestId, expected } = await body(req);
        if (!Object.hasOwn(channels, c) || !/^[a-z_]+$/.test(op)) return json(res, 400, { error: "unknown component or op" });
        const { queue, waiters, lastSeen } = channels[c]; // the add-in refuses names outside its own fixed list
        // A loaded add-in asks for work at least every 20 seconds.
        if (!waiters.length && Date.now() - lastSeen > 45000) return json(res, 503, { error: lastSeen ? "WPS is not answering; a dialog may be open in WPS" : "add-in not connected; nothing ran" });
        if(res.destroyed) return;
        const id=crypto.randomUUID(), key=args?.document ? c+"|"+args.document : null;
        const write=!/^(info|read|read_format|read_layout|read_table|list_captions|list_review|sheet_find|sheet_read|slides_read|export_pdf)$/.test(op)
          && !(op==="sheet_chart" && args?.action==="export");
        if (write && requestId && duplicate(requestId)) return json(res,409,{error:"duplicate request; read back before retrying"});
        const timer=setTimeout(()=>{
          const active=channels[c].active===id;
          finish(id,504,{error:active ? "delivered but no reply; outcome unknown, read back before retrying" : "queued request expired; nothing ran"});
        },/^(save|export_pdf)$/.test(op)?120000:30000);
        pending.set(id,{res,timer,c,key,op,write,expected:write ? expected : undefined});
        queue.push({id,op,args:args || {}});
        res.on("close",()=>{
          // A delivered operation may already have modified WPS. Keep the
          // channel locked until its actual reply or timeout.
          if (pending.has(id) && channels[c].active!==id) finish(id,499,{});
        });
        return pump(c);
      }
      json(res, 404, { error: "not found" });
    } catch (e) { log("ERR", e.message); if (!res.headersSent) json(res, 500, { error: e.message }); }
  });
}
if (process.argv[1] && fs.realpathSync(process.argv[1])===fileURLToPath(import.meta.url)) {
  createBridge(path.dirname(fileURLToPath(import.meta.url))).listen(PORT,"127.0.0.1",()=>console.log(new Date().toISOString(),"listening",PORT));
}
