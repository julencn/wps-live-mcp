// Shared by the live tests: talks to the MCP server like a client does. The tests rewrite their file,
// so only files called ...测试... are accepted.
import { spawn } from "node:child_process"; import readline from "node:readline"; import fs from "node:fs"; import path from "node:path"; import { fileURLToPath } from "node:url";
export const ROOT = path.dirname(path.dirname(fileURLToPath(import.meta.url))), TEST = path.join(ROOT, "test");
const BLANK = "/Applications/wpsoffice.app/Contents/Resources/office6/mui/zh_CN/templates/newfile";
export function blank(name) { if (!name.includes("测试")) throw new Error("use a test file"); fs.mkdirSync(TEST, { recursive: true }); const f = path.join(TEST, name); fs.copyFileSync(BLANK + path.extname(name), f); return f; }
export async function session(file, mine) {
  const D = path.basename(file); if (!D.includes("测试")) { console.error("refused: use a test document"); process.exit(2); }
  const p = spawn(process.execPath, [path.join(ROOT, "mcp.mjs")], { stdio: ["pipe", "pipe", "inherit"] }), wait = new Map(), used = new Set(), began = Date.now(); let id = 0, bad = 0, n = 0;
  readline.createInterface({ input: p.stdout }).on("line", (l) => { const m = JSON.parse(l); wait.get(m.id)?.(m); });
  const rpc = (method, params) => new Promise((ok) => { wait.set(++id, ok); p.stdin.write(JSON.stringify({ jsonrpc: "2.0", id, method, params }) + "\n"); });
  const call = async (name, a, want) => {
    used.add("wps_" + name); const t = Date.now(), r = (await rpc("tools/call", { name: "wps_" + name, arguments: a })).result, ok = !r.isError === want; n++;
    if (!ok) bad++; if (!ok || Date.now() - t > 3000) console.log(ok ? "slow" : "FAIL", want ? name : name + " (refusal)", Date.now() - t + "ms", ok ? "" : r.content[0].text.slice(0, 300));
    if (r.content.some((c) => c.type === "image")) return r; try { return JSON.parse(r.content[0].text); } catch { return { text: r.content[0].text }; }
  };
  const check = (l, v, got) => { n++; if (!v) { bad++; console.log("FAIL   -", l, JSON.stringify(got)?.slice(0, 400)); } };
  await rpc("initialize", { protocolVersion: "2025-06-18" }); const tools = (await rpc("tools/list")).result.tools.map((t) => t.name).filter(mine);
  const images = (r, dir, prefix) => { fs.mkdirSync(dir, { recursive: true }); (r.content || []).filter((x) => x.type === "image").forEach((x, k) => fs.writeFileSync(path.join(dir, prefix + (k + 1) + ".png"), Buffer.from(x.data, "base64"))); };
  return { D, call, check, raw: async (name,a)=>(await rpc("tools/call",{name:"wps_"+name,arguments:a})).result, images, c: (name, a = {}) => call(name, { document: D, ...a }, true), no: (name, a = {}) => call(name, { document: D, ...a }, false),
    end() { const missed = tools.filter((x) => !used.has(x)); check("every tool exercised", !missed.length, missed); console.log(bad ? `${bad} of ${n} FAILED` : `ALL ${n} PASS`, `${used.size} tools, ${((Date.now() - began) / 1000).toFixed(1)}s`); p.stdin.end(); process.exitCode = bad ? 1 : 0; } };
}
