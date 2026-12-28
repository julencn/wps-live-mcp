#!/usr/bin/env node
// node setup.mjs install | uninstall | doctor
// Registers the add-in with WPS, runs the bridge at login, and adds the MCP server to Claude Code.
import fs from "node:fs"; import os from "node:os"; import path from "node:path"; import { execFileSync, spawnSync } from "node:child_process"; import { fileURLToPath } from "node:url";

const ROOT = path.dirname(fileURLToPath(import.meta.url)), HOME = os.homedir(), LABEL = "local.wps-live.bridge", UID = process.getuid?.();
const CONTAINER = path.join(HOME, "Library/Containers/com.kingsoft.wpsoffice.mac/Data"), PUBLISH = path.join(CONTAINER, ".kingsoft/wps/jsaddons/publish.xml");
const PLIST = path.join(HOME, "Library/LaunchAgents", LABEL + ".plist");
const ENTRY = [["wps-live", "wps", ""], ["wps-live-et", "et", "et/"], ["wps-live-wpp", "wpp", "wpp/"]].map(([name, type, dir]) => `  <jspluginonline name="${name}" type="${type}" url="http://127.0.0.1:38917/${dir}" enable="enable_dev" install="null"/>\n`).join("");
const EMPTY = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<jsplugins>\n</jsplugins>\n';
const xml = (s) => s.replace(/[&<>]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;" })[c]);

// publish.xml is shared with other add-ins: only our own entry is ever added or removed.
export const removeEntry = (s) => s.replace(/[ \t]*<jspluginonline\b[^>]*\bname="wps-live(?:-et|-wpp)?"[^>]*\/>\r?\n?/g, "");
export const addEntry = (s) => {
  s = removeEntry(s || EMPTY).replace(/<jsplugins\s*\/>/, "<jsplugins>\n</jsplugins>");
  if (!s.includes("</jsplugins>")) throw new Error("publish.xml has an unknown format; not changed: " + PUBLISH);
  return s.replace("</jsplugins>", ENTRY + "</jsplugins>");
};

const has = (cmd) => spawnSync("/usr/bin/which", [cmd], { encoding: "utf8" }).stdout.trim();
// Prefer the stable symlink on PATH: the real path of a Homebrew node changes with every upgrade.
const node = () => { const p = has("node"); return p && fs.realpathSync(p) === fs.realpathSync(process.execPath) ? p : process.execPath; };
const quiet = (cmd, args) => spawnSync(cmd, args, { encoding: "utf8" });
const read = (f) => (fs.existsSync(f) ? fs.readFileSync(f, "utf8") : "");
export function validStatus(s) {
  return !!s && !s.error && ["writer","wpp","et"].every(c=>{
    const h=s[c];
    return h && typeof h.connected==="boolean" && (h.seenMsAgo===null ||
      (Number.isFinite(h.seenMsAgo) && h.seenMsAgo>=0));
  });
}
let statusFailure="";
const status = async () => {
  try {
    const t=read(path.join(ROOT,".token")).trim();
    if (!t) { statusFailure="本目录缺少连接信息"; return null; }
    const r=await fetch("http://127.0.0.1:38917/status",{method:"POST",headers:{"X-Token":t},signal:AbortSignal.timeout(3000)});
    if (!r.ok) { statusFailure="服务返回 HTTP "+r.status+"，检查客户端和服务目录是否一致"; return null; }
    const s=await r.json();
    if (!validStatus(s)) {statusFailure="服务没有返回有效的组件状态";return null;}
    return s;
  } catch { statusFailure="无法连接本地服务，请检查 server.log"; return null; }
};
const until = async (f, ms) => { for (const end = Date.now() + ms; Date.now() < end; await new Promise((r) => setTimeout(r, 250))) if (await f()) return true; return false; };

function requirements() {
  if (process.platform !== "darwin") throw new Error("only macOS is supported");
  if (Number(process.versions.node.split(".")[0]) < 20) throw new Error("Node.js 20 or later is needed");
  if (!fs.existsSync("/Applications/wpsoffice.app")) throw new Error("WPS Office was not found in /Applications");
  if (!fs.existsSync(CONTAINER)) throw new Error("open WPS once, then run this again");
}
async function install() {
  requirements();
  fs.mkdirSync(path.dirname(PUBLISH), { recursive: true }); fs.writeFileSync(PUBLISH, addEntry(read(PUBLISH)));
  fs.mkdirSync(path.dirname(PLIST), { recursive: true });
  const log = xml(path.join(ROOT, "server.log"));
  fs.writeFileSync(PLIST, `<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE plist PUBLIC "-//Apple//DTD PLIST 1.0//EN" "http://www.apple.com/DTDs/PropertyList-1.0.dtd">
<plist version="1.0"><dict>
  <key>Label</key><string>${LABEL}</string>
  <key>ProgramArguments</key><array><string>${xml(node())}</string><string>${xml(path.join(ROOT, "server.mjs"))}</string></array>
  <key>RunAtLoad</key><true/><key>KeepAlive</key><true/><key>ThrottleInterval</key><integer>10</integer>
  <key>StandardOutPath</key><string>${log}</string><key>StandardErrorPath</key><string>${log}</string>
</dict></plist>
`);
  quiet("/bin/launchctl", ["bootout", `gui/${UID}/${LABEL}`]);
  await until(() => quiet("/bin/launchctl", ["print", `gui/${UID}/${LABEL}`]).status !== 0, 5000);
  execFileSync("/bin/launchctl", ["bootstrap", `gui/${UID}`, PLIST]);
  if (!(await until(status, 8000))) throw new Error("the bridge did not start; see server.log");
  const claude = has("claude"), command = [node(), path.join(ROOT, "mcp.mjs")];
  if (claude) { quiet(claude, ["mcp", "remove", "wps-live", "-s", "user"]); execFileSync(claude, ["mcp", "add", "-s", "user", "wps-live", "--", ...command], { stdio: "ignore" }); console.log("已加入 Claude Code（所有项目可用）"); }
  console.log("其他 MCP 客户端可用这段配置：\n" + JSON.stringify({ mcpServers: { "wps-live": { command: command[0], args: [command[1]] } } }, null, 2));
  console.log("\n安装完成。请重启 WPS 并打开一个文档，再重开 Claude Code 会话。");
}
async function uninstall() {
  quiet("/bin/launchctl", ["bootout", `gui/${UID}/${LABEL}`]); fs.rmSync(PLIST, { force: true });
  if (fs.existsSync(PUBLISH)) { const s = removeEntry(read(PUBLISH)); if (/<jsplugin/.test(s.replace(/<\/?jsplugins\s*\/?>/g, ""))) fs.writeFileSync(PUBLISH, s); else fs.rmSync(PUBLISH); }
  const claude = has("claude"); if (claude) quiet(claude, ["mcp", "remove", "wps-live", "-s", "user"]);
  console.log("已卸载，重启 WPS 后“AI 写作”标签消失。程序文件和 backups/ 里的备份仍保留在：\n" + ROOT);
}
async function doctor() {
  let bad = 0; const line = (ok, name, fix) => { if (!ok) bad++; console.log((ok ? "✔ " : "✘ ") + name + (ok ? "" : " → " + fix)); };
  try { requirements(); line(true, "系统、Node.js、WPS"); } catch (e) { line(false, "系统、Node.js、WPS", e.message); }
  line(["wps-live", "wps-live-et", "wps-live-wpp"].every((n) => read(PUBLISH).includes(`name="${n}"`)), "加载项已注册（文字、表格、演示）", "运行 node setup.mjs install");
  const s = await status(); line(!!s, "本地服务运行中", statusFailure);
  // Each component loads its add-in with its first open file, so one that is not in use is not a fault.
  const live = Object.entries({ writer: "文字", et: "表格", wpp: "演示" }).filter(([c]) => s?.[c]?.connected || (s?.[c]?.seenMsAgo ?? 1e9) < 40000).map(([, n]) => n);
  if(s) line(live.length > 0, "WPS 已连接" + (live.length ? "：" + live.join("、") : ""), "在 WPS 打开一个文件；已打开则重启 WPS");
  const claude = has("claude");
  if (claude) {
    const r=quiet(claude,["mcp","get","wps-live"]);
    if (r.stdout.includes("Not checked") && r.stdout.includes("folder not trusted"))
      console.log("• 当前目录未获 Claude Code 信任，跳过 Claude 连接检查。可在已信任的项目中运行 claude mcp get wps-live。");
    else line(r.status===0 && r.stdout.includes("Connected"),"Claude Code 能启动 MCP","运行 claude mcp get wps-live 查看连接状态");
  }
  process.exitCode = bad ? 1 : 0;
}
if (process.argv[1] && fs.realpathSync(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const run = { install, uninstall, doctor }[process.argv[2]];
  if (!run) { console.error("usage: node setup.mjs install | uninstall | doctor"); process.exit(2); }
  run().catch((e) => { console.error("失败：" + e.message); process.exit(1); });
}
