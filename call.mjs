// usage: node call.mjs <status | op> [json args] [writer | et | wpp]
import fs from "node:fs";
const token = fs.readFileSync(new URL(".token", import.meta.url), "utf8");
const [op, args = "{}", component = "writer"] = process.argv.slice(2);
const r = await fetch("http://127.0.0.1:38917/" + (op === "status" ? "status" : "call"), { method: "POST", headers: { "X-Token": token }, body: JSON.stringify({ op, component, args: JSON.parse(args) }) });
console.log(r.status, await r.text());
