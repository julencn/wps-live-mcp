// Shared by the three add-ins: polls the local bridge and runs named operations from a fixed list.
// Pure helpers are at the top so test.mjs can check them outside WPS; the add-ins use them as globals.
const CM = 72 / 2.54;
const round = (v, n) => Math.round(v * 10 ** n) / 10 ** n;
// WPS stores colours as blue-green-red.
const bgr = (h) => { const m = /^#?([0-9a-f]{2})([0-9a-f]{2})([0-9a-f]{2})$/i.exec(h); if (!m) throw new Error("color must be #RRGGBB"); return parseInt(m[3] + m[2] + m[1], 16); };
const hex = (v) => (v === 9999999 ? "mixed" : v < 0 || v > 0xffffff ? "auto" : "#" + [v & 255, (v >> 8) & 255, v >> 16].map((x) => x.toString(16).padStart(2, "0")).join(""));
function matchesExpected(text, expect) {
  if (typeof expect !== "string") return false;
  return text === expect;
}

if (typeof module !== "undefined") Object.assign(module.exports, { bgr, hex, matchesExpected });
else (function () {
  const { token, version, component } = window.WPS_LIVE, app = () => window.Application, fail = (m) => { throw new Error(m); };
  function send(path, data, done) {
    const x = new XMLHttpRequest();
    x.open("POST", path, true); x.timeout = 30000;
    x.setRequestHeader("Content-Type", "application/json"); x.setRequestHeader("X-Token", token);
    x.onload = () => { let r = null; try { r = JSON.parse(x.responseText); } catch (e) {} done && done(x.status === 200 ? null : x.status, r); };
    x.onerror = x.ontimeout = () => done && done("network");
    let payload;
    try { payload=JSON.stringify(data || {}); } catch (_) { payload=null; }
    if (path==="/result" && (!payload || payload.length>15000000)) {
      payload=JSON.stringify({id:data.id,component,error:"operation ran, but its reply was too large or not serializable; read back smaller ranges before retrying"});
    }
    x.send(payload);
  }
  // Every operation names its file, so a switched tab can never receive the edit.
  function pick(list, name) {
    const hits = [];
    for (let i = 1; i <= list.Count; i++) { const d = list.Item(i); if (d.FullName === name) return d; if (d.Name === name) hits.push(d); }
    if (hits.length > 1) fail("several open files are called " + name + "; use fullName");
    return hits[0] || fail("document not open: " + name);
  }
  function start(ops) {
    const loop = () => send("/poll", { version, component }, (err, cmd) => {
      if (err) return setTimeout(loop, 2000);
      if (cmd && cmd.reload) return setTimeout(() => location.reload(), 200);
      if (!cmd || !cmd.id) return setTimeout(loop, 0);
      const out = { id: cmd.id, component };
      try { if (!Object.prototype.hasOwnProperty.call(ops, cmd.op)) fail("unknown operation " + cmd.op); out.result = ops[cmd.op](cmd.args || {}); } catch (e) { out.error = String((e && e.message) || e); }
      send("/result", out, () => setTimeout(loop, 0));
    });
    send("/log", { event: "loaded", component, version }); loop();
  }
  window.onerror = (m, s, l) => send("/log", { component, error: String(m), line: l });
  window.OnAddinLoad = () => true; window.OnAction = () => true;
  window.wpsLive = { app, fail, pick, start };
})();
