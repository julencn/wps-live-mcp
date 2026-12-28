// osascript -l JavaScript quiet-open.js <file> <seconds>
// Opens a file in WPS and hands the keyboard straight back whenever WPS brings itself forward.
// Prints how long WPS was in front, in milliseconds.
ObjC.import("AppKit");
function run([file, seconds]) {
  const ws = $.NSWorkspace.sharedWorkspace, WPS = "com.kingsoft.wpsoffice.mac", tick = () => $.NSRunLoop.currentRunLoop.runUntilDate($.NSDate.dateWithTimeIntervalSinceNow(0.015));
  const front = () => ws.frontmostApplication, user = front(), own = user.bundleIdentifier.js === WPS;
  const t = $.NSTask.alloc.init; t.launchPath = "/usr/bin/open"; t.arguments = $(["-g", "-a", "/Applications/wpsoffice.app", file]); t.launch;
  let stolen = 0, times = 0, last = Date.now(), was = false; const end = last + Number(seconds) * 1000;
  while (Date.now() < end) {
    tick(); const now = Date.now(), is = !own && front().bundleIdentifier.js === WPS;
    if (is) { stolen += now - last; if (!was) times++; user.activateWithOptions(2); }
    was = is; last = now;
  }
  return JSON.stringify({ stolenMs: stolen, times, userWasInWps: own });
}
