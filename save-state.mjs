// Writer can return from Save before Saved settles. Only observe the same
// file: never re-save later edits or use a forced close as a workaround.
export async function confirmWriterSave(result, readSaved, sleep = ms => new Promise(done => setTimeout(done, ms))) {
  let consecutive = result.saved ? 1 : 0;
  for (const delay of [100, 150, 250, 400, 600]) {
    await sleep(delay);
    const state = await readSaved(result.fullName);
    if (state == null) break;
    consecutive = state ? consecutive + 1 : 0;
    if (consecutive >= 2) return { ...result, saved: true };
  }
  return { ...result, saved: false, note: "Could not confirm a stable saved state. Leave the file open and check for new edits." };
}
