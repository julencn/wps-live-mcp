import fs from "node:fs";
import path from "node:path";
import {randomUUID} from "node:crypto";

// The subset of JSON Schema used by all tools in tools.mjs. Validate before
// looking up a document or sending any work to WPS.
function check(p, v, key) {
  const fail = why => { throw new Error(key + " " + why); };
  if (p.anyOf) {
    for (const option of p.anyOf) {
      try { check(option, v, key); return; } catch {}
    }
    fail("does not match any supported form");
  }
  if (Object.hasOwn(p, "const") && v !== p.const) fail("must be " + p.const);
  if (p.enum && !p.enum.includes(v)) fail("must be one of " + p.enum.join(", "));
  if (p.type) {
    const kind = v === null ? "null" : Array.isArray(v) ? "array" : typeof v;
    if (![p.type].flat().some(t => t === kind || t === "integer" && Number.isInteger(v))) fail("must be " + p.type);
  }
  if (typeof v === "number" && (!Number.isFinite(v) || v < p.minimum || v > p.maximum)) fail("is outside the allowed range");
  if (Array.isArray(v)) {
    if (v.length < p.minItems || v.length > p.maxItems) fail("has an invalid number of entries");
    if (p.items) v.forEach((item,i) => check(p.items, item, key + "[" + i + "]"));
  }
  if (p.properties) {
    for (const k of p.required || []) if (!Object.hasOwn(v,k)) fail("is missing " + k);
    for (const [k,x] of Object.entries(v)) {
      if (Object.hasOwn(p.properties,k)) check(p.properties[k],x,key+"."+k);
      else if (p.additionalProperties === false) fail("has unknown argument " + k);
    }
  }
}
export function checkPages(pages,total=Number.MAX_SAFE_INTEGER) {
  if(pages===undefined) return;
  if(!/^[1-9]\d*(?:-[1-9]\d*)?(?:,[1-9]\d*(?:-[1-9]\d*)?)*$/.test(pages))
    throw new Error("pages must look like 1-3 or 2,5");
  for(const part of pages.split(",")) {
    const [lo,hi=lo]=part.split("-").map(Number);
    if(lo>hi || hi>total) throw new Error("invalid page range "+part+" for "+total+" pages");
  }
}
export function validate(name, schema, a) {
  check(schema,a,name);
  if(name==="wps_print") checkPages(a.pages);
  if(name==="wps_preview" && a.to<(a.from || 1)) throw new Error("last page must be at or after first page");
  if(a.columnWidthsCm?.some(w=>w<=0)) throw new Error("column widths must be positive");
  if (a.match === "") throw new Error("match must not be empty");
  if (name === "wps_insert" && a.items.some(x => /[\r\n]/.test(x.text))) throw new Error("one paragraph per item");
  if (name === "wps_set_list" && a.paragraphs.some((n,i) => n !== a.paragraphs[0] + i)) throw new Error("use consecutive paragraphs in ascending order");
  if (a.revisions && new Set(a.revisions).size !== a.revisions.length) throw new Error("duplicate revision indices");
  for (const style of [a,a.title,a.body,a.highlight]) {
    if (!style || typeof style !== "object") continue;
    for(const k of ["size","widthCm","heightCm","columnWidth","rowHeight","lineWidth","lineSpacing","lineSpacingPt"])
      if(style[k]<=0) throw new Error(k+" must be positive");
    for (const k of ["color","background","fill","line"]) {
      const v=style[k];
      if (v === undefined || (k==="fill" || k==="line") && v==="none" && style===a) continue;
      if (!/^#?[0-9a-f]{6}$/i.test(v)) throw new Error(k+" must be #RRGGBB");
    }
  }
  if (a.highlight?.when==="between" && a.highlight.value2===undefined) throw new Error("between needs value2");
  if (a.dropdown && (a.dropdown.some(x=>!x || x.includes(",")) || a.dropdown.join(",").length>255)) throw new Error("invalid dropdown choices");
}

// Publish a complete sibling temporary file, using link for atomic no-clobber.
export function publish(src,dest,overwrite) {
  const tmp=path.join(path.dirname(dest),".wps-live-"+randomUUID());
  fs.copyFileSync(src,tmp,fs.constants.COPYFILE_EXCL);
  try {
    if (overwrite) fs.renameSync(tmp,dest);
    else {
      try { fs.linkSync(tmp,dest); }
      catch (e) {
        if (e.code === "EEXIST") throw new Error("file exists; pass overwrite=true to replace it: "+dest);
        if (!["ENOTSUP","EPERM","EOPNOTSUPP"].includes(e.code)) throw e;
        fs.copyFileSync(tmp,dest,fs.constants.COPYFILE_EXCL);
      }
    }
  } finally { fs.rmSync(tmp,{force:true}); }
}

// WPS occasionally drops a background open during a component switch.
// A similarly named document (e.g. a cloud copy) cannot confirm the target.
export async function confirmOpen(file, list, launch, wait, signal) {
  const base=path.basename(file);
  let lastFailure="", stolen=0;
  const check=async()=>{
    signal?.throwIfAborted();
    try {
      const info=await list();
      lastFailure=info.notAnswering?.map(x=>x.kind).join(", ")||"";
      return info.documents.find(d=>{
        if(d.fullName===file) return true;
        if(!d.fullName || !path.isAbsolute(d.fullName)) return false;
        try { return fs.realpathSync(d.fullName)===fs.realpathSync(file); } catch { return false; }
      });
    } catch(e) { signal?.throwIfAborted(); lastFailure=e.message; }
  };
  for(let round=0;round<3;round++) {
    const known=await check();
    if(known) return {opened:base,fullName:known.fullName,...(round?{wpsInFrontMs:stolen}:{alreadyOpen:true})};
    signal?.throwIfAborted();
    stolen+=launch().stolenMs;
    for(let i=0;i<16;i++) {
      const d=await check();
      if(d) return {opened:base,fullName:d.fullName,wpsInFrontMs:stolen};
      await wait(300);
    }
  }
  const after=await check();
  if(after) return {opened:base,fullName:after.fullName,wpsInFrontMs:stolen};
  throw new Error("WPS did not confirm opening "+file+". Check dialogs and the exact path in wps_info before retrying or editing."+(lastFailure?" Last status: "+lastFailure:""));
}
