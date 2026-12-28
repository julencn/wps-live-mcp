import fs from "node:fs";
import path from "node:path";
import os from "node:os";
import {publish} from "./guard.mjs";

// Offline snapshot. Never interpolate document content in HTML attributes, URLs or CSS.
const escape=s=>String(s).replaceAll("&","&amp;").replaceAll("<","&lt;").replaceAll(">","&gt;");
export function reviewHtml({notes,totalRevisions},name) {
  const rows=notes.map(({i,body,original,current})=>{
    const pending=original!==current;
    const old=original===null ? '<small class="old">原文范围不确定，请在 WPS 中核对</small>' :
      pending && original ? '<del>'+escape(original)+'</del>' : '';
    const active=current ? '<ins>'+escape(current)+'</ins>' :
      pending ? '<small class="gone">删除原文</small><small class="point">位置批注</small>' : '<small>位置批注</small>';
    return '<article><span class="number">'+escape(String(i).padStart(2,"0"))+'</span><div class="copy">'+old+active+
      '</div><aside><b>备注</b>'+escape(body)+'</aside></article>';
  }).join("\n");
  const changes=notes.some(n=>n.original!==n.current);
  return `<!doctype html>
<html lang="zh-CN"><head><meta charset="utf-8">
<meta http-equiv="Content-Security-Policy" content="default-src 'none'; style-src 'unsafe-inline'">
<meta name="viewport" content="width=device-width,initial-scale=1"><title>批注对照 · ${escape(name)}</title>
<style>
*{box-sizing:border-box}body{margin:0 auto;background:#f6f6f3;color:#172a38;font:16px/1.65 -apple-system,"PingFang SC",sans-serif;max-width:1060px;padding:5vw 4vw}
header{border-top:4px solid #173a50;padding-top:18px}h1{font-size:clamp(24px,4vw,36px);margin:5px 0;letter-spacing:.02em}p,footer,small{color:#536675;font-size:14px;margin:6px 0}p,aside,.copy{overflow-wrap:anywhere}
main{margin:22px 0}input{margin:0 5px;accent-color:#154e77}label{cursor:pointer;margin-right:16px}label small{display:inline}
section{margin-top:15px;background:white;border-top:1px solid #ced9df}
article{display:grid;grid-template-columns:2.5rem 1.45fr 1fr;gap:14px;align-items:baseline;border-bottom:1px solid #d7dfe1;padding:19px 20px;break-inside:avoid}
.number{font:14px ui-monospace,monospace;color:#607581}.copy{font-size:19px;white-space:pre-wrap}
aside{white-space:pre-wrap;border-left:3px solid #db9b35;padding-left:14px;font-size:15px;color:#3d4851}
b{font-size:13px;color:#87510b;margin-right:10px}del{box-decoration-break:clone;-webkit-box-decoration-break:clone;padding:.04em .16em}
del{color:#a72e44;background:#ffe7ea;margin-right:.5em;text-decoration-thickness:1.4px}
ins{color:#000;background:transparent;font-weight:400;text-decoration:none;border:0}
.point,#final:checked~section :is(del,.old,.gone){display:none}#final:checked~section .point{display:inline}
footer{border-top:1px solid #d8dfdf;padding-top:13px}
@media(max-width:650px){article{grid-template-columns:1.5em 1fr;gap:10px;padding:15px 12px}aside{grid-column:2}.copy{font-size:17px}label{font-size:14px}}
@media print{body{padding:0;background:white;print-color-adjust:exact;-webkit-print-color-adjust:exact}input,label{display:none}}
</style></head><body>
<header><p>WPS 文字　/　${escape(name)}</p><h1>批注对照</h1>
<p>${notes.length} 条备注　·　全文有 ${totalRevisions} 条待处理修订。这里只列出批注覆盖的文字。</p></header>
<main>${changes ? '<input type="radio" name="mode" id="all" checked><label for="all">原文与新文</label><input type="radio" name="mode" id="final"><label for="final">预览接受后</label><p>红色删除线表示原文，黑色正文为保留的文字。</p>' : ''}
<section>${rows || '<p>当前文档没有批注。</p>'}</section></main>
<footer>本页是导出时的快照。处理修订请回到 WPS，修改后可重新导出。</footer></body></html>`;
}

export function exportReview(snapshot,name,args) {
  if(!path.isAbsolute(args.path) || !/\.html$/i.test(args.path)) throw new Error("path must be absolute and end in .html");
  const dir=fs.mkdtempSync(path.join(os.tmpdir(),"wps-review-"));
  try {
    const src=path.join(dir,"review.html");
    fs.writeFileSync(src,reviewHtml(snapshot,name),{mode:0o600});
    publish(src,args.path,args.overwrite);
  } finally { fs.rmSync(dir,{recursive:true,force:true}); }
  return {path:args.path,comments:snapshot.notes.length,totalRevisions:snapshot.totalRevisions};
}
