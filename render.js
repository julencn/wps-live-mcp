// osascript -l JavaScript render.js <pdf> <outDir> <firstPage> <lastPage> <widthPx>
// Renders PDF pages to PNG with the PDFKit that ships with macOS. Prints JSON.
ObjC.import("PDFKit"); ObjC.import("AppKit");
// Mac WPS can export complete comment text in Highlight and Popup
// annotations even in final view. Work only on a new temporary PDF.
// Links and form widgets are unrelated to review markup.
function reviewAnnotations(doc, remove) {
  let found=0, keep=0;
  for(let n=0; n<doc.pageCount; n++) {
    const page=doc.pageAtIndex(n), list=page.annotations;
    for(let j=list.count-1;j>=0;j--) {
      const item=list.objectAtIndex(j), type=ObjC.unwrap(item.type);
      if(type==="Link" || type==="Widget") {keep++; continue;}
      found++;
      if(remove) page.removeAnnotation(item);
    }
  }
  return {found,keep};
}
function run(argv) {
  const doc = $.PDFDocument.alloc.initWithURL($.NSURL.fileURLWithPath(argv[0]));
  if (doc.isNil()) throw new Error("cannot read PDF");
  if(argv[1]==="slides") {
    const info=JSON.parse(argv[3]),hidden=info.hidden,total=info.pages-hidden.length;
    if(!Number.isInteger(total) || total<1 || Number(doc.pageCount)!==info.pages)
      throw new Error("unexpected slide PDF page count; no file published");
    // Work on a new PDF only. Remove pages in reverse so indices stay valid.
    for(const i of hidden.slice().reverse()) doc.removePageAtIndex(i-1);
    if(!doc.writeToURL($.NSURL.fileURLWithPath(argv[2]))) throw new Error("cannot save visible slides");
    const check=$.PDFDocument.alloc.initWithURL($.NSURL.fileURLWithPath(argv[2]));
    if(check.isNil() || Number(check.pageCount)!==total) throw new Error("cannot verify visible slide count");
    return JSON.stringify({total});
  }
  if(argv[1]==="final" || argv[1]==="inspect") {
    const clean=argv[1]==="final", stats=reviewAnnotations(doc,clean);
    if(clean && stats.found) {
      if(!doc.writeToURL($.NSURL.fileURLWithPath(argv[2]))) throw new Error("cannot save final PDF");
      const check=$.PDFDocument.alloc.initWithURL($.NSURL.fileURLWithPath(argv[2]));
      if(check.isNil() || check.pageCount!==doc.pageCount) throw new Error("cannot verify final PDF pages");
      const after=reviewAnnotations(check,false);
      if(after.found || after.keep!==stats.keep) throw new Error("cannot verify final PDF annotations");
    }
    return JSON.stringify({total:doc.pageCount,review:stats.found,retained:stats.keep});
  }
  if (argv.length === 1) return JSON.stringify({total:doc.pageCount});
  const total = doc.pageCount, first = Number(argv[2]), last = Math.min(Number(argv[3]), total), width = Number(argv[4]), files = [];
  for (let n = first; n <= last; n++) {
    const page = doc.pageAtIndex(n - 1), box = page.boundsForBox($.kPDFDisplayBoxMediaBox), turned = page.rotation % 180 !== 0;
    const w = turned ? box.size.height : box.size.width, h = turned ? box.size.width : box.size.height;
    const rep = $.NSBitmapImageRep.alloc.initWithBitmapDataPlanesPixelsWidePixelsHighBitsPerSampleSamplesPerPixelHasAlphaIsPlanarColorSpaceNameBytesPerRowBitsPerPixel(null, width, Math.round(width * h / w), 8, 4, true, false, $.NSDeviceRGBColorSpace, 0, 0);
    const ctx = $.NSGraphicsContext.graphicsContextWithBitmapImageRep(rep), cg = ctx.CGContext;
    $.CGContextSetRGBFillColor(cg, 1, 1, 1, 1); $.CGContextFillRect(cg, $.CGRectMake(0, 0, width, width * h / w));
    $.CGContextScaleCTM(cg, width / w, width / w); page.drawWithBoxToContext($.kPDFDisplayBoxMediaBox, cg); ctx.flushGraphics;
    const file = argv[1] + "/page-" + n + ".png";
    rep.representationUsingTypeProperties($.NSBitmapImageFileTypePNG, $.NSDictionary.dictionary).writeToFileAtomically(file, true); files.push(file);
  }
  return JSON.stringify({ total, files });
}
