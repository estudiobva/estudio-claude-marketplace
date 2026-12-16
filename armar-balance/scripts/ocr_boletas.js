// OCR local con Vision de macOS de boletas impresas como imagen. Nada sale de la compu.
// Uso: osascript -l JavaScript ocr_pdf.js lista.txt salida.jsonl   (lista: una ruta de PDF por renglón)
ObjC.import('Foundation'); ObjC.import('AppKit'); ObjC.import('Quartz'); ObjC.import('Vision');
function ocr(ruta) {
  const doc = $.PDFDocument.alloc.initWithURL($.NSURL.fileURLWithPath(ruta));
  if (doc.isNil()) return '';
  const out = [];
  for (let i = 0; i < Math.min(Number(doc.pageCount), 3); i++) {
    const pag = doc.pageAtIndex(i), c = pag.boundsForBox(0), e = 2600 / Math.max(c.size.width, c.size.height);
    const img = pag.thumbnailOfSizeForBox($.NSMakeSize(c.size.width * e, c.size.height * e), 0);
    const req = $.VNRecognizeTextRequest.alloc.init;
    req.recognitionLevel = 0; req.usesLanguageCorrection = false;
    req.recognitionLanguages = $(['es-ES', 'en-US']);
    const h = $.VNImageRequestHandler.alloc.initWithDataOptions(img.TIFFRepresentation, $({}));
    h.performRequestsError($([req]), null);
    const cs = [], rs = req.results, n = rs.isNil() ? 0 : Number(rs.count);
    for (let k = 0; k < n; k++) {
      const o = rs.objectAtIndex(k), b = o.boundingBox, t = o.topCandidates(1);
      if (Number(t.count)) cs.push([b.origin.y + b.size.height / 2, b.origin.x, ObjC.unwrap(t.objectAtIndex(0).string)]);
    }
    cs.sort((a, b) => b[0] - a[0]);
    const reng = [];   // renglones: misma altura, de izquierda a derecha
    for (const x of cs) { const u = reng[reng.length - 1]; if (u && Math.abs(u[0][0] - x[0]) < 0.006) u.push(x); else reng.push([x]); }
    out.push(reng.map(r => r.sort((a, b) => a[1] - b[1]).map(x => x[2]).join(' ')).join('\n'));
  }
  return out.join('\n');
}
function run(argv) {
  const rutas = ObjC.unwrap($.NSString.stringWithContentsOfFileEncodingError(argv[0], 4, null)).split('\n').filter(x => x);
  const res = rutas.map(r => { let t = ''; try { t = ocr(r); } catch (e) { t = ''; } return JSON.stringify({ ruta: r, texto: t }); });
  $(res.join('\n') + '\n').writeToFileAtomicallyEncodingError(argv[1], true, 4, null);
  return String(res.length);
}
