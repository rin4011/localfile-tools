/* office.js — LocalFile Tools Phase 2: minimal Office (docx/xlsx/pptx) read/write.
 * Self-contained ES module: no imports, no external libraries, no DOMParser
 * (plain string/regex XML handling, so it also runs in Node >= 18).
 * All functions are async because ZIP deflate uses CompressionStream /
 * DecompressionStream ('deflate-raw') when available, with a stored-only
 * fallback for writing when CompressionStream is missing.
 *
 * Page-break convention for buildDocx(paragraphs):
 *   - a top-level string is one paragraph;
 *   - a string containing '\f' (form feed) is split there and a page break
 *     is inserted between the parts;
 *   - an inner array is treated as one page: its strings are paragraphs and
 *     a page break follows the page (except after the last one).
 */

// ---------- small helpers ----------
const enc = new TextEncoder();
const dec = new TextDecoder('utf-8');
export const u8ToText = u8 => dec.decode(u8);
export const textToU8 = s => enc.encode(s);

export function xmlEscape(s) {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/'/g, '&apos;');
}
export function xmlUnescape(s) {
  return String(s)
    .replace(/&#x([0-9a-fA-F]+);/g, (_, h) => String.fromCodePoint(parseInt(h, 16)))
    .replace(/&#(\d+);/g, (_, d) => String.fromCodePoint(parseInt(d, 10)))
    .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'").replace(/&amp;/g, '&');
}
// All <tag ...>text</tag> contents (non-greedy, dotall), tag without namespace handling.
function tagContents(xml, tag) {
  const out = [];
  const re = new RegExp(`<${tag}(?:\\s[^>]*)?>([\\s\\S]*?)</${tag}>`, 'g');
  let m; while ((m = re.exec(xml))) out.push(m[1]);
  return out;
}
function attr(tagText, name) {
  const m = tagText.match(new RegExp(`${name}="([^"]*)"`));
  return m ? xmlUnescape(m[1]) : null;
}

// ---------- CRC32 ----------
const CRC_TABLE = (() => {
  const t = new Int32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1;
    t[n] = c;
  }
  return t;
})();
export function crc32(u8) {
  let c = -1;
  for (let i = 0; i < u8.length; i++) c = CRC_TABLE[(c ^ u8[i]) & 0xFF] ^ (c >>> 8);
  return (c ^ -1) >>> 0;
}

// ---------- deflate / inflate via web streams ----------
async function streamThrough(u8, stream) {
  const writer = stream.writable.getWriter();
  const reader = stream.readable.getReader();
  const chunks = [];
  const reading = (async () => {
    for (;;) { const { done, value } = await reader.read(); if (done) break; chunks.push(value); }
  })();
  await writer.write(u8); await writer.close(); await reading;
  const total = chunks.reduce((a, c) => a + c.length, 0);
  const out = new Uint8Array(total); let off = 0;
  for (const c of chunks) { out.set(c, off); off += c.length; }
  return out;
}
const hasDeflate = typeof CompressionStream !== 'undefined';
const hasInflate = typeof DecompressionStream !== 'undefined';
async function deflateRaw(u8) {
  if (!hasDeflate) return null;
  try { return await streamThrough(u8, new CompressionStream('deflate-raw')); }
  catch { return null; }
}
async function inflateRaw(u8, expectedSize) {
  if (!hasInflate) throw new Error('DecompressionStream is not available; cannot read deflated ZIP entries.');
  const out = await streamThrough(u8, new DecompressionStream('deflate-raw'));
  if (expectedSize != null && out.length !== expectedSize) {
    // Some encoders pad; trust the stream output if it decoded at all.
  }
  return out;
}

// ---------- ZIP reading ----------
export async function unzip(buf) {
  const u8 = buf instanceof Uint8Array ? buf : new Uint8Array(buf);
  const dv = new DataView(u8.buffer, u8.byteOffset, u8.byteLength);
  // Find End Of Central Directory (signature 0x06054b50), scanning from the end.
  let eocd = -1;
  for (let i = u8.length - 22; i >= Math.max(0, u8.length - 22 - 65536); i--) {
    if (dv.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
  }
  if (eocd < 0) throw new Error('Not a ZIP file (EOCD not found).');
  const count = dv.getUint16(eocd + 10, true);
  let p = dv.getUint32(eocd + 16, true); // central directory offset
  const files = new Map();
  for (let n = 0; n < count; n++) {
    if (dv.getUint32(p, true) !== 0x02014b50) throw new Error('Bad central directory entry.');
    const method = dv.getUint16(p + 10, true);
    const compSize = dv.getUint32(p + 20, true);
    const rawSize = dv.getUint32(p + 24, true);
    const nameLen = dv.getUint16(p + 28, true);
    const extraLen = dv.getUint16(p + 30, true);
    const commentLen = dv.getUint16(p + 32, true);
    const localOff = dv.getUint32(p + 42, true);
    const name = dec.decode(u8.subarray(p + 46, p + 46 + nameLen));
    // Local header: skip its name/extra to reach the data.
    const lNameLen = dv.getUint16(localOff + 26, true);
    const lExtraLen = dv.getUint16(localOff + 28, true);
    const dataOff = localOff + 30 + lNameLen + lExtraLen;
    const comp = u8.subarray(dataOff, dataOff + compSize);
    let data;
    if (method === 0) data = new Uint8Array(comp);
    else if (method === 8) data = await inflateRaw(comp, rawSize);
    else throw new Error(`Unsupported ZIP compression method ${method} for ${name}`);
    files.set(name, data);
    p += 46 + nameLen + extraLen + commentLen;
  }
  return files;
}
export async function unzipText(buf) {
  const files = await unzip(buf);
  const out = new Map();
  for (const [k, v] of files) out.set(k, dec.decode(v));
  return out;
}

// ---------- ZIP writing ----------
export async function zip(entries) {
  // entries: [{ name, text | data(Uint8Array) }]
  const chunks = []; const central = []; let offset = 0;
  const push = u8 => { chunks.push(u8); offset += u8.length; };
  // DOS date/time (fixed-ish: now, clamped to >= 1980)
  const now = new Date();
  const dosTime = ((now.getHours() << 11) | (now.getMinutes() << 5) | (now.getSeconds() >> 1)) & 0xFFFF;
  const dosDate = (((Math.max(1980, now.getFullYear()) - 1980) << 9) | ((now.getMonth() + 1) << 5) | now.getDate()) & 0xFFFF;
  for (const e of entries) {
    const nameU8 = enc.encode(e.name);
    const data = e.data ? (e.data instanceof Uint8Array ? e.data : new Uint8Array(e.data)) : enc.encode(e.text ?? '');
    const crc = crc32(data);
    const deflated = data.length > 0 ? await deflateRaw(data) : null;
    const useDeflate = deflated && deflated.length < data.length;
    const method = useDeflate ? 8 : 0;
    const comp = useDeflate ? deflated : data;
    const local = new DataView(new ArrayBuffer(30));
    local.setUint32(0, 0x04034b50, true); local.setUint16(4, 20, true);
    local.setUint16(6, 0x0800, true); // UTF-8 filename flag
    local.setUint16(8, method, true); local.setUint16(10, dosTime, true); local.setUint16(12, dosDate, true);
    local.setUint32(14, crc, true); local.setUint32(18, comp.length, true); local.setUint32(22, data.length, true);
    local.setUint16(26, nameU8.length, true); local.setUint16(28, 0, true);
    central.push({ nameU8, crc, method, compSize: comp.length, rawSize: data.length, localOff: offset, dosTime, dosDate });
    push(new Uint8Array(local.buffer)); push(nameU8); push(comp);
  }
  const cdStart = offset;
  for (const c of central) {
    const cd = new DataView(new ArrayBuffer(46));
    cd.setUint32(0, 0x02014b50, true); cd.setUint16(4, 20, true); cd.setUint16(6, 20, true);
    cd.setUint16(8, 0x0800, true); cd.setUint16(10, c.method, true);
    cd.setUint16(12, c.dosTime, true); cd.setUint16(14, c.dosDate, true);
    cd.setUint32(16, c.crc, true); cd.setUint32(20, c.compSize, true); cd.setUint32(24, c.rawSize, true);
    cd.setUint16(28, c.nameU8.length, true); cd.setUint32(42, c.localOff, true);
    push(new Uint8Array(cd.buffer)); push(c.nameU8);
  }
  const cdSize = offset - cdStart;
  const eocd = new DataView(new ArrayBuffer(22));
  eocd.setUint32(0, 0x06054b50, true);
  eocd.setUint16(8, central.length, true); eocd.setUint16(10, central.length, true);
  eocd.setUint32(12, cdSize, true); eocd.setUint32(16, cdStart, true);
  push(new Uint8Array(eocd.buffer));
  const out = new Uint8Array(offset); let off = 0;
  for (const c of chunks) { out.set(c, off); off += c.length; }
  return out.buffer;
}

// ---------- shared package parts ----------
const RELS_XMLNS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const rootRels = target => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${RELS_XMLNS}"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="${target}"/></Relationships>`;
const emptyRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${RELS_XMLNS}"></Relationships>`;

// ---------- DOCX ----------
export async function extractDocxText(buf) {
  const files = await unzipText(buf);
  const xml = files.get('word/document.xml');
  if (!xml) throw new Error('word/document.xml not found — not a .docx file.');
  const paras = [];
  // Paragraphs, including self-closing <w:p/> as empty paragraphs.
  const re = /<w:p(?:\s[^>]*)?(?:\/>|>([\s\S]*?)<\/w:p>)/g;
  let m;
  while ((m = re.exec(xml))) {
    const inner = m[1] || '';
    let text = '';
    const tre = /<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>|<w:tab\s*\/>|<w:br(?:\s[^>]*)?\/>/g;
    let t;
    while ((t = tre.exec(inner))) {
      if (t[1] !== undefined) text += xmlUnescape(t[1]);
      else text += t[0].startsWith('<w:tab') ? '\t' : '\n';
    }
    paras.push(text);
  }
  return paras;
}

export async function buildDocx(paragraphs) {
  const body = [];
  const paraXml = text => `<w:p><w:r><w:t xml:space="preserve">${xmlEscape(text)}</w:t></w:r></w:p>`;
  const breakXml = `<w:p><w:r><w:br w:type="page"/></w:r></w:p>`;
  (paragraphs || []).forEach((item, idx, arr) => {
    if (Array.isArray(item)) {
      item.forEach(p => String(p).split('\f').forEach((seg, i, segs) => {
        body.push(paraXml(seg)); if (i < segs.length - 1) body.push(breakXml);
      }));
      if (idx < arr.length - 1) body.push(breakXml);
    } else {
      String(item).split('\f').forEach((seg, i, segs) => {
        body.push(paraXml(seg)); if (i < segs.length - 1) body.push(breakXml);
      });
    }
  });
  const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body.join('')}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr></w:body></w:document>`;
  const contentTypes = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`;
  return zip([
    { name: '[Content_Types].xml', text: contentTypes },
    { name: '_rels/.rels', text: rootRels('word/document.xml') },
    { name: 'word/document.xml', text: documentXml },
    { name: 'word/_rels/document.xml.rels', text: emptyRels },
  ]);
}

// ---------- XLSX ----------
function colLetters(idx) { // 0-based -> A, B, ... AA
  let s = ''; let n = idx + 1;
  while (n > 0) { const r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = Math.floor((n - 1) / 26); }
  return s;
}
function colIndex(letters) {
  let n = 0; for (const ch of letters) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}

export async function extractXlsxText(buf) {
  const files = await unzipText(buf);
  // Shared strings
  const shared = [];
  const ssXml = files.get('xl/sharedStrings.xml');
  if (ssXml) for (const si of tagContents(ssXml, 'si')) {
    shared.push(tagContents(si, 't').map(xmlUnescape).join(''));
  }
  // Sheet name -> target, in workbook order
  const wbXml = files.get('xl/workbook.xml');
  if (!wbXml) throw new Error('xl/workbook.xml not found — not a .xlsx file.');
  const relsXml = files.get('xl/_rels/workbook.xml.rels') || '';
  const relTarget = {};
  for (const m of relsXml.matchAll(/<Relationship\b[^>]*>/g)) {
    relTarget[attr(m[0], 'Id')] = attr(m[0], 'Target');
  }
  const sheets = [];
  const sheetTags = wbXml.match(/<sheet\b[^>]*>/g) || [];
  // Fallback: if no rels mapping, guess sheet files in numeric order.
  const fallbackSheets = [...files.keys()].filter(k => /^xl\/worksheets\/sheet\d+\.xml$/.test(k)).sort();
  sheetTags.forEach((tag, i) => {
    const name = attr(tag, 'name') || `Sheet${i + 1}`;
    const rid = tag.match(/r:id="([^"]*)"/)?.[1];
    let target = rid ? relTarget[rid] : null;
    let path;
    if (target) {
      path = target.startsWith('/') ? target.slice(1) : 'xl/' + target.replace(/^\.\//, '');
      path = path.replace('xl/xl/', 'xl/');
    } else path = fallbackSheets[i];
    const xml = path ? files.get(path) : null;
    sheets.push({ name, rows: xml ? parseSheetXml(xml, shared) : [] });
  });
  if (!sheets.length) { // workbook without <sheet> entries: parse whatever sheets exist
    for (const p of fallbackSheets) sheets.push({ name: p.split('/').pop(), rows: parseSheetXml(files.get(p), shared) });
  }
  return sheets;
}

function parseSheetXml(xml, shared) {
  const rows = [];
  const rowRe = /<row\b([^>]*)>([\s\S]*?)<\/row>|<row\b([^>]*)\/>/g;
  let m;
  while ((m = rowRe.exec(xml))) {
    const rowAttrs = m[1] || m[3] || '';
    const inner = m[2] || '';
    const rNum = parseInt(attr(rowAttrs, 'r') || `${rows.length + 1}`, 10);
    while (rows.length < rNum - 1) rows.push([]);
    const cells = [];
    const cellRe = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
    let c;
    while ((c = cellRe.exec(inner))) {
      const cAttrs = c[1] || ''; const cInner = c[2] || '';
      const ref = attr(cAttrs, 'r');
      const colMatch = ref ? ref.match(/^[A-Z]+/) : null;
      const idx = colMatch ? colIndex(colMatch[0]) : cells.length;
      while (cells.length < idx) cells.push('');
      const type = attr(cAttrs, 't');
      let val = '';
      if (type === 'inlineStr') {
        val = tagContents(cInner, 't').map(xmlUnescape).join('');
      } else {
        const v = tagContents(cInner, 'v')[0];
        if (v !== undefined) {
          const raw = xmlUnescape(v);
          val = type === 's' ? (shared[parseInt(raw, 10)] ?? '') : raw;
        }
      }
      cells[idx] = val;
    }
    rows[rNum - 1] = cells;
  }
  return rows;
}

export async function buildXlsx(rows) {
  const rowXml = (row, rIdx) => {
    const cells = (row || []).map((v, cIdx) =>
      `<c r="${colLetters(cIdx)}${rIdx + 1}" t="inlineStr"><is><t xml:space="preserve">${xmlEscape(String(v ?? ''))}</t></is></c>`).join('');
    return `<row r="${rIdx + 1}">${cells}</row>`;
  };
  const sheetXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>${(rows || []).map(rowXml).join('')}</sheetData></worksheet>`;
  const workbookXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>`;
  const wbRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${RELS_XMLNS}"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`;
  const contentTypes = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`;
  return zip([
    { name: '[Content_Types].xml', text: contentTypes },
    { name: '_rels/.rels', text: rootRels('xl/workbook.xml') },
    { name: 'xl/workbook.xml', text: workbookXml },
    { name: 'xl/_rels/workbook.xml.rels', text: wbRels },
    { name: 'xl/worksheets/sheet1.xml', text: sheetXml },
  ]);
}

// ---------- PPTX ----------
export async function extractPptxText(buf) {
  const files = await unzipText(buf);
  const slidePaths = [...files.keys()]
    .filter(k => /^ppt\/slides\/slide\d+\.xml$/.test(k))
    .sort((a, b) => parseInt(a.match(/(\d+)\.xml$/)[1], 10) - parseInt(b.match(/(\d+)\.xml$/)[1], 10));
  if (!slidePaths.length) throw new Error('ppt/slides/*.xml not found — not a .pptx file.');
  return slidePaths.map(p => tagContents(files.get(p), 'a:t').map(xmlUnescape));
}

const PPTX_THEME = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme"><a:themeElements><a:clrScheme name="Office"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2><a:accent1><a:srgbClr val="4472C4"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2><a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4><a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6><a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme><a:fontScheme name="Office"><a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme><a:fmtScheme name="Office"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"><a:lumMod val="110000"/><a:lumOff val="90000"/></a:schemeClr></a:gs><a:gs pos="100000"><a:schemeClr val="phClr"><a:lumMod val="105000"/><a:lumOff val="95000"/></a:schemeClr></a:gs></a:gsLst><a:linTo ang="5400000" scaled="0"/></a:gradFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst><a:lnStyleLst><a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"><a:tint val="95000"/><a:satMod val="170000"/></a:schemeClr></a:solidFill><a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"><a:tint val="93000"/><a:satMod val="150000"/></a:schemeClr></a:gs><a:gs pos="100000"><a:schemeClr val="phClr"><a:tint val="98000"/><a:satMod val="130000"/></a:schemeClr></a:gs></a:gsLst><a:linTo ang="5400000" scaled="0"/></a:gradFill></a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>`;
const PPTX_MASTER = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:bg><p:bgPr><a:solidFill><a:schemeClr val="lt1"/></a:solidFill><a:effectLst/></p:bgPr></p:bg><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst><p:txStyles><p:titleStyle><a:lvl1pPr algn="l"><a:defRPr sz="3200"/></a:lvl1pPr></p:titleStyle><p:bodyStyle><a:lvl1pPr><a:defRPr sz="1800"/></a:lvl1pPr></p:bodyStyle><p:otherStyle><a:lvl1pPr><a:defRPr sz="1800"/></a:lvl1pPr></p:otherStyle></p:txStyles></p:sldMaster>`;
const PPTX_LAYOUT = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" preserve="1"><p:cSld name="Blank"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`;

export async function buildPptx(slides) {
  const list = (slides && slides.length ? slides : [[]]).map(s => Array.isArray(s) ? s : [String(s)]);
  const slideXml = lines => {
    const paras = (lines.length ? lines : ['']).map(line =>
      `<a:p><a:r><a:rPr lang="ja-JP" sz="1800"/><a:t>${xmlEscape(String(line))}</a:t></a:r></a:p>`).join('');
    return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr><p:sp><p:nvSpPr><p:cNvPr id="2" name="TextBox 1"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="457200" y="457200"/><a:ext cx="8229600" cy="5943600"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr wrap="square"/><a:lstStyle/>${paras}</p:txBody></p:sp></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`;
  };
  const presRels = [`<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>`,
    ...list.map((_, i) => `<Relationship Id="rId${i + 2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${i + 1}.xml"/>`),
    `<Relationship Id="rId${list.length + 2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>`].join('');
  const presentationXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst>${list.map((_, i) => `<p:sldId id="${256 + i}" r:id="rId${i + 2}"/>`).join('')}</p:sldIdLst><p:sldSz cx="9144000" cy="6858000" type="screen4x3"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`;
  const contentTypes = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/><Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/><Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/><Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>${list.map((_, i) => `<Override PartName="/ppt/slides/slide${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`).join('')}</Types>`;
  const slideRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${RELS_XMLNS}"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/></Relationships>`;
  const masterRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${RELS_XMLNS}"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/></Relationships>`;
  const layoutRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${RELS_XMLNS}"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/></Relationships>`;
  const entries = [
    { name: '[Content_Types].xml', text: contentTypes },
    { name: '_rels/.rels', text: rootRels('ppt/presentation.xml') },
    { name: 'ppt/presentation.xml', text: presentationXml },
    { name: 'ppt/_rels/presentation.xml.rels', text: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${RELS_XMLNS}">${presRels}</Relationships>` },
    { name: 'ppt/slideMasters/slideMaster1.xml', text: PPTX_MASTER },
    { name: 'ppt/slideMasters/_rels/slideMaster1.xml.rels', text: masterRels },
    { name: 'ppt/slideLayouts/slideLayout1.xml', text: PPTX_LAYOUT },
    { name: 'ppt/slideLayouts/_rels/slideLayout1.xml.rels', text: layoutRels },
    { name: 'ppt/theme/theme1.xml', text: PPTX_THEME },
  ];
  list.forEach((lines, i) => {
    entries.push({ name: `ppt/slides/slide${i + 1}.xml`, text: slideXml(lines) });
    entries.push({ name: `ppt/slides/_rels/slide${i + 1}.xml.rels`, text: slideRels });
  });
  return zip(entries);
}
