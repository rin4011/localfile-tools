import { PDFDocument, degrees, rgb, StandardFonts } from './vendor/pdf-lib.esm.min.js';
import * as pdfjsLib from './vendor/pdf.min.mjs';
import { extractDocxText, extractXlsxText, extractPptxText, buildDocx, buildXlsx, buildPptx } from './office.js';

pdfjsLib.GlobalWorkerOptions.workerSrc = './vendor/pdf.worker.min.mjs';

const $ = (sel, el = document) => el.querySelector(sel);
const $$ = (sel, el = document) => [...el.querySelectorAll(sel)];

/* ---------- 多言語対応（日本語／英語。辞書を足せば言語を増やせる） ---------- */
const STR = {
  ja: {
    titleTag: 'LocalFile Tools ― ファイルを送らないPDF・画像ツール（試作版）',
    badge: '試作版',
    lead: 'ファイルは<strong>どこにも送信されません</strong>。すべての処理はあなたのブラウザの中で完結します。登録不要・無料。',
    note: '試作版のため、大きなファイルでは動作が重くなることがあります。推奨は1ファイル50MBまでです。',
    footer: '処理に使うライブラリ: pdf-lib / PDF.js（いずれもブラウザ内で動作）。このページ自体がファイルを受け取るサーバーを持ちません。',
    drop: 'ここにファイルをドロップ、またはクリックして選択',
    run: '実行', running: '実行中…', done: '実行完了', doneDetail: '実行完了：{detail}',
    loading: '読み込み中…', loadingName: '読み込み中…：{name}',
    loaded: '✓ 読み込み済み', loadedCount: '✓ 読み込み済み（{n}件）', loadFailed: '✕ 読み込み失敗：{msg}',
    pages: '全{p}ページ',
    canRun: 'ファイルが読み込めました。実行できます。',
    imgLoaded: '{n}件の画像が読み込めました。実行できます。',
    notImage: '{name} は画像ファイルではありません。', selectImage: '画像ファイルを選んでください。',
    pdfOpenError: 'このPDFは開けませんでした。パスワード付き（暗号化）PDFや破損したPDFは試作版では未対応です。',
    rangeError: 'ページ指定の形式が違います: {part}',
    noPageSelected: 'ページが選択されていません。',
    choosePages: 'ページを選んで操作を実行してください。',
    addMorePdf: 'あと1つ以上PDFを追加すると結合できます。',
    converting: '実行中…（{p}/{total} ページ変換済み）',
    failGeneric: '処理に失敗しました。', failConvert: '変換に失敗しました。対応していない形式の可能性があります。',
    failImage: '処理に失敗しました。対応していない画像形式の可能性があります。',
    failEncrypted: '処理に失敗しました。暗号化PDFは未対応です。',
    failNoText: 'テキストが抽出できませんでした。スキャン画像のみのPDFの可能性があります。',
    downloadPrefix: 'ダウンロード: {name}',
    fmt: '形式', quality: '品質（JPG/WebP）', maxWidth: '最大幅px（空欄=そのまま）', operation: '操作',
    opExtract: '選択ページを抽出して新しいPDFに', opDelete: '選択ページを削除', opRotate: '選択ページを90°回転', opSplit: '選択ページを1ページずつ分割',
    scale: '拡大率', times: '倍',
    t_image: 'JPG/PNGのサイズ変換', t_pageops: 'PDFページの抽出/削除/回転/分割', t_merge: 'PDF結合', t_img2pdf: 'JPG/PNG→PDF', t_pdf2img: 'PDF→JPG/PNG', t_pagenum: 'PDFにページ番号を追加', t_pdf2text: 'PDF→テキスト抽出',
    ret_image: '保持されるもの: 画像そのもの（再エンコードされます）。失われるもの: EXIF（位置情報・撮影情報）は除去されます。アニメーションGIF/WebPは静止画になります。',
    ret_pageops: '保持されるもの: ページの内容そのもの。失われる可能性があるもの: 注釈・フォーム・しおり等の構造情報（pdf-libの再保存仕様）。暗号化PDF・破損PDFは未対応です。',
    ret_merge: '保持されるもの: 各PDFのページ内容。失われる可能性があるもの: 注釈・フォーム・しおり等の構造情報。暗号化PDFは未対応です。',
    ret_img2pdf: '保持されるもの: 画像の見た目（ページサイズは画像に合わせます）。失われるもの: EXIF等のメタ情報。HEICはブラウザにより開けない場合があります。',
    ret_pdf2img: '保持されるもの: ページの見た目（画像化されます）。失われるもの: テキスト情報（検索・コピーはできません）。',
    ret_pagenum: '各ページの右下に「n / 総数」の形式で番号を描き足します。元のテキスト・画像は保持されます。',
    ret_pdf2text: 'テキスト情報を持つPDFからのみ抽出できます。スキャン画像だけのPDFでは文字は取れません（OCRは対象外です）。',
    t_pdf2word: 'PDF→Word（簡易）', t_pdf2xlsx: 'PDF→Excel（簡易）', t_pdf2pptx: 'PDF→PowerPoint（簡易）',
    t_word2pdf: 'Word→PDF（簡易）', t_xlsx2pdf: 'Excel→PDF（簡易）', t_pptx2pdf: 'PowerPoint→PDF（簡易）',
    ret_pdf2word: '簡易変換です。保持されるもの: テキストのみ（PDFのページごとに改ページ）。失われるもの: レイアウト・フォント・色・画像・表の罫線・脚注など。段落や改行の位置は近似で、再編集のたたき台用途です。',
    ret_pdf2xlsx: '簡易変換です。保持されるもの: テキストのみ（1行=1行、空白の並びで列を推測）。失われるもの: レイアウト・罫線・書式。数値は文字列として入ります。列がずれることがあります。',
    ret_pdf2pptx: '簡易変換です。保持されるもの: テキストのみ（PDFの1ページ=1スライド、テキストボックスに流し込み）。失われるもの: レイアウト・画像・デザイン。',
    ret_word2pdf: '簡易変換です。保持されるもの: テキストの内容（段落順）。描き方はテキストを画像として描画するため、日本語も表示されますが、PDF内の文字は選択・検索できません。書式・画像・表は保持されません。',
    ret_xlsx2pdf: '簡易変換です。保持されるもの: セルの文字（シートごとに改ページ、横向き）。描き方はテキストの画像化のため、PDF内の文字は選択・検索できません。数式は計算結果ではなく文字列になる場合があります。罫線・書式は保持されません。',
    ret_pptx2pdf: '簡易変換です。保持されるもの: スライド内のテキスト（スライドごとに1ページ、横向き）。描き方はテキストの画像化のため、PDF内の文字は選択・検索できません。図形・画像・デザインは保持されません。',
    paragraphs: '{n}段落', sheets: '{n}シート', slides: '{n}スライド',
    failOffice: 'Officeファイルを開けませんでした。.docx／.xlsx／.pptx 形式か確認してください（旧形式 .doc／.xls／.ppt は未対応です）。',
  },
  en: {
    titleTag: 'LocalFile Tools — Private PDF & Image Tools (Prototype)',
    badge: 'Prototype',
    lead: 'Your files are <strong>never sent anywhere</strong>. Everything runs entirely in your browser. No sign-up, free.',
    note: 'Prototype: very large files may be slow. Recommended up to 50 MB per file.',
    footer: 'Libraries used: pdf-lib / PDF.js (both run in your browser). This page has no server that receives files.',
    drop: 'Drop files here, or click to choose',
    run: 'Run', running: 'Running…', done: 'Done', doneDetail: 'Done: {detail}',
    loading: 'Loading…', loadingName: 'Loading…: {name}',
    loaded: '✓ Loaded', loadedCount: '✓ Loaded ({n} files)', loadFailed: '✕ Failed to load: {msg}',
    pages: '{p} pages',
    canRun: 'File loaded. You can run it now.',
    imgLoaded: '{n} image(s) loaded. You can run it now.',
    notImage: '{name} is not an image file.', selectImage: 'Please choose an image file.',
    pdfOpenError: 'Could not open this PDF. Encrypted (password-protected) or corrupted PDFs are not supported in this prototype.',
    rangeError: 'Invalid page range: {part}',
    noPageSelected: 'No pages selected.',
    choosePages: 'Select pages, then run the operation.',
    addMorePdf: 'Add at least one more PDF to merge.',
    converting: 'Running… ({p}/{total} pages converted)',
    failGeneric: 'Processing failed.', failConvert: 'Conversion failed. The format may not be supported.',
    failImage: 'Processing failed. The image format may not be supported.',
    failEncrypted: 'Processing failed. Encrypted PDFs are not supported.',
    failNoText: 'No text could be extracted. The PDF may contain only scanned images.',
    downloadPrefix: 'Download: {name}',
    fmt: 'Format', quality: 'Quality (JPG/WebP)', maxWidth: 'Max width px (blank = original)', operation: 'Operation',
    opExtract: 'Extract selected pages into a new PDF', opDelete: 'Delete selected pages', opRotate: 'Rotate selected pages 90°', opSplit: 'Split selected pages into single-page PDFs',
    scale: 'Scale', times: 'x',
    t_image: 'Resize / Convert JPG & PNG', t_pageops: 'Extract / Delete / Rotate / Split PDF Pages', t_merge: 'Merge PDFs', t_img2pdf: 'JPG/PNG to PDF', t_pdf2img: 'PDF to JPG/PNG', t_pagenum: 'Add Page Numbers to PDF', t_pdf2text: 'Extract Text from PDF',
    ret_image: 'Kept: the image itself (re-encoded). Removed: EXIF data (location / camera info). Animated GIF/WebP become still images.',
    ret_pageops: 'Kept: the page contents. May be lost: annotations, forms, bookmarks and other structural data (pdf-lib re-save behaviour). Encrypted or corrupted PDFs are not supported.',
    ret_merge: 'Kept: the pages of each PDF. May be lost: annotations, forms, bookmarks and other structural data. Encrypted PDFs are not supported.',
    ret_img2pdf: 'Kept: how the image looks (page size matches the image). Removed: EXIF and other metadata. HEIC may not open in some browsers.',
    ret_pdf2img: 'Kept: how each page looks (as an image). Lost: text data (no searching or copying).',
    ret_pagenum: 'Adds “n / total” at the bottom-right of each page. Original text and images are kept.',
    ret_pdf2text: 'Only PDFs that contain text data can be extracted. Scanned-image-only PDFs yield no text (OCR is out of scope).',
    t_pdf2word: 'PDF to Word (Simplified)', t_pdf2xlsx: 'PDF to Excel (Simplified)', t_pdf2pptx: 'PDF to PowerPoint (Simplified)',
    t_word2pdf: 'Word to PDF (Simplified)', t_xlsx2pdf: 'Excel to PDF (Simplified)', t_pptx2pdf: 'PowerPoint to PDF (Simplified)',
    ret_pdf2word: 'Simplified conversion. Kept: text only (one PDF page = one Word page break). Lost: layout, fonts, colours, images, table borders, footnotes. Paragraph and line positions are approximate — best as a draft for re-editing.',
    ret_pdf2xlsx: 'Simplified conversion. Kept: text only (one line = one row; columns guessed from runs of spaces). Lost: layout, borders, formatting. Numbers are stored as text and columns may shift.',
    ret_pdf2pptx: 'Simplified conversion. Kept: text only (one PDF page = one slide, poured into a text box). Lost: layout, images, design.',
    ret_word2pdf: 'Simplified conversion. Kept: the text content in paragraph order. Text is rendered as an image, so Japanese displays correctly, but text in the PDF cannot be selected or searched. Formatting, images and tables are not kept.',
    ret_xlsx2pdf: 'Simplified conversion. Kept: cell text (one sheet per page section, landscape). Text is rendered as an image, so it cannot be selected or searched in the PDF. Formulas may appear as text rather than computed results. Borders and formatting are not kept.',
    ret_pptx2pdf: 'Simplified conversion. Kept: slide text (one slide = one page, landscape). Text is rendered as an image, so it cannot be selected or searched in the PDF. Shapes, images and design are not kept.',
    paragraphs: '{n} paragraphs', sheets: '{n} sheets', slides: '{n} slides',
    failOffice: 'Could not open this Office file. Please check it is .docx / .xlsx / .pptx (legacy .doc / .xls / .ppt are not supported).',
  },
};
let LANG = 'ja';
try { LANG = localStorage.getItem('lft-lang') || 'ja'; } catch (e) {}
if (!STR[LANG]) LANG = 'ja';
function t(key, vars = {}) {
  let s = (STR[LANG] && STR[LANG][key]) || STR.ja[key] || key;
  for (const [k, v] of Object.entries(vars)) s = s.replaceAll(`{${k}}`, v);
  return s;
}
function applyStaticI18n() {
  document.documentElement.lang = LANG;
  document.title = t('titleTag');
  const badge = $('.badge'); if (badge) badge.textContent = t('badge');
  const lead = $('.lead'); if (lead) lead.innerHTML = t('lead');
  const note = $('.note'); if (note) note.textContent = t('note');
  const foot = $('footer p'); if (foot) foot.textContent = t('footer');
  $$('#lang-switch button').forEach(b => {
    b.classList.toggle('active', b.dataset.setlang === LANG);
    b.addEventListener('click', () => {
      try { localStorage.setItem('lft-lang', b.dataset.setlang); } catch (e) {}
      location.reload();
    });
  });
}

function download(blob, name) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url; a.download = name; a.className = 'download'; a.textContent = t('downloadPrefix', { name });
  return { url, a };
}
function mountDownload(container, blob, name) {
  const { url, a } = download(blob, name);
  a.addEventListener('click', () => setTimeout(() => URL.revokeObjectURL(url), 4000));
  container.appendChild(a);
}
function setStatus(el, msg, isError = false) {
  el.textContent = msg;
  el.classList.toggle('error', isError);
}
function beginRun(u) {
  u.run.disabled = true;
  u.run.textContent = t('running');
  u.run.classList.add('running');
  u.run.classList.remove('done');
  setStatus(u.status, t('running'));
}
function completeRun(u, detail = '') {
  u.run.disabled = false;
  u.run.textContent = t('done');
  u.run.classList.remove('running');
  u.run.classList.add('done');
  setStatus(u.status, detail ? t('doneDetail', { detail }) : t('done'));
}
function failRun(u, msg) {
  u.run.disabled = false;
  u.run.textContent = t('run');
  u.run.classList.remove('running', 'done');
  setStatus(u.status, msg || t('failGeneric'), true);
}
function resetRun(u) {
  if (!u.run) return;
  u.run.textContent = t('run');
  u.run.classList.remove('running', 'done');
}
function formatSize(bytes) {
  if (!Number.isFinite(bytes)) return '';
  if (bytes >= 1024 * 1024) {
    const mb = bytes / (1024 * 1024);
    return `${parseFloat(mb.toFixed(2))} MB`;
  }
  if (bytes >= 1024) return `${Math.round(bytes / 1024)} KB`;
  return `${bytes} B`;
}
function showLoading(u, name = '') {
  if (!u.feedback) return;
  u.feedback.hidden = false;
  u.feedback.className = 'load-feedback loading';
  u.feedback.textContent = name ? t('loadingName', { name }) : t('loading');
}
function showLoaded(u, entries) {
  // entries: [{ file, pages? }] — 端末内だけで表示し、外部送信はしない
  resetRun(u);
  if (!u.feedback) return;
  const list = (Array.isArray(entries) ? entries : [entries]).filter(Boolean);
  u.feedback.hidden = false;
  u.feedback.className = 'load-feedback success';
  u.feedback.innerHTML = '';
  const head = document.createElement('div');
  head.className = 'load-feedback-head';
  head.textContent = list.length > 1 ? t('loadedCount', { n: list.length }) : t('loaded');
  u.feedback.appendChild(head);
  const ul = document.createElement('ul');
  ul.className = 'load-feedback-list';
  for (const e of list) {
    const f = e.file || e;
    const li = document.createElement('li');
    const detail = [`${formatSize(f.size)}`];
    if (e.detail) detail.push(e.detail);
    if (e.pages != null) detail.push(t('pages', { p: e.pages }));
    li.textContent = `${f.name}（${detail.join('・')}）`;
    ul.appendChild(li);
  }
  u.feedback.appendChild(ul);
}
function showLoadError(u, msg) {
  if (!u.feedback) return;
  u.feedback.hidden = false;
  u.feedback.className = 'load-feedback load-error';
  u.feedback.textContent = t('loadFailed', { msg });
}
async function getPdfPageCount(file) {
  const doc = await readPdf(file);
  return doc.getPageCount();
}
async function readPdf(file) {
  const buf = await file.arrayBuffer();
  try {
    return await PDFDocument.load(buf, { ignoreEncryption: false });
  } catch (e) {
    throw new Error(t('pdfOpenError'));
  }
}
function parseRanges(text, max) {
  // "1-3,5" -> [0,1,2,4] (0-based, sorted, unique, clamped)
  const out = new Set();
  for (const part of text.split(',').map(s => s.trim()).filter(Boolean)) {
    const m = part.match(/^(\d+)(?:-(\d+))?$/);
    if (!m) throw new Error(t('rangeError', { part }));
    const a = parseInt(m[1], 10), b = m[2] ? parseInt(m[2], 10) : a;
    for (let p = a; p <= b; p++) if (p >= 1 && p <= max) out.add(p - 1);
  }
  return [...out].sort((x, y) => x - y);
}
function dropZone(el, input, onFiles) {
  let dragDepth = 0;
  el.addEventListener('click', () => input.click());
  el.addEventListener('dragenter', e => { e.preventDefault(); dragDepth++; el.classList.add('over'); });
  el.addEventListener('dragover', e => { e.preventDefault(); el.classList.add('over'); });
  el.addEventListener('dragleave', e => { e.preventDefault(); dragDepth = Math.max(0, dragDepth - 1); if (!dragDepth) el.classList.remove('over'); });
  el.addEventListener('drop', e => { e.preventDefault(); dragDepth = 0; el.classList.remove('over'); onFiles([...e.dataTransfer.files]); });
  input.addEventListener('change', () => { onFiles([...input.files]); input.value = ''; });
}

const TOOLS = [
  { id: 'image', title: t('t_image'), build: buildImageTool },
  { id: 'pageops', title: t('t_pageops'), build: buildPageOps },
  { id: 'merge', title: t('t_merge'), build: buildMerge },
  { id: 'img2pdf', title: t('t_img2pdf'), build: buildImg2Pdf },
  { id: 'pdf2img', title: t('t_pdf2img'), build: buildPdf2Img },
  { id: 'pagenum', title: t('t_pagenum'), build: buildPageNum },
  { id: 'pdf2text', title: t('t_pdf2text'), build: buildPdf2Text },
  { id: 'pdf2word', title: t('t_pdf2word'), build: buildPdf2Word },
  { id: 'pdf2xlsx', title: t('t_pdf2xlsx'), build: buildPdf2Xlsx },
  { id: 'pdf2pptx', title: t('t_pdf2pptx'), build: buildPdf2Pptx },
  { id: 'word2pdf', title: t('t_word2pdf'), build: buildWord2Pdf },
  { id: 'xlsx2pdf', title: t('t_xlsx2pdf'), build: buildXlsx2Pdf },
  { id: 'pptx2pdf', title: t('t_pptx2pdf'), build: buildPptx2Pdf },
];

applyStaticI18n();
const nav = $('#tool-list');
const panels = $('#panels');
TOOLS.forEach((t, i) => {
  const b = document.createElement('button');
  b.textContent = t.title; b.dataset.target = t.id;
  if (i === 0) b.classList.add('active');
  b.addEventListener('click', () => {
    $$('#tool-list button').forEach(x => x.classList.toggle('active', x === b));
    $$('section.tool').forEach(s => s.hidden = s.id !== `tool-${t.id}`);
  });
  nav.appendChild(b);
  const sec = document.createElement('section');
  sec.className = 'tool'; sec.id = `tool-${t.id}`; sec.hidden = i !== 0;
  panels.appendChild(sec);
  t.build(sec);
});

function shell(sec, retention) {
  sec.innerHTML = `<p class="retention">${t(retention)}</p>
    <div class="drop" tabindex="0">${t('drop')}</div>
    <input type="file" hidden>
    <div class="load-feedback" role="status" aria-live="polite" hidden></div>
    <div class="filelist"></div>
    <div class="extra"></div>
    <div class="row"><button class="run" disabled>${t('run')}</button></div>
    <p class="status" role="status"></p>
    <div class="out"></div>`;
  return { drop: $('.drop', sec), input: $('input[type=file]', sec), feedback: $('.load-feedback', sec), list: $('.filelist', sec), extra: $('.extra', sec), run: $('.run', sec), status: $('.status', sec), out: $('.out', sec) };
}

/* ---------- 1. 画像加工 ---------- */
function buildImageTool(sec) {
  const u = shell(sec, 'ret_image');
  u.input.accept = 'image/*';
  u.extra.innerHTML = `<div class="row">
    <label>${t('fmt')} <select id="fmt"><option value="image/jpeg">JPG</option><option value="image/png">PNG</option><option value="image/webp">WebP</option></select></label>
    <label>${t('quality')} <input id="q" type="number" min="10" max="100" value="80" style="width:70px">%</label>
    <label>${t('maxWidth')} <input id="w" type="number" min="1" placeholder="例: 1600" style="width:100px"></label></div>`;
  let file = null;
  const onFiles = fs => {
    file = fs[0] || null;
    if (!file) return;
    if (!file.type.startsWith('image/')) { showLoadError(u, t('notImage', { name: file.name })); setStatus(u.status, t('selectImage'), true); u.run.disabled = true; file = null; return; }
    showLoaded(u, [{ file }]);
    setStatus(u.status, t('canRun'));
    u.run.disabled = false;
  };
  dropZone(u.drop, u.input, onFiles);
  u.run.addEventListener('click', async () => {
    try {
      beginRun(u); u.out.innerHTML = '';
      const bmp = await createImageBitmap(file);
      const maxW = parseInt($('#w', sec).value, 10);
      const scale = maxW && bmp.width > maxW ? maxW / bmp.width : 1;
      const canvas = document.createElement('canvas');
      canvas.width = Math.round(bmp.width * scale); canvas.height = Math.round(bmp.height * scale);
      const ctx = canvas.getContext('2d');
      if ($('#fmt', sec).value === 'image/jpeg') { ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, canvas.width, canvas.height); }
      ctx.drawImage(bmp, 0, 0, canvas.width, canvas.height);
      bmp.close();
      const fmt = $('#fmt', sec).value, q = parseInt($('#q', sec).value, 10) / 100;
      const ext = fmt === 'image/png' ? 'png' : fmt === 'image/webp' ? 'webp' : 'jpg';
      canvas.toBlob(blob => {
        if (!blob) { failRun(u, t('failConvert')); return; }
        completeRun(u, `${(file.size/1024).toFixed(0)} KB → ${(blob.size/1024).toFixed(0)} KB`);
        mountDownload(u.out, blob, file.name.replace(/\.[^.]+$/, '') + '.' + ext);
        canvas.width = 0; canvas.height = 0;
      }, fmt, q);
    } catch (e) { failRun(u, e.message || t('failGeneric')); }
  });
}

/* ---------- 2. PDFページ操作（共通基盤: サムネイル＋選択） ---------- */
function buildPageOps(sec) {
  const u = shell(sec, 'ret_pageops');
  u.input.accept = 'application/pdf';
  u.extra.innerHTML = `<div class="row">
    <label>${t('operation')} <select id="op">
      <option value="extract">${t('opExtract')}</option>
      <option value="delete">${t('opDelete')}</option>
      <option value="rotate">${t('opRotate')}</option>
      <option value="split">${t('opSplit')}</option>
    </select></label></div>
    <div class="thumbs" aria-label="ページ一覧"></div>`;
  let file = null, pageCount = 0;
  const onFiles = async fs => {
    file = fs[0]; if (!file) return;
    u.run.disabled = true;
    try {
      showLoading(u, file.name);
      setStatus(u.status, t('loading'));
      const doc = await readPdf(file); pageCount = doc.getPageCount();
      showLoaded(u, [{ file, pages: pageCount }]);
      const thumbs = $('.thumbs', sec); thumbs.innerHTML = '';
      const pdf = await pdfjsLib.getDocument({ data: await file.arrayBuffer() }).promise;
      for (let p = 1; p <= pageCount; p++) {
        const page = await pdf.getPage(p);
        const vp = page.getViewport({ scale: 0.35 });
        const c = document.createElement('canvas'); c.width = vp.width; c.height = vp.height;
        await page.render({ canvasContext: c.getContext('2d'), viewport: vp }).promise;
        const d = document.createElement('div'); d.className = 'thumb';
        d.innerHTML = `<label><input type="checkbox" value="${p-1}"> ${p}</label>`;
        d.prepend(c); thumbs.appendChild(d);
        page.cleanup();
      }
      await pdf.destroy();
      setStatus(u.status, t('choosePages')); u.run.disabled = false;
    } catch (e) { showLoadError(u, e.message); setStatus(u.status, e.message, true); u.run.disabled = true; }
  };
  dropZone(u.drop, u.input, onFiles);
  u.run.addEventListener('click', async () => {
    try {
      const sel = $$('.thumbs input:checked', sec).map(x => parseInt(x.value, 10)).sort((a, b) => a - b);
      if (!sel.length) { failRun(u, t('noPageSelected')); return; }
      beginRun(u); u.out.innerHTML = '';
      const src = await readPdf(file);
      const op = $('#op', sec).value;
      const base = file.name.replace(/\.pdf$/i, '');
      if (op === 'split') {
        for (const idx of sel) {
          const out = await PDFDocument.create();
          const [pg] = await out.copyPages(src, [idx]); out.addPage(pg);
          mountDownload(u.out, new Blob([await out.save()], { type: 'application/pdf' }), `${base}_p${idx+1}.pdf`);
        }
      } else {
        const out = await PDFDocument.create();
        let indices;
        if (op === 'extract') indices = sel;
        else indices = src.getPageIndices().filter(i => op === 'rotate' ? true : !sel.includes(i));
        const pages = await out.copyPages(src, indices);
        pages.forEach(pg => out.addPage(pg));
        if (op === 'rotate') {
          const pos = new Map(indices.map((v, i) => [v, i]));
          for (const idx of sel) { const pg = out.getPage(pos.get(idx)); pg.setRotation(degrees((pg.getRotation().angle + 90) % 360)); }
        }
        mountDownload(u.out, new Blob([await out.save()], { type: 'application/pdf' }), `${base}_${op}.pdf`);
      }
      completeRun(u);
    } catch (e) { failRun(u, e.message || t('failGeneric')); }
  });
}

/* ---------- 3. PDF結合 ---------- */
function buildMerge(sec) {
  const u = shell(sec, 'ret_merge');
  u.input.accept = 'application/pdf'; u.input.multiple = true;
  let entries = []; // [{file, pages}]
  const files = () => entries.map(e => e.file);
  const render = () => {
    showLoaded(u, entries);
    u.list.innerHTML = '';
    entries.forEach((e, i) => {
      const row = document.createElement('div');
      const label = document.createElement('span');
      label.textContent = `${i+1}. ${e.file.name}（${formatSize(e.file.size)}・${t('pages', { p: e.pages })}） `;
      const up = document.createElement('button'); up.textContent = '↑'; up.dataset.up = i;
      const dn = document.createElement('button'); dn.textContent = '↓'; dn.dataset.dn = i;
      row.append(label, up, dn); u.list.appendChild(row);
    });
    $$('button[data-up]', u.list).forEach(b => b.onclick = () => { const i = +b.dataset.up; if (i > 0) { [entries[i-1], entries[i]] = [entries[i], entries[i-1]]; render(); } });
    $$('button[data-dn]', u.list).forEach(b => b.onclick = () => { const i = +b.dataset.dn; if (i < entries.length-1) { [entries[i+1], entries[i]] = [entries[i], entries[i+1]]; render(); } });
    u.run.disabled = entries.length < 2;
    if (entries.length === 1) setStatus(u.status, t('addMorePdf'));
  };
  dropZone(u.drop, u.input, async fs => {
    for (const f of fs) {
      try {
        showLoading(u, f.name);
        const pages = await getPdfPageCount(f);
        entries.push({ file: f, pages });
      } catch (e) { showLoadError(u, `${f.name}：${e.message}`); setStatus(u.status, e.message, true); }
    }
    if (entries.length) render();
  });
  u.run.addEventListener('click', async () => {
    try {
      beginRun(u); u.out.innerHTML = '';
      const out = await PDFDocument.create();
      for (const f of files()) {
        const src = await readPdf(f);
        (await out.copyPages(src, src.getPageIndices())).forEach(p => out.addPage(p));
      }
      mountDownload(u.out, new Blob([await out.save()], { type: 'application/pdf' }), 'merged.pdf');
      completeRun(u, t('pages', { p: out.getPageCount() }));
    } catch (e) { failRun(u, e.message || t('failGeneric')); }
  });
}

/* ---------- 4. 画像→PDF ---------- */
function buildImg2Pdf(sec) {
  const u = shell(sec, 'ret_img2pdf');
  u.input.accept = 'image/*'; u.input.multiple = true;
  let files = [];
  dropZone(u.drop, u.input, fs => {
    const valid = fs.filter(f => f.type.startsWith('image/'));
    const invalid = fs.filter(f => !f.type.startsWith('image/'));
    if (invalid.length) showLoadError(u, t('notImage', { name: invalid[0].name }));
    files = files.concat(valid);
    if (files.length) { showLoaded(u, files.map(file => ({ file }))); setStatus(u.status, t('imgLoaded', { n: files.length })); }
    u.run.disabled = !files.length;
  });
  u.run.addEventListener('click', async () => {
    try {
      beginRun(u); u.out.innerHTML = '';
      const out = await PDFDocument.create();
      for (const f of files) {
        const bmp = await createImageBitmap(f);
        const canvas = document.createElement('canvas'); canvas.width = bmp.width; canvas.height = bmp.height;
        const ctx = canvas.getContext('2d'); ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, canvas.width, canvas.height); ctx.drawImage(bmp, 0, 0); bmp.close();
        const jpg = await new Promise(r => canvas.toBlob(r, 'image/jpeg', 0.9));
        const img = await out.embedJpg(await jpg.arrayBuffer());
        const page = out.addPage([img.width, img.height]); page.drawImage(img, { x: 0, y: 0, width: img.width, height: img.height });
        canvas.width = 0; canvas.height = 0;
      }
      mountDownload(u.out, new Blob([await out.save()], { type: 'application/pdf' }), 'images.pdf');
      completeRun(u);
    } catch (e) { failRun(u, t('failImage')); }
  });
}

/* ---------- 5. PDF→画像 ---------- */
function buildPdf2Img(sec) {
  const u = shell(sec, 'ret_pdf2img');
  u.input.accept = 'application/pdf';
  u.extra.innerHTML = `<div class="row">
    <label>形式 <select id="fmt"><option value="image/jpeg">JPG</option><option value="image/png">PNG</option></select></label>
    <label>${t('scale')} <input id="scale" type="number" step="0.5" min="1" max="4" value="1" style="width:70px">${t('times')}</label></div>`;
  let file = null;
  dropZone(u.drop, u.input, async fs => {
    file = fs[0] || null; if (!file) return;
    u.run.disabled = true;
    try { showLoading(u, file.name); const pages = await getPdfPageCount(file); showLoaded(u, [{ file, pages }]); setStatus(u.status, t('canRun')); u.run.disabled = false; }
    catch (e) { showLoadError(u, e.message); setStatus(u.status, e.message, true); file = null; }
  });
  u.run.addEventListener('click', async () => {
    try {
      beginRun(u); u.out.innerHTML = '';
      const pdf = await pdfjsLib.getDocument({ data: await file.arrayBuffer() }).promise;
      const fmt = $('#fmt', sec).value, ext = fmt === 'image/png' ? 'png' : 'jpg';
      const scale = parseFloat($('#scale', sec).value) || 1;
      const base = file.name.replace(/\.pdf$/i, '');
      for (let p = 1; p <= pdf.numPages; p++) {
        const page = await pdf.getPage(p);
        const vp = page.getViewport({ scale });
        const canvas = document.createElement('canvas'); canvas.width = vp.width; canvas.height = vp.height;
        const ctx = canvas.getContext('2d'); ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, canvas.width, canvas.height);
        await page.render({ canvasContext: ctx, viewport: vp }).promise;
        const blob = await new Promise(r => canvas.toBlob(r, fmt, 0.9));
        mountDownload(u.out, blob, `${base}_p${p}.${ext}`);
        canvas.width = 0; canvas.height = 0; page.cleanup();
        setStatus(u.status, t('converting', { p, total: pdf.numPages }));
      }
      await pdf.destroy();
      completeRun(u);
    } catch (e) { failRun(u, t('failEncrypted')); }
  });
}

/* ---------- 6. ページ番号 ---------- */
function buildPageNum(sec) {
  const u = shell(sec, 'ret_pagenum');
  u.input.accept = 'application/pdf';
  let file = null;
  dropZone(u.drop, u.input, async fs => {
    file = fs[0] || null; if (!file) return;
    u.run.disabled = true;
    try { showLoading(u, file.name); const pages = await getPdfPageCount(file); showLoaded(u, [{ file, pages }]); setStatus(u.status, t('canRun')); u.run.disabled = false; }
    catch (e) { showLoadError(u, e.message); setStatus(u.status, e.message, true); file = null; }
  });
  u.run.addEventListener('click', async () => {
    try {
      beginRun(u); u.out.innerHTML = '';
      const doc = await readPdf(file);
      const font = await doc.embedFont(StandardFonts.Helvetica);
      const pages = doc.getPages(), total = pages.length;
      pages.forEach((page, i) => {
        const { width } = page.getSize();
        const text = `${i+1} / ${total}`;
        page.drawText(text, { x: width - 24 - font.widthOfTextAtSize(text, 10), y: 16, size: 10, font, color: rgb(0.3, 0.3, 0.3) });
      });
      mountDownload(u.out, new Blob([await doc.save()], { type: 'application/pdf' }), file.name.replace(/\.pdf$/i, '') + '_numbered.pdf');
      completeRun(u);
    } catch (e) { failRun(u, e.message || t('failGeneric')); }
  });
}

/* ---------- 7. PDF→テキスト ---------- */
function buildPdf2Text(sec) {
  const u = shell(sec, 'ret_pdf2text');
  u.input.accept = 'application/pdf';
  let file = null;
  dropZone(u.drop, u.input, async fs => {
    file = fs[0] || null; if (!file) return;
    u.run.disabled = true;
    try { showLoading(u, file.name); const pages = await getPdfPageCount(file); showLoaded(u, [{ file, pages }]); setStatus(u.status, t('canRun')); u.run.disabled = false; }
    catch (e) { showLoadError(u, e.message); setStatus(u.status, e.message, true); file = null; }
  });
  u.run.addEventListener('click', async () => {
    try {
      beginRun(u); u.out.innerHTML = '';
      const pdf = await pdfjsLib.getDocument({ data: await file.arrayBuffer() }).promise;
      let text = '';
      for (let p = 1; p <= pdf.numPages; p++) {
        const page = await pdf.getPage(p);
        const tc = await page.getTextContent();
        text += `--- ${p}ページ目 ---\n` + tc.items.map(it => it.str).join(' ') + '\n\n';
        page.cleanup();
      }
      await pdf.destroy();
      if (!text.trim() || pdf.numPages && !text.replace(/--- \d+ページ目 ---/g, '').trim()) {
        failRun(u, t('failNoText')); return;
      }
      mountDownload(u.out, new Blob([text], { type: 'text/plain;charset=utf-8' }), file.name.replace(/\.pdf$/i, '') + '.txt');
      completeRun(u);
    } catch (e) { failRun(u, t('failEncrypted')); }
  });
}

/* ================= Phase 2: Office簡易変換 ================= */
const MIME = {
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
};
const isCJK = ch => /[぀-ヿ㐀-鿿가-힯]/.test(ch || '');
async function getPdfLines(file) {
  // PDF -> ページごとの行配列（pdf.js のテキスト位置で粗く行復元）
  const pdf = await pdfjsLib.getDocument({ data: await file.arrayBuffer() }).promise;
  const pages = [];
  for (let p = 1; p <= pdf.numPages; p++) {
    const page = await pdf.getPage(p);
    const tc = await page.getTextContent();
    const items = tc.items.filter(it => it.str != null).map(it => ({ str: it.str, x: it.transform[4], y: it.transform[5] }));
    items.sort((a, b) => (b.y - a.y) || (a.x - b.x));
    const lines = [];
    let cur = null, curY = null;
    for (const it of items) {
      if (cur === null || Math.abs(it.y - curY) > 2.5) { cur = []; lines.push(cur); curY = it.y; }
      cur.push(it.str);
    }
    pages.push(lines.map(parts => {
      let out = '';
      for (const part of parts) {
        if (!out) { out = part; continue; }
        out += (isCJK(out.slice(-1)) || isCJK(part[0]) ? '' : ' ') + part;
      }
      return out.trim();
    }).filter(l => l !== ''));
    page.cleanup();
  }
  await pdf.destroy();
  return pages;
}
function wrapLine(ctx, text, maxW) {
  if (!text) return [''];
  const out = [];
  let cur = '';
  for (const ch of text) {
    if (ctx.measureText(cur + ch).width > maxW && cur) { out.push(cur); cur = ch; }
    else cur += ch;
  }
  if (cur) out.push(cur);
  return out.length ? out : [''];
}
async function textPagesToPdfBlob(pagesLines, landscape = false) {
  // テキストを Canvas に描いて画像化し PDF に貼る（日本語フォント埋め込み不要にする方式）
  const W = landscape ? 842 : 595, H = landscape ? 595 : 842, S = 2;
  const out = await PDFDocument.create();
  const margin = 90, fontPx = 26, lh = 40;
  for (const logical of pagesLines) {
    const probe = document.createElement('canvas').getContext('2d');
    probe.font = `${fontPx}px sans-serif`;
    const wrapped = [];
    for (const line of logical) wrapped.push(...wrapLine(probe, line, W * S - margin * 2));
    const perPage = Math.max(1, Math.floor((H * S - margin * 2) / lh));
    const chunks = [];
    for (let i = 0; i < wrapped.length; i += perPage) chunks.push(wrapped.slice(i, i + perPage));
    if (!chunks.length) chunks.push([]);
    for (const chunk of chunks) {
      const canvas = document.createElement('canvas');
      canvas.width = W * S; canvas.height = H * S;
      const ctx = canvas.getContext('2d');
      ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, canvas.width, canvas.height);
      ctx.fillStyle = '#111'; ctx.font = `${fontPx}px sans-serif`; ctx.textBaseline = 'top';
      chunk.forEach((line, i) => ctx.fillText(line, margin, margin + i * lh));
      const png = await new Promise(r => canvas.toBlob(r, 'image/png'));
      const img = await out.embedPng(await png.arrayBuffer());
      const page = out.addPage([W, H]);
      page.drawImage(img, { x: 0, y: 0, width: W, height: H });
      canvas.width = 0; canvas.height = 0;
    }
  }
  return new Blob([await out.save()], { type: 'application/pdf' });
}
function pdfInputTool(sec, retentionKey, onRun) {
  const u = shell(sec, retentionKey);
  u.input.accept = 'application/pdf';
  let file = null;
  dropZone(u.drop, u.input, async fs => {
    file = fs[0] || null; if (!file) return;
    u.run.disabled = true;
    try { showLoading(u, file.name); const pages = await getPdfPageCount(file); showLoaded(u, [{ file, pages }]); setStatus(u.status, t('canRun')); u.run.disabled = false; }
    catch (e) { showLoadError(u, e.message); setStatus(u.status, e.message, true); file = null; }
  });
  u.run.addEventListener('click', async () => {
    try { beginRun(u); u.out.innerHTML = ''; await onRun(u, file); }
    catch (e) { failRun(u, e.message || t('failGeneric')); }
  });
  return u;
}
function officeInputTool(sec, retentionKey, accept, extract, detailOf, onRun) {
  const u = shell(sec, retentionKey);
  u.input.accept = accept;
  let file = null, data = null;
  dropZone(u.drop, u.input, async fs => {
    file = fs[0] || null; if (!file) return;
    u.run.disabled = true; data = null;
    try {
      showLoading(u, file.name);
      data = await extract(await file.arrayBuffer());
      showLoaded(u, [{ file, detail: detailOf(data) }]);
      setStatus(u.status, t('canRun')); u.run.disabled = false;
    } catch (e) { showLoadError(u, t('failOffice')); setStatus(u.status, t('failOffice'), true); file = null; }
  });
  u.run.addEventListener('click', async () => {
    try { beginRun(u); u.out.innerHTML = ''; await onRun(u, file, data); }
    catch (e) { failRun(u, e.message || t('failGeneric')); }
  });
  return u;
}
const baseName = (file, ext) => file.name.replace(/\.[^.]+$/, '') + ext;

/* ---------- 8. PDF→Word（簡易） ---------- */
function buildPdf2Word(sec) {
  pdfInputTool(sec, 'ret_pdf2word', async (u, file) => {
    const pages = await getPdfLines(file);
    if (!pages.some(p => p.length)) { failRun(u, t('failNoText')); return; }
    const buf = await buildDocx(pages);
    mountDownload(u.out, new Blob([buf], { type: MIME.docx }), baseName(file, '.docx'));
    completeRun(u);
  });
}
/* ---------- 9. PDF→Excel（簡易） ---------- */
function buildPdf2Xlsx(sec) {
  pdfInputTool(sec, 'ret_pdf2xlsx', async (u, file) => {
    const pages = await getPdfLines(file);
    if (!pages.some(p => p.length)) { failRun(u, t('failNoText')); return; }
    const rows = [];
    for (const page of pages) for (const line of page) rows.push(line.split(/\t|\s{2,}/).map(c => c.trim()));
    const buf = await buildXlsx(rows.length ? rows : [['']]);
    mountDownload(u.out, new Blob([buf], { type: MIME.xlsx }), baseName(file, '.xlsx'));
    completeRun(u);
  });
}
/* ---------- 10. PDF→PowerPoint（簡易） ---------- */
function buildPdf2Pptx(sec) {
  pdfInputTool(sec, 'ret_pdf2pptx', async (u, file) => {
    const pages = await getPdfLines(file);
    if (!pages.some(p => p.length)) { failRun(u, t('failNoText')); return; }
    const buf = await buildPptx(pages.map(p => p.length ? p : ['']));
    mountDownload(u.out, new Blob([buf], { type: MIME.pptx }), baseName(file, '.pptx'));
    completeRun(u);
  });
}
/* ---------- 11. Word→PDF（簡易） ---------- */
function buildWord2Pdf(sec) {
  officeInputTool(sec, 'ret_word2pdf', '.docx', extractDocxText,
    paras => t('paragraphs', { n: paras.length }),
    async (u, file, paras) => {
      const blob = await textPagesToPdfBlob([paras]);
      mountDownload(u.out, blob, baseName(file, '.pdf'));
      completeRun(u);
    });
}
/* ---------- 12. Excel→PDF（簡易） ---------- */
function buildXlsx2Pdf(sec) {
  officeInputTool(sec, 'ret_xlsx2pdf', '.xlsx', extractXlsxText,
    sheets => t('sheets', { n: sheets.length }),
    async (u, file, sheets) => {
      const pages = sheets.map(sh => [sh.name, ...sh.rows.map(r => r.join('  |  '))]);
      const blob = await textPagesToPdfBlob(pages, true);
      mountDownload(u.out, blob, baseName(file, '.pdf'));
      completeRun(u);
    });
}
/* ---------- 13. PowerPoint→PDF（簡易） ---------- */
function buildPptx2Pdf(sec) {
  officeInputTool(sec, 'ret_pptx2pdf', '.pptx', extractPptxText,
    slides => t('slides', { n: slides.length }),
    async (u, file, slides) => {
      const pages = slides.map(runs => [runs.join('')]);
      const blob = await textPagesToPdfBlob(pages, true);
      mountDownload(u.out, blob, baseName(file, '.pdf'));
      completeRun(u);
    });
}
