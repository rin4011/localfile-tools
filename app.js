import { PDFDocument, degrees, rgb, StandardFonts } from './vendor/pdf-lib.esm.min.js';
import * as pdfjsLib from './vendor/pdf.min.mjs';

pdfjsLib.GlobalWorkerOptions.workerSrc = './vendor/pdf.worker.min.mjs';

const $ = (sel, el = document) => el.querySelector(sel);
const $$ = (sel, el = document) => [...el.querySelectorAll(sel)];

function download(blob, name) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url; a.download = name; a.className = 'download'; a.textContent = `ダウンロード: ${name}`;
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
  u.run.textContent = '実行中…';
  u.run.classList.add('running');
  u.run.classList.remove('done');
  setStatus(u.status, '実行中…');
}
function completeRun(u, detail = '') {
  u.run.disabled = false;
  u.run.textContent = '実行完了';
  u.run.classList.remove('running');
  u.run.classList.add('done');
  setStatus(u.status, detail ? `実行完了：${detail}` : '実行完了');
}
function failRun(u, msg) {
  u.run.disabled = false;
  u.run.textContent = '実行';
  u.run.classList.remove('running', 'done');
  setStatus(u.status, msg || '処理に失敗しました。', true);
}
function resetRun(u) {
  if (!u.run) return;
  u.run.textContent = '実行';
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
  u.feedback.textContent = name ? `読み込み中…：${name}` : '読み込み中…';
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
  head.textContent = list.length > 1 ? `✓ 読み込み済み（${list.length}件）` : '✓ 読み込み済み';
  u.feedback.appendChild(head);
  const ul = document.createElement('ul');
  ul.className = 'load-feedback-list';
  for (const e of list) {
    const f = e.file || e;
    const li = document.createElement('li');
    const detail = [`${formatSize(f.size)}`];
    if (e.pages != null) detail.push(`全${e.pages}ページ`);
    li.textContent = `${f.name}（${detail.join('・')}）`;
    ul.appendChild(li);
  }
  u.feedback.appendChild(ul);
}
function showLoadError(u, msg) {
  if (!u.feedback) return;
  u.feedback.hidden = false;
  u.feedback.className = 'load-feedback load-error';
  u.feedback.textContent = `✕ 読み込み失敗：${msg}`;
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
    throw new Error('このPDFは開けませんでした。パスワード付き（暗号化）PDFや破損したPDFは試作版では未対応です。');
  }
}
function parseRanges(text, max) {
  // "1-3,5" -> [0,1,2,4] (0-based, sorted, unique, clamped)
  const out = new Set();
  for (const part of text.split(',').map(s => s.trim()).filter(Boolean)) {
    const m = part.match(/^(\d+)(?:-(\d+))?$/);
    if (!m) throw new Error(`ページ指定の形式が違います: ${part}`);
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
  { id: 'image', title: 'JPG/PNGのサイズ変換', build: buildImageTool },
  { id: 'pageops', title: 'PDFページの抽出/削除/回転/分割', build: buildPageOps },
  { id: 'merge', title: 'PDF結合', build: buildMerge },
  { id: 'img2pdf', title: 'JPG/PNG→PDF', build: buildImg2Pdf },
  { id: 'pdf2img', title: 'PDF→画像（JPG/PNG）', build: buildPdf2Img },
  { id: 'pagenum', title: 'PDFにページ番号を追加', build: buildPageNum },
  { id: 'pdf2text', title: 'PDF→テキスト抽出', build: buildPdf2Text },
];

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
  sec.innerHTML = `<p class="retention">${retention}</p>
    <div class="drop" tabindex="0">ここにファイルをドロップ、またはクリックして選択</div>
    <input type="file" hidden>
    <div class="load-feedback" role="status" aria-live="polite" hidden></div>
    <div class="filelist"></div>
    <div class="extra"></div>
    <div class="row"><button class="run" disabled>実行</button></div>
    <p class="status" role="status"></p>
    <div class="out"></div>`;
  return { drop: $('.drop', sec), input: $('input[type=file]', sec), feedback: $('.load-feedback', sec), list: $('.filelist', sec), extra: $('.extra', sec), run: $('.run', sec), status: $('.status', sec), out: $('.out', sec) };
}

/* ---------- 1. 画像加工 ---------- */
function buildImageTool(sec) {
  const u = shell(sec, '保持されるもの: 画像そのもの（再エンコードされます）。失われるもの: EXIF（位置情報・撮影情報）は除去されます。アニメーションGIF/WebPは静止画になります。');
  u.input.accept = 'image/*';
  u.extra.innerHTML = `<div class="row">
    <label>形式 <select id="fmt"><option value="image/jpeg">JPG</option><option value="image/png">PNG</option><option value="image/webp">WebP</option></select></label>
    <label>品質（JPG/WebP） <input id="q" type="number" min="10" max="100" value="80" style="width:70px">%</label>
    <label>最大幅px（空欄=そのまま） <input id="w" type="number" min="1" placeholder="例: 1600" style="width:100px"></label></div>`;
  let file = null;
  const onFiles = fs => {
    file = fs[0] || null;
    if (!file) return;
    if (!file.type.startsWith('image/')) { showLoadError(u, `${file.name} は画像ファイルではありません。`); setStatus(u.status, '画像ファイルを選んでください。', true); u.run.disabled = true; file = null; return; }
    showLoaded(u, [{ file }]);
    setStatus(u.status, 'ファイルが読み込めました。実行できます。');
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
        if (!blob) { failRun(u, '変換に失敗しました。対応していない形式の可能性があります。'); return; }
        completeRun(u, `${(file.size/1024).toFixed(0)} KB → ${(blob.size/1024).toFixed(0)} KB`);
        mountDownload(u.out, blob, file.name.replace(/\.[^.]+$/, '') + '.' + ext);
        canvas.width = 0; canvas.height = 0;
      }, fmt, q);
    } catch (e) { failRun(u, e.message || '処理に失敗しました。'); }
  });
}

/* ---------- 2. PDFページ操作（共通基盤: サムネイル＋選択） ---------- */
function buildPageOps(sec) {
  const u = shell(sec, '保持されるもの: ページの内容そのもの。失われる可能性があるもの: 注釈・フォーム・しおり等の構造情報（pdf-libの再保存仕様）。暗号化PDF・破損PDFは未対応です。');
  u.input.accept = 'application/pdf';
  u.extra.innerHTML = `<div class="row">
    <label>操作 <select id="op">
      <option value="extract">選択ページを抽出して新しいPDFに</option>
      <option value="delete">選択ページを削除</option>
      <option value="rotate">選択ページを90°回転</option>
      <option value="split">選択ページを1ページずつ分割</option>
    </select></label></div>
    <div class="thumbs" aria-label="ページ一覧"></div>`;
  let file = null, pageCount = 0;
  const onFiles = async fs => {
    file = fs[0]; if (!file) return;
    u.run.disabled = true;
    try {
      showLoading(u, file.name);
      setStatus(u.status, '読み込み中…');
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
      setStatus(u.status, 'ページを選んで操作を実行してください。'); u.run.disabled = false;
    } catch (e) { showLoadError(u, e.message); setStatus(u.status, e.message, true); u.run.disabled = true; }
  };
  dropZone(u.drop, u.input, onFiles);
  u.run.addEventListener('click', async () => {
    try {
      const sel = $$('.thumbs input:checked', sec).map(x => parseInt(x.value, 10)).sort((a, b) => a - b);
      if (!sel.length) { failRun(u, 'ページが選択されていません。'); return; }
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
    } catch (e) { failRun(u, e.message || '処理に失敗しました。'); }
  });
}

/* ---------- 3. PDF結合 ---------- */
function buildMerge(sec) {
  const u = shell(sec, '保持されるもの: 各PDFのページ内容。失われる可能性があるもの: 注釈・フォーム・しおり等の構造情報。暗号化PDFは未対応です。');
  u.input.accept = 'application/pdf'; u.input.multiple = true;
  let entries = []; // [{file, pages}]
  const files = () => entries.map(e => e.file);
  const render = () => {
    showLoaded(u, entries);
    u.list.innerHTML = '';
    entries.forEach((e, i) => {
      const row = document.createElement('div');
      const label = document.createElement('span');
      label.textContent = `${i+1}. ${e.file.name}（${formatSize(e.file.size)}・全${e.pages}ページ） `;
      const up = document.createElement('button'); up.textContent = '↑'; up.dataset.up = i;
      const dn = document.createElement('button'); dn.textContent = '↓'; dn.dataset.dn = i;
      row.append(label, up, dn); u.list.appendChild(row);
    });
    $$('button[data-up]', u.list).forEach(b => b.onclick = () => { const i = +b.dataset.up; if (i > 0) { [entries[i-1], entries[i]] = [entries[i], entries[i-1]]; render(); } });
    $$('button[data-dn]', u.list).forEach(b => b.onclick = () => { const i = +b.dataset.dn; if (i < entries.length-1) { [entries[i+1], entries[i]] = [entries[i], entries[i+1]]; render(); } });
    u.run.disabled = entries.length < 2;
    if (entries.length === 1) setStatus(u.status, 'あと1つ以上PDFを追加すると結合できます。');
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
      completeRun(u, `全${out.getPageCount()}ページ`);
    } catch (e) { failRun(u, e.message || '処理に失敗しました。'); }
  });
}

/* ---------- 4. 画像→PDF ---------- */
function buildImg2Pdf(sec) {
  const u = shell(sec, '保持されるもの: 画像の見た目（ページサイズは画像に合わせます）。失われるもの: EXIF等のメタ情報。HEICはブラウザにより開けない場合があります。');
  u.input.accept = 'image/*'; u.input.multiple = true;
  let files = [];
  dropZone(u.drop, u.input, fs => {
    const valid = fs.filter(f => f.type.startsWith('image/'));
    const invalid = fs.filter(f => !f.type.startsWith('image/'));
    if (invalid.length) showLoadError(u, `${invalid[0].name} は画像ファイルではありません。`);
    files = files.concat(valid);
    if (files.length) { showLoaded(u, files.map(file => ({ file }))); setStatus(u.status, `${files.length}件の画像が読み込めました。実行できます。`); }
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
    } catch (e) { failRun(u, '処理に失敗しました。対応していない画像形式の可能性があります。'); }
  });
}

/* ---------- 5. PDF→画像 ---------- */
function buildPdf2Img(sec) {
  const u = shell(sec, '保持されるもの: ページの見た目（画像化されます）。失われるもの: テキスト情報（検索・コピーはできません）。');
  u.input.accept = 'application/pdf';
  u.extra.innerHTML = `<div class="row">
    <label>形式 <select id="fmt"><option value="image/jpeg">JPG</option><option value="image/png">PNG</option></select></label>
    <label>拡大率 <input id="scale" type="number" step="0.5" min="1" max="4" value="1" style="width:70px">倍</label></div>`;
  let file = null;
  dropZone(u.drop, u.input, async fs => {
    file = fs[0] || null; if (!file) return;
    u.run.disabled = true;
    try { showLoading(u, file.name); const pages = await getPdfPageCount(file); showLoaded(u, [{ file, pages }]); setStatus(u.status, 'ファイルが読み込めました。実行できます。'); u.run.disabled = false; }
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
        setStatus(u.status, `実行中…（${p}/${pdf.numPages} ページ変換済み）`);
      }
      await pdf.destroy();
      completeRun(u);
    } catch (e) { failRun(u, '処理に失敗しました。暗号化PDFは未対応です。'); }
  });
}

/* ---------- 6. ページ番号 ---------- */
function buildPageNum(sec) {
  const u = shell(sec, '各ページの右下に「n / 総数」の形式で番号を描き足します。元のテキスト・画像は保持されます。');
  u.input.accept = 'application/pdf';
  let file = null;
  dropZone(u.drop, u.input, async fs => {
    file = fs[0] || null; if (!file) return;
    u.run.disabled = true;
    try { showLoading(u, file.name); const pages = await getPdfPageCount(file); showLoaded(u, [{ file, pages }]); setStatus(u.status, 'ファイルが読み込めました。実行できます。'); u.run.disabled = false; }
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
    } catch (e) { failRun(u, e.message || '処理に失敗しました。'); }
  });
}

/* ---------- 7. PDF→テキスト ---------- */
function buildPdf2Text(sec) {
  const u = shell(sec, 'テキスト情報を持つPDFからのみ抽出できます。スキャン画像だけのPDFでは文字は取れません（OCRは対象外です）。');
  u.input.accept = 'application/pdf';
  let file = null;
  dropZone(u.drop, u.input, async fs => {
    file = fs[0] || null; if (!file) return;
    u.run.disabled = true;
    try { showLoading(u, file.name); const pages = await getPdfPageCount(file); showLoaded(u, [{ file, pages }]); setStatus(u.status, 'ファイルが読み込めました。実行できます。'); u.run.disabled = false; }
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
        failRun(u, 'テキストが抽出できませんでした。スキャン画像のみのPDFの可能性があります。'); return;
      }
      mountDownload(u.out, new Blob([text], { type: 'text/plain;charset=utf-8' }), file.name.replace(/\.pdf$/i, '') + '.txt');
      completeRun(u);
    } catch (e) { failRun(u, '処理に失敗しました。暗号化PDFは未対応です。'); }
  });
}
