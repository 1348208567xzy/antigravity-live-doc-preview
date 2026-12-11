import { App, applyDocumentTheme, applyHostStyleVariables } from '@modelcontextprotocol/ext-apps';
import { renderAsync as renderDocxAsync } from 'docx-preview';
import JSZip from 'jszip';
import { marked } from 'marked';
import * as pdfjsLib from 'pdfjs-dist/build/pdf.min.mjs';
import * as pdfjsWorker from 'pdfjs-dist/build/pdf.worker.min.mjs';
import * as XLSX from 'xlsx';
import { parsePptxBytes } from './pptx-renderer.js';

globalThis.pdfjsWorker = pdfjsWorker;
const app = new App({ name: 'Live Doc Preview', version: '1.0.0' }, {});

const state = {
  view: 'empty',
  fileMeta: null,
  mode: 'auto',
  zoom: 1,
  autoRefresh: true,
  autoFollow: false,
  pollTimer: null,
  isLoading: false,
  lastMtimeMs: 0,
  lastSize: 0,
  pptxData: null,
  slideIndex: 0,
  workbook: null,
  activeSheet: '',
  quotedText: '',
  locationLabel: '',
  stagedFeedbacks: [],
  hostCaps: {},
};

const els = {
  badgeCategory: document.getElementById('badge-category'),
  fileName: document.getElementById('file-name'),
  statusPath: document.getElementById('status-path'),
  statusInfo: document.getElementById('status-info'),
  viewport: document.getElementById('viewport'),
  btnBrowse: document.getElementById('btn-browse'),
  btnRefresh: document.getElementById('btn-refresh'),
  btnAutoRefresh: document.getElementById('btn-auto-refresh'),
  btnAutoFollow: document.getElementById('btn-auto-follow'),
  btnOfficePdf: document.getElementById('btn-office-pdf'),
  btnModeRaw: document.getElementById('btn-mode-raw'),
  btnModeHex: document.getElementById('btn-mode-hex'),
  btnZoomOut: document.getElementById('btn-zoom-out'),
  btnZoomIn: document.getElementById('btn-zoom-in'),
  btnQuoteSel: document.getElementById('btn-quote-sel'),
  btnClearQuote: document.getElementById('btn-clear-quote'),
  locationBadge: document.getElementById('location-badge'),
  quoteBox: document.getElementById('quote-box'),
  feedbackInput: document.getElementById('feedback-input'),
  btnSendFeedback: document.getElementById('btn-send-feedback'),
  btnAttachContext: document.getElementById('btn-attach-context'),
};

const formatBytes = (b) => (!Number.isFinite(b) || b < 1024 ? `${b || 0} B` : `${(b / 1024).toFixed(1)} KB`);
const esc = (s) => String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
const setStatus = (m) => { els.statusInfo.textContent = m; };

function updateLocationBadge(label) {
  state.locationLabel = label || '';
  els.locationBadge.textContent = state.locationLabel;
  els.locationBadge.classList.toggle('hidden', !state.locationLabel);
}

function updateQuoteDisplay() {
  els.quoteBox.textContent = state.quotedText ? `引用: ${state.quotedText}` : '';
  els.quoteBox.classList.toggle('hidden', !state.quotedText);
  els.btnClearQuote.classList.toggle('hidden', !state.quotedText);
}

function updateToolbarButtons() {
  const m = state.fileMeta;
  els.btnAutoRefresh.classList.toggle('active', state.autoRefresh);
  els.btnAutoFollow.classList.toggle('active', state.autoFollow);
  if (!m || state.view !== 'file') {
    els.btnOfficePdf.classList.add('hidden');
    els.btnModeRaw.classList.add('hidden');
    els.btnModeHex.classList.add('hidden');
    return;
  }
  els.btnOfficePdf.classList.toggle('hidden', !m.supportsOfficePdf);
  els.btnOfficePdf.classList.toggle('active', state.mode === 'office_pdf');
  els.btnModeRaw.classList.remove('hidden');
  els.btnModeRaw.classList.toggle('active', state.mode === 'raw');
  els.btnModeHex.classList.remove('hidden');
  els.btnModeHex.classList.toggle('active', state.mode === 'hex');
}

async function callAppTool(name, args) {
  const res = await app.callServerTool({ name, arguments: args });
  if (res?.isError) throw new Error(res.content?.map((c) => c.text).join('\n') || `${name} failed`);
  return res?.structuredContent ?? {};
}

function b64ToBytes(b64) {
  const bin = atob(b64);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i += 1) out[i] = bin.charCodeAt(i);
  return out;
}

async function fetchAllBytes(filePath, totalChunks, totalBytes, label = '读取中') {
  const out = new Uint8Array(totalBytes);
  let offset = 0;
  for (let i = 0; i < totalChunks; i += 1) {
    setStatus(`${label} (${i + 1}/${totalChunks})...`);
    const ch = await callAppTool('app_read_chunk', { filePath, chunkIndex: i, asText: false });
    const arr = b64ToBytes(ch.base64 || '');
    out.set(arr, offset);
    offset += arr.length;
  }
  return out;
}

function stopPolling() {
  if (state.pollTimer) { clearInterval(state.pollTimer); state.pollTimer = null; }
}

function startPolling() {
  stopPolling();
  if (!state.autoRefresh || state.view !== 'file' || !state.fileMeta) return;
  state.pollTimer = setInterval(async () => {
    if (state.isLoading || !state.fileMeta || document.hidden) return;
    try {
      const p = await callAppTool('app_poll_file', { filePath: state.fileMeta.filePath, autoFollowLatest: state.autoFollow });
      if (p.newerSibling && state.autoFollow) {
        await loadFile(p.newerSibling.filePath, { preservePosition: false });
        return;
      }
      if (p.exists && (p.mtimeMs !== state.lastMtimeMs || p.size !== state.lastSize)) {
        await loadFile(state.fileMeta.filePath, { preservePosition: true });
      }
    } catch {}
  }, 1200);
}

async function openBrowser(dirPath) {
  state.view = 'browser';
  state.fileMeta = null;
  stopPolling();
  updateToolbarButtons();
  updateLocationBadge('');
  els.badgeCategory.textContent = '目录';
  els.fileName.textContent = '选择要实时预览的文件';
  const listing = await callAppTool('app_list_dir', { dirPath, limit: 100 });
  els.statusPath.textContent = listing.dirPath;
  renderDirectoryListing(listing);
}

function renderDirectoryListing(listing) {
  els.viewport.className = 'viewport plain';
  const wrap = document.createElement('div');
  wrap.className = 'center-card';
  wrap.innerHTML = `<div style="display:flex;justify-content:space-between;margin-bottom:8px;"><strong>工作目录浏览</strong><span class="browser-item-meta">${esc(listing.dirPath)}</span></div>`;
  const listEl = document.createElement('div');
  listEl.className = 'browser-list';
  if (listing.parentPath) {
    const up = document.createElement('button');
    up.className = 'browser-item';
    up.innerHTML = '<span>📁 ..</span><span class="browser-item-meta">返回上级</span>';
    up.onclick = () => openBrowser(listing.parentPath);
    listEl.appendChild(up);
  }
  for (const it of listing.items || []) {
    const b = document.createElement('button');
    b.className = 'browser-item';
    b.innerHTML = `<span>${it.isDir ? '📁' : '📄'} ${esc(it.name)}</span><span class="browser-item-meta">${it.isDir ? '目录' : formatBytes(it.size)}</span>`;
    b.onclick = () => (it.isDir ? openBrowser(it.path) : loadFile(it.path));
    listEl.appendChild(b);
  }
  wrap.appendChild(listEl);
  els.viewport.replaceChildren(wrap);
}

async function loadFile(filePath, { preservePosition = false, requestedMode, requestedPage, note } = {}) {
  if (state.isLoading) return;
  state.isLoading = true;
  const prevTop = preservePosition ? els.viewport.scrollTop : 0;
  const prevSlide = preservePosition ? state.slideIndex : (requestedPage ? requestedPage - 1 : 0);
  const prevSheet = preservePosition ? state.activeSheet : '';
  try {
    const info = await callAppTool('app_get_file_info', { filePath });
    state.view = 'file';
    state.fileMeta = info;
    state.lastMtimeMs = info.mtimeMs;
    state.lastSize = info.size;
    if (requestedMode) state.mode = requestedMode;
    else if (!preservePosition) state.mode = 'auto';
    els.fileName.textContent = info.fileName;
    els.statusPath.textContent = info.filePath;
    els.badgeCategory.textContent = (info.ext || info.category).replace('.', '').toUpperCase();
    updateToolbarButtons();
    await renderCurrentFile({ prevSlide, prevSheet, requestedPage });
    if (preservePosition) els.viewport.scrollTop = prevTop;
    setStatus(note || `已加载 · ${formatBytes(info.size)} · ${new Date(info.mtimeMs).toLocaleTimeString()}`);
    startPolling();
  } catch (err) {
    els.viewport.className = 'viewport plain';
    els.viewport.innerHTML = `<div class="center-card"><strong>加载失败</strong><p>${esc(err.message || err)}</p></div>`;
  } finally {
    state.isLoading = false;
  }
}

async function renderCurrentFile({ prevSlide = 0, prevSheet = '', requestedPage = 1 } = {}) {
  const info = state.fileMeta;
  if (!info) return;
  if (state.mode === 'hex') {
    const bytes = await fetchAllBytes(info.filePath, Math.min(info.totalChunks, 2), Math.min(info.size, 2 * 384 * 1024));
    renderHexView(bytes, info);
    return;
  }
  if (state.mode === 'raw') {
    const r = await callAppTool('app_read_chunk', { filePath: info.filePath, asText: true });
    renderCodeView(r.text || '', r);
    return;
  }
  if (state.mode === 'office_pdf' && info.supportsOfficePdf) {
    setStatus('正在调用本地 Office 静默导出高保真 PDF...');
    const conv = await callAppTool('app_convert_office_pdf', { filePath: info.filePath });
    const bytes = await fetchAllBytes(conv.pdfPath, conv.totalChunks, conv.size, '读取导出PDF');
    await renderPdfBytes(bytes, requestedPage);
    return;
  }
  const cat = info.category;
  if (cat === 'docx') {
    const bytes = await fetchAllBytes(info.filePath, info.totalChunks, info.size, '读取 Word');
    await renderDocxBytes(bytes);
  } else if (cat === 'pptx') {
    const bytes = await fetchAllBytes(info.filePath, info.totalChunks, info.size, '读取 PPT');
    await renderPptxBytes(bytes, prevSlide);
  } else if ((cat === 'office_legacy_word' || cat === 'office_legacy_ppt') && info.supportsOfficePdf) {
    state.mode = 'office_pdf';
    updateToolbarButtons();
    const conv = await callAppTool('app_convert_office_pdf', { filePath: info.filePath });
    const bytes = await fetchAllBytes(conv.pdfPath, conv.totalChunks, conv.size, '读取导出PDF');
    await renderPdfBytes(bytes, requestedPage);
  } else if (cat === 'spreadsheet') {
    const bytes = await fetchAllBytes(info.filePath, info.totalChunks, info.size, '读取表格');
    renderSpreadsheetBytes(bytes, info.ext, prevSheet);
  } else if (cat === 'pdf') {
    const bytes = await fetchAllBytes(info.filePath, info.totalChunks, info.size, '读取 PDF');
    await renderPdfBytes(bytes, requestedPage);
  } else if (cat === 'markdown' || cat === 'html' || cat === 'ipynb' || cat === 'text') {
    const r = await callAppTool('app_read_chunk', { filePath: info.filePath, asText: true });
    if (cat === 'markdown') {
      els.viewport.className = 'viewport';
      const box = document.createElement('div');
      box.className = 'prose';
      box.innerHTML = marked.parse(r.text || '');
      els.viewport.replaceChildren(box);
      updateLocationBadge('Markdown');
    } else if (cat === 'html') {
      els.viewport.className = 'viewport';
      const doc = new DOMParser().parseFromString(r.text || '', 'text/html');
      doc.querySelectorAll('script').forEach((s) => s.remove());
      const box = document.createElement('div');
      box.className = 'prose';
      box.innerHTML = doc.body ? doc.body.innerHTML : esc(r.text);
      els.viewport.replaceChildren(box);
      updateLocationBadge('HTML 预览');
    } else {
      renderCodeView(r.text || '', r);
    }
  } else if (cat === 'svg' || cat === 'image' || cat === 'audio' || cat === 'video') {
    const bytes = await fetchAllBytes(info.filePath, info.totalChunks, info.size, '读取媒体');
    const url = URL.createObjectURL(new Blob([bytes]));
    els.viewport.className = 'viewport';
    const stage = document.createElement('div');
    stage.className = 'media-stage';
    const el = document.createElement(cat === 'audio' ? 'audio' : cat === 'video' ? 'video' : 'img');
    el.src = url;
    if (cat === 'audio' || cat === 'video') el.controls = true;
    stage.appendChild(el);
    els.viewport.replaceChildren(stage);
  } else if (cat === 'archive') {
    const bytes = await fetchAllBytes(info.filePath, info.totalChunks, info.size, '读取归档');
    const zip = await JSZip.loadAsync(bytes);
    const entries = Object.values(zip.files).sort((a, b) => a.name.localeCompare(b.name));
    els.viewport.className = 'viewport plain';
    const card = document.createElement('div');
    card.className = 'center-card';
    card.innerHTML = `<strong>归档内容 (${entries.length} 项)</strong>`;
    const list = document.createElement('div');
    list.className = 'browser-list';
    entries.slice(0, 200).forEach((e) => {
      const b = document.createElement('button');
      b.className = 'browser-item';
      b.innerHTML = `<span>${e.dir ? '📁' : '📄'} ${esc(e.name)}</span>`;
      list.appendChild(b);
    });
    card.appendChild(list);
    els.viewport.replaceChildren(card);
  } else {
    const bytes = await fetchAllBytes(info.filePath, Math.min(info.totalChunks, 2), Math.min(info.size, 2 * 384 * 1024));
    renderHexView(bytes, info);
  }
}

async function renderDocxBytes(bytes) {
  els.viewport.className = 'viewport';
  const outer = document.createElement('div');
  outer.style.overflow = 'hidden';
  const stage = document.createElement('div');
  stage.className = 'docx-stage';
  const sh = document.createElement('div');
  const bh = document.createElement('div');
  stage.append(sh, bh);
  outer.appendChild(stage);
  els.viewport.replaceChildren(outer);
  await renderDocxAsync(bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength), bh, sh, {
    inWrapper: true, breakPages: true, renderHeaders: true, renderFooters: true, useBase64URL: true,
  });
  const sections = bh.querySelectorAll('section.docx');
  updateLocationBadge(sections.length ? `Word · 共 ${sections.length} 页` : 'Word 文档');
  requestAnimationFrame(() => {
    const first = bh.querySelector('section.docx');
    const nw = first ? first.offsetWidth : bh.scrollWidth || 794;
    const aw = Math.max(260, els.viewport.clientWidth - 32);
    const eff = Number(((nw > aw ? aw / nw : 1) * state.zoom).toFixed(3));
    stage.style.transform = `scale(${eff})`;
    stage.style.width = `${nw}px`;
    outer.style.width = `${Math.ceil(nw * eff)}px`;
    outer.style.margin = '0 auto';
    if (stage.scrollHeight > 0) outer.style.height = `${Math.ceil(stage.scrollHeight * eff)}px`;
  });
}

async function renderPptxBytes(bytes, initialSlide = 0) {
  els.viewport.className = 'viewport';
  state.pptxData = await parsePptxBytes(bytes);
  if (!state.pptxData.slides.length) {
    els.viewport.innerHTML = '<div class="center-card">未解析到幻灯片</div>';
    return;
  }
  state.slideIndex = Math.max(0, Math.min(initialSlide, state.pptxData.slides.length - 1));
  drawPptxStage();
}

function drawPptxStage() {
  const data = state.pptxData;
  const idx = state.slideIndex;
  const total = data.slides.length;
  const slide = data.slides[idx];
  updateLocationBadge(`幻灯片 ${idx + 1} / ${total}`);
  const c = document.createElement('div');
  c.className = 'pptx-container';
  const ctrl = document.createElement('div');
  ctrl.className = 'pptx-controls';
  ctrl.innerHTML = `<div><button id="pp-prev" ${idx === 0 ? 'disabled' : ''}>◀ 上一页</button> <strong>${idx + 1}/${total}</strong> <button id="pp-next" ${idx >= total - 1 ? 'disabled' : ''}>下一页 ▶</button></div>`;
  const frame = document.createElement('div');
  frame.className = 'slide-frame';
  frame.style.aspectRatio = String(data.aspectRatio || 16 / 9);
  frame.style.backgroundColor = slide.bgColor || '#fff';
  if (slide.bgImage) { frame.style.backgroundImage = `url("${slide.bgImage}")`; frame.style.backgroundSize = 'cover'; }
  for (const el of slide.elements) {
    const n = document.createElement('div');
    n.className = 'slide-el';
    n.style.cssText = `left:${el.x}%;top:${el.y}%;width:${el.w}%;height:${el.h}%;`;
    if (el.kind === 'image') { const img = document.createElement('img'); img.src = el.src; n.appendChild(img); }
    else if (el.kind === 'shape') {
      if (el.fillColor) n.style.backgroundColor = el.fillColor;
      for (const p of el.paragraphs || []) {
        const pe = document.createElement('div');
        for (const r of p.runs || []) {
          const sp = document.createElement('span');
          sp.textContent = r.text;
          sp.style.color = r.color || '#111827';
          if (r.bold) sp.style.fontWeight = '700';
          pe.appendChild(sp);
        }
        n.appendChild(pe);
      }
    }
    frame.appendChild(n);
  }
  c.append(ctrl, frame);
  els.viewport.replaceChildren(c);
  document.getElementById('pp-prev').onclick = () => { if (state.slideIndex > 0) { state.slideIndex -= 1; drawPptxStage(); } };
  document.getElementById('pp-next').onclick = () => { if (state.slideIndex < total - 1) { state.slideIndex += 1; drawPptxStage(); } };
}

async function renderPdfBytes(bytes) {
  els.viewport.className = 'viewport';
  const container = document.createElement('div');
  container.className = 'pdf-container';
  els.viewport.replaceChildren(container);
  const pdf = await pdfjsLib.getDocument({ data: bytes.slice() }).promise;
  updateLocationBadge(`PDF · 共 ${pdf.numPages} 页`);
  const dpr = Math.min(window.devicePixelRatio || 1, 2);
  const baseW = Math.max(300, els.viewport.clientWidth - 36);
  for (let p = 1; p <= pdf.numPages; p += 1) {
    const page = await pdf.getPage(p);
    const unscaled = page.getViewport({ scale: 1 });
    const vp = page.getViewport({ scale: (baseW / unscaled.width) * state.zoom });
    const card = document.createElement('div');
    card.className = 'pdf-page-card';
    card.style.width = `${Math.floor(vp.width)}px`;
    const head = document.createElement('div');
    head.className = 'pdf-page-head';
    const qBtn = document.createElement('button');
    qBtn.textContent = '📌 引用本页';
    head.append(document.createTextNode(`第 ${p} / ${pdf.numPages} 页`), qBtn);
    const canvas = document.createElement('canvas');
    canvas.width = Math.floor(vp.width * dpr);
    canvas.height = Math.floor(vp.height * dpr);
    canvas.style.width = `${Math.floor(vp.width)}px`;
    canvas.style.height = `${Math.floor(vp.height)}px`;
    const ctx = canvas.getContext('2d');
    ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
    await page.render({ canvasContext: ctx, viewport: vp }).promise;
    const tc = await page.getTextContent();
    const txt = tc.items.map((i) => i.str).join(' ').replace(/\s+/g, ' ').trim();
    qBtn.onclick = () => {
      updateLocationBadge(`第 ${p} / ${pdf.numPages} 页`);
      state.quotedText = txt.slice(0, 240) || `第 ${p} 页`;
      updateQuoteDisplay();
    };
    card.append(head, canvas);
    container.appendChild(card);
  }
}

function renderSpreadsheetBytes(bytes, ext, initialSheet = '') {
  els.viewport.className = 'viewport plain';
  const wb = ext === '.csv' || ext === '.tsv'
    ? XLSX.read(new TextDecoder('utf-8').decode(bytes), { type: 'string', FS: ext === '.tsv' ? '\t' : ',' })
    : XLSX.read(bytes, { type: 'array' });
  state.workbook = wb;
  const names = wb.SheetNames || [];
  if (!names.length) return;
  state.activeSheet = initialSheet && names.includes(initialSheet) ? initialSheet : names[0];
  const rows = XLSX.utils.sheet_to_json(wb.Sheets[state.activeSheet], { header: 1, defval: '' });
  updateLocationBadge(`工作表: ${state.activeSheet}`);
  const wrap = document.createElement('div');
  wrap.className = 'sheet-table-wrap';
  const tbl = document.createElement('table');
  tbl.className = 'sheet-table';
  rows.slice(0, 500).forEach((r, ri) => {
    const tr = document.createElement('tr');
    r.forEach((v, ci) => {
      const td = document.createElement('td');
      td.textContent = String(v ?? '');
      td.onclick = () => {
        const ref = `${state.activeSheet}!${XLSX.utils.encode_col(ci)}${ri + 1}`;
        updateLocationBadge(ref);
        state.quotedText = `${ref} = "${td.textContent.slice(0, 120)}"`;
        updateQuoteDisplay();
      };
      tr.appendChild(td);
    });
    tbl.appendChild(tr);
  });
  wrap.appendChild(tbl);
  els.viewport.replaceChildren(wrap);
}

function renderCodeView(text, meta = {}) {
  els.viewport.className = 'viewport plain';
  const lines = text.split(/\r?\n/);
  updateLocationBadge(`${meta.encoding || 'utf-8'} · ${lines.length} 行`);
  const viewer = document.createElement('div');
  viewer.className = 'code-viewer';
  lines.slice(0, 3000).forEach((line, i) => {
    const row = document.createElement('div');
    row.className = 'code-line';
    const no = document.createElement('span');
    no.className = 'line-no';
    no.textContent = String(i + 1);
    no.onclick = () => { updateLocationBadge(`L${i + 1}`); state.quotedText = `L${i + 1}: ${line.slice(0, 120)}`; updateQuoteDisplay(); };
    const txt = document.createElement('span');
    txt.className = 'line-text';
    txt.textContent = line;
    row.append(no, txt);
    viewer.appendChild(row);
  });
  els.viewport.replaceChildren(viewer);
}

function renderHexView(bytes, info) {
  els.viewport.className = 'viewport plain';
  updateLocationBadge(`二进制 · ${info.magic || ''}`);
  const lines = [];
  for (let off = 0; off < Math.min(bytes.length, 8192); off += 16) {
    const sl = bytes.subarray(off, off + 16);
    lines.push(`${off.toString(16).padStart(8, '0')}  ${Array.from(sl, (b) => b.toString(16).padStart(2, '0')).join(' ').padEnd(47, ' ')}  |${Array.from(sl, (b) => (b >= 32 && b <= 126 ? String.fromCharCode(b) : '.')).join('')}|`);
  }
  els.viewport.innerHTML = `<div class="center-card"><div class="hex-grid">${esc(lines.join('\n'))}</div></div>`;
}

function buildFeedbackPayload() {
  const comment = els.feedbackInput.value.trim();
  if (!comment && !state.quotedText) return null;
  const parts = ['[实时预览修改意见]'];
  if (state.fileMeta) parts.push(`文件: ${state.fileMeta.filePath}`);
  if (state.locationLabel) parts.push(`位置: ${state.locationLabel}`);
  if (state.quotedText) parts.push(`引用内容: "${state.quotedText}"`);
  if (comment) parts.push(`修改意见: ${comment}`);
  return parts.join('\n');
}

els.btnBrowse.onclick = () => openBrowser(state.fileMeta?.dirPath || '');
els.btnRefresh.onclick = () => state.fileMeta && loadFile(state.fileMeta.filePath, { preservePosition: true });
els.btnAutoRefresh.onclick = () => { state.autoRefresh = !state.autoRefresh; updateToolbarButtons(); if (state.autoRefresh) startPolling(); else stopPolling(); };
els.btnAutoFollow.onclick = () => { state.autoFollow = !state.autoFollow; updateToolbarButtons(); };
els.btnOfficePdf.onclick = () => { if (!state.fileMeta) return; state.mode = state.mode === 'office_pdf' ? 'auto' : 'office_pdf'; updateToolbarButtons(); loadFile(state.fileMeta.filePath, { requestedMode: state.mode }); };
els.btnModeRaw.onclick = () => { if (!state.fileMeta) return; state.mode = state.mode === 'raw' ? 'auto' : 'raw'; updateToolbarButtons(); loadFile(state.fileMeta.filePath, { requestedMode: state.mode }); };
els.btnModeHex.onclick = () => { if (!state.fileMeta) return; state.mode = state.mode === 'hex' ? 'auto' : 'hex'; updateToolbarButtons(); loadFile(state.fileMeta.filePath, { requestedMode: state.mode }); };
els.btnZoomIn.onclick = () => { state.zoom = Math.min(2.4, Number((state.zoom + 0.15).toFixed(2))); if (state.fileMeta) renderCurrentFile({ prevSlide: state.slideIndex, prevSheet: state.activeSheet }); };
els.btnZoomOut.onclick = () => { state.zoom = Math.max(0.5, Number((state.zoom - 0.15).toFixed(2))); if (state.fileMeta) renderCurrentFile({ prevSlide: state.slideIndex, prevSheet: state.activeSheet }); };
els.btnQuoteSel.onclick = () => { const s = window.getSelection()?.toString()?.trim(); if (s) { state.quotedText = s.slice(0, 500); updateQuoteDisplay(); } };
els.btnClearQuote.onclick = () => { state.quotedText = ''; updateQuoteDisplay(); };

els.btnSendFeedback.onclick = async () => {
  const payload = buildFeedbackPayload();
  if (!payload) return;
  const res = await app.sendMessage({ role: 'user', content: [{ type: 'text', text: payload }] });
  if (!res?.isError) { els.feedbackInput.value = ''; state.quotedText = ''; updateQuoteDisplay(); setStatus('已发送修改意见'); }
};

els.btnAttachContext.onclick = async () => {
  const payload = buildFeedbackPayload();
  if (!payload) return;
  state.stagedFeedbacks.push({ type: 'text', text: payload, _meta: { 'com.google.antigravity/ui': { label: `审阅意见 (${state.fileMeta?.fileName || '预览'})` } } });
  await app.updateModelContext({ content: state.stagedFeedbacks });
  els.feedbackInput.value = ''; state.quotedText = ''; updateQuoteDisplay(); setStatus(`已暂存第 ${state.stagedFeedbacks.length} 条意见`);
};

els.feedbackInput.addEventListener('keydown', (e) => { if ((e.ctrlKey || e.metaKey) && e.key === 'Enter') { e.preventDefault(); els.btnSendFeedback.click(); } });

app.ontoolresult = (result) => {
  const d = result?.structuredContent;
  if (!d) return;
  if (d.view === 'file' && d.filePath) loadFile(d.filePath, { preservePosition: state.fileMeta?.filePath === d.filePath, requestedMode: d.requestedMode || 'auto', requestedPage: d.requestedPage || 1, note: d.note || '' });
  else if (d.view === 'browser' && d.listing) renderDirectoryListing(d.listing);
};
app.onhostcontextchanged = (ctx) => {
  if (ctx?.theme) applyDocumentTheme(ctx.theme);
  if (ctx?.styles?.variables) applyHostStyleVariables(ctx.styles.variables);
};

(async () => {
  await app.connect();
  const ctx = app.getHostContext();
  if (ctx?.theme) applyDocumentTheme(ctx.theme);
  if (ctx?.styles?.variables) applyHostStyleVariables(ctx.styles.variables);
  state.hostCaps = app.getHostCapabilities() || {};
  els.btnSendFeedback.disabled = !state.hostCaps.message;
  els.btnAttachContext.disabled = !state.hostCaps.updateModelContext;
})();
