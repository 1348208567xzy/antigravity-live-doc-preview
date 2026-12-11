import { renderAsync as renderDocxAsync } from 'docx-preview';
import JSZip from 'jszip';
import { marked } from 'marked';
import * as pdfjsLib from 'pdfjs-dist/build/pdf.min.mjs';
import * as pdfjsWorker from 'pdfjs-dist/build/pdf.worker.min.mjs';
import * as XLSX from 'xlsx';
import { parsePptxBytes } from './pptx-renderer.js';

globalThis.pdfjsWorker = pdfjsWorker;

function injectUniversalCss() {
  if (document.getElementById('ag-prism-office-bundle-css')) return;
  const st = document.createElement('style');
  st.id = 'ag-prism-office-bundle-css';
  st.textContent = `
    .wb-univ-scroll {
      flex: 1 1 auto; min-height: 0; overflow: auto; padding: 14px;
      background: var(--wb-bg); color: var(--wb-fg);
    }
    .wb-docx-stage { transform-origin: top left; margin: 0 auto; user-select: text !important; -webkit-user-select: text !important; }
    .wb-docx-stage * { user-select: text !important; -webkit-user-select: text !important; }
    .wb-docx-stage .docx-wrapper { background: transparent !important; padding: 0 !important; }
    .wb-docx-stage .docx-wrapper > section.docx {
      margin: 0 auto 14px auto !important;
      box-shadow: 0 6px 24px rgba(0, 0, 0, 0.25) !important;
      border-radius: 3px;
    }
    .wb-pdf-pages { display: flex; flex-direction: column; align-items: center; gap: 14px; }
    .wb-pdf-card {
      background: #ffffff; border-radius: 4px;
      border: 1px solid var(--wb-border-strong); box-shadow: 0 6px 22px rgba(0,0,0,0.24);
    }
    .wb-pdf-head {
      position: sticky; top: 0; z-index: 4;
      display: flex; align-items: center; justify-content: space-between; gap: 8px;
      padding: 4px 10px; font-size: 11px; color: var(--wb-muted);
      background: var(--wb-surface); border-bottom: 1px solid var(--wb-border);
      border-radius: 4px 4px 0 0;
    }
    .wb-pdf-canvas-wrap {
      position: relative; overflow: hidden; background: #ffffff;
      border-radius: 0 0 4px 4px;
    }
    .wb-pdf-canvas-wrap > canvas { display: block; }
    .wb-pdf-placeholder {
      position: absolute; inset: 0; display: flex; align-items: center; justify-content: center;
      color: #64748b; font-size: 12px; background: #f8fafc; pointer-events: none;
    }
    .wb-pdf-text-layer {
      color-scheme: only light; position: absolute; text-align: initial; inset: 0;
      overflow: clip; opacity: 1; line-height: 1; letter-spacing: normal; word-spacing: normal;
      -webkit-text-size-adjust: none; text-size-adjust: none; forced-color-adjust: none;
      transform-origin: 0 0; caret-color: CanvasText; z-index: 2;
      --min-font-size: 1; --text-scale-factor: calc(var(--total-scale-factor) * var(--min-font-size));
      --min-font-size-inv: calc(1 / var(--min-font-size));
    }
    .wb-pdf-text-layer :is(span, br) {
      color: transparent; position: absolute; white-space: pre; cursor: text; transform-origin: 0% 0%;
      -webkit-user-select: text; user-select: text;
    }
    .wb-pdf-text-layer > :not(.markedContent),
    .wb-pdf-text-layer .markedContent span:not(.markedContent) {
      z-index: 1; --font-height: 0;
      font-size: calc(var(--text-scale-factor) * var(--font-height));
      --scale-x: 1; --rotate: 0deg;
      transform: rotate(var(--rotate)) scaleX(var(--scale-x)) scale(var(--min-font-size-inv));
    }
    .wb-pdf-text-layer .markedContent { display: contents; }
    .wb-pdf-text-layer ::selection { background: rgba(59, 130, 246, 0.30); color: transparent; }
    .wb-pdf-text-layer .endOfContent {
      display: block; position: absolute; inset: 100% 0 0; z-index: 0; cursor: default;
      -webkit-user-select: none; user-select: none;
    }
    .wb-crop-mode .wb-pdf-canvas-wrap,
    .wb-crop-mode .docx-wrapper > section.docx { cursor: crosshair !important; user-select: none !important; }
    .wb-crop-mode .wb-pdf-text-layer { pointer-events: none !important; }
    .wb-crop-rect {
      position: absolute; z-index: 8; pointer-events: none;
      border: 2px solid var(--wb-accent); background: rgba(59, 130, 246, 0.16);
      box-shadow: 0 0 0 9999px rgba(0, 0, 0, 0.12);
    }
    .wb-fb-quote.wb-quote-flash { outline: 2px solid var(--wb-accent); }
    .wb-pptx-wrap { display: flex; flex-direction: column; gap: 10px; max-width: 1120px; margin: 0 auto; }
    .wb-pptx-bar {
      display: flex; align-items: center; justify-content: space-between; gap: 8px; flex-wrap: wrap;
      padding: 6px 10px; border-radius: var(--wb-r-md);
      background: var(--wb-surface); border: 1px solid var(--wb-border);
    }
    .wb-slide-frame {
      position: relative; width: 100%; background: #ffffff; color: #111827;
      border-radius: var(--wb-r-md); overflow: hidden;
      border: 1px solid var(--wb-border-strong); box-shadow: 0 8px 28px rgba(0,0,0,0.28);
    }
    .wb-slide-el { position: absolute; overflow: hidden; box-sizing: border-box; word-break: break-word; }
    .wb-slide-el img { width: 100%; height: 100%; object-fit: contain; display: block; }
    .wb-slide-tbl { width: 100%; height: 100%; border-collapse: collapse; font-size: 11px; background: #fff; color: #111827; }
    .wb-slide-tbl td { border: 1px solid #cbd5e1; padding: 3px 5px; vertical-align: top; }
    .wb-slide-strip { display: flex; gap: 5px; overflow-x: auto; padding: 2px 0; }
    .wb-slide-notes {
      padding: 8px 12px; border-radius: var(--wb-r-md);
      background: var(--wb-surface); border: 1px solid var(--wb-border);
      color: var(--wb-fg-sec); font-size: 12px;
    }
    .wb-sheet-tabs { display: flex; gap: 5px; flex-wrap: wrap; margin-bottom: 8px; }
    .wb-prose {
      max-width: 880px; margin: 0 auto; padding: 18px 22px; line-height: 1.7;
      background: var(--wb-surface); border: 1px solid var(--wb-border); border-radius: var(--wb-r-lg);
      color: var(--wb-fg);
    }
    .wb-prose pre {
      padding: 10px 12px; border-radius: var(--wb-r-md); overflow: auto;
      background: var(--wb-panel); border: 1px solid var(--wb-border);
      font-family: var(--wb-font-mono); font-size: 12px;
    }
    .wb-prose table { border-collapse: collapse; width: 100%; margin: 10px 0; }
    .wb-prose th, .wb-prose td { border: 1px solid var(--wb-border); padding: 6px 10px; }
    .wb-card {
      max-width: 980px; margin: 0 auto; padding: 14px;
      background: var(--wb-surface); border: 1px solid var(--wb-border); border-radius: var(--wb-r-lg);
    }
    .wb-list { display: flex; flex-direction: column; gap: 4px; margin-top: 8px; }
    .wb-list-btn {
      display: flex; align-items: center; justify-content: space-between; width: 100%; text-align: left;
      padding: 6px 10px; border-radius: var(--wb-r-sm); cursor: pointer;
      background: var(--wb-panel); border: 1px solid var(--wb-border); color: var(--wb-fg);
      font-size: 12px;
    }
    .wb-list-btn:hover { background: var(--wb-elevated); }
    .wb-hex {
      font-family: var(--wb-font-mono); font-size: 12px; line-height: 1.5; white-space: pre;
      overflow: auto; padding: 10px; border-radius: var(--wb-r-md);
      background: var(--wb-panel); border: 1px solid var(--wb-border); color: var(--wb-fg-sec);
    }
    .wb-feedback-dock {
      flex-shrink: 0; display: flex; flex-direction: column; gap: 4px; padding: 5px 8px;
      background: var(--wb-surface); border-top: 1px solid var(--wb-border);
    }
    .wb-feedback-dock[data-collapsed="1"] .wb-fb-body { display: none; }
    .wb-fb-head { display: flex; align-items: center; justify-content: space-between; gap: 6px; flex-wrap: wrap; }
    .wb-fb-quote {
      font-size: 11px; padding: 3px 7px; border-left: 3px solid var(--wb-accent);
      background: var(--wb-panel); border-radius: var(--wb-r-sm); max-height: 44px; overflow: auto;
      color: var(--wb-fg-sec); white-space: pre-wrap;
    }
    .wb-fb-row { display: flex; gap: 6px; align-items: flex-end; }
    .wb-fb-input {
      flex: 1; min-height: 34px; max-height: 76px; resize: vertical;
      padding: 5px 8px; border-radius: var(--wb-r-sm);
      border: 1px solid var(--wb-border); background: var(--wb-panel); color: var(--wb-fg);
      font-family: inherit; font-size: 12px; outline: none;
    }
    .wb-fb-input:focus { border-color: var(--wb-accent); }
    .wb-fb-btns { display: flex; gap: 4px; flex-direction: column; }
  `;
  document.head.appendChild(st);
}

function escapeHtml(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function formatBytes(bytes) {
  const n = Number(bytes);
  if (!Number.isFinite(n) || n < 0) return '';
  if (n < 1024) return `${n} B`;
  if (n < 1048576) return `${(n / 1024).toFixed(1)} KB`;
  return `${(n / 1048576).toFixed(2)} MB`;
}

function getFeedbackController(appEl, state, showToast) {
  injectUniversalCss();
  if (state.__feedbackCtrl) return state.__feedbackCtrl;

  const dock = document.createElement('footer');
  dock.className = 'wb-feedback-dock';
  dock.innerHTML = `
    <div class="wb-fb-head">
      <div style="display:flex;align-items:center;gap:6px;flex-wrap:wrap;">
        <span id="wb-fb-loc" class="wb-pill" style="display:none;"></span>
        <button id="wb-fb-quote-btn" type="button" class="wb-btn">📌 引用选中</button>
        <button id="wb-fb-crop-btn" type="button" class="wb-btn" style="display:none;" title="拖拽框选图片/扫描页文字或局部区域并自动识字引用（也可按住 Alt 键直接框选）">✂️ 框选引用</button>
        <button id="wb-fb-clear-btn" type="button" class="wb-btn" style="display:none;">清除引用</button>
      </div>
      <div style="display:flex;align-items:center;gap:6px;">
        <span style="font-size:11px;color:var(--wb-muted);">Ctrl+Enter 直接发送</span>
        <button id="wb-fb-toggle" type="button" class="wb-btn">收起意见栏</button>
      </div>
    </div>
    <div class="wb-fb-body" style="display:flex;flex-direction:column;gap:6px;">
      <div id="wb-fb-quote-box" class="wb-fb-quote" style="display:none;"></div>
      <div class="wb-fb-row">
        <textarea id="wb-fb-input" class="wb-fb-input" placeholder="边看边提修改意见（例如：第2页公式对齐、把第3张幻灯片字号放大...）"></textarea>
        <div class="wb-fb-btns">
          <button id="wb-fb-send" type="button" class="wb-btn" data-active="1">直接发送修改</button>
          <button id="wb-fb-insert" type="button" class="wb-btn">填入输入框</button>
        </div>
      </div>
    </div>
  `;
  appEl.appendChild(dock);

  const locEl = dock.querySelector('#wb-fb-loc');
  const quoteBtn = dock.querySelector('#wb-fb-quote-btn');
  const cropBtn = dock.querySelector('#wb-fb-crop-btn');
  const clearBtn = dock.querySelector('#wb-fb-clear-btn');
  const quoteBox = dock.querySelector('#wb-fb-quote-box');
  const inputEl = dock.querySelector('#wb-fb-input');
  const sendBtn = dock.querySelector('#wb-fb-send');
  const insertBtn = dock.querySelector('#wb-fb-insert');
  const toggleBtn = dock.querySelector('#wb-fb-toggle');

  let quotedText = '';
  let locationLabel = '';
  let pageQuoterFn = null;
  let cropToggleFn = null;
  let cropActive = false;

  const setCropActive = (active) => {
    cropActive = Boolean(active);
    cropBtn.setAttribute('data-active', cropActive ? '1' : '0');
    cropBtn.textContent = cropActive ? '✂️ 正在框选（拖拽区域）' : '✂️ 框选引用';
    if (cropToggleFn) cropToggleFn(cropActive);
  };

  const setRegionQuoter = (fn) => {
    cropToggleFn = typeof fn === 'function' ? fn : null;
    cropActive = false;
    cropBtn.setAttribute('data-active', '0');
    cropBtn.textContent = '✂️ 框选引用';
    cropBtn.style.display = cropToggleFn ? 'inline-flex' : 'none';
  };

  cropBtn.onclick = () => {
    if (!cropToggleFn) return;
    const next = !cropActive;
    setCropActive(next);
    if (next) showToast('请在预览页面上按住鼠标左键拖拽框选要修改的区域');
  };

  const focusInput = () => {
    dock.setAttribute('data-collapsed', '0');
    toggleBtn.textContent = '收起意见栏';
    try { inputEl.focus({ preventScroll: true }); } catch { try { inputEl.focus(); } catch {} }
  };

  const syncQuote = () => {
    if (quotedText) {
      quoteBox.textContent = `引用: ${quotedText}`;
      quoteBox.style.display = 'block';
      clearBtn.style.display = 'inline-flex';
      quoteBox.classList.remove('wb-quote-flash');
      void quoteBox.offsetWidth;
      quoteBox.classList.add('wb-quote-flash');
      setTimeout(() => quoteBox.classList.remove('wb-quote-flash'), 450);
    } else {
      quoteBox.style.display = 'none';
      clearBtn.style.display = 'none';
    }
  };

  const setLocation = (label) => {
    locationLabel = label || '';
    if (locationLabel) {
      locEl.textContent = locationLabel;
      locEl.style.display = 'inline-flex';
    } else {
      locEl.style.display = 'none';
    }
  };

  const setQuote = (txt, { focus = false } = {}) => {
    quotedText = String(txt || '').trim().slice(0, 500);
    syncQuote();
    if (focus && quotedText) focusInput();
  };

  const setPageQuoter = (fn) => {
    pageQuoterFn = typeof fn === 'function' ? fn : null;
  };

  quoteBtn.onclick = async () => {
    const sel = window.getSelection()?.toString()?.trim();
    if (sel) {
      setQuote(sel, { focus: true });
      return;
    }
    if (pageQuoterFn) {
      const ok = await pageQuoterFn();
      if (ok !== false) return;
    }
    showToast('请先用鼠标在预览区划选一段内容');
  };
  clearBtn.onclick = () => setQuote('');

  toggleBtn.onclick = () => {
    const collapsed = dock.getAttribute('data-collapsed') === '1';
    dock.setAttribute('data-collapsed', collapsed ? '0' : '1');
    toggleBtn.textContent = collapsed ? '收起意见栏' : '展开提意见';
  };

  const emit = (sendNow) => {
    const comment = inputEl.value.trim();
    if (!comment && !quotedText) {
      showToast('请先输入修改意见或引用内容');
      return;
    }
    const targetPath = state.meta?.absPath || state.path;
    const parts = ['[实时预览修改意见]'];
    if (targetPath) parts.push(`文件: ${targetPath}`);
    if (locationLabel) parts.push(`位置: ${locationLabel}`);
    if (quotedText) parts.push(`引用内容: "${quotedText}"`);
    if (comment) parts.push(`修改意见: ${comment}`);
    const payload = parts.join('\n');

    if (window.parent && window.parent !== window) {
      window.parent.postMessage(
        { type: 'ag-prism-workbench-feedback', text: payload, sendNow: Boolean(sendNow) },
        '*'
      );
      inputEl.value = '';
      setQuote('');
      showToast(sendNow ? '修改意见已发送给 AI' : '已填入聊天输入框');
    } else {
      navigator.clipboard?.writeText(payload).catch(() => {});
      showToast('已复制修改意见到剪贴板');
    }
  };

  sendBtn.onclick = () => emit(true);
  insertBtn.onclick = () => emit(false);
  inputEl.addEventListener('keydown', (ev) => {
    if ((ev.ctrlKey || ev.metaKey) && ev.key === 'Enter') {
      ev.preventDefault();
      emit(true);
    }
  });

  state.__feedbackCtrl = { setLocation, setQuote, setPageQuoter, setRegionQuoter, setCropActive, focusInput, dock };
  return state.__feedbackCtrl;
}

async function mountUniversalStage(ctx) {
  injectUniversalCss();
  const { state, toolsEl, stageEl, buildApiUrl, setMetaPills, showToast, el } = ctx;
  const fb = getFeedbackController(document.getElementById('wb-app'), state, showToast);

  toolsEl.replaceChildren();
  stageEl.replaceChildren();

  let zoom = state.__univZoom || 1;
  let slideIdx = state.__univSlideIdx || 0;
  let activeSheet = state.__univSheet || '';
  let useOfficePdf = Boolean(state.__univOfficePdf);
  let disposed = false;
  let stageCleanup = null;
  fb.setPageQuoter(null);
  fb.setRegionQuoter(null);

  const runCanvasOcr = async (canvas) => {
    if (!canvas) return '';
    try {
      const srcW = canvas.width;
      const srcH = canvas.height;
      if (srcW < 4 || srcH < 4) return '';
      const scale = srcW < 600 ? Math.min(2, 900 / srcW) : srcW > 1600 ? 1600 / srcW : 1;
      let targetCanvas = canvas;
      if (Math.abs(scale - 1) > 0.05) {
        targetCanvas = document.createElement('canvas');
        targetCanvas.width = Math.max(1, Math.round(srcW * scale));
        targetCanvas.height = Math.max(1, Math.round(srcH * scale));
        const tctx = targetCanvas.getContext('2d');
        tctx.fillStyle = '#ffffff';
        tctx.fillRect(0, 0, targetCanvas.width, targetCanvas.height);
        tctx.drawImage(canvas, 0, 0, targetCanvas.width, targetCanvas.height);
      }
      const pngBase64 = targetCanvas.toDataURL('image/png');
      const ocrRes = await fetch(buildApiUrl('/ocr'), {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ pngBase64 }),
      });
      if (!ocrRes.ok) return '';
      const j = await ocrRes.json();
      return String(j?.text || '').trim();
    } catch {
      return '';
    }
  };

  const kind = state.kind;
  const meta = state.meta || {};
  const canOfficePdf = Boolean(meta.supportsOfficePdf);

  const scroller = el('div', 'wb-univ-scroll');
  stageEl.appendChild(scroller);

  // Toolbar controls
  const btnZoomOut = el('button', 'wb-btn', '－');
  const btnZoomIn = el('button', 'wb-btn', '＋');
  const zoomLabel = el('span', 'wb-mono-readout', `${Math.round(zoom * 100)}%`);
  btnZoomOut.type = btnZoomIn.type = 'button';
  toolsEl.append(btnZoomOut, zoomLabel, btnZoomIn);

  let btnOfficePdf = null;
  if (canOfficePdf && kind !== 'office_pdf') {
    btnOfficePdf = el('button', 'wb-btn', '📄 Office 高保真');
    btnOfficePdf.type = 'button';
    btnOfficePdf.setAttribute('data-active', useOfficePdf ? '1' : '0');
    btnOfficePdf.onclick = () => {
      useOfficePdf = !useOfficePdf;
      state.__univOfficePdf = useOfficePdf;
      btnOfficePdf.setAttribute('data-active', useOfficePdf ? '1' : '0');
      void renderBody(true);
    };
    toolsEl.appendChild(btnOfficePdf);
  }

  let reRenderFn = null;
  btnZoomIn.onclick = () => {
    zoom = Math.min(2.4, Number((zoom + 0.15).toFixed(2)));
    state.__univZoom = zoom;
    zoomLabel.textContent = `${Math.round(zoom * 100)}%`;
    if (reRenderFn) reRenderFn();
  };
  btnZoomOut.onclick = () => {
    zoom = Math.max(0.5, Number((zoom - 0.15).toFixed(2)));
    state.__univZoom = zoom;
    zoomLabel.textContent = `${Math.round(zoom * 100)}%`;
    if (reRenderFn) reRenderFn();
  };

  async function renderBody(resetScroll = false) {
    if (disposed) return;
    if (typeof stageCleanup === 'function') {
      try { stageCleanup(); } catch {}
      stageCleanup = null;
    }
    const prevScroll = resetScroll ? 0 : scroller.scrollTop;
    reRenderFn = null;

    const extLabel = (meta.ext || state.kind || 'FILE').replace('.', '').toUpperCase();
    setMetaPills([extLabel, meta.size ? formatBytes(meta.size) : '']);

    // High-Fidelity Microsoft Office COM PDF Mode (rendered via pdfjsLib canvas, zero iframe plugin issues)
    if (kind === 'office_pdf' || (canOfficePdf && useOfficePdf)) {
      fb.setLocation('Office 高保真 PDF');
      scroller.replaceChildren(el('div', 'wb-empty', '正在调用本机 Microsoft Office 静默生成高保真 PDF（首次约 1–3 秒，之后秒开）…'));
      const pdfUrl = buildApiUrl('/office-pdf', { mtime: meta.mtimeMs || Date.now() });
      const res = await fetch(pdfUrl);
      if (disposed) return;
      if (!res.ok) {
        let msg = 'Office 转换失败';
        try {
          const j = await res.json();
          if (j?.error) msg = j.error;
        } catch {}
        const errCard = el('div', 'wb-card');
        errCard.innerHTML = `<div style="margin-bottom:10px;"><strong>Office 高保真导出失败</strong><p style="color:var(--wb-muted);margin:6px 0 0 0;">${escapeHtml(msg)}</p></div>`;
        if (canOfficePdf && kind !== 'office_pdf') {
          const backBtn = el('button', 'wb-btn', '切回极速本地渲染');
          backBtn.type = 'button';
          backBtn.setAttribute('data-active', '1');
          backBtn.onclick = () => {
            useOfficePdf = false;
            state.__univOfficePdf = false;
            if (btnOfficePdf) btnOfficePdf.setAttribute('data-active', '0');
            void renderBody(true);
          };
          errCard.appendChild(backBtn);
        }
        scroller.replaceChildren(errCard);
        return;
      }

      const pdfBuf = await res.arrayBuffer();
      if (disposed) return;
      const pdfDoc = await pdfjsLib.getDocument({ data: new Uint8Array(pdfBuf) }).promise;
      if (disposed) {
        try { await pdfDoc.destroy(); } catch {}
        return;
      }

      const numPages = pdfDoc.numPages;
      const firstPage = await pdfDoc.getPage(1);
      if (disposed) {
        try { await pdfDoc.destroy(); } catch {}
        return;
      }
      const firstVp1 = firstPage.getViewport({ scale: 1 });
      const defaultAspect = firstVp1.width > 0 ? firstVp1.height / firstVp1.width : 0.75;

      let activeVisiblePage = 1;
      let renderEpoch = 0;
      let pdfObserver = null;
      let activeRenderTask = null;
      let queueRunning = false;
      let scrollRaf = 0;

      const pageEntries = new Array(numPages);
      const renderedOrder = [];
      const MAX_CACHED_CANVASES = 14;

      const extractPageText = async (entry) => {
        if (entry.text !== null) return entry.text;
        try {
          if (!entry.pageObj) entry.pageObj = await pdfDoc.getPage(entry.pageNum);
          const tc = await entry.pageObj.getTextContent();
          entry.text = tc.items.map((it) => it.str).join(' ').replace(/\s+/g, ' ').trim();
          entry.textContent = tc;
        } catch {
          entry.text = '';
        }
        return entry.text;
      };

      const quotePdfPage = async (pageNum) => {
        const idx = Math.max(0, Math.min(numPages - 1, pageNum - 1));
        const entry = pageEntries[idx];
        if (!entry) return false;
        let txt = await extractPageText(entry);
        if (!txt) {
          if (typeof entry.ocrText === 'string') {
            txt = entry.ocrText;
          } else {
            showToast(`正在离线识别第 ${entry.pageNum} 页图片文字…`);
            try {
              let ocrCanvas = entry.canvas;
              if (!ocrCanvas) {
                if (!entry.pageObj) entry.pageObj = await pdfDoc.getPage(entry.pageNum);
                const ovp = entry.pageObj.getViewport({ scale: 1.35 });
                ocrCanvas = document.createElement('canvas');
                ocrCanvas.width = Math.max(1, Math.floor(ovp.width));
                ocrCanvas.height = Math.max(1, Math.floor(ovp.height));
                const octx = ocrCanvas.getContext('2d', { alpha: false });
                octx.fillStyle = '#ffffff';
                octx.fillRect(0, 0, ocrCanvas.width, ocrCanvas.height);
                await entry.pageObj.render({ canvasContext: octx, viewport: ovp }).promise;
              }
              const ocrOut = await runCanvasOcr(ocrCanvas);
              entry.ocrText = ocrOut;
              txt = ocrOut;
            } catch {}
          }
        }
        fb.setLocation(`Office 高保真 · 第 ${entry.pageNum} / ${numPages} 页`);
        fb.setQuote(txt ? txt.slice(0, 260) : `第 ${entry.pageNum} 页（图片/扫描页）`, { focus: true });
        showToast(txt ? `已识别并引用第 ${entry.pageNum} 页内容` : `已引用第 ${entry.pageNum} 页位置，可直接输入修改意见`);
        return true;
      };

      const evictFarCanvases = () => {
        while (renderedOrder.length > MAX_CACHED_CANVASES) {
          let victimIdx = -1;
          let maxDist = -1;
          for (let i = 0; i < renderedOrder.length; i += 1) {
            const candidate = renderedOrder[i];
            if (candidate.inView) continue;
            const d = Math.abs(candidate.pageNum - activeVisiblePage);
            if (d > maxDist) {
              maxDist = d;
              victimIdx = i;
            }
          }
          if (victimIdx < 0) break;
          const victim = renderedOrder.splice(victimIdx, 1)[0];
          try { victim.textLayerTask?.cancel?.(); } catch {}
          if (victim.canvas) {
            victim.canvas.width = 0;
            victim.canvas.height = 0;
            victim.canvas = null;
          }
          victim.renderedEpoch = -1;
          victim.canvasWrap.replaceChildren(el('div', 'wb-pdf-placeholder', `第 ${victim.pageNum} 页（滚动到此自动加载）`));
        }
      };

      const pumpRenderQueue = async (myEpoch) => {
        if (queueRunning) return;
        queueRunning = true;
        try {
          while (!disposed && renderEpoch === myEpoch) {
            let best = null;
            let bestDist = Infinity;
            for (const entry of pageEntries) {
              if (!entry || !entry.inView || entry.renderedEpoch === myEpoch) continue;
              const dist = Math.abs(entry.pageNum - activeVisiblePage);
              if (dist < bestDist) {
                bestDist = dist;
                best = entry;
              }
            }
            if (!best) break;

            if (!best.pageObj) {
              best.pageObj = await pdfDoc.getPage(best.pageNum);
            }
            if (disposed || renderEpoch !== myEpoch) break;
            if (!best.inView) continue;

            const availW = Math.max(280, scroller.clientWidth - 34);
            const unscaled = best.pageObj.getViewport({ scale: 1 });
            const fitScale = (availW / unscaled.width) * zoom;
            const vp = best.pageObj.getViewport({ scale: fitScale });
            const dpr = Math.min(window.devicePixelRatio || 1, 1.5);

            const boxW = Math.floor(vp.width);
            const boxH = Math.floor(vp.height);
            best.card.style.width = `${boxW}px`;
            best.canvasWrap.style.width = `${boxW}px`;
            best.canvasWrap.style.height = `${boxH}px`;

            const canvas = document.createElement('canvas');
            canvas.width = Math.max(1, Math.floor(boxW * dpr));
            canvas.height = Math.max(1, Math.floor(boxH * dpr));
            canvas.style.width = `${boxW}px`;
            canvas.style.height = `${boxH}px`;

            const ctx2d = canvas.getContext('2d', { alpha: false });
            ctx2d.fillStyle = '#ffffff';
            ctx2d.fillRect(0, 0, canvas.width, canvas.height);
            ctx2d.setTransform(dpr, 0, 0, dpr, 0, 0);

            const renderTask = best.pageObj.render({ canvasContext: ctx2d, viewport: vp });
            activeRenderTask = renderTask;
            try {
              await renderTask.promise;
            } catch (err) {
              if (err?.name === 'RenderingCancelledException') continue;
              throw err;
            } finally {
              if (activeRenderTask === renderTask) activeRenderTask = null;
            }
            if (disposed || renderEpoch !== myEpoch) break;

            const textLayerDiv = document.createElement('div');
            textLayerDiv.className = 'wb-pdf-text-layer textLayer';
            textLayerDiv.style.setProperty('--total-scale-factor', String(vp.scale));

            best.canvas = canvas;
            best.renderedEpoch = myEpoch;
            best.canvasWrap.replaceChildren(canvas, textLayerDiv);
            if (!renderedOrder.includes(best)) renderedOrder.push(best);

            if (typeof pdfjsLib.TextLayer === 'function') {
              try {
                const tc = best.textContent || (await best.pageObj.getTextContent());
                if (disposed || renderEpoch !== myEpoch) break;
                best.textContent = tc;
                if (best.text === null) {
                  best.text = tc.items.map((it) => it.str).join(' ').replace(/\s+/g, ' ').trim();
                }
                const tl = new pdfjsLib.TextLayer({ textContentSource: tc, container: textLayerDiv, viewport: vp });
                best.textLayerTask = tl;
                await tl.render();
              } catch {}
            }

            evictFarCanvases();
            await new Promise((r) => setTimeout(r, 0));
          }
        } finally {
          queueRunning = false;
        }
      };

      const updateVisiblePageFromScroll = () => {
        if (disposed || !pageEntries.length) return;
        const scRect = scroller.getBoundingClientRect();
        const targetY = scRect.top + scRect.height * 0.35;
        let bestPage = activeVisiblePage;
        let bestDist = Infinity;
        for (const entry of pageEntries) {
          if (!entry) continue;
          const r = entry.card.getBoundingClientRect();
          if (r.bottom >= scRect.top && r.top <= scRect.bottom) {
            const d = r.top <= targetY && r.bottom >= targetY ? 0 : Math.abs((r.top + r.bottom) * 0.5 - targetY);
            if (d < bestDist) {
              bestDist = d;
              bestPage = entry.pageNum;
              if (d === 0) break;
            }
          }
        }
        if (bestPage !== activeVisiblePage) {
          activeVisiblePage = bestPage;
          fb.setLocation(`Office 高保真 · 第 ${activeVisiblePage} / ${numPages} 页`);
          void pumpRenderQueue(renderEpoch);
        }
      };

      const onScroll = () => {
        if (scrollRaf) return;
        scrollRaf = requestAnimationFrame(() => {
          scrollRaf = 0;
          updateVisiblePageFromScroll();
        });
      };
      scroller.addEventListener('scroll', onScroll, { passive: true });

      const buildOrResizePdfCards = (preserveTop = false) => {
        if (disposed) return;
        const savedTop = preserveTop ? scroller.scrollTop : 0;
        renderEpoch += 1;
        const myEpoch = renderEpoch;
        try { activeRenderTask?.cancel?.(); } catch {}
        activeRenderTask = null;
        if (pdfObserver) {
          pdfObserver.disconnect();
          pdfObserver = null;
        }
        renderedOrder.length = 0;

        const availW = Math.max(280, scroller.clientWidth - 34);
        const targetW = Math.floor(availW * zoom);
        const estH = Math.max(120, Math.floor(targetW * defaultAspect));

        const container = el('div', 'wb-pdf-pages');
        for (let p = 1; p <= numPages; p += 1) {
          let entry = pageEntries[p - 1];
          if (!entry) {
            const card = el('div', 'wb-pdf-card');
            const head = el('div', 'wb-pdf-head');
            const titleSpan = el('span', '', `第 ${p} / ${numPages} 页`);
            const quotePageBtn = el('button', 'wb-btn', '📌 引用本页');
            quotePageBtn.type = 'button';
            quotePageBtn.style.height = '22px';
            quotePageBtn.style.fontSize = '11px';
            head.append(titleSpan, quotePageBtn);

            const canvasWrap = el('div', 'wb-pdf-canvas-wrap');
            card.append(head, canvasWrap);

            entry = {
              pageNum: p,
              pageObj: p === 1 ? firstPage : null,
              card,
              canvasWrap,
              canvas: null,
              textLayerTask: null,
              textContent: null,
              text: null,
              inView: p <= 2,
              renderedEpoch: -1,
            };
            quotePageBtn.onclick = (ev) => {
              ev.stopPropagation();
              void quotePdfPage(p);
            };
            card.onclick = () => {
              activeVisiblePage = p;
              fb.setLocation(`Office 高保真 · 第 ${p} / ${numPages} 页`);
            };
            pageEntries[p - 1] = entry;
          } else {
            try { entry.textLayerTask?.cancel?.(); } catch {}
            if (entry.canvas) {
              entry.canvas.width = 0;
              entry.canvas.height = 0;
              entry.canvas = null;
            }
            entry.renderedEpoch = -1;
          }

          let cardW = targetW;
          let cardH = estH;
          if (entry.pageObj) {
            const u = entry.pageObj.getViewport({ scale: 1 });
            if (u.width > 0) {
              cardW = Math.floor(availW * zoom);
              cardH = Math.floor(cardW * (u.height / u.width));
            }
          }
          entry.card.style.width = `${cardW}px`;
          entry.canvasWrap.style.width = `${cardW}px`;
          entry.canvasWrap.style.height = `${cardH}px`;
          entry.canvasWrap.replaceChildren(el('div', 'wb-pdf-placeholder', `正在加载第 ${p} 页…`));
          container.appendChild(entry.card);
        }

        scroller.replaceChildren(container);
        if (preserveTop) scroller.scrollTop = savedTop;

        fb.setLocation(`Office 高保真 · 第 ${activeVisiblePage} / ${numPages} 页`);
        fb.setPageQuoter(() => quotePdfPage(activeVisiblePage));

        pdfObserver = new IntersectionObserver(
          (entries) => {
            if (disposed || renderEpoch !== myEpoch) return;
            for (const ioEv of entries) {
              const idx = Number(ioEv.target.getAttribute('data-pdf-idx') || -1);
              if (idx >= 0 && pageEntries[idx]) {
                pageEntries[idx].inView = ioEv.isIntersecting;
              }
            }
            void pumpRenderQueue(myEpoch);
          },
          { root: scroller, rootMargin: '500px 0px', threshold: 0 }
        );
        for (let i = 0; i < pageEntries.length; i += 1) {
          pageEntries[i].card.setAttribute('data-pdf-idx', String(i));
          pdfObserver.observe(pageEntries[i].card);
        }
        void pumpRenderQueue(myEpoch);
      };

      let cropModeEnabled = false;
      fb.setRegionQuoter((active) => {
        cropModeEnabled = Boolean(active);
        scroller.classList.toggle('wb-crop-mode', cropModeEnabled);
      });

      const onPdfMouseDown = (ev) => {
        if (ev.button !== 0 || (!cropModeEnabled && !ev.altKey)) return;
        const wrap = ev.target?.closest?.('.wb-pdf-canvas-wrap');
        if (!wrap) return;
        const card = wrap.closest('.wb-pdf-card');
        const idx = Number(card?.getAttribute('data-pdf-idx') || -1);
        const entry = idx >= 0 ? pageEntries[idx] : null;
        if (!entry) return;
        ev.preventDefault();
        ev.stopPropagation();

        const wr = wrap.getBoundingClientRect();
        const startX = Math.max(0, Math.min(wr.width, ev.clientX - wr.left));
        const startY = Math.max(0, Math.min(wr.height, ev.clientY - wr.top));
        const rectEl = document.createElement('div');
        rectEl.className = 'wb-crop-rect';
        rectEl.style.left = `${startX}px`;
        rectEl.style.top = `${startY}px`;
        rectEl.style.width = '0px';
        rectEl.style.height = '0px';
        wrap.appendChild(rectEl);

        let curX = startX;
        let curY = startY;
        const onMove = (mev) => {
          curX = Math.max(0, Math.min(wr.width, mev.clientX - wr.left));
          curY = Math.max(0, Math.min(wr.height, mev.clientY - wr.top));
          rectEl.style.left = `${Math.min(startX, curX)}px`;
          rectEl.style.top = `${Math.min(startY, curY)}px`;
          rectEl.style.width = `${Math.abs(curX - startX)}px`;
          rectEl.style.height = `${Math.abs(curY - startY)}px`;
        };
        const onUp = async () => {
          window.removeEventListener('mousemove', onMove);
          window.removeEventListener('mouseup', onUp);
          rectEl.remove();

          const x = Math.min(startX, curX);
          const y = Math.min(startY, curY);
          const w = Math.abs(curX - startX);
          const h = Math.abs(curY - startY);
          if (w < 8 || h < 8 || wr.width <= 0 || wr.height <= 0) return;

          fb.setCropActive(false);
          const x1Pct = Math.round((x / wr.width) * 100);
          const x2Pct = Math.round(((x + w) / wr.width) * 100);
          const y1Pct = Math.round((y / wr.height) * 100);
          const y2Pct = Math.round(((y + h) / wr.height) * 100);
          const loc = `Office 高保真 · 第 ${entry.pageNum} / ${numPages} 页 · 区域(X:${x1Pct}%~${x2Pct}%, Y:${y1Pct}%~${y2Pct}%)`;
          fb.setLocation(loc);
          showToast('正在识别框选区域文字…');

          let recognized = '';
          try {
            let srcCanvas = entry.canvas;
            if (!srcCanvas) {
              if (!entry.pageObj) entry.pageObj = await pdfDoc.getPage(entry.pageNum);
              const ovp = entry.pageObj.getViewport({ scale: 1.5 });
              srcCanvas = document.createElement('canvas');
              srcCanvas.width = Math.max(1, Math.floor(ovp.width));
              srcCanvas.height = Math.max(1, Math.floor(ovp.height));
              const octx = srcCanvas.getContext('2d', { alpha: false });
              octx.fillStyle = '#ffffff';
              octx.fillRect(0, 0, srcCanvas.width, srcCanvas.height);
              await entry.pageObj.render({ canvasContext: octx, viewport: ovp }).promise;
            }
            const sx = Math.floor((x / wr.width) * srcCanvas.width);
            const sy = Math.floor((y / wr.height) * srcCanvas.height);
            const sw = Math.max(4, Math.floor((w / wr.width) * srcCanvas.width));
            const sh = Math.max(4, Math.floor((h / wr.height) * srcCanvas.height));
            const cropCanvas = document.createElement('canvas');
            cropCanvas.width = sw;
            cropCanvas.height = sh;
            const cctx = cropCanvas.getContext('2d', { alpha: false });
            cctx.fillStyle = '#ffffff';
            cctx.fillRect(0, 0, sw, sh);
            cctx.drawImage(srcCanvas, sx, sy, sw, sh, 0, 0, sw, sh);
            recognized = await runCanvasOcr(cropCanvas);
          } catch {}

          fb.setQuote(
            recognized ? recognized.slice(0, 320) : `第 ${entry.pageNum} 页框选区域 (X:${x1Pct}%~${x2Pct}%, Y:${y1Pct}%~${y2Pct}%)`,
            { focus: true }
          );
          showToast(recognized ? '已识别框选文字并引用，可直接输入修改意见' : '已引用框选区域坐标，可直接输入修改意见');
        };
        window.addEventListener('mousemove', onMove);
        window.addEventListener('mouseup', onUp);
      };
      scroller.addEventListener('mousedown', onPdfMouseDown);

      stageCleanup = () => {
        renderEpoch += 1;
        if (scrollRaf) cancelAnimationFrame(scrollRaf);
        scroller.removeEventListener('scroll', onScroll);
        scroller.removeEventListener('mousedown', onPdfMouseDown);
        scroller.classList.remove('wb-crop-mode');
        try { activeRenderTask?.cancel?.(); } catch {}
        if (pdfObserver) pdfObserver.disconnect();
        for (const entry of pageEntries) {
          if (!entry) continue;
          try { entry.textLayerTask?.cancel?.(); } catch {}
          if (entry.canvas) {
            entry.canvas.width = 0;
            entry.canvas.height = 0;
            entry.canvas = null;
          }
        }
        try { void pdfDoc.destroy(); } catch {}
      };

      buildOrResizePdfCards(false);
      reRenderFn = () => {
        buildOrResizePdfCards(true);
      };
      if (!resetScroll && prevScroll > 0) scroller.scrollTop = prevScroll;
      return;
    }

    scroller.style.padding = '14px';

    if (kind === 'docx') {
      scroller.replaceChildren(el('div', 'wb-empty', '正在解析 Word 文档…'));
      const buf = await fetch(buildApiUrl('/stream')).then((r) => r.arrayBuffer());
      if (disposed) return;
      const outer = document.createElement('div');
      outer.style.overflow = 'hidden';
      const stage = el('div', 'wb-docx-stage');
      const styleHost = document.createElement('div');
      const bodyHost = document.createElement('div');
      stage.append(styleHost, bodyHost);
      outer.appendChild(stage);
      scroller.replaceChildren(outer);
      await renderDocxAsync(buf, bodyHost, styleHost, {
        inWrapper: true,
        ignoreWidth: false,
        ignoreHeight: false,
        breakPages: true,
        renderHeaders: true,
        renderFooters: true,
        renderFootnotes: true,
        renderEndnotes: true,
        useBase64URL: true,
      });
      const sections = bodyHost.querySelectorAll('section.docx');
      fb.setLocation(sections.length ? `Word · 共 ${sections.length} 页` : 'Word 文档');
      const quoteWordActive = async () => {
        const scRect = scroller.getBoundingClientRect();
        let activeIdx = 0;
        let activeSec = sections[0] || null;
        let activeTxt = '';
        sections.forEach((sec, idx) => {
          const r = sec.getBoundingClientRect();
          if (r.top <= scRect.top + scRect.height * 0.5 && r.bottom >= scRect.top) {
            activeIdx = idx;
            activeSec = sec;
            activeTxt = String(sec.textContent || '').replace(/\s+/g, ' ').trim();
          }
        });
        if (!activeTxt && activeSec) {
          const img = activeSec.querySelector('img');
          if (img && img.naturalWidth > 0 && img.naturalHeight > 0) {
            showToast(`正在识别 Word 第 ${activeIdx + 1} 页图片文字…`);
            const oc = document.createElement('canvas');
            oc.width = Math.min(1600, img.naturalWidth);
            oc.height = Math.max(1, Math.round(img.naturalHeight * (oc.width / img.naturalWidth)));
            oc.getContext('2d').drawImage(img, 0, 0, oc.width, oc.height);
            activeTxt = await runCanvasOcr(oc);
          }
        }
        if (!activeTxt) activeTxt = String(bodyHost.textContent || '').replace(/\s+/g, ' ').trim();
        fb.setLocation(sections.length ? `Word · 第 ${activeIdx + 1} / ${sections.length} 页` : 'Word 文档');
        fb.setQuote(activeTxt ? activeTxt.slice(0, 260) : `Word 第 ${activeIdx + 1} 页`, { focus: true });
        showToast(activeTxt ? `已引用 Word 第 ${activeIdx + 1} 页内容` : `已引用 Word 第 ${activeIdx + 1} 页位置`);
        return true;
      };
      fb.setPageQuoter(quoteWordActive);
      let docxCropEnabled = false;
      fb.setRegionQuoter((active) => {
        docxCropEnabled = Boolean(active);
        scroller.classList.toggle('wb-crop-mode', docxCropEnabled);
      });
      const onDocxMouseDown = (ev) => {
        if (ev.button !== 0 || (!docxCropEnabled && !ev.altKey)) return;
        const sec = ev.target?.closest?.('section.docx');
        if (!sec) return;
        ev.preventDefault();
        ev.stopPropagation();
        const secIdx = Math.max(0, Array.from(sections).indexOf(sec));
        const sr = sec.getBoundingClientRect();
        const startX = Math.max(0, Math.min(sr.width, ev.clientX - sr.left));
        const startY = Math.max(0, Math.min(sr.height, ev.clientY - sr.top));
        const scaleX = sec.offsetWidth > 0 ? sr.width / sec.offsetWidth : 1;
        const scaleY = sec.offsetHeight > 0 ? sr.height / sec.offsetHeight : 1;
        sec.style.position = 'relative';
        const rectEl = document.createElement('div');
        rectEl.className = 'wb-crop-rect';
        sec.appendChild(rectEl);
        let curX = startX;
        let curY = startY;
        const onMove = (mev) => {
          curX = Math.max(0, Math.min(sr.width, mev.clientX - sr.left));
          curY = Math.max(0, Math.min(sr.height, mev.clientY - sr.top));
          rectEl.style.left = `${Math.min(startX, curX) / scaleX}px`;
          rectEl.style.top = `${Math.min(startY, curY) / scaleY}px`;
          rectEl.style.width = `${Math.abs(curX - startX) / scaleX}px`;
          rectEl.style.height = `${Math.abs(curY - startY) / scaleY}px`;
        };
        const onUp = async () => {
          window.removeEventListener('mousemove', onMove);
          window.removeEventListener('mouseup', onUp);
          rectEl.remove();
          const x = Math.min(startX, curX);
          const y = Math.min(startY, curY);
          const w = Math.abs(curX - startX);
          const h = Math.abs(curY - startY);
          if (w < 8 || h < 8 || sr.width <= 0 || sr.height <= 0) return;
          fb.setCropActive(false);
          const x1Pct = Math.round((x / sr.width) * 100);
          const x2Pct = Math.round(((x + w) / sr.width) * 100);
          const y1Pct = Math.round((y / sr.height) * 100);
          const y2Pct = Math.round(((y + h) / sr.height) * 100);
          fb.setLocation(`Word · 第 ${secIdx + 1} / ${Math.max(1, sections.length)} 页 · 区域(X:${x1Pct}%~${x2Pct}%, Y:${y1Pct}%~${y2Pct}%)`);
          showToast('正在识别框选区域文字…');

          let recognized = '';
          const selClientRect = { left: sr.left + x, top: sr.top + y, right: sr.left + x + w, bottom: sr.top + y + h };
          const imgs = sec.querySelectorAll('img');
          for (const img of imgs) {
            const ir = img.getBoundingClientRect();
            const ox1 = Math.max(selClientRect.left, ir.left);
            const oy1 = Math.max(selClientRect.top, ir.top);
            const ox2 = Math.min(selClientRect.right, ir.right);
            const oy2 = Math.min(selClientRect.bottom, ir.bottom);
            if (ox2 - ox1 > 6 && oy2 - oy1 > 6 && img.naturalWidth > 0 && ir.width > 0) {
              const sx = Math.floor(((ox1 - ir.left) / ir.width) * img.naturalWidth);
              const sy = Math.floor(((oy1 - ir.top) / ir.height) * img.naturalHeight);
              const sw = Math.max(4, Math.floor(((ox2 - ox1) / ir.width) * img.naturalWidth));
              const sh = Math.max(4, Math.floor(((oy2 - oy1) / ir.height) * img.naturalHeight));
              const cropCanvas = document.createElement('canvas');
              cropCanvas.width = sw;
              cropCanvas.height = sh;
              const cctx = cropCanvas.getContext('2d', { alpha: false });
              cctx.fillStyle = '#ffffff';
              cctx.fillRect(0, 0, sw, sh);
              cctx.drawImage(img, sx, sy, sw, sh, 0, 0, sw, sh);
              recognized = await runCanvasOcr(cropCanvas);
              if (recognized) break;
            }
          }
          fb.setQuote(
            recognized ? recognized.slice(0, 320) : `Word 第 ${secIdx + 1} 页框选区域 (X:${x1Pct}%~${x2Pct}%, Y:${y1Pct}%~${y2Pct}%)`,
            { focus: true }
          );
          showToast(recognized ? '已识别框选文字并引用' : '已引用框选区域坐标');
        };
        window.addEventListener('mousemove', onMove);
        window.addEventListener('mouseup', onUp);
      };
      scroller.addEventListener('mousedown', onDocxMouseDown);
      stageCleanup = () => {
        scroller.removeEventListener('mousedown', onDocxMouseDown);
        scroller.classList.remove('wb-crop-mode');
      };
      const applyDocxZoom = () => {
        const firstSec = bodyHost.querySelector('section.docx');
        const naturalW = firstSec ? firstSec.offsetWidth : bodyHost.scrollWidth || 794;
        const availW = Math.max(260, scroller.clientWidth - 32);
        const fitFactor = naturalW > availW ? availW / naturalW : 1;
        const effScale = Number((fitFactor * zoom).toFixed(3));
        stage.style.transform = `scale(${effScale})`;
        stage.style.width = `${naturalW}px`;
        outer.style.width = `${Math.ceil(naturalW * effScale)}px`;
        outer.style.margin = '0 auto';
        const natH = stage.scrollHeight || bodyHost.scrollHeight;
        if (natH > 0) outer.style.height = `${Math.ceil(natH * effScale)}px`;
      };
      requestAnimationFrame(applyDocxZoom);
      reRenderFn = applyDocxZoom;
      if (!resetScroll) scroller.scrollTop = prevScroll;
      return;
    }

    if (kind === 'pptx') {
      scroller.replaceChildren(el('div', 'wb-empty', '正在解析 PPT 幻灯片…'));
      const buf = await fetch(buildApiUrl('/stream')).then((r) => r.arrayBuffer());
      if (disposed) return;
      const data = await parsePptxBytes(new Uint8Array(buf));
      if (!data.slides.length) {
        scroller.replaceChildren(el('div', 'wb-empty', '该 PPTX 文件中未解析到幻灯片。'));
        return;
      }
      slideIdx = Math.max(0, Math.min(slideIdx, data.slides.length - 1));
      const drawSlide = () => {
        state.__univSlideIdx = slideIdx;
        const slide = data.slides[slideIdx];
        const total = data.slides.length;
        fb.setLocation(`幻灯片 ${slideIdx + 1} / ${total}`);

        const wrap = el('div', 'wb-pptx-wrap');
        const bar = el('div', 'wb-pptx-bar');
        const nav = document.createElement('div');
        nav.style.cssText = 'display:flex;align-items:center;gap:6px;';
        const btnPrev = el('button', 'wb-btn', '◀ 上一页');
        const btnNext = el('button', 'wb-btn', '下一页 ▶');
        const btnQuoteSlide = el('button', 'wb-btn', '📌 引用本页');
        btnPrev.disabled = slideIdx === 0;
        btnNext.disabled = slideIdx >= total - 1;
        btnPrev.onclick = () => { slideIdx -= 1; drawSlide(); };
        btnNext.onclick = () => { slideIdx += 1; drawSlide(); };
        const extractSlideText = (sl) => {
          const bufTxt = [];
          for (const it of sl.elements || []) {
            if (it.kind === 'shape') {
              for (const p of it.paragraphs || []) {
                const line = (p.runs || []).map((r) => r.text).join('').trim();
                if (line) bufTxt.push(line);
              }
            } else if (it.kind === 'table') {
              for (const row of it.rows || []) {
                const line = row.filter(Boolean).join(' | ');
                if (line) bufTxt.push(line);
              }
            }
          }
          return bufTxt.join(' / ').replace(/\s+/g, ' ').trim();
        };
        const quoteActiveSlide = () => {
          const txt = extractSlideText(slide);
          fb.setLocation(`幻灯片 ${slideIdx + 1} / ${total}`);
          fb.setQuote(txt ? txt.slice(0, 260) : `第 ${slideIdx + 1} 页幻灯片`, { focus: true });
          showToast(`已引用第 ${slideIdx + 1} 页幻灯片`);
          return true;
        };
        btnQuoteSlide.onclick = quoteActiveSlide;
        fb.setPageQuoter(quoteActiveSlide);
        nav.append(btnPrev, el('strong', '', `第 ${slideIdx + 1} / ${total} 页`), btnNext, btnQuoteSlide);
        bar.append(nav, el('span', 'wb-pill', '需要100%原版字体/动画请点上方「Office 高保真」'));

        const stageBox = document.createElement('div');
        stageBox.style.width = `${Math.round(zoom * 100)}%`;
        stageBox.style.margin = '0 auto';

        const frame = el('div', 'wb-slide-frame');
        frame.style.aspectRatio = String(data.aspectRatio || 16 / 9);
        frame.style.backgroundColor = slide.bgColor || '#ffffff';
        if (slide.bgImage) {
          frame.style.backgroundImage = `url("${slide.bgImage}")`;
          frame.style.backgroundSize = 'cover';
          frame.style.backgroundPosition = 'center';
        }

        for (const item of slide.elements) {
          const node = el('div', 'wb-slide-el');
          node.style.left = `${item.x}%`;
          node.style.top = `${item.y}%`;
          node.style.width = `${item.w}%`;
          node.style.height = `${item.h}%`;
          if (item.kind === 'image') {
            const img = document.createElement('img');
            img.src = item.src;
            node.appendChild(img);
          } else if (item.kind === 'table') {
            const tbl = el('table', 'wb-slide-tbl');
            for (const row of item.rows) {
              const tr = document.createElement('tr');
              for (const cell of row) {
                const td = document.createElement('td');
                td.textContent = cell;
                tr.appendChild(td);
              }
              tbl.appendChild(tr);
            }
            node.appendChild(tbl);
          } else if (item.kind === 'shape') {
            if (item.fillColor) node.style.backgroundColor = item.fillColor;
            if (item.borderColor) node.style.border = `1px solid ${item.borderColor}`;
            for (const p of item.paragraphs || []) {
              const pEl = document.createElement('div');
              pEl.style.textAlign = p.algn === 'ctr' ? 'center' : p.algn === 'r' ? 'right' : 'left';
              pEl.style.paddingLeft = `${(p.lvl || 0) * 14}px`;
              pEl.style.marginBottom = '3px';
              pEl.style.lineHeight = '1.3';
              if (p.bullet) {
                const b = document.createElement('span');
                b.textContent = `${p.bullet} `;
                pEl.appendChild(b);
              }
              for (const r of p.runs || []) {
                const sp = document.createElement('span');
                sp.textContent = r.text;
                sp.style.fontSize = r.fontSizePt ? `${Math.max(9, Math.round(r.fontSizePt * 0.72))}px` : '13px';
                if (r.bold) sp.style.fontWeight = '700';
                if (r.italic) sp.style.fontStyle = 'italic';
                if (r.underline) sp.style.textDecoration = 'underline';
                sp.style.color = r.color || '#111827';
                pEl.appendChild(sp);
              }
              node.appendChild(pEl);
            }
          }
          frame.appendChild(node);
        }
        stageBox.appendChild(frame);

        const strip = el('div', 'wb-slide-strip');
        for (let i = 0; i < total; i += 1) {
          const pill = el('button', 'wb-btn', `P${i + 1}`);
          pill.type = 'button';
          if (i === slideIdx) pill.setAttribute('data-active', '1');
          pill.onclick = () => { slideIdx = i; drawSlide(); };
          strip.appendChild(pill);
        }

        wrap.append(bar, stageBox, strip);
        if (slide.notes) {
          const notes = el('div', 'wb-slide-notes');
          notes.innerHTML = `<strong>演讲者备注：</strong>${escapeHtml(slide.notes)}`;
          wrap.appendChild(notes);
        }
        scroller.replaceChildren(wrap);
      };
      drawSlide();
      reRenderFn = drawSlide;
      return;
    }

    if (kind === 'spreadsheet') {
      scroller.replaceChildren(el('div', 'wb-empty', '正在解析工作簿…'));
      const buf = await fetch(buildApiUrl('/stream')).then((r) => r.arrayBuffer());
      if (disposed) return;
      const wb = XLSX.read(new Uint8Array(buf), { type: 'array' });
      const names = wb.SheetNames || [];
      if (!names.length) {
        scroller.replaceChildren(el('div', 'wb-empty', '表格为空'));
        return;
      }
      if (!activeSheet || !names.includes(activeSheet)) activeSheet = names[0];

      const drawSheet = () => {
        state.__univSheet = activeSheet;
        const rows = XLSX.utils.sheet_to_json(wb.Sheets[activeSheet], { header: 1, defval: '' });
        fb.setLocation(`工作表: ${activeSheet} (${rows.length} 行)`);

        const wrap = document.createElement('div');
        const tabs = el('div', 'wb-sheet-tabs');
        for (const n of names) {
          const b = el('button', 'wb-btn', n);
          b.type = 'button';
          if (n === activeSheet) b.setAttribute('data-active', '1');
          b.onclick = () => { activeSheet = n; drawSheet(); };
          tabs.appendChild(b);
        }

        const tblWrap = el('div', 'wb-table-scroll');
        tblWrap.style.maxHeight = 'calc(100vh - 230px)';
        tblWrap.style.border = '1px solid var(--wb-border)';
        tblWrap.style.borderRadius = 'var(--wb-r-md)';
        const tbl = el('table', 'wb-table');
        const maxRows = Math.min(rows.length, 600);
        const maxCols = rows.slice(0, maxRows).reduce((m, r) => Math.max(m, r.length), 0);

        const thead = document.createElement('thead');
        const htr = document.createElement('tr');
        htr.appendChild(el('th', 'wb-col-idx', '#'));
        for (let c = 0; c < maxCols; c += 1) {
          htr.appendChild(el('th', '', XLSX.utils.encode_col(c)));
        }
        thead.appendChild(htr);
        tbl.appendChild(thead);

        const tbody = document.createElement('tbody');
        for (let r = 0; r < maxRows; r += 1) {
          const tr = document.createElement('tr');
          tr.appendChild(el('td', 'wb-col-idx', String(r + 1)));
          for (let c = 0; c < maxCols; c += 1) {
            const val = rows[r]?.[c] ?? '';
            const td = el('td', '', String(val));
            const ref = `${activeSheet}!${XLSX.utils.encode_col(c)}${r + 1}`;
            td.title = `${ref} (点击引用到反馈)`;
            td.onclick = () => {
              fb.setLocation(ref);
              fb.setQuote(`${ref} = "${String(val).slice(0, 120)}"`);
            };
            tr.appendChild(td);
          }
          tbody.appendChild(tr);
        }
        tbl.appendChild(tbody);
        tblWrap.appendChild(tbl);
        wrap.append(tabs, tblWrap);
        scroller.replaceChildren(wrap);
      };
      drawSheet();
      return;
    }

    if (kind === 'ipynb') {
      const txt = await fetch(buildApiUrl('/stream')).then((r) => r.text());
      if (disposed) return;
      fb.setLocation('Jupyter Notebook');
      const box = el('div', 'wb-prose');
      try {
        const nb = JSON.parse(txt);
        for (let i = 0; i < (nb.cells || []).length; i += 1) {
          const cell = nb.cells[i];
          const src = Array.isArray(cell.source) ? cell.source.join('') : String(cell.source || '');
          const card = document.createElement('div');
          card.style.marginBottom = '14px';
          if (cell.cell_type === 'markdown') {
            card.innerHTML = marked.parse(src);
          } else {
            card.innerHTML = `<div style="font-size:11px;color:var(--wb-muted);">In [${i + 1}] (${escapeHtml(cell.cell_type)})</div><pre><code>${escapeHtml(src)}</code></pre>`;
            for (const out of cell.outputs || []) {
              const t = Array.isArray(out.text) ? out.text.join('') : out.text || out.data?.['text/plain']?.join?.('') || '';
              if (t) {
                const pre = document.createElement('pre');
                pre.textContent = t;
                card.appendChild(pre);
              }
              const png = out.data?.['image/png'];
              if (png) {
                const img = document.createElement('img');
                img.src = `data:image/png;base64,${Array.isArray(png) ? png.join('') : png}`;
                img.style.maxWidth = '100%';
                card.appendChild(img);
              }
            }
          }
          box.appendChild(card);
        }
      } catch {
        box.innerHTML = `<pre>${escapeHtml(txt)}</pre>`;
      }
      scroller.replaceChildren(box);
      return;
    }

    if (kind === 'archive') {
      scroller.replaceChildren(el('div', 'wb-empty', '正在读取压缩包目录…'));
      const buf = await fetch(buildApiUrl('/stream')).then((r) => r.arrayBuffer());
      if (disposed) return;
      const zip = await JSZip.loadAsync(buf);
      const entries = Object.values(zip.files).sort((a, b) => a.name.localeCompare(b.name));
      fb.setLocation(`归档 · ${entries.length} 项`);

      const card = el('div', 'wb-card');
      const slot = document.createElement('div');
      slot.style.margin = '8px 0';
      const list = el('div', 'wb-list');
      for (const entry of entries.slice(0, 300)) {
        const b = el('button', 'wb-list-btn');
        b.type = 'button';
        b.innerHTML = `<span>${entry.dir ? '📁' : '📄'} ${escapeHtml(entry.name)}</span><span style="color:var(--wb-muted);font-size:11px;">${entry.dir ? '目录' : '查看内容'}</span>`;
        if (!entry.dir) {
          b.onclick = async () => {
            const content = await entry.async('string');
            fb.setLocation(`归档内: ${entry.name}`);
            slot.innerHTML = `<pre class="wb-hex" style="max-height:260px;">${escapeHtml(content.slice(0, 14000))}</pre>`;
          };
        }
        list.appendChild(b);
      }
      card.append(el('strong', '', `归档文件列表 (${entries.length} 项)`), slot, list);
      scroller.replaceChildren(card);
      return;
    }

    // Universal Binary Hex + ASCII fallback
    fb.setLocation(`二进制检视 · ${meta.magic || 'Binary'}`);
    const res = await fetch(buildApiUrl('/stream'), { headers: { Range: 'bytes=0-16383' } });
    if (disposed) return;
    const bytes = new Uint8Array(await res.arrayBuffer());
    const lines = [];
    for (let off = 0; off < bytes.length; off += 16) {
      const sl = bytes.subarray(off, off + 16);
      const addr = off.toString(16).padStart(8, '0');
      const hex = Array.from(sl, (b) => b.toString(16).padStart(2, '0')).join(' ').padEnd(47, ' ');
      const asc = Array.from(sl, (b) => (b >= 32 && b <= 126 ? String.fromCharCode(b) : '.')).join('');
      lines.push(`${addr}  ${hex}  |${asc}|`);
    }
    const card = el('div', 'wb-card');
    card.innerHTML = `
      <div style="margin-bottom:8px;">
        <strong>格式识别：</strong>${escapeHtml(meta.magic || 'Binary')} ·
        <strong>总大小：</strong>${formatBytes(meta.size || bytes.length)}（展示前 ${bytes.length} 字节）
      </div>
      <div class="wb-hex">${escapeHtml(lines.join('\n'))}</div>
    `;
    scroller.replaceChildren(card);
  }

  void renderBody(false);
  return () => {
    disposed = true;
    fb.setPageQuoter(null);
    if (typeof stageCleanup === 'function') {
      try { stageCleanup(); } catch {}
      stageCleanup = null;
    }
  };
}

globalThis.PrismOfficeBundle = {
  renderDocxAsync,
  parsePptxBytes,
  XLSX,
  JSZip,
  marked,
  pdfjsLib,
  mountUniversalStage,
  getFeedbackController,
};
