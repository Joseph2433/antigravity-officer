import * as pdfjsLib from 'pdfjs-dist/build/pdf.mjs';
import { renderAsync as renderDocxAsync } from 'docx-preview';
import { init as initPptxPreview } from 'pptx-preview';
import * as XLSX from 'xlsx';

export function formatBytes(bytes) {
  if (!Number.isFinite(bytes) || bytes < 0) return '';
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

export function detectFamily(name = '') {
  const lower = String(name).toLowerCase();
  const dot = lower.lastIndexOf('.');
  const ext = dot >= 0 ? lower.slice(dot) : '';
  if (ext === '.pdf') return { ext, family: 'pdf', badge: 'PDF', badgeCls: 'ov-badge-pdf' };
  if (ext === '.docx' || ext === '.doc' || ext === '.rtf' || ext === '.odt') {
    return {
      ext,
      family: 'word',
      legacy: ext !== '.docx',
      badge: ext.slice(1).toUpperCase(),
      badgeCls: 'ov-badge-word',
    };
  }
  if (ext === '.pptx' || ext === '.ppt' || ext === '.odp') {
    return {
      ext,
      family: 'ppt',
      legacy: ext !== '.pptx',
      badge: ext.slice(1).toUpperCase(),
      badgeCls: 'ov-badge-ppt',
    };
  }
  if (['.xlsx', '.xls', '.csv', '.tsv', '.ods'].includes(ext)) {
    return {
      ext,
      family: 'excel',
      legacy: ext === '.xls' || ext === '.ods',
      badge: ext.slice(1).toUpperCase(),
      badgeCls: 'ov-badge-excel',
    };
  }
  return { ext, family: 'unknown', badge: ext.slice(1).toUpperCase() || 'DOC', badgeCls: 'ov-badge-meta' };
}

/**
 * Shared Office & PDF viewer UI controller.
 *
 * `adapter` interface:
 * - pdfOptions?: { cMapUrl?: string, standardFontDataUrl?: string }
 * - canSystemAction?: boolean
 * - canQuoteToChat?: boolean
 * - canBrowseWorkspace?: boolean
 * - loadDocument({ target, mode, onProgress }): Promise<{
 *     renderKind: 'pdf' | 'docx-dom' | 'pptx-dom' | 'sheet' | 'image',
 *     bytes?: Uint8Array,
 *     imageUrl?: string,
 *     meta: { name, ext, size?, path?, fileUri?, availableModes?, activeMode, converterLabel? }
 *   }>
 * - listWorkspaceFiles?(): Promise<Array<{ path, name, relPath, ext, size, mtimeMs }>>
 * - triggerSystemAction?(action, filePath): Promise<void>
 * - quoteToChat?({ text, pageLabel, fileName, fileUri }): Promise<void>
 * - setTabTitle?(title): void
 */
export function createOfficeViewer(rootEl, adapter) {
  const state = {
    currentTarget: null, // { kind: 'path' | 'mcp-file' | 'local-blob', path?, name, resourceUri?, bytes? }
    meta: null,
    activeMode: null,
    renderKind: null,
    pdfDoc: null,
    totalPages: 0,
    currentPage: 1,
    zoomMode: 'fit-width', // 'fit-width' | 'fit-page' | number (scale multiplier e.g. 1.0)
    zoomScale: 1.0,
    showRail: true,
    showSearch: false,
    darkPaper: false,
    searchQuery: '',
    searchMatches: [], // Array<{ pageNum, snippet }>
    activeMatchIdx: -1,
    pageTextsCache: new Map(),
    renderedPages: new Set(),
    renderingPages: new Map(),
    renderedThumbs: new Set(),
    pageObserver: null,
    thumbObserver: null,
    pptxInstance: null,
    workbook: null,
    activeSheetName: '',
    selectedCellText: '',
    loadSeq: 0,
  };

  rootEl.innerHTML = `
    <div class="ov-toolbar" id="ov-toolbar">
      <div class="ov-toolbar-group" style="min-width:0;flex:1;">
        <button class="ov-btn ov-btn-icon hidden" id="btn-back-browser" title="返回工作区文档列表">☰</button>
        <button class="ov-btn ov-btn-icon hidden" id="btn-toggle-rail" title="切换缩略图侧栏">◧</button>
        <span class="ov-badge hidden" id="lbl-badge"></span>
        <span class="ov-file-title" id="lbl-title">Office & PDF Preview</span>
        <span class="ov-badge ov-badge-meta hidden" id="lbl-meta"></span>
      </div>

      <div class="ov-toolbar-group hidden" id="grp-mode">
        <select class="ov-select" id="sel-mode" title="切换渲染引擎"></select>
      </div>

      <div class="ov-toolbar-group hidden" id="grp-nav">
        <button class="ov-btn ov-btn-icon" id="btn-prev" title="上一页">‹</button>
        <input class="ov-input ov-page-input" id="inp-page" type="number" min="1" value="1" />
        <span style="color:var(--ov-muted);font-size:12px;font-variant-numeric:tabular-nums;" id="lbl-total">/ 1</span>
        <button class="ov-btn ov-btn-icon" id="btn-next" title="下一页">›</button>
        <div class="ov-sep"></div>
        <button class="ov-btn ov-btn-icon" id="btn-zoom-out" title="缩小">−</button>
        <select class="ov-select" id="sel-zoom" title="缩放比例">
          <option value="fit-width">适应宽度</option>
          <option value="fit-page">适应页面</option>
          <option value="0.75">75%</option>
          <option value="1">100%</option>
          <option value="1.25">125%</option>
          <option value="1.5">150%</option>
          <option value="2">200%</option>
          <option value="3">300%</option>
        </select>
        <button class="ov-btn ov-btn-icon" id="btn-zoom-in" title="放大">+</button>
      </div>

      <div class="ov-toolbar-group">
        <button class="ov-btn ov-btn-icon hidden" id="btn-force-reload" title="强制刷新并重新转换排版">↻</button>
        <button class="ov-btn ov-btn-icon hidden" id="btn-search" title="全文搜索 (Cmd/Ctrl+F)">🔍</button>
        <button class="ov-btn ov-btn-icon hidden" id="btn-dark-paper" title="纸张护眼深色反色">🌙</button>
        <button class="ov-btn hidden" id="btn-quote" title="将选中文字或当前页引用到聊天输入框">💬 引用</button>
        <button class="ov-btn hidden" id="btn-quicklook" title="调用 macOS 原生 QuickLook 浮窗预览">QuickLook</button>
        <button class="ov-btn ov-btn-icon hidden" id="btn-reveal" title="在 Finder 中显示">📁</button>
        <button class="ov-btn ov-btn-icon hidden" id="btn-open-ext" title="使用系统默认 Office 应用打开">↗</button>
      </div>
    </div>

    <div class="ov-searchbar hidden" id="ov-searchbar">
      <input class="ov-input" id="inp-search" type="text" placeholder="搜索文档内容（回车查找下一个）..." style="flex:1;max-width:340px;" />
      <button class="ov-btn ov-btn-icon" id="btn-search-prev" title="上一个匹配">↑</button>
      <button class="ov-btn ov-btn-icon" id="btn-search-next" title="下一个匹配">↓</button>
      <span id="lbl-search-stat" style="color:var(--ov-muted);font-size:12px;min-width:68px;"></span>
      <button class="ov-btn ov-btn-icon" id="btn-search-close" title="关闭搜索">✕</button>
    </div>

    <div class="ov-body">
      <div class="ov-rail hidden" id="ov-rail"></div>
      <div class="ov-stage" id="ov-stage" tabindex="0"></div>
    </div>
    <input type="file" id="inp-local-file" accept=".pdf,.doc,.docx,.ppt,.pptx,.xls,.xlsx,.csv,.tsv,.rtf,.odt,.odp,.ods" style="display:none;" />
  `;

  const el = {
    btnBackBrowser: rootEl.querySelector('#btn-back-browser'),
    btnToggleRail: rootEl.querySelector('#btn-toggle-rail'),
    lblBadge: rootEl.querySelector('#lbl-badge'),
    lblTitle: rootEl.querySelector('#lbl-title'),
    lblMeta: rootEl.querySelector('#lbl-meta'),
    grpMode: rootEl.querySelector('#grp-mode'),
    selMode: rootEl.querySelector('#sel-mode'),
    grpNav: rootEl.querySelector('#grp-nav'),
    btnPrev: rootEl.querySelector('#btn-prev'),
    inpPage: rootEl.querySelector('#inp-page'),
    lblTotal: rootEl.querySelector('#lbl-total'),
    btnNext: rootEl.querySelector('#btn-next'),
    btnZoomOut: rootEl.querySelector('#btn-zoom-out'),
    selZoom: rootEl.querySelector('#sel-zoom'),
    btnZoomIn: rootEl.querySelector('#btn-zoom-in'),
    btnForceReload: rootEl.querySelector('#btn-force-reload'),
    btnSearch: rootEl.querySelector('#btn-search'),
    btnDarkPaper: rootEl.querySelector('#btn-dark-paper'),
    btnQuote: rootEl.querySelector('#btn-quote'),
    btnQuicklook: rootEl.querySelector('#btn-quicklook'),
    btnReveal: rootEl.querySelector('#btn-reveal'),
    btnOpenExt: rootEl.querySelector('#btn-open-ext'),
    searchBar: rootEl.querySelector('#ov-searchbar'),
    inpSearch: rootEl.querySelector('#inp-search'),
    btnSearchPrev: rootEl.querySelector('#btn-search-prev'),
    btnSearchNext: rootEl.querySelector('#btn-search-next'),
    lblSearchStat: rootEl.querySelector('#lbl-search-stat'),
    btnSearchClose: rootEl.querySelector('#btn-search-close'),
    rail: rootEl.querySelector('#ov-rail'),
    stage: rootEl.querySelector('#ov-stage'),
    inpLocalFile: rootEl.querySelector('#inp-local-file'),
  };

  let toastTimer = null;
  function showToast(msg) {
    let t = rootEl.querySelector('.ov-toast');
    if (!t) {
      t = document.createElement('div');
      t.className = 'ov-toast';
      rootEl.appendChild(t);
    }
    t.textContent = msg;
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => t.remove(), 2400);
  }

  function setHidden(node, hidden) {
    if (!node) return;
    node.classList.toggle('hidden', Boolean(hidden));
  }

  async function cleanupActiveDocument() {
    if (state.pageObserver) {
      state.pageObserver.disconnect();
      state.pageObserver = null;
    }
    if (state.thumbObserver) {
      state.thumbObserver.disconnect();
      state.thumbObserver = null;
    }
    state.renderedPages.clear();
    state.renderingPages.clear();
    state.renderedThumbs.clear();
    state.pageTextsCache.clear();
    state.searchMatches = [];
    state.activeMatchIdx = -1;
    state.workbook = null;
    state.selectedCellText = '';
    if (state.pptxInstance) {
      try {
        state.pptxInstance.destroy?.();
      } catch {}
      state.pptxInstance = null;
    }
    if (state.pdfDoc) {
      const old = state.pdfDoc;
      state.pdfDoc = null;
      try {
        await old.destroy();
      } catch {}
    }
  }

  function updateToolbarVisibility() {
    const hasDoc = Boolean(state.meta);
    const isPdf = state.renderKind === 'pdf';
    const isLocalPath = Boolean(state.meta?.path && adapter.canSystemAction);

    setHidden(el.btnBackBrowser, !(hasDoc && adapter.canBrowseWorkspace));
    setHidden(el.btnToggleRail, !isPdf);
    setHidden(el.grpNav, !isPdf);
    setHidden(el.btnForceReload, !hasDoc);
    setHidden(el.btnSearch, !(hasDoc && (isPdf || state.renderKind === 'sheet' || state.renderKind === 'docx-dom')));
    setHidden(el.btnDarkPaper, !(hasDoc && (isPdf || state.renderKind === 'docx-dom')));
    setHidden(el.btnQuote, !(hasDoc && adapter.canQuoteToChat));
    setHidden(el.btnQuicklook, !isLocalPath);
    setHidden(el.btnReveal, !isLocalPath);
    setHidden(el.btnOpenExt, !isLocalPath);

    const modes = state.meta?.availableModes || [];
    setHidden(el.grpMode, modes.length <= 1);
    if (modes.length > 1) {
      el.selMode.innerHTML = modes
        .map((m) => `<option value="${m.id}" ${m.id === state.activeMode ? 'selected' : ''}>${m.label}</option>`)
        .join('');
    }
  }

  function renderLoading(message, subMessage = '') {
    el.stage.innerHTML = `
      <div class="ov-center-box">
        <div class="ov-spinner"></div>
        <div style="color:var(--ov-fg);font-weight:500;">${escapeHtml(message)}</div>
        ${subMessage ? `<div style="font-size:12px;">${escapeHtml(subMessage)}</div>` : ''}
      </div>
    `;
  }

  function renderError(title, detail) {
    const canQuickLook = Boolean(state.currentTarget?.path && adapter.canSystemAction);
    el.stage.innerHTML = `
      <div class="ov-center-box">
        <div style="font-size:28px;">⚠️</div>
        <div style="color:var(--ov-fg);font-weight:600;font-size:14px;">${escapeHtml(title)}</div>
        <div style="max-width:520px;line-height:1.5;word-break:break-word;">${escapeHtml(detail)}</div>
        <div style="display:flex;gap:8px;margin-top:6px;">
          <button class="ov-btn ov-btn-primary" id="btn-retry-load">重试加载</button>
          ${canQuickLook ? `<button class="ov-btn" id="btn-err-ql">用系统 QuickLook 预览</button>` : ''}
          ${canQuickLook ? `<button class="ov-btn" id="btn-err-open">默认应用打开</button>` : ''}
        </div>
      </div>
    `;
    el.stage.querySelector('#btn-retry-load')?.addEventListener('click', () => {
      if (state.currentTarget) openTarget(state.currentTarget, { mode: state.activeMode });
    });
    el.stage.querySelector('#btn-err-ql')?.addEventListener('click', () => {
      adapter.triggerSystemAction?.('quicklook', state.currentTarget.path);
    });
    el.stage.querySelector('#btn-err-open')?.addEventListener('click', () => {
      adapter.triggerSystemAction?.('open', state.currentTarget.path);
    });
  }

  // ==================== PDF.js High-Fidelity Renderer ====================
  async function mountPdfBytes(bytes, initialPage = 1) {
    const extraPdfOpts = { ...(adapter.pdfOptions || {}) };
    if (extraPdfOpts.cMapUrl && extraPdfOpts.cMapPacked === undefined) {
      extraPdfOpts.cMapPacked = true;
    }
    const loadingTask = pdfjsLib.getDocument({
      data: bytes.slice(),
      isEvalSupported: false,
      ...extraPdfOpts,
    });

    const pdfDoc = await loadingTask.promise;
    state.pdfDoc = pdfDoc;
    state.totalPages = pdfDoc.numPages;
    state.currentPage = Math.min(Math.max(1, initialPage || 1), pdfDoc.numPages);

    el.lblTotal.textContent = `/ ${pdfDoc.numPages}`;
    el.inpPage.max = String(pdfDoc.numPages);
    el.inpPage.value = String(state.currentPage);
    setHidden(el.rail, !state.showRail || pdfDoc.numPages <= 1);
    el.btnToggleRail.classList.toggle('ov-btn-active', state.showRail && pdfDoc.numPages > 1);

    await layoutPdfPages();
    if (state.currentPage > 1) {
      scrollToPdfPage(state.currentPage, false);
    }
  }

  async function computeEffectiveScale(firstPage) {
    const baseVp = firstPage.getViewport({ scale: 1 });
    const stageWidth = Math.max(280, el.stage.clientWidth - 44);
    const stageHeight = Math.max(240, el.stage.clientHeight - 44);
    if (state.zoomMode === 'fit-width') {
      return Math.min(2.6, Math.max(0.4, stageWidth / baseVp.width));
    }
    if (state.zoomMode === 'fit-page') {
      return Math.min(2.6, Math.max(0.35, Math.min(stageWidth / baseVp.width, stageHeight / baseVp.height)));
    }
    const parsed = Number(state.zoomMode);
    return Number.isFinite(parsed) && parsed > 0 ? parsed : 1.0;
  }

  async function layoutPdfPages() {
    const pdfDoc = state.pdfDoc;
    if (!pdfDoc) return;

    if (state.pageObserver) state.pageObserver.disconnect();
    if (state.thumbObserver) state.thumbObserver.disconnect();
    state.renderedPages.clear();
    state.renderingPages.clear();
    state.renderedThumbs.clear();

    const firstPage = await pdfDoc.getPage(1);
    const scale = await computeEffectiveScale(firstPage);
    state.zoomScale = scale;
    const defaultVp = firstPage.getViewport({ scale });

    const listEl = document.createElement('div');
    listEl.className = 'ov-pdf-list';
    el.rail.innerHTML = '';

    for (let p = 1; p <= pdfDoc.numPages; p++) {
      const pageWrap = document.createElement('div');
      pageWrap.className = 'ov-pdf-page';
      pageWrap.dataset.page = String(p);
      pageWrap.style.width = `${Math.round(defaultVp.width)}px`;
      pageWrap.style.height = `${Math.round(defaultVp.height)}px`;
      pageWrap.innerHTML = `<div class="ov-pdf-placeholder">第 ${p} 页</div>`;
      listEl.appendChild(pageWrap);

      if (pdfDoc.numPages > 1) {
        const thumbItem = document.createElement('div');
        thumbItem.className = `ov-thumb-item ${p === state.currentPage ? 'active' : ''}`;
        thumbItem.dataset.page = String(p);
        const ratio = defaultVp.height / Math.max(1, defaultVp.width);
        thumbItem.innerHTML = `
          <div class="ov-thumb-box" style="height:${Math.max(54, Math.round(118 * ratio))}px;"></div>
          <span class="ov-thumb-label">${p}</span>
        `;
        thumbItem.addEventListener('click', () => scrollToPdfPage(p, true));
        el.rail.appendChild(thumbItem);
      }
    }

    el.stage.innerHTML = '';
    el.stage.appendChild(listEl);

    state.pageObserver = new IntersectionObserver(
      (entries) => {
        for (const entry of entries) {
          if (entry.isIntersecting) {
            const p = Number(entry.target.dataset.page);
            if (p) void renderSinglePdfPage(p, entry.target);
          }
        }
      },
      { root: el.stage, rootMargin: '650px 0px' }
    );

    listEl.querySelectorAll('.ov-pdf-page').forEach((node) => state.pageObserver.observe(node));

    if (pdfDoc.numPages > 1) {
      state.thumbObserver = new IntersectionObserver(
        (entries) => {
          for (const entry of entries) {
            if (entry.isIntersecting) {
              const p = Number(entry.target.dataset.page);
              if (p) void renderSingleThumbnail(p, entry.target);
            }
          }
        },
        { root: el.rail, rootMargin: '240px 0px' }
      );
      el.rail.querySelectorAll('.ov-thumb-item').forEach((node) => state.thumbObserver.observe(node));
    }
  }

  async function renderSinglePdfPage(pageNum, container) {
    if (!state.pdfDoc || state.renderedPages.has(pageNum) || state.renderingPages.has(pageNum)) return;
    const pdfDoc = state.pdfDoc;
    const scale = state.zoomScale;

    const job = (async () => {
      const page = await pdfDoc.getPage(pageNum);
      if (state.pdfDoc !== pdfDoc) return;
      const vp = page.getViewport({ scale });
      const dpr = Math.min(window.devicePixelRatio || 1, 2.25);

      container.style.width = `${Math.round(vp.width)}px`;
      container.style.height = `${Math.round(vp.height)}px`;

      const canvas = document.createElement('canvas');
      canvas.width = Math.ceil(vp.width * dpr);
      canvas.height = Math.ceil(vp.height * dpr);
      canvas.style.width = `${Math.round(vp.width)}px`;
      canvas.style.height = `${Math.round(vp.height)}px`;

      const ctx = canvas.getContext('2d', { alpha: false });
      ctx.scale(dpr, dpr);
      await page.render({ canvasContext: ctx, viewport: vp }).promise;
      if (state.pdfDoc !== pdfDoc) return;

      const textLayerDiv = document.createElement('div');
      textLayerDiv.className = 'textLayer';
      textLayerDiv.style.setProperty('--scale-factor', String(scale));

      container.innerHTML = '';
      container.appendChild(canvas);
      container.appendChild(textLayerDiv);

      try {
        const textContent = await page.getTextContent();
        if (state.pdfDoc !== pdfDoc) return;
        if (typeof pdfjsLib.TextLayer === 'function') {
          const tl = new pdfjsLib.TextLayer({
            textContentSource: textContent,
            container: textLayerDiv,
            viewport: vp,
          });
          await tl.render();
        }
        highlightSearchInTextLayer(textLayerDiv, state.searchQuery);
      } catch {}

      state.renderedPages.add(pageNum);
    })();

    state.renderingPages.set(pageNum, job);
    try {
      await job;
    } finally {
      state.renderingPages.delete(pageNum);
    }
  }

  async function renderSingleThumbnail(pageNum, itemEl) {
    if (!state.pdfDoc || state.renderedThumbs.has(pageNum)) return;
    state.renderedThumbs.add(pageNum);
    const pdfDoc = state.pdfDoc;
    try {
      const page = await pdfDoc.getPage(pageNum);
      if (state.pdfDoc !== pdfDoc) return;
      const base = page.getViewport({ scale: 1 });
      const thumbScale = 118 / Math.max(1, base.width);
      const vp = page.getViewport({ scale: thumbScale });
      const dpr = Math.min(window.devicePixelRatio || 1, 2);
      const canvas = document.createElement('canvas');
      canvas.width = Math.ceil(vp.width * dpr);
      canvas.height = Math.ceil(vp.height * dpr);
      const ctx = canvas.getContext('2d', { alpha: false });
      ctx.scale(dpr, dpr);
      await page.render({ canvasContext: ctx, viewport: vp }).promise;
      const box = itemEl.querySelector('.ov-thumb-box');
      if (box) {
        box.style.height = 'auto';
        box.innerHTML = '';
        box.appendChild(canvas);
      }
    } catch {}
  }

  function scrollToPdfPage(pageNum, smooth = true) {
    const clamped = Math.min(Math.max(1, pageNum), state.totalPages || 1);
    state.currentPage = clamped;
    el.inpPage.value = String(clamped);
    syncActiveThumb(clamped);
    const target = el.stage.querySelector(`.ov-pdf-page[data-page="${clamped}"]`);
    if (target) {
      target.scrollIntoView({ behavior: smooth ? 'smooth' : 'auto', block: 'start' });
    }
  }

  function syncActiveThumb(pageNum) {
    el.rail.querySelectorAll('.ov-thumb-item').forEach((n) => {
      const active = Number(n.dataset.page) === pageNum;
      n.classList.toggle('active', active);
    });
  }

  el.stage.addEventListener('scroll', () => {
    if (state.renderKind !== 'pdf' || !state.pdfDoc) return;
    const stageRect = el.stage.getBoundingClientRect();
    const midY = stageRect.top + stageRect.height * 0.36;
    let bestPage = state.currentPage;
    let bestDist = Infinity;
    el.stage.querySelectorAll('.ov-pdf-page').forEach((node) => {
      const r = node.getBoundingClientRect();
      if (r.top <= midY && r.bottom >= midY) {
        bestPage = Number(node.dataset.page);
        bestDist = 0;
      } else {
        const d = Math.min(Math.abs(r.top - midY), Math.abs(r.bottom - midY));
        if (d < bestDist) {
          bestDist = d;
          bestPage = Number(node.dataset.page);
        }
      }
    });
    if (bestPage !== state.currentPage) {
      state.currentPage = bestPage;
      if (document.activeElement !== el.inpPage) {
        el.inpPage.value = String(bestPage);
      }
      syncActiveThumb(bestPage);
    }
  });

  // ==================== DOCX Fast DOM Renderer ====================
  async function mountDocxBytes(bytes) {
    setHidden(el.rail, true);
    const host = document.createElement('div');
    host.className = 'ov-docx-host';
    el.stage.innerHTML = '';
    el.stage.appendChild(host);
    await renderDocxAsync(bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength), host, null, {
      inWrapper: true,
      breakPages: true,
      ignoreWidth: false,
      ignoreHeight: false,
      renderHeaders: true,
      renderFooters: true,
      renderFootnotes: true,
      renderEndnotes: true,
      useBase64URL: true,
    });
  }

  // ==================== PPTX Fast DOM Renderer ====================
  async function mountPptxBytes(bytes) {
    setHidden(el.rail, true);
    const host = document.createElement('div');
    host.className = 'ov-pptx-host';
    el.stage.innerHTML = '';
    el.stage.appendChild(host);
    const width = Math.min(960, Math.max(460, el.stage.clientWidth - 48));
    const height = Math.round((width * 9) / 16);
    const previewer = initPptxPreview(host, { width, height });
    state.pptxInstance = previewer;
    const ab = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength);
    await previewer.preview(ab);
  }

  // ==================== SheetJS Excel / CSV Renderer ====================
  function mountSpreadsheetBytes(bytes) {
    setHidden(el.rail, true);
    const wb = XLSX.read(bytes, { type: 'array', cellDates: true });
    state.workbook = wb;
    state.activeSheetName = wb.SheetNames[0] || '';
    renderActiveWorksheet();
  }

  function renderActiveWorksheet() {
    const wb = state.workbook;
    if (!wb || !state.activeSheetName) return;
    const ws = wb.Sheets[state.activeSheetName];
    const rows = XLSX.utils.sheet_to_json(ws, { header: 1, raw: false, defval: '' });
    const q = state.searchQuery.trim().toLowerCase();

    const filteredRows = [];
    for (let r = 0; r < rows.length; r++) {
      const row = rows[r];
      if (!Array.isArray(row)) continue;
      if (q && r > 0) {
        const hit = row.some((cell) => String(cell ?? '').toLowerCase().includes(q));
        if (!hit) continue;
      }
      filteredRows.push({ origIdx: r + 1, cells: row });
    }

    let maxCols = 1;
    for (const item of filteredRows.slice(0, 500)) {
      if (item.cells.length > maxCols) maxCols = item.cells.length;
    }
    maxCols = Math.min(maxCols, 64);

    const colHeaders = [];
    for (let c = 0; c < maxCols; c++) {
      colHeaders.push(`<th>${XLSX.utils.encode_col(c)}</th>`);
    }

    const displayLimit = 1500;
    const sliced = filteredRows.slice(0, displayLimit);
    const bodyHtml = sliced
      .map(({ origIdx, cells }) => {
        const tds = [];
        for (let c = 0; c < maxCols; c++) {
          const val = cells[c] ?? '';
          const colRef = `${XLSX.utils.encode_col(c)}${origIdx}`;
          tds.push(`<td data-cell="${colRef}">${escapeHtml(String(val))}</td>`);
        }
        return `<tr><th class="ov-row-num">${origIdx}</th>${tds.join('')}</tr>`;
      })
      .join('');

    const tabsHtml = wb.SheetNames.map(
      (name) =>
        `<button class="ov-btn ${name === state.activeSheetName ? 'ov-btn-active' : ''}" data-sheet="${escapeHtml(
          name
        )}">${escapeHtml(name)}</button>`
    ).join('');

    el.stage.innerHTML = `
      <div class="ov-sheet-wrap">
        <div class="ov-sheet-table-scroll">
          <table class="ov-sheet-table">
            <thead><tr><th style="width:42px;">#</th>${colHeaders.join('')}</tr></thead>
            <tbody>${bodyHtml || '<tr><td colspan="99" style="text-align:center;padding:24px;color:var(--ov-muted);">无匹配数据</td></tr>'}</tbody>
          </table>
        </div>
        <div class="ov-sheet-tabs">
          ${tabsHtml}
          <span style="margin-left:auto;color:var(--ov-muted);font-size:11.5px;">
            共 ${rows.length} 行${filteredRows.length > displayLimit ? `（当前展示前 ${displayLimit} 行）` : ''}
          </span>
        </div>
      </div>
    `;

    if (q) {
      el.lblSearchStat.textContent = `${filteredRows.length} 行匹配`;
    }

    el.stage.querySelectorAll('[data-sheet]').forEach((btn) => {
      btn.addEventListener('click', () => {
        state.activeSheetName = btn.dataset.sheet;
        renderActiveWorksheet();
      });
    });

    el.stage.querySelectorAll('td[data-cell]').forEach((td) => {
      td.addEventListener('click', () => {
        el.stage.querySelectorAll('td.ov-cell-selected').forEach((n) => n.classList.remove('ov-cell-selected'));
        td.classList.add('ov-cell-selected');
        state.selectedCellText = `[${state.activeSheetName}!${td.dataset.cell}] ${td.textContent}`;
      });
    });
  }

  // ==================== Search ====================
  function highlightSearchInTextLayer(textLayerEl, query) {
    if (!textLayerEl) return;
    const q = (query || '').trim().toLowerCase();
    textLayerEl.querySelectorAll('span').forEach((sp) => {
      sp.classList.remove('ov-search-hit', 'ov-search-hit-active');
      if (q && sp.textContent.toLowerCase().includes(q)) {
        sp.classList.add('ov-search-hit');
      }
    });
  }

  async function runDocumentSearch(query, step = 1) {
    state.searchQuery = query;
    const q = query.trim().toLowerCase();

    if (state.renderKind === 'sheet') {
      renderActiveWorksheet();
      return;
    }

    if (state.renderKind === 'docx-dom') {
      if (!q) {
        el.lblSearchStat.textContent = '';
        return;
      }
      window.find?.(query, false, step < 0, true);
      return;
    }

    if (state.renderKind !== 'pdf' || !state.pdfDoc) return;

    el.stage.querySelectorAll('.textLayer').forEach((tl) => highlightSearchInTextLayer(tl, q));
    if (!q) {
      state.searchMatches = [];
      state.activeMatchIdx = -1;
      el.lblSearchStat.textContent = '';
      return;
    }

    const matches = [];
    for (let p = 1; p <= state.pdfDoc.numPages; p++) {
      let text = state.pageTextsCache.get(p);
      if (text === undefined) {
        const page = await state.pdfDoc.getPage(p);
        const tc = await page.getTextContent();
        text = tc.items.map((it) => it.str || '').join(' ');
        state.pageTextsCache.set(p, text);
      }
      if (text.toLowerCase().includes(q)) {
        matches.push({ pageNum: p });
      }
    }

    state.searchMatches = matches;
    if (matches.length === 0) {
      state.activeMatchIdx = -1;
      el.lblSearchStat.textContent = '0 匹配页';
      return;
    }

    state.activeMatchIdx =
      state.activeMatchIdx < 0
        ? 0
        : (state.activeMatchIdx + step + matches.length) % matches.length;
    const targetMatch = matches[state.activeMatchIdx];
    el.lblSearchStat.textContent = `第 ${state.activeMatchIdx + 1}/${matches.length} 匹配页`;
    scrollToPdfPage(targetMatch.pageNum, true);
  }

  // ==================== Open Target ====================
  async function openTarget(target, { mode, initialPage = 1, forceRefresh = false } = {}) {
    const seq = ++state.loadSeq;
    await cleanupActiveDocument();
    state.currentTarget = target;

    const fam = detectFamily(target.name || target.path || '');
    el.lblTitle.textContent = target.name || '加载中...';
    el.lblBadge.className = `ov-badge ${fam.badgeCls}`;
    el.lblBadge.textContent = fam.badge;
    setHidden(el.lblBadge, false);
    setHidden(el.lblMeta, true);

    renderLoading(
      `正在加载 ${target.name || '文档'}...`,
      fam.family === 'ppt' || fam.legacy ? '正在通过无头 LibreOffice 进行高保真排版转换（首次转换约 1~3 秒，后续秒开）' : ''
    );

    try {
      const loaded = await adapter.loadDocument({
        target,
        mode,
        forceRefresh,
        onProgress: (msg, sub) => {
          if (state.loadSeq === seq) renderLoading(msg, sub);
        },
      });
      if (state.loadSeq !== seq) return;

      state.meta = loaded.meta;
      state.activeMode = loaded.meta.activeMode;
      state.renderKind = loaded.renderKind;

      const info = detectFamily(loaded.meta.name);
      el.lblTitle.textContent = loaded.meta.name;
      el.lblTitle.title = loaded.meta.path || loaded.meta.name;
      el.lblBadge.className = `ov-badge ${info.badgeCls}`;
      el.lblBadge.textContent = info.badge;

      const metaParts = [];
      if (loaded.meta.size) metaParts.push(formatBytes(loaded.meta.size));
      if (loaded.meta.converterLabel) metaParts.push(loaded.meta.converterLabel);
      if (metaParts.length > 0) {
        el.lblMeta.textContent = metaParts.join(' · ');
        setHidden(el.lblMeta, false);
      }

      adapter.setTabTitle?.(loaded.meta.name);
      updateToolbarVisibility();

      if (loaded.renderKind === 'pdf') {
        await mountPdfBytes(loaded.bytes, initialPage);
      } else if (loaded.renderKind === 'docx-dom') {
        await mountDocxBytes(loaded.bytes);
      } else if (loaded.renderKind === 'pptx-dom') {
        await mountPptxBytes(loaded.bytes);
      } else if (loaded.renderKind === 'sheet') {
        mountSpreadsheetBytes(loaded.bytes);
      } else if (loaded.renderKind === 'image') {
        setHidden(el.rail, true);
        el.stage.innerHTML = `
          <div style="display:flex;justify-content:center;padding:20px;">
            <img src="${loaded.imageUrl}" style="max-width:100%;height:auto;box-shadow:0 4px 18px rgba(0,0,0,.25);border-radius:4px;" />
          </div>
        `;
      }
    } catch (err) {
      if (state.loadSeq !== seq) return;
      renderError(`无法预览 ${target.name || '该文档'}`, err?.message || String(err));
    }
  }

  // ==================== Workspace Browser View ====================
  async function showWorkspaceBrowser() {
    await cleanupActiveDocument();
    state.meta = null;
    state.renderKind = null;
    el.lblTitle.textContent = 'Office & PDF 预览中心';
    setHidden(el.lblBadge, true);
    setHidden(el.lblMeta, true);
    setHidden(el.rail, true);
    updateToolbarVisibility();

    el.stage.innerHTML = `
      <div class="ov-browser">
        <div class="ov-dropzone" id="ov-dropzone">
          <div style="font-size:24px;margin-bottom:6px;">📄</div>
          <div style="color:var(--ov-fg);font-weight:600;margin-bottom:4px;">拖入或点击选择本地 PDF / Word / PPT / Excel 文件</div>
          <div style="font-size:12px;color:var(--ov-muted);">支持 .pdf · .docx · .doc · .pptx · .ppt · .xlsx · .xls · .csv（同时支持从左侧工作区文件树直接点击秒开）</div>
        </div>
        <div style="display:flex;gap:8px;margin-bottom:12px;">
          <input class="ov-input" id="inp-filter-files" type="text" placeholder="筛选工作区文档或输入本地绝对路径回车打开..." style="flex:1;" />
          <button class="ov-btn" id="btn-open-path">打开路径</button>
        </div>
        <div id="ov-ws-list" class="ov-file-list">
          <div style="text-align:center;padding:18px;color:var(--ov-muted);">正在扫描工作区文档...</div>
        </div>
      </div>
    `;

    const dz = el.stage.querySelector('#ov-dropzone');
    dz?.addEventListener('click', () => el.inpLocalFile.click());

    const inpFilter = el.stage.querySelector('#inp-filter-files');
    const btnOpenPath = el.stage.querySelector('#btn-open-path');
    const wsListEl = el.stage.querySelector('#ov-ws-list');

    let allFiles = [];
    function renderRows(filterText = '') {
      if (!wsListEl) return;
      const q = filterText.trim().toLowerCase();
      const rows = q
        ? allFiles.filter((f) => f.name.toLowerCase().includes(q) || (f.relPath || '').toLowerCase().includes(q))
        : allFiles;
      if (rows.length === 0) {
        wsListEl.innerHTML = `<div style="text-align:center;padding:24px;color:var(--ov-muted);">当前工作区暂无匹配的 Office / PDF 文档，可直接拖入文件或从文件树点击打开。</div>`;
        return;
      }
      wsListEl.innerHTML = rows
        .map((f) => {
          const info = detectFamily(f.name);
          return `
            <div class="ov-file-row" data-path="${escapeHtml(f.path)}">
              <div style="display:flex;align-items:center;gap:8px;min-width:0;flex:1;">
                <span class="ov-badge ${info.badgeCls}">${info.badge}</span>
                <div style="min-width:0;flex:1;">
                  <div style="font-weight:500;color:var(--ov-fg);overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">${escapeHtml(f.name)}</div>
                  <div style="font-size:11px;color:var(--ov-muted);overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">${escapeHtml(f.relPath || f.path)}</div>
                </div>
              </div>
              <span style="font-size:11.5px;color:var(--ov-muted);flex-shrink:0;">${formatBytes(f.size)}</span>
            </div>
          `;
        })
        .join('');

      wsListEl.querySelectorAll('.ov-file-row').forEach((row) => {
        row.addEventListener('click', () => {
          const p = row.dataset.path;
          openTarget({ kind: 'path', path: p, name: p.split('/').pop() });
        });
      });
    }

    const tryOpenTypedPath = () => {
      const val = inpFilter?.value.trim() || '';
      if (val.startsWith('/') || val.startsWith('~/') || val.startsWith('file://')) {
        openTarget({ kind: 'path', path: val, name: val.split('/').pop() });
        return true;
      }
      return false;
    };

    inpFilter?.addEventListener('input', () => renderRows(inpFilter.value));
    inpFilter?.addEventListener('keydown', (e) => {
      if (e.key === 'Enter' && !tryOpenTypedPath() && allFiles.length > 0) {
        const firstRow = wsListEl?.querySelector('.ov-file-row');
        firstRow?.click();
      }
    });
    btnOpenPath?.addEventListener('click', () => {
      if (!tryOpenTypedPath()) showToast('请输入以 / 或 ~/ 开头的本地文件绝对路径');
    });

    if (adapter.listWorkspaceFiles) {
      try {
        allFiles = (await adapter.listWorkspaceFiles()) || [];
        renderRows(inpFilter?.value || '');
      } catch {
        renderRows('');
      }
    } else {
      renderRows('');
    }
  }

  // ==================== Event Bindings ====================
  el.btnBackBrowser.addEventListener('click', () => void showWorkspaceBrowser());
  el.btnForceReload?.addEventListener('click', () => {
    if (state.currentTarget) {
      void openTarget(state.currentTarget, {
        mode: state.activeMode,
        initialPage: state.currentPage,
        forceRefresh: true,
      });
    }
  });

  el.btnToggleRail.addEventListener('click', () => {
    state.showRail = !state.showRail;
    setHidden(el.rail, !state.showRail || state.totalPages <= 1);
    el.btnToggleRail.classList.toggle('ov-btn-active', state.showRail);
    if (state.renderKind === 'pdf' && (state.zoomMode === 'fit-width' || state.zoomMode === 'fit-page')) {
      void layoutPdfPages();
    }
  });

  el.selMode.addEventListener('change', () => {
    if (state.currentTarget) {
      void openTarget(state.currentTarget, { mode: el.selMode.value, initialPage: state.currentPage });
    }
  });

  el.btnPrev.addEventListener('click', () => scrollToPdfPage(state.currentPage - 1, true));
  el.btnNext.addEventListener('click', () => scrollToPdfPage(state.currentPage + 1, true));
  el.inpPage.addEventListener('change', () => scrollToPdfPage(Number(el.inpPage.value) || 1, true));

  el.selZoom.addEventListener('change', () => {
    state.zoomMode = el.selZoom.value;
    void layoutPdfPages().then(() => scrollToPdfPage(state.currentPage, false));
  });

  function stepZoom(delta) {
    if (state.renderKind !== 'pdf') return;
    const next = Math.min(3.5, Math.max(0.4, Math.round((state.zoomScale + delta) * 20) / 20));
    state.zoomMode = String(next);
    const opt = Array.from(el.selZoom.options).find((o) => Number(o.value) === next);
    if (opt) {
      el.selZoom.value = opt.value;
    }
    void layoutPdfPages().then(() => scrollToPdfPage(state.currentPage, false));
  }

  el.btnZoomOut.addEventListener('click', () => stepZoom(-0.2));
  el.btnZoomIn.addEventListener('click', () => stepZoom(0.2));

  el.stage.addEventListener(
    'wheel',
    (e) => {
      if ((e.ctrlKey || e.metaKey) && state.renderKind === 'pdf') {
        e.preventDefault();
        stepZoom(e.deltaY < 0 ? 0.15 : -0.15);
      }
    },
    { passive: false }
  );

  el.btnDarkPaper.addEventListener('click', () => {
    state.darkPaper = !state.darkPaper;
    el.stage.classList.toggle('dark-paper', state.darkPaper);
    el.btnDarkPaper.classList.toggle('ov-btn-active', state.darkPaper);
  });

  el.btnSearch.addEventListener('click', () => {
    state.showSearch = !state.showSearch;
    setHidden(el.searchBar, !state.showSearch);
    el.btnSearch.classList.toggle('ov-btn-active', state.showSearch);
    if (state.showSearch) el.inpSearch.focus();
  });

  el.btnSearchClose.addEventListener('click', () => {
    state.showSearch = false;
    setHidden(el.searchBar, true);
    el.btnSearch.classList.remove('ov-btn-active');
    void runDocumentSearch('');
  });

  el.inpSearch.addEventListener('keydown', (e) => {
    if (e.key === 'Enter') {
      e.preventDefault();
      state.activeMatchIdx = -1;
      void runDocumentSearch(el.inpSearch.value, e.shiftKey ? -1 : 1);
    } else if (e.key === 'Escape') {
      el.btnSearchClose.click();
    }
  });
  el.btnSearchNext.addEventListener('click', () => void runDocumentSearch(el.inpSearch.value, 1));
  el.btnSearchPrev.addEventListener('click', () => void runDocumentSearch(el.inpSearch.value, -1));

  window.addEventListener('keydown', (e) => {
    if ((e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 'f' && state.meta) {
      e.preventDefault();
      if (!state.showSearch) el.btnSearch.click();
      else el.inpSearch.select();
    }
  });

  el.btnQuote.addEventListener('click', async () => {
    if (!state.meta || !adapter.quoteToChat) return;
    const selText = (window.getSelection?.()?.toString() || '').trim() || state.selectedCellText;
    let text = selText;
    let pageLabel = '';
    if (state.renderKind === 'pdf') {
      pageLabel = `第 ${state.currentPage}/${state.totalPages} 页`;
      if (!text && state.pdfDoc) {
        try {
          const page = await state.pdfDoc.getPage(state.currentPage);
          const tc = await page.getTextContent();
          text = tc.items.map((it) => it.str || '').join(' ').trim().slice(0, 1200);
        } catch {}
      }
    } else if (state.renderKind === 'sheet') {
      pageLabel = `工作表 ${state.activeSheetName}`;
    }
    await adapter.quoteToChat({
      text: text || `请结合文档《${state.meta.name}》${pageLabel ? `（${pageLabel}）` : ''}进行分析`,
      pageLabel,
      fileName: state.meta.name,
      fileUri: state.meta.fileUri || state.meta.path || state.meta.name,
    });
    showToast(selText ? '已将选中内容附加到对话输入框' : '已将当前文档页引用到对话输入框');
  });

  el.btnQuicklook.addEventListener('click', () => {
    if (state.meta?.path) adapter.triggerSystemAction?.('quicklook', state.meta.path);
  });
  el.btnReveal.addEventListener('click', () => {
    if (state.meta?.path) adapter.triggerSystemAction?.('reveal', state.meta.path);
  });
  el.btnOpenExt.addEventListener('click', () => {
    if (state.meta?.path) adapter.triggerSystemAction?.('open', state.meta.path);
  });

  // Drag & drop local file support anywhere in the viewer
  function handleChosenFile(file) {
    if (!file) return;
    const reader = new FileReader();
    reader.onload = () => {
      const bytes = new Uint8Array(reader.result);
      void openTarget({
        kind: 'local-blob',
        name: file.name,
        size: file.size,
        bytes,
      });
    };
    reader.readAsArrayBuffer(file);
  }

  el.inpLocalFile.addEventListener('change', () => {
    const f = el.inpLocalFile.files?.[0];
    if (f) handleChosenFile(f);
    el.inpLocalFile.value = '';
  });

  rootEl.addEventListener('dragover', (e) => {
    e.preventDefault();
    rootEl.querySelector('#ov-dropzone')?.classList.add('dragover');
  });
  rootEl.addEventListener('dragleave', () => {
    rootEl.querySelector('#ov-dropzone')?.classList.remove('dragover');
  });
  rootEl.addEventListener('drop', (e) => {
    e.preventDefault();
    rootEl.querySelector('#ov-dropzone')?.classList.remove('dragover');
    const f = e.dataTransfer?.files?.[0];
    if (f) handleChosenFile(f);
  });

  return {
    openTarget,
    showWorkspaceBrowser,
    showToast,
  };
}

function escapeHtml(s) {
  return String(s ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}
