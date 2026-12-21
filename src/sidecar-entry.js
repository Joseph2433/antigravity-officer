import * as pdfjsWorker from 'pdfjs-dist/build/pdf.worker.mjs';
import { createOfficeViewer, detectFamily } from './viewer-core.js';

// Pre-populate pdfjsWorker so PDF.js works reliably even inside SafeContentFrame blob: origins
// where cross-origin Web Workers are restricted.
globalThis.pdfjsWorker = pdfjsWorker;

function getSidecarSearchParams() {
  const rawSearch =
    (typeof window.__ANTIGRAVITY_SIDECAR_SEARCH__ === 'string' &&
      window.__ANTIGRAVITY_SIDECAR_SEARCH__) ||
    window.location.search ||
    '';
  const normalized = rawSearch && !rawSearch.startsWith('?') ? `?${rawSearch}` : rawSearch;
  return new URLSearchParams(normalized);
}

function resolveUrl(relPath) {
  try {
    const base =
      typeof document.baseURI === 'string' && document.baseURI
        ? document.baseURI
        : window.location.href;
    return new URL(relPath, base).href;
  } catch {
    return relPath;
  }
}

async function apiFetchJson(path, options = {}) {
  const url = resolveUrl(path);
  const fetcher = window.sidecar?.fetch ? window.sidecar.fetch : fetch;
  const res = await fetcher(url, options);
  const data = await res.json().catch(() => ({}));
  if (!res.ok || data?.error) {
    throw new Error(data?.error || `HTTP ${res.status}`);
  }
  return data;
}

async function apiFetchBytes(path) {
  const url = resolveUrl(path);
  const res = await fetch(url);
  if (!res.ok) {
    let msg = `HTTP ${res.status}`;
    try {
      const errJson = await res.json();
      if (errJson?.error) msg = errJson.error;
    } catch {}
    throw new Error(msg);
  }
  const ab = await res.arrayBuffer();
  return {
    bytes: new Uint8Array(ab),
    converter: res.headers.get('X-Office-Converter') || '',
    cached: res.headers.get('X-Office-Cached') === 'true',
  };
}

function boot() {
  const rootEl = document.getElementById('app');
  const params = getSidecarSearchParams();
  const initialFile = params.get('file');
  const initialPage = Number(params.get('page')) || 1;

  const adapter = {
    pdfOptions: {
      cMapUrl: resolveUrl('/cmaps/'),
      standardFontDataUrl: resolveUrl('/standard_fonts/'),
    },
    canSystemAction: true,
    canQuoteToChat: Boolean(window.sidecar?.ui?.addArtifactComment),
    canBrowseWorkspace: !initialFile,

    async loadDocument({ target, mode, forceRefresh, onProgress }) {
      // Case 1: Drag-and-dropped local File blob
      if (target.kind === 'local-blob' && target.bytes) {
        const fam = detectFamily(target.name);
        if (fam.family === 'pdf') {
          return {
            renderKind: 'pdf',
            bytes: target.bytes,
            meta: { name: target.name, ext: fam.ext, size: target.size, activeMode: 'pdf', availableModes: [] },
          };
        }
        if (fam.ext === '.docx') {
          return {
            renderKind: 'docx-dom',
            bytes: target.bytes,
            meta: { name: target.name, ext: fam.ext, size: target.size, activeMode: 'docx-dom', availableModes: [] },
          };
        }
        if (fam.ext === '.pptx') {
          return {
            renderKind: 'pptx-dom',
            bytes: target.bytes,
            meta: { name: target.name, ext: fam.ext, size: target.size, activeMode: 'pptx-dom', availableModes: [] },
          };
        }
        if (fam.family === 'excel') {
          return {
            renderKind: 'sheet',
            bytes: target.bytes,
            meta: { name: target.name, ext: fam.ext, size: target.size, activeMode: 'sheet', availableModes: [] },
          };
        }
        throw new Error(`老版本二进制格式 (${fam.ext}) 请通过文件树或输入本地路径打开，以便调用本机高保真转换引擎。`);
      }

      // Case 2: Local filesystem path via Sidecar backend
      const fileParam = encodeURIComponent(target.path);
      const meta = await apiFetchJson(`/api/meta?file=${fileParam}`);
      const chosenMode =
        mode && meta.availableModes?.some((m) => m.id === mode) ? mode : meta.recommendedMode;

      if (chosenMode === 'pdf') {
        if (meta.family !== 'pdf') {
          onProgress?.(
            `正在通过 LibreOffice 转换 ${meta.name}...`,
            '高保真矢量 PDF 排版模式（转换结果自动缓存，二次打开秒开）'
          );
        }
        const forceQuery = forceRefresh ? '&force=1' : '';
        const { bytes, converter, cached } = await apiFetchBytes(
          `/api/render-pdf?file=${fileParam}${forceQuery}`
        );
        const converterLabel =
          meta.family === 'pdf'
            ? '原生 PDF'
            : cached
            ? '高保真缓存'
            : converter.includes('soffice')
            ? 'LibreOffice 高保真'
            : '';
        return {
          renderKind: 'pdf',
          bytes,
          meta: { ...meta, activeMode: 'pdf', converterLabel },
        };
      }

      if (chosenMode === 'docx-dom') {
        const endpoint = meta.legacy ? `/api/render-docx?file=${fileParam}` : `/api/raw?file=${fileParam}`;
        const { bytes } = await apiFetchBytes(endpoint);
        return {
          renderKind: 'docx-dom',
          bytes,
          meta: {
            ...meta,
            activeMode: 'docx-dom',
            converterLabel: meta.legacy ? 'textutil 转换' : '极速分页',
          },
        };
      }

      if (chosenMode === 'pptx-dom') {
        const { bytes } = await apiFetchBytes(`/api/raw?file=${fileParam}`);
        return {
          renderKind: 'pptx-dom',
          bytes,
          meta: { ...meta, activeMode: 'pptx-dom', converterLabel: '前端幻灯片' },
        };
      }

      if (chosenMode === 'sheet') {
        const { bytes } = await apiFetchBytes(`/api/raw?file=${fileParam}`);
        return {
          renderKind: 'sheet',
          bytes,
          meta: { ...meta, activeMode: 'sheet', converterLabel: '交互表格' },
        };
      }

      if (chosenMode === 'ql-png') {
        return {
          renderKind: 'image',
          imageUrl: resolveUrl(`/api/render-ql-png?file=${fileParam}`),
          meta: { ...meta, activeMode: 'ql-png', converterLabel: 'QuickLook 预览' },
        };
      }

      throw new Error(`不支持的渲染模式: ${chosenMode}`);
    },

    async listWorkspaceFiles() {
      let uris = [];
      if (window.sidecar?.getWorkspaceUris) {
        try {
          uris = await Promise.race([
            window.sidecar.getWorkspaceUris(),
            new Promise((r) => setTimeout(() => r([]), 1200)),
          ]);
        } catch {
          uris = [];
        }
      }
      const res = await apiFetchJson('/api/workspace-files', {
        method: 'POST',
        body: JSON.stringify({ workspaceUris: uris }),
      });
      return res.files || [];
    },

    async triggerSystemAction(action, filePath) {
      await apiFetchJson('/api/system-action', {
        method: 'POST',
        body: JSON.stringify({ action, file: filePath }),
      });
    },

    async quoteToChat({ text, pageLabel, fileName, fileUri }) {
      if (window.sidecar?.ui?.addArtifactComment) {
        window.sidecar.ui.addArtifactComment({
          id: `office-quote-${Date.now()}`,
          uri: fileUri,
          pageTitle: `${fileName}${pageLabel ? ` (${pageLabel})` : ''}`,
          selection: text.slice(0, 2000),
          comment: `引用自《${fileName}》${pageLabel ? ` ${pageLabel}` : ''}`,
        });
      }
    },

    setTabTitle(title) {
      // Only override tab title when launched as standalone aux_pane, not file-tab which already displays filename
      if (!initialFile && window.sidecar?.ui?.setTabTitle) {
        window.sidecar.ui.setTabTitle(title ? `Office: ${title}` : 'Office Preview');
      }
    },
  };

  const viewer = createOfficeViewer(rootEl, adapter);

  if (initialFile) {
    const cleanName = initialFile.split('/').pop() || initialFile;
    void viewer.openTarget({ kind: 'path', path: initialFile, name: cleanName }, { initialPage });
  } else {
    void viewer.showWorkspaceBrowser();
    if (window.sidecar?.onWorkspaceChange) {
      window.sidecar.onWorkspaceChange(() => {
        if (!initialFile) void viewer.showWorkspaceBrowser();
      });
    }
  }
}

if (document.readyState === 'loading') {
  document.addEventListener('DOMContentLoaded', boot);
} else {
  boot();
}
