import * as pdfjsWorker from 'pdfjs-dist/build/pdf.worker.mjs';
import { App, applyDocumentTheme, applyHostStyleVariables } from '@modelcontextprotocol/ext-apps';
import { createOfficeViewer, detectFamily } from './viewer-core.js';

// Run PDF.js worker logic in-thread so strict `default-src 'none'` MCP App CSP
// never blocks `new Worker(...)` or external script fetches.
globalThis.pdfjsWorker = pdfjsWorker;

function base64ToUint8Array(b64) {
  const clean = b64.includes(',') ? b64.split(',').pop() : b64;
  const bin = atob(clean);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) {
    out[i] = bin.charCodeAt(i);
  }
  return out;
}

function uint8ArrayToBase64(bytes) {
  let binary = '';
  const chunkSize = 0x8000;
  for (let i = 0; i < bytes.length; i += chunkSize) {
    binary += String.fromCharCode(...bytes.subarray(i, i + chunkSize));
  }
  return btoa(binary);
}

const CHUNK_BYTES = 512 * 1024; // 512 KiB chunks keep every CallToolResult well under 1 MiB

async function bootMcpApp() {
  const rootEl = document.getElementById('app');
  const app = new App({ name: 'Office & PDF Preview', version: '1.0.0' }, {}, { autoResize: false });

  let pendingInputArgs = null;
  let pendingToolResult = null;
  let connected = false;
  let viewer = null;

  async function callAppJsonTool(name, args) {
    const res = await app.callServerTool({ name, arguments: args });
    if (res?.isError) {
      const msg = res?.content?.find((c) => c.type === 'text')?.text || `${name} 调用失败`;
      throw new Error(msg);
    }
    if (res?.structuredContent) return res.structuredContent;
    const txt = res?.content?.find((c) => c.type === 'text')?.text;
    return txt ? JSON.parse(txt) : {};
  }

  async function readCacheFileInChunks(cacheKey, totalSize, onProgress, label = '') {
    const out = new Uint8Array(totalSize);
    let offset = 0;
    while (offset < totalSize) {
      const len = Math.min(CHUNK_BYTES, totalSize - offset);
      if (totalSize > CHUNK_BYTES * 2) {
        const pct = Math.round((offset / totalSize) * 100);
        onProgress?.(`正在传输高保真渲染数据 (${pct}%)...`, label);
      }
      const chunkRes = await callAppJsonTool('app_read_cache_chunk', {
        cacheKey,
        offset,
        length: len,
      });
      const chunkBytes = base64ToUint8Array(chunkRes.base64Chunk || '');
      out.set(chunkBytes, offset);
      if (chunkBytes.length === 0) break;
      offset += chunkBytes.length;
    }
    return out;
  }

  async function readLocalPathOrConvert(filePath, targetFormat, onProgress) {
    const prep = await callAppJsonTool('app_prepare_local_file', {
      filePath,
      targetFormat, // 'raw' | 'pdf' | 'docx'
    });
    const bytes = await readCacheFileInChunks(
      prep.readToken,
      prep.size,
      onProgress,
      prep.converterLabel || ''
    );
    return { bytes, prep };
  }

  async function convertBlobViaLocalServer(rawBytes, fileName, targetFormat, onProgress) {
    // Upload in chunks if > 512 KB so request stays compact
    const uploadId = `up-${Date.now()}-${Math.random().toString(36).slice(2, 8)}`;
    for (let offset = 0; offset < rawBytes.length; offset += CHUNK_BYTES) {
      const slice = rawBytes.subarray(offset, Math.min(rawBytes.length, offset + CHUNK_BYTES));
      const isLast = offset + slice.length >= rawBytes.length;
      const pct = Math.round(((offset + slice.length) / rawBytes.length) * 100);
      onProgress?.(
        isLast ? `正在通过无头 LibreOffice 转换 ${fileName}...` : `正在发送文档数据 (${pct}%)...`,
        '远端/沙盒文件由本机高保真引擎接力渲染'
      );
      const res = await callAppJsonTool('app_convert_blob_chunk', {
        uploadId,
        fileName,
        base64Chunk: uint8ArrayToBase64(slice),
        isLast,
        targetFormat,
      });
      if (isLast) {
        const outBytes = await readCacheFileInChunks(res.cacheKey, res.size, onProgress, 'LibreOffice 高保真');
        return { bytes: outBytes, converterLabel: res.converterLabel || 'LibreOffice 高保真' };
      }
    }
    throw new Error('空文件无法转换');
  }

  function buildModesForFamily(fam, sofficeAvailable = true) {
    if (fam.family === 'pdf') return [{ id: 'pdf', label: 'PDF 原生渲染' }];
    if (fam.family === 'ppt') {
      const modes = [];
      if (sofficeAvailable) modes.push({ id: 'pdf', label: '高保真排版 (PDF)' });
      if (fam.ext === '.pptx') modes.push({ id: 'pptx-dom', label: '极速前端幻灯片' });
      return modes;
    }
    if (fam.family === 'word') {
      if (fam.legacy) {
        return [
          ...(sofficeAvailable ? [{ id: 'pdf', label: '高保真排版 (PDF)' }] : []),
          { id: 'docx-dom', label: '极速分页视图' },
        ];
      }
      return [
        { id: 'docx-dom', label: '极速分页视图' },
        ...(sofficeAvailable ? [{ id: 'pdf', label: '高保真排版 (PDF)' }] : []),
      ];
    }
    if (fam.family === 'excel') {
      return [
        { id: 'sheet', label: '交互电子表格' },
        ...(sofficeAvailable && fam.ext !== '.csv' && fam.ext !== '.tsv'
          ? [{ id: 'pdf', label: '打印排版 (PDF)' }]
          : []),
      ];
    }
    return [{ id: 'pdf', label: '高保真 PDF' }];
  }

  const cmapCache = new Map();
  const fontCache = new Map();

  class McpCMapReaderFactory {
    async fetch({ name }) {
      if (cmapCache.has(name)) {
        return { cMapData: cmapCache.get(name).slice(), isCompressed: true };
      }
      const res = await callAppJsonTool('app_read_pdf_asset', { kind: 'cmap', name });
      const bytes = base64ToUint8Array(res.base64Data || '');
      cmapCache.set(name, bytes);
      return { cMapData: bytes.slice(), isCompressed: true };
    }
  }

  class McpStandardFontDataFactory {
    async fetch({ filename }) {
      if (fontCache.has(filename)) {
        return fontCache.get(filename).slice();
      }
      const res = await callAppJsonTool('app_read_pdf_asset', { kind: 'font', name: filename });
      const bytes = base64ToUint8Array(res.base64Data || '');
      fontCache.set(filename, bytes);
      return bytes.slice();
    }
  }

  const adapter = {
    pdfOptions: {
      CMapReaderFactory: McpCMapReaderFactory,
      StandardFontDataFactory: McpStandardFontDataFactory,
    },
    canSystemAction: false,
    canQuoteToChat: false,
    canBrowseWorkspace: true,

    async loadDocument({ target, mode, onProgress }) {
      const fam = detectFamily(target.name || target.path || '');

      // Case A: Host `file` entrypoint (`antigravity-file://<uuid>/<name>`) — works in Remote SSH too!
      if (target.kind === 'mcp-file' && target.resourceUri) {
        onProgress?.(`正在读取 ${target.name}...`, '');
        const resourceRes = await app.readServerResource({ uri: target.resourceUri });
        const blobB64 = resourceRes?.contents?.[0]?.blob;
        if (!blobB64) {
          throw new Error('宿主未返回有效的文件二进制数据 (可能超过 10 MiB 上限)');
        }
        const rawBytes = base64ToUint8Array(blobB64);
        const availableModes = buildModesForFamily(fam, true);
        const chosenMode =
          mode && availableModes.some((m) => m.id === mode) ? mode : availableModes[0]?.id || 'pdf';

        if (chosenMode === 'pdf') {
          if (fam.family === 'pdf') {
            return {
              renderKind: 'pdf',
              bytes: rawBytes,
              meta: {
                name: target.name,
                ext: fam.ext,
                size: rawBytes.length,
                fileUri: target.resourceUri,
                activeMode: 'pdf',
                availableModes,
                converterLabel: '原生 PDF',
              },
            };
          }
          const converted = await convertBlobViaLocalServer(rawBytes, target.name, 'pdf', onProgress);
          return {
            renderKind: 'pdf',
            bytes: converted.bytes,
            meta: {
              name: target.name,
              ext: fam.ext,
              size: rawBytes.length,
              fileUri: target.resourceUri,
              activeMode: 'pdf',
              availableModes,
              converterLabel: converted.converterLabel,
            },
          };
        }

        if (chosenMode === 'docx-dom') {
          let docxBytes = rawBytes;
          let converterLabel = '极速分页';
          if (fam.legacy) {
            const converted = await convertBlobViaLocalServer(rawBytes, target.name, 'docx', onProgress);
            docxBytes = converted.bytes;
            converterLabel = 'textutil 转换';
          }
          return {
            renderKind: 'docx-dom',
            bytes: docxBytes,
            meta: {
              name: target.name,
              ext: fam.ext,
              size: rawBytes.length,
              fileUri: target.resourceUri,
              activeMode: 'docx-dom',
              availableModes,
              converterLabel,
            },
          };
        }

        if (chosenMode === 'pptx-dom') {
          return {
            renderKind: 'pptx-dom',
            bytes: rawBytes,
            meta: {
              name: target.name,
              ext: fam.ext,
              size: rawBytes.length,
              fileUri: target.resourceUri,
              activeMode: 'pptx-dom',
              availableModes,
              converterLabel: '前端幻灯片',
            },
          };
        }

        if (chosenMode === 'sheet') {
          return {
            renderKind: 'sheet',
            bytes: rawBytes,
            meta: {
              name: target.name,
              ext: fam.ext,
              size: rawBytes.length,
              fileUri: target.resourceUri,
              activeMode: 'sheet',
              availableModes,
              converterLabel: '交互表格',
            },
          };
        }
      }

      // Case B: Drag-and-dropped local File blob
      if (target.kind === 'local-blob' && target.bytes) {
        const availableModes = buildModesForFamily(fam, true);
        const chosenMode =
          mode && availableModes.some((m) => m.id === mode) ? mode : availableModes[0]?.id || 'pdf';
        if (chosenMode === 'pdf' && fam.family !== 'pdf') {
          const converted = await convertBlobViaLocalServer(target.bytes, target.name, 'pdf', onProgress);
          return {
            renderKind: 'pdf',
            bytes: converted.bytes,
            meta: {
              name: target.name,
              ext: fam.ext,
              size: target.bytes.length,
              activeMode: 'pdf',
              availableModes,
              converterLabel: converted.converterLabel,
            },
          };
        }
        if (chosenMode === 'docx-dom' && fam.legacy) {
          const converted = await convertBlobViaLocalServer(target.bytes, target.name, 'docx', onProgress);
          return {
            renderKind: 'docx-dom',
            bytes: converted.bytes,
            meta: {
              name: target.name,
              ext: fam.ext,
              size: target.bytes.length,
              activeMode: 'docx-dom',
              availableModes,
              converterLabel: 'textutil 转换',
            },
          };
        }
        return {
          renderKind: chosenMode,
          bytes: target.bytes,
          meta: {
            name: target.name,
            ext: fam.ext,
            size: target.bytes.length,
            activeMode: chosenMode,
            availableModes,
          },
        };
      }

      // Case C: Local filesystem path via MCP server chunked reader (no 10 MiB limit!)
      if (target.kind === 'path' && target.path) {
        adapter.canSystemAction = true;
        const availableModes = buildModesForFamily(fam, true);
        const chosenMode =
          mode && availableModes.some((m) => m.id === mode) ? mode : availableModes[0]?.id || 'pdf';
        const targetFormat =
          chosenMode === 'pdf'
            ? 'pdf'
            : chosenMode === 'docx-dom' && fam.legacy
            ? 'docx'
            : 'raw';
        onProgress?.(`正在加载 ${target.name || target.path}...`, '');
        const { bytes, prep } = await readLocalPathOrConvert(target.path, targetFormat, onProgress);
        return {
          renderKind: chosenMode,
          bytes,
          meta: {
            name: prep.name || target.name,
            ext: prep.ext || fam.ext,
            size: prep.originalSize || bytes.length,
            path: prep.path || target.path,
            fileUri: prep.fileUri,
            activeMode: chosenMode,
            availableModes,
            converterLabel: prep.converterLabel,
          },
        };
      }

      throw new Error('缺少可打开的文件参数');
    },

    async listWorkspaceFiles() {
      const res = await callAppJsonTool('app_list_workspace_docs', {});
      return res.files || [];
    },

    async triggerSystemAction(action, filePath) {
      await callAppJsonTool('app_system_action', { action, filePath });
    },

    async quoteToChat({ text, pageLabel, fileName }) {
      const caps = app.getHostCapabilities();
      if (caps?.updateModelContext) {
        await app.updateModelContext({
          content: [
            {
              type: 'text',
              text: `[引用文档: ${fileName}${pageLabel ? ` (${pageLabel})` : ''}]\n${text}`,
              _meta: {
                'com.google.antigravity/ui': {
                  label: `${fileName}${pageLabel ? ` · ${pageLabel}` : ''}`,
                },
              },
            },
          ],
        });
      }
    },
  };

  function routeFromPayload(args, structured) {
    if (!viewer) return;
    const fileObj = args?.file || structured?.file;
    if (fileObj?.resourceUri) {
      adapter.canBrowseWorkspace = false;
      void viewer.openTarget({
        kind: 'mcp-file',
        name: fileObj.name || 'document',
        resourceUri: fileObj.resourceUri,
      });
      return;
    }
    const fp = structured?.filePath || args?.filePath;
    if (fp) {
      const page = Number(structured?.page || args?.page) || 1;
      const mode = structured?.mode && structured.mode !== 'auto' ? structured.mode : undefined;
      void viewer.openTarget(
        { kind: 'path', path: fp, name: structured?.fileName || fp.split('/').pop() },
        { mode, initialPage: page }
      );
      return;
    }
    void viewer.showWorkspaceBrowser();
  }

  // Register handlers BEFORE connect() so no initial notification is missed
  app.ontoolinput = (params) => {
    pendingInputArgs = params?.arguments || {};
  };

  app.ontoolresult = (result) => {
    pendingToolResult = result?.structuredContent || {};
    if (connected) {
      routeFromPayload(pendingInputArgs, pendingToolResult);
    }
  };

  app.onhostcontextchanged = (ctx) => {
    if (ctx?.theme) applyDocumentTheme(ctx.theme);
    if (ctx?.styles?.variables) applyHostStyleVariables(ctx.styles.variables);
  };

  await app.connect();
  connected = true;

  const ctx = app.getHostContext();
  if (ctx?.theme) applyDocumentTheme(ctx.theme);
  if (ctx?.styles?.variables) applyHostStyleVariables(ctx.styles.variables);

  const caps = app.getHostCapabilities();
  adapter.canQuoteToChat = Boolean(caps?.updateModelContext);

  // Report sensible inline height (ignored in side pane / file / global views)
  try {
    await app.sendSizeChanged({ width: Math.max(480, window.innerWidth || 680), height: 620 });
  } catch {}

  viewer = createOfficeViewer(rootEl, adapter);
  if (pendingInputArgs || pendingToolResult) {
    routeFromPayload(pendingInputArgs, pendingToolResult);
  } else {
    void viewer.showWorkspaceBrowser();
  }
}

if (document.readyState === 'loading') {
  document.addEventListener('DOMContentLoaded', () => void bootMcpApp());
} else {
  void bootMcpApp();
}
