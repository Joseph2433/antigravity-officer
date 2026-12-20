import { closeSync, existsSync, openSync, readFileSync, readSync, statSync } from 'node:fs';
import { homedir } from 'node:os';
import { basename, dirname, extname, isAbsolute, join, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { Server } from '@modelcontextprotocol/sdk/server/index.js';
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import {
  CallToolRequestSchema,
  ListResourcesRequestSchema,
  ListToolsRequestSchema,
  ReadResourceRequestSchema,
} from '@modelcontextprotocol/sdk/types.js';
import {
  CLAIMED_EXTENSIONS,
  classifyExtension,
  convertBuffer,
  convertDocToDocx,
  convertToPdf,
  detectCapabilities,
  getDefaultCacheDir,
  listWorkspaceOfficeFiles,
  normalizeFileUriOrPath,
  triggerSystemAction,
} from '../lib/converter.mjs';

const __dirname = dirname(fileURLToPath(import.meta.url));
// Supports running either from `mcp/server.mjs` (dev) or bundled `mcp/dist/server.mjs` (installed)
const PLUGIN_ROOT =
  basename(__dirname) === 'dist' ? resolve(__dirname, '..', '..') : resolve(__dirname, '..');
const VIEWER_HTML_PATH =
  basename(__dirname) === 'dist'
    ? join(__dirname, 'viewer.html')
    : join(__dirname, 'dist', 'viewer.html');
const VENDOR_PDFJS = join(PLUGIN_ROOT, 'vendor', 'pdfjs');
const PDFJS_DIR = existsSync(VENDOR_PDFJS)
  ? VENDOR_PDFJS
  : join(PLUGIN_ROOT, 'node_modules', 'pdfjs-dist');
const UI_RESOURCE_URI = 'ui://office-preview/viewer.html';

const dataDirArg = process.argv.find((a) => a.startsWith('--data-dir='));
const customDataDir = dataDirArg ? dataDirArg.slice('--data-dir='.length).trim() : '';
const CACHE_DIR = getDefaultCacheDir(customDataDir ? join(customDataDir, 'cache') : undefined);

// Maps opaque read tokens to validated local file paths for chunked reading
const readTokenPaths = new Map();
// Maps uploadId -> Array<Buffer> for chunked blob uploads from Remote SSH `antigravity-file://`
const pendingUploads = new Map();

function registerReadToken(absPath) {
  const token = `tok-${Date.now()}-${Math.random().toString(36).slice(2, 10)}`;
  readTokenPaths.set(token, absPath);
  if (readTokenPaths.size > 256) {
    const oldest = readTokenPaths.keys().next().value;
    readTokenPaths.delete(oldest);
  }
  return token;
}

function readSliceBase64(absPath, offset = 0, length = 524288) {
  const st = statSync(absPath);
  const safeOffset = Math.max(0, Math.min(Number(offset) || 0, st.size));
  const safeLen = Math.max(0, Math.min(Number(length) || 524288, st.size - safeOffset));
  if (safeLen === 0) return { base64Chunk: '', bytesRead: 0, totalSize: st.size };
  const fd = openSync(absPath, 'r');
  try {
    const buf = Buffer.allocUnsafe(safeLen);
    const bytesRead = readSync(fd, buf, 0, safeLen, safeOffset);
    return {
      base64Chunk: buf.subarray(0, bytesRead).toString('base64'),
      bytesRead,
      totalSize: st.size,
    };
  } finally {
    closeSync(fd);
  }
}

function jsonToolResponse(textSummary, structuredContent) {
  return {
    content: [{ type: 'text', text: textSummary }],
    structuredContent,
  };
}

const APP_ONLY_META = {
  ui: {
    visibility: ['app'],
  },
};

const server = new Server(
  {
    name: 'office-preview-viewer',
    version: '1.0.0',
  },
  {
    capabilities: {
      tools: {},
      resources: {},
    },
  }
);

server.setRequestHandler(ListResourcesRequestSchema, async () => {
  return {
    resources: [
      {
        uri: UI_RESOURCE_URI,
        name: 'Office & PDF Preview App',
        description: 'Interactive high-fidelity viewer for PDF, Word, PowerPoint, and Excel files.',
        mimeType: 'text/html;profile=mcp-app',
        _meta: {
          ui: {
            prefersBorder: false,
          },
        },
      },
    ],
  };
});

server.setRequestHandler(ReadResourceRequestSchema, async (req) => {
  const uri = req.params?.uri;
  if (uri !== UI_RESOURCE_URI) {
    throw new Error(`Unknown resource URI: ${uri}`);
  }
  const html = readFileSync(VIEWER_HTML_PATH, 'utf-8');
  return {
    contents: [
      {
        uri: UI_RESOURCE_URI,
        mimeType: 'text/html;profile=mcp-app',
        text: html,
        _meta: {
          ui: {
            prefersBorder: false,
          },
        },
      },
    ],
  };
});

server.setRequestHandler(ListToolsRequestSchema, async () => {
  return {
    tools: [
      {
        name: 'office_file_viewer',
        title: 'Office & PDF File Viewer',
        description:
          'Host-invoked custom file viewer for PDF (.pdf), Word (.doc/.docx), PowerPoint (.ppt/.pptx), and Excel (.xls/.xlsx).',
        inputSchema: {
          type: 'object',
          properties: {
            file: {
              type: 'object',
              properties: {
                name: { type: 'string' },
                resourceUri: { type: 'string' },
              },
            },
          },
        },
        _meta: {
          ui: {
            resourceUri: UI_RESOURCE_URI,
          },
          'com.google.antigravity/ui': {
            entrypoints: [
              {
                type: 'file',
                title: 'Office & PDF Preview',
                extensions: CLAIMED_EXTENSIONS,
              },
            ],
          },
        },
      },
      {
        name: 'preview_office_document',
        title: 'Office Preview',
        description:
          'Open and preview a local PDF, Word (.doc/.docx), PowerPoint (.ppt/.pptx), or Excel (.xls/.xlsx/.csv) file in the Antigravity side panel, or open the workspace Office document browser when called without arguments.',
        inputSchema: {
          type: 'object',
          properties: {
            filePath: {
              type: 'string',
              description: 'Optional absolute path or file:// URI of the document to preview.',
            },
            page: {
              type: 'number',
              description: 'Optional 1-based page or slide number to jump to.',
            },
            mode: {
              type: 'string',
              enum: ['auto', 'pdf', 'docx-dom', 'pptx-dom', 'sheet'],
              description: 'Optional rendering mode override (default: auto).',
            },
          },
        },
        _meta: {
          ui: {
            resourceUri: UI_RESOURCE_URI,
            visibility: ['model', 'app'],
          },
          'com.google.antigravity/ui': {
            entrypoints: [
              {
                type: 'aux_pane',
                title: 'Office Preview',
                hideFloatingComposer: true,
              },
              {
                type: 'global',
                title: 'Office Preview',
              },
            ],
          },
        },
      },
      {
        name: 'preview_office_inline',
        title: 'Inline Office & PDF Preview',
        description:
          'Render an interactive PDF, Word, PowerPoint, or Excel preview card directly inline inside the chat stream.',
        inputSchema: {
          type: 'object',
          properties: {
            filePath: {
              type: 'string',
              description: 'Absolute path or file:// URI of the document to preview inline.',
            },
            page: {
              type: 'number',
              description: 'Optional 1-based page or slide number.',
            },
          },
          required: ['filePath'],
        },
        _meta: {
          ui: {
            resourceUri: UI_RESOURCE_URI,
            visibility: ['model', 'app'],
          },
        },
      },
      {
        name: 'app_prepare_local_file',
        description: 'App-only helper to validate/convert a local file and obtain a chunked read token.',
        inputSchema: {
          type: 'object',
          properties: {
            filePath: { type: 'string' },
            targetFormat: { type: 'string', enum: ['raw', 'pdf', 'docx'] },
          },
          required: ['filePath'],
        },
        _meta: APP_ONLY_META,
      },
      {
        name: 'app_read_cache_chunk',
        description: 'App-only helper to read a byte slice of a prepared local or cached file.',
        inputSchema: {
          type: 'object',
          properties: {
            cacheKey: { type: 'string' },
            offset: { type: 'number' },
            length: { type: 'number' },
          },
          required: ['cacheKey'],
        },
        _meta: APP_ONLY_META,
      },
      {
        name: 'app_convert_blob_chunk',
        description: 'App-only helper to upload and convert an antigravity-file:// Office blob via headless LibreOffice or textutil.',
        inputSchema: {
          type: 'object',
          properties: {
            uploadId: { type: 'string' },
            fileName: { type: 'string' },
            base64Chunk: { type: 'string' },
            isLast: { type: 'boolean' },
            targetFormat: { type: 'string', enum: ['pdf', 'docx'] },
          },
          required: ['uploadId', 'fileName', 'base64Chunk', 'isLast'],
        },
        _meta: APP_ONLY_META,
      },
      {
        name: 'app_read_pdf_asset',
        description: 'App-only helper to read PDF.js CJK CMap (.bcmap) and standard font files.',
        inputSchema: {
          type: 'object',
          properties: {
            kind: { type: 'string', enum: ['cmap', 'font'] },
            name: { type: 'string' },
          },
          required: ['kind', 'name'],
        },
        _meta: APP_ONLY_META,
      },
      {
        name: 'app_list_workspace_docs',
        description: 'App-only helper to list Office and PDF files in workspace or recent folders.',
        inputSchema: {
          type: 'object',
          properties: {
            roots: {
              type: 'array',
              items: { type: 'string' },
            },
          },
        },
        _meta: APP_ONLY_META,
      },
      {
        name: 'app_system_action',
        description: 'App-only helper to trigger macOS QuickLook, Reveal in Finder, or Open in Default App.',
        inputSchema: {
          type: 'object',
          properties: {
            action: { type: 'string', enum: ['quicklook', 'reveal', 'open'] },
            filePath: { type: 'string' },
          },
          required: ['action', 'filePath'],
        },
        _meta: APP_ONLY_META,
      },
    ],
  };
});

server.setRequestHandler(CallToolRequestSchema, async (req) => {
  const name = req.params?.name;
  const args = req.params?.arguments || {};

  try {
    if (name === 'office_file_viewer') {
      const file = args.file || {};
      return jsonToolResponse(
        `Opened custom file viewer for ${file.name || 'document'}.`,
        { file }
      );
    }

    if (name === 'preview_office_document' || name === 'preview_office_inline') {
      const rawPath = normalizeFileUriOrPath(args.filePath || '');
      if (!rawPath) {
        const caps = detectCapabilities();
        return jsonToolResponse(
          `Opened Office & PDF Preview browser (LibreOffice headless: ${caps.sofficeAvailable ? 'ready' : 'unavailable'}).`,
          { mode: 'browser', capabilities: caps }
        );
      }
      const absPath = isAbsolute(rawPath) ? resolve(rawPath) : resolve(process.cwd(), rawPath);
      if (!existsSync(absPath)) {
        throw new Error(`文件不存在: ${absPath}`);
      }
      const st = statSync(absPath);
      const info = classifyExtension(absPath);
      const fileName = basename(absPath);
      return jsonToolResponse(
        `已在 Office Preview 面板打开《${fileName}》（类型: ${info.label}, 大小: ${st.size} 字节${args.page ? `, 跳转第 ${args.page} 页` : ''}）。`,
        {
          filePath: absPath,
          fileName,
          ext: info.ext,
          family: info.family,
          size: st.size,
          page: args.page || 1,
          mode: args.mode || 'auto',
        }
      );
    }

    if (name === 'app_prepare_local_file') {
      const rawPath = normalizeFileUriOrPath(args.filePath || '');
      const absPath = isAbsolute(rawPath) ? resolve(rawPath) : resolve(process.cwd(), rawPath);
      if (!existsSync(absPath) || !statSync(absPath).isFile()) {
        throw new Error(`文件不存在或不可读: ${absPath}`);
      }
      const origStat = statSync(absPath);
      const info = classifyExtension(absPath);
      const targetFormat = args.targetFormat || 'raw';

      let targetPath = absPath;
      let converterLabel = '';
      if (targetFormat === 'pdf' && info.ext !== '.pdf') {
        const res = await convertToPdf(absPath, { cacheDir: CACHE_DIR });
        targetPath = res.pdfPath;
        converterLabel = res.cached ? '高保真缓存' : 'LibreOffice 高保真';
      } else if (targetFormat === 'docx' && info.ext !== '.docx') {
        const res = await convertDocToDocx(absPath, { cacheDir: CACHE_DIR });
        targetPath = res.docxPath;
        converterLabel = 'textutil 转换';
      } else if (info.ext === '.pdf') {
        converterLabel = '原生 PDF';
      }

      const outStat = statSync(targetPath);
      const readToken = registerReadToken(targetPath);
      return jsonToolResponse('ok', {
        readToken,
        size: outStat.size,
        originalSize: origStat.size,
        name: basename(absPath),
        ext: info.ext,
        path: absPath,
        fileUri: pathToFileURL(absPath).href,
        converterLabel,
      });
    }

    if (name === 'app_read_cache_chunk') {
      const key = String(args.cacheKey || '');
      let targetPath = readTokenPaths.get(key);
      if (!targetPath) {
        const safeBase = basename(key);
        const candidate = join(CACHE_DIR, safeBase);
        if (existsSync(candidate)) {
          targetPath = candidate;
        }
      }
      if (!targetPath || !existsSync(targetPath)) {
        throw new Error(`读取令牌或缓存已过期: ${key}`);
      }
      const slice = readSliceBase64(targetPath, args.offset, args.length);
      return jsonToolResponse('chunk', slice);
    }

    if (name === 'app_convert_blob_chunk') {
      const uploadId = String(args.uploadId || '');
      if (!uploadId) throw new Error('缺少 uploadId');
      const chunkBuf = Buffer.from(String(args.base64Chunk || ''), 'base64');
      let list = pendingUploads.get(uploadId);
      if (!list) {
        list = [];
        pendingUploads.set(uploadId, list);
      }
      list.push(chunkBuf);

      if (!args.isLast) {
        return jsonToolResponse('uploaded_part', { ok: true, complete: false });
      }

      pendingUploads.delete(uploadId);
      const fullBuf = Buffer.concat(list);
      const target = args.targetFormat === 'docx' ? 'docx' : 'pdf';
      const converted = await convertBuffer(fullBuf, {
        fileName: args.fileName || 'document.bin',
        target,
        cacheDir: CACHE_DIR,
      });
      return jsonToolResponse('converted', {
        ok: true,
        complete: true,
        cacheKey: converted.cacheKey,
        size: converted.size,
        converterLabel:
          target === 'docx'
            ? 'textutil 转换'
            : converted.cached
            ? '高保真缓存'
            : 'LibreOffice 高保真',
      });
    }

    if (name === 'app_read_pdf_asset') {
      const safeName = basename(String(args.name || ''));
      if (!safeName) throw new Error('缺少资源名称');
      let assetPath;
      if (args.kind === 'cmap') {
        const fname = safeName.endsWith('.bcmap') ? safeName : `${safeName}.bcmap`;
        assetPath = join(PDFJS_DIR, 'cmaps', fname);
      } else {
        assetPath = join(PDFJS_DIR, 'standard_fonts', safeName);
      }
      if (!existsSync(assetPath)) {
        throw new Error(`PDF 字体/CMap 资源不存在: ${safeName}`);
      }
      const b64 = readFileSync(assetPath).toString('base64');
      return jsonToolResponse('asset', { base64Data: b64 });
    }

    if (name === 'app_list_workspace_docs') {
      const roots =
        Array.isArray(args.roots) && args.roots.length > 0
          ? args.roots
          : [process.cwd(), join(homedir(), 'Desktop'), join(homedir(), 'Downloads')];
      const files = listWorkspaceOfficeFiles(roots, { maxFiles: 120, maxDepth: 4 });
      return jsonToolResponse('files', { files });
    }

    if (name === 'app_system_action') {
      const res = triggerSystemAction(args.action, normalizeFileUriOrPath(args.filePath));
      return jsonToolResponse('ok', res);
    }

    throw new Error(`Unknown tool: ${name}`);
  } catch (err) {
    return {
      isError: true,
      content: [{ type: 'text', text: err?.message || String(err) }],
    };
  }
});

const transport = new StdioServerTransport();
await server.connect(transport);
