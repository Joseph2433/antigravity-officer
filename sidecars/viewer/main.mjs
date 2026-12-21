import { existsSync, readFileSync, readdirSync, statSync } from 'node:fs';
import { dirname, extname, isAbsolute, join, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { SidecarApp, Response } from 'sidecar_sdk';
import {
  classifyExtension,
  convertDocToDocx,
  convertToPdf,
  detectCapabilities,
  generateQuickLookPreviewPng,
  getDefaultCacheDir,
  listWorkspaceOfficeFiles,
  normalizeFileUriOrPath,
  triggerSystemAction,
} from '../../lib/converter.mjs';

const __dirname = dirname(fileURLToPath(import.meta.url));
const PLUGIN_ROOT = resolve(__dirname, '..', '..');
const PUBLIC_DIR = join(__dirname, 'public');
const VENDOR_PDFJS = join(PLUGIN_ROOT, 'vendor', 'pdfjs');
const PDFJS_DIR = existsSync(VENDOR_PDFJS)
  ? VENDOR_PDFJS
  : join(PLUGIN_ROOT, 'node_modules', 'pdfjs-dist');
const CACHE_DIR = getDefaultCacheDir();

const MIME_BY_EXT = {
  '.html': 'text/html; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.js': 'application/javascript; charset=utf-8',
  '.mjs': 'application/javascript; charset=utf-8',
  '.json': 'application/json; charset=utf-8',
  '.svg': 'image/svg+xml',
  '.png': 'image/png',
  '.bcmap': 'application/octet-stream',
  '.pfb': 'application/octet-stream',
  '.ttf': 'font/ttf',
  '.otf': 'font/otf',
  '.pdf': 'application/pdf',
  '.docx': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  '.pptx': 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  '.xlsx': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  '.xls': 'application/vnd.ms-excel',
};

function resolveValidatedLocalFile(rawParam) {
  const normalized = normalizeFileUriOrPath(rawParam);
  if (!normalized || !isAbsolute(normalized)) {
    throw new Error('缺少有效的本地文件绝对路径');
  }
  const abs = resolve(normalized);
  if (!existsSync(abs)) {
    throw new Error(`文件不存在: ${abs}`);
  }
  const st = statSync(abs);
  if (!st.isFile()) {
    throw new Error(`目标路径不是普通文件: ${abs}`);
  }
  return { abs, st };
}

function chooseRecommendedMode(info, caps) {
  if (info.family === 'pdf') {
    return {
      recommendedMode: 'pdf',
      availableModes: [{ id: 'pdf', label: 'PDF 原生渲染' }],
    };
  }
  if (info.family === 'ppt') {
    const modes = [];
    if (caps.sofficeAvailable) {
      modes.push({ id: 'pdf', label: '高保真排版 (PDF)' });
    }
    if (info.ext === '.pptx') {
      modes.push({ id: 'pptx-dom', label: '极速前端幻灯片' });
    }
    if (!caps.sofficeAvailable && info.legacy && caps.quicklookAvailable) {
      modes.push({ id: 'ql-png', label: 'QuickLook 预览图' });
    }
    return {
      recommendedMode: modes[0]?.id || (info.ext === '.pptx' ? 'pptx-dom' : 'pdf'),
      availableModes: modes,
    };
  }
  if (info.family === 'word') {
    const modes = [];
    if (info.legacy) {
      if (caps.sofficeAvailable) {
        modes.push({ id: 'pdf', label: '高保真排版 (PDF)' });
      }
      if (caps.textutilAvailable || caps.sofficeAvailable) {
        modes.push({ id: 'docx-dom', label: '极速分页视图' });
      }
    } else {
      modes.push({ id: 'docx-dom', label: '极速分页视图' });
      if (caps.sofficeAvailable) {
        modes.push({ id: 'pdf', label: '高保真排版 (PDF)' });
      }
    }
    return {
      recommendedMode: modes[0]?.id || 'docx-dom',
      availableModes: modes,
    };
  }
  if (info.family === 'excel') {
    const modes = [{ id: 'sheet', label: '交互电子表格' }];
    if (caps.sofficeAvailable && info.ext !== '.csv' && info.ext !== '.tsv') {
      modes.push({ id: 'pdf', label: '打印排版 (PDF)' });
    }
    return {
      recommendedMode: 'sheet',
      availableModes: modes,
    };
  }
  return {
    recommendedMode: caps.sofficeAvailable ? 'pdf' : 'raw',
    availableModes: caps.sofficeAvailable ? [{ id: 'pdf', label: '高保真 PDF' }] : [],
  };
}

const app = new SidecarApp();

// Main viewer HTML shell
app.page('/', () => {
  const htmlPath = join(PUBLIC_DIR, 'index.html');
  return new Response(readFileSync(htmlPath, 'utf-8'), {
    contentType: 'text/html; charset=utf-8',
    headers: { 'Cache-Control': 'no-cache' },
  });
});

// Register static assets in public/
function registerStaticDir(urlPrefix, dirPath, cacheControl = 'public, max-age=3600') {
  if (!existsSync(dirPath)) return;
  for (const name of readdirSync(dirPath)) {
    const full = join(dirPath, name);
    try {
      if (!statSync(full).isFile()) continue;
    } catch {
      continue;
    }
    const ext = extname(name).toLowerCase();
    const contentType = MIME_BY_EXT[ext] || 'application/octet-stream';
    app.page(`${urlPrefix}/${name}`, () => {
      return new Response(readFileSync(full), {
        contentType,
        headers: { 'Cache-Control': cacheControl },
      });
    });
  }
}

registerStaticDir('/static', PUBLIC_DIR, 'no-cache');
registerStaticDir('/cmaps', join(PDFJS_DIR, 'cmaps'), 'public, max-age=86400');
registerStaticDir('/standard_fonts', join(PDFJS_DIR, 'standard_fonts'), 'public, max-age=86400');

// Also expose pdf.worker.mjs directly at /static/pdf.worker.mjs
const pdfWorkerPath = join(PDFJS_DIR, 'build', 'pdf.worker.mjs');
if (existsSync(pdfWorkerPath)) {
  app.page('/static/pdf.worker.mjs', () => {
    return new Response(readFileSync(pdfWorkerPath), {
      contentType: 'application/javascript; charset=utf-8',
      headers: { 'Cache-Control': 'public, max-age=86400' },
    });
  });
}

// API: Runtime capabilities
app.api(
  '/api/capabilities',
  () => {
    return detectCapabilities();
  },
  'GET'
);

// API: File metadata & recommended rendering mode
app.api(
  '/api/meta',
  (data) => {
    const { abs, st } = resolveValidatedLocalFile(data.file);
    const info = classifyExtension(abs);
    const caps = detectCapabilities();
    const { recommendedMode, availableModes } = chooseRecommendedMode(info, caps);
    return {
      exists: true,
      path: abs,
      fileUri: pathToFileURL(abs).href,
      name: abs.split('/').pop(),
      ext: info.ext,
      family: info.family,
      legacy: Boolean(info.legacy),
      label: info.label,
      size: st.size,
      mtimeMs: st.mtimeMs,
      capabilities: caps,
      recommendedMode,
      availableModes,
    };
  },
  'GET'
);

// API: Raw binary file bytes (for .pdf, .docx, .pptx, .xlsx, .xls, .csv)
app.api(
  '/api/raw',
  (data) => {
    const { abs } = resolveValidatedLocalFile(data.file);
    const ext = extname(abs).toLowerCase();
    const contentType = MIME_BY_EXT[ext] || 'application/octet-stream';
    return new Response(readFileSync(abs), {
      contentType,
      headers: { 'Cache-Control': 'no-store' },
    });
  },
  'GET'
);

// API: High-fidelity PDF conversion via headless LibreOffice (or direct PDF)
app.api(
  '/api/render-pdf',
  async (data) => {
    const { abs } = resolveValidatedLocalFile(data.file);
    const forceRefresh = data.force === '1' || data.force === 'true';
    const { pdfPath, cached, converter } = await convertToPdf(abs, {
      cacheDir: CACHE_DIR,
      forceRefresh,
    });
    return new Response(readFileSync(pdfPath), {
      contentType: 'application/pdf',
      headers: {
        'Cache-Control': 'no-store',
        'X-Office-Converter': converter,
        'X-Office-Cached': String(Boolean(cached)),
      },
    });
  },
  'GET'
);

// API: Legacy .doc / .rtf -> .docx conversion for docx-preview
app.api(
  '/api/render-docx',
  async (data) => {
    const { abs } = resolveValidatedLocalFile(data.file);
    const { docxPath, cached, converter } = await convertDocToDocx(abs, { cacheDir: CACHE_DIR });
    return new Response(readFileSync(docxPath), {
      contentType: MIME_BY_EXT['.docx'],
      headers: {
        'Cache-Control': 'no-store',
        'X-Office-Converter': converter,
        'X-Office-Cached': String(Boolean(cached)),
      },
    });
  },
  'GET'
);

// API: QuickLook PNG fallback
app.api(
  '/api/render-ql-png',
  async (data) => {
    const { abs } = resolveValidatedLocalFile(data.file);
    const { pngPath } = await generateQuickLookPreviewPng(abs, { cacheDir: CACHE_DIR });
    return new Response(readFileSync(pngPath), {
      contentType: 'image/png',
      headers: { 'Cache-Control': 'no-store' },
    });
  },
  'GET'
);

// API: List Office & PDF files in active workspace(s)
app.api(
  '/api/workspace-files',
  (data) => {
    const uris = Array.isArray(data.workspaceUris) ? data.workspaceUris : [];
    const files = listWorkspaceOfficeFiles(uris);
    return { files, capabilities: detectCapabilities() };
  },
  'POST'
);

// API: Trigger macOS QuickLook / Reveal in Finder / Open in Default App
app.api(
  '/api/system-action',
  (data) => {
    return triggerSystemAction(data.action, normalizeFileUriOrPath(data.file));
  },
  'POST'
);

app.run();
