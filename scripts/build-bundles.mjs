import { copyFileSync, mkdirSync, readFileSync, statSync, writeFileSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import * as esbuild from 'esbuild';

const __dirname = dirname(fileURLToPath(import.meta.url));
const ROOT = resolve(__dirname, '..');
const SIDECAR_PUBLIC = join(ROOT, 'sidecars', 'viewer', 'public');
const MCP_DIST = join(ROOT, 'mcp', 'dist');

mkdirSync(SIDECAR_PUBLIC, { recursive: true });
mkdirSync(MCP_DIST, { recursive: true });

// 1. Copy shared styles.css to Sidecar public directory
const cssPath = join(ROOT, 'src', 'styles.css');
const cssText = readFileSync(cssPath, 'utf-8');
copyFileSync(cssPath, join(SIDECAR_PUBLIC, 'styles.css'));

// 2. Bundle Sidecar frontend JS
await esbuild.build({
  entryPoints: [join(ROOT, 'src', 'sidecar-entry.js')],
  bundle: true,
  minify: true,
  format: 'iife',
  target: ['es2022'],
  outfile: join(SIDECAR_PUBLIC, 'sidecar-bundle.js'),
  define: {
    'process.env.NODE_ENV': '"production"',
  },
});

const sidecarSize = statSync(join(SIDECAR_PUBLIC, 'sidecar-bundle.js')).size;
console.log(`[build] sidecar-bundle.js: ${(sidecarSize / (1024 * 1024)).toFixed(2)} MiB`);

// 3. Bundle MCP App frontend JS and inline into a single-file < 10 MiB HTML document
const mcpBundleRes = await esbuild.build({
  entryPoints: [join(ROOT, 'src', 'mcp-app-entry.js')],
  bundle: true,
  minify: true,
  write: false,
  format: 'iife',
  target: ['es2022'],
  define: {
    'process.env.NODE_ENV': '"production"',
  },
});

const mcpJsText = mcpBundleRes.outputFiles[0].text;
const safeInlineJs = mcpJsText.replace(/<\/script/gi, '<\\/script');

const singleFileHtml = `<!DOCTYPE html>
<html lang="zh-CN">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>Office &amp; PDF Preview</title>
  <style>${cssText}</style>
</head>
<body>
  <div id="app"></div>
  <script>${safeInlineJs}</script>
</body>
</html>`;

const outHtmlPath = join(MCP_DIST, 'viewer.html');
writeFileSync(outHtmlPath, singleFileHtml, 'utf-8');
const htmlSize = statSync(outHtmlPath).size;
console.log(`[build] mcp/dist/viewer.html: ${(htmlSize / (1024 * 1024)).toFixed(2)} MiB`);
if (htmlSize >= 10 * 1024 * 1024) {
  throw new Error(`MCP App single-file HTML exceeds 10 MiB host limit: ${htmlSize} bytes`);
}

// 4. Bundle MCP stdio server into a standalone zero-node_modules Node ESM file
await esbuild.build({
  entryPoints: [join(ROOT, 'mcp', 'server.mjs')],
  bundle: true,
  minify: true,
  platform: 'node',
  format: 'esm',
  target: ['node20'],
  outfile: join(MCP_DIST, 'server.mjs'),
  banner: {
    js: "import { createRequire as __agyCreateRequire } from 'node:module'; const require = __agyCreateRequire(import.meta.url);",
  },
});

const srvSize = statSync(join(MCP_DIST, 'server.mjs')).size;
console.log(`[build] mcp/dist/server.mjs: ${(srvSize / 1024).toFixed(1)} KiB`);
