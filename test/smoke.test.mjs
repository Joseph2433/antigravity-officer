import test from 'node:test';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { existsSync, mkdtempSync, readFileSync, rmSync, statSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StdioClientTransport } from '@modelcontextprotocol/sdk/client/stdio.js';
import * as pdfjsLib from 'pdfjs-dist/build/pdf.mjs';
import { CLAIMED_EXTENSIONS, classifyExtension, convertToPdf, detectCapabilities } from '../lib/converter.mjs';

const __dirname = dirname(fileURLToPath(import.meta.url));
const ROOT = resolve(__dirname, '..');

test('plugin manifest & build outputs are valid and within Antigravity limits', () => {
  const manifest = JSON.parse(readFileSync(join(ROOT, 'plugin.json'), 'utf-8'));
  assert.equal(manifest.name, 'office-preview');

  const sidecarBundle = join(ROOT, 'sidecars', 'viewer', 'public', 'sidecar-bundle.js');
  const mcpHtml = join(ROOT, 'mcp', 'dist', 'viewer.html');
  const mcpServer = join(ROOT, 'mcp', 'dist', 'server.mjs');

  assert.equal(existsSync(sidecarBundle), true, 'sidecar-bundle.js exists');
  assert.equal(existsSync(mcpHtml), true, 'mcp/dist/viewer.html exists');
  assert.equal(existsSync(mcpServer), true, 'mcp/dist/server.mjs exists');

  const htmlBytes = statSync(mcpHtml).size;
  assert.ok(htmlBytes > 500_000 && htmlBytes < 10 * 1024 * 1024, `viewer.html size ${htmlBytes} < 10 MiB`);
});

test('converter extension classification & capability detection', () => {
  assert.equal(classifyExtension('report.pdf').family, 'pdf');
  assert.equal(classifyExtension('legacy.doc').legacy, true);
  assert.equal(classifyExtension('modern.docx').legacy, false);
  assert.equal(classifyExtension('deck.ppt').family, 'ppt');
  assert.equal(classifyExtension('deck.pptx').family, 'ppt');
  assert.equal(classifyExtension('sheet.xlsx').family, 'excel');

  const caps = detectCapabilities();
  assert.equal(typeof caps.sofficeAvailable, 'boolean');
});

test('bundled MCP stdio server exposes UI resource, file entrypoint, and CJK CMap reader', async () => {
  const transport = new StdioClientTransport({
    command: process.execPath,
    args: [join(ROOT, 'mcp', 'dist', 'server.mjs')],
  });
  const client = new Client({ name: 'smoke-test', version: '1.0.0' }, { capabilities: {} });
  await client.connect(transport);

  try {
    const { resources } = await client.listResources();
    assert.equal(resources[0].uri, 'ui://office-preview/viewer.html');
    assert.equal(resources[0].mimeType, 'text/html;profile=mcp-app');

    const { tools } = await client.listTools();
    const fileTool = tools.find((t) => t.name === 'office_file_viewer');
    assert.ok(fileTool, 'office_file_viewer registered');
    assert.deepEqual(
      fileTool._meta['com.google.antigravity/ui'].entrypoints[0].extensions,
      CLAIMED_EXTENSIONS
    );

    const cmap = await client.callTool({
      name: 'app_read_pdf_asset',
      arguments: { kind: 'cmap', name: 'UniGB-UCS2-H' },
    });
    assert.ok(cmap.structuredContent.base64Data.length > 1000, 'CJK CMap returned');
  } finally {
    await client.close();
  }
});

test('headless LibreOffice converts Chinese .doc to PDF without CJK font mojibake', async (t) => {
  const caps = detectCapabilities();
  if (!caps.sofficeAvailable || !caps.textutilAvailable) {
    t.skip('soffice or textutil not available on this host');
    return;
  }
  const tmpDir = mkdtempSync(join(tmpdir(), 'officer-cjk-test-'));
  try {
    const htmlFile = join(tmpDir, 'in.html');
    const docFile = join(tmpDir, 'sample_cjk.doc');
    writeFileSync(
      htmlFile,
      '<!DOCTYPE html><html><head><meta charset="utf-8"></head><body><h1>中文高保真排版回归测试</h1><p>宋体微软雅黑表格不乱码 2026</p></body></html>',
      'utf-8'
    );
    execFileSync(caps.textutilPath, ['-convert', 'doc', '-output', docFile, htmlFile]);

    const { pdfPath } = await convertToPdf(docFile, { cacheDir: join(tmpDir, 'cache') });
    const pdfBytes = new Uint8Array(readFileSync(pdfPath));
    const doc = await pdfjsLib.getDocument({ data: pdfBytes }).promise;
    const page = await doc.getPage(1);
    const tc = await page.getTextContent();
    const extracted = tc.items.map((it) => it.str || '').join('');
    await doc.destroy();

    assert.ok(
      extracted.includes('中文高保真排版回归测试'),
      `Expected clean Chinese text in converted PDF, got: ${extracted}`
    );
    assert.ok(
      extracted.includes('宋体微软雅黑表格不乱码'),
      `Expected body Chinese text in converted PDF, got: ${extracted}`
    );
  } finally {
    rmSync(tmpDir, { recursive: true, force: true });
  }
});
