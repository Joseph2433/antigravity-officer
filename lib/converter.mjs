import { execFile, spawn } from 'node:child_process';
import { createHash, randomUUID } from 'node:crypto';
import {
  copyFileSync,
  existsSync,
  mkdirSync,
  mkdtempSync,
  readFileSync,
  readdirSync,
  realpathSync,
  renameSync,
  rmSync,
  statSync,
  utimesSync,
  writeFileSync,
} from 'node:fs';
import { homedir, platform, tmpdir } from 'node:os';
import { basename, dirname, extname, isAbsolute, join, relative, resolve } from 'node:path';
import { pathToFileURL } from 'node:url';

export const CLAIMED_EXTENSIONS = [
  '.pdf',
  '.docx',
  '.doc',
  '.pptx',
  '.ppt',
  '.xlsx',
  '.xls',
];

export const ALL_VIEWABLE_EXTENSIONS = new Set([
  ...CLAIMED_EXTENSIONS,
  '.csv',
  '.tsv',
  '.rtf',
  '.odt',
  '.odp',
  '.ods',
]);

const SKIP_SCAN_DIRS = new Set([
  '.git',
  '.hg',
  '.svn',
  'node_modules',
  'out',
  'build',
  'dist',
  'target',
  '.next',
  '.cache',
  '__pycache__',
  '.venv',
  'venv',
]);

const MAX_CACHE_ENTRIES = 80;
const inFlightJobs = new Map();

export function getDefaultCacheDir(customDataDir) {
  const base =
    customDataDir ||
    process.env.OFFICE_PREVIEW_CACHE_DIR ||
    join(homedir(), '.gemini', 'antigravity', 'office_preview_cache');
  mkdirSync(base, { recursive: true });
  return base;
}

export function classifyExtension(fileNameOrPath) {
  const ext = extname(String(fileNameOrPath || '')).toLowerCase();
  switch (ext) {
    case '.pdf':
      return { ext, family: 'pdf', label: 'PDF' };
    case '.docx':
      return { ext, family: 'word', legacy: false, label: 'Word (DOCX)' };
    case '.doc':
    case '.rtf':
    case '.odt':
      return { ext, family: 'word', legacy: true, label: `Word (${ext.slice(1).toUpperCase()})` };
    case '.pptx':
      return { ext, family: 'ppt', legacy: false, label: 'PowerPoint (PPTX)' };
    case '.ppt':
    case '.odp':
      return { ext, family: 'ppt', legacy: true, label: `PowerPoint (${ext.slice(1).toUpperCase()})` };
    case '.xlsx':
    case '.xls':
    case '.ods':
    case '.csv':
    case '.tsv':
      return {
        ext,
        family: 'excel',
        legacy: ext === '.xls' || ext === '.ods',
        label: `Spreadsheet (${ext.slice(1).toUpperCase()})`,
      };
    default:
      return { ext, family: 'unknown', legacy: false, label: ext || 'Unknown' };
  }
}

function findExecutableOnPath(binName) {
  const pathEnv = process.env.PATH || '';
  for (const dir of pathEnv.split(':')) {
    if (!dir) continue;
    const candidate = join(dir, binName);
    try {
      const st = statSync(candidate);
      if (st.isFile()) return candidate;
    } catch {}
  }
  return null;
}

export function findSofficeBinary() {
  const candidates = [
    process.env.OFFICE_PREVIEW_SOFFICE,
    '/Applications/LibreOffice.app/Contents/MacOS/soffice',
    '/opt/homebrew/bin/soffice',
    '/usr/local/bin/soffice',
    findExecutableOnPath('soffice'),
    findExecutableOnPath('libreoffice'),
  ].filter(Boolean);

  for (const c of candidates) {
    try {
      if (existsSync(c) && statSync(c).isFile()) {
        return c;
      }
    } catch {}
  }
  return null;
}

export function detectCapabilities() {
  const soffice = findSofficeBinary();
  const isMac = platform() === 'darwin';
  const textutil = isMac && existsSync('/usr/bin/textutil') ? '/usr/bin/textutil' : null;
  const qlmanage = isMac && existsSync('/usr/bin/qlmanage') ? '/usr/bin/qlmanage' : null;
  return {
    platform: platform(),
    sofficeAvailable: Boolean(soffice),
    sofficePath: soffice,
    textutilAvailable: Boolean(textutil),
    textutilPath: textutil,
    quicklookAvailable: Boolean(qlmanage),
    qlmanagePath: qlmanage,
  };
}

function execFileAsync(cmd, args, { timeoutMs = 60000, env, cwd } = {}) {
  return new Promise((resolvePromise, rejectPromise) => {
    execFile(
      cmd,
      args,
      {
        cwd: cwd && existsSync(cwd) ? cwd : tmpdir(),
        timeout: timeoutMs,
        maxBuffer: 16 * 1024 * 1024,
        env: env || process.env,
      },
      (err, stdout, stderr) => {
        if (err) {
          const detail = (stderr || stdout || err.message || '').toString().trim();
          rejectPromise(new Error(`${basename(cmd)} failed: ${detail || err.message}`));
          return;
        }
        resolvePromise({ stdout, stderr });
      }
    );
  });
}

function computeFileCacheKey(filePath, suffix, hashContents = false) {
  const real = realpathSync(filePath);
  const st = statSync(real);
  const h = createHash('sha256');
  if (hashContents) {
    h.update(readFileSync(real));
  } else {
    h.update(`${real}\0${st.size}\0${Math.floor(st.mtimeMs)}`);
  }
  h.update(`\0${suffix}`);
  return h.digest('hex').slice(0, 32);
}

function escapeXml(str) {
  return String(str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

/**
 * On macOS, headless LibreOffice (`--headless` -> `svp` VCL backend) uses `fontconfig` + FreeType
 * instead of Apple CoreText, and Homebrew LibreOffice ships without a macOS `fonts.conf`, causing
 * all Chinese/CJK characters to fall back to bundled non-CJK fonts (producing tofu/mojibake).
 * Generating an explicit `fonts.conf` with macOS system, AssetV2, user, and Office font directories
 * plus Windows <-> macOS Chinese font aliases fixes CJK glyph embedding and ToUnicode CMaps 100%.
 */
export function ensureSofficeFontconfig(cacheDir = getDefaultCacheDir()) {
  if (platform() !== 'darwin') {
    return null;
  }
  mkdirSync(cacheDir, { recursive: true });
  const fcCacheDir = join(cacheDir, 'fontconfig-cache-v2');
  mkdirSync(fcCacheDir, { recursive: true });
  const confPath = join(cacheDir, 'macos-fonts-v2.conf');

  if (!existsSync(confPath)) {
    const candidateDirs = [
      '/System/Library/Fonts',
      '/System/Library/Fonts/Supplemental',
      '/System/Library/AssetsV2/com_apple_MobileAsset_Font7',
      '/System/Library/AssetsV2/com_apple_MobileAsset_Font8',
      '/Library/Fonts',
      join(homedir(), 'Library', 'Fonts'),
      '/Applications/Microsoft Word.app/Contents/Resources/DFonts',
      '/Applications/Microsoft PowerPoint.app/Contents/Resources/DFonts',
      '/Applications/Microsoft Excel.app/Contents/Resources/DFonts',
      '/Applications/wpsoffice.app/Contents/Resources/fonts',
      '/Applications/LibreOffice.app/Contents/Resources/fonts/truetype',
    ].filter((d) => existsSync(d));

    const dirXml = candidateDirs.map((d) => `  <dir>${escapeXml(d)}</dir>`).join('\n');
    const aliasPairs = [
      [['SimSun', '宋体', 'NSimSun', '新宋体', 'SimSun-ExtB'], ['SimSun', 'Songti SC', 'STSong', 'PingFang SC', 'STHeiti', 'Arial Unicode MS']],
      [['SimHei', '黑体'], ['SimHei', 'Heiti SC', 'STHeiti', 'PingFang SC', 'Arial Unicode MS']],
      [['Microsoft YaHei', '微软雅黑', 'Microsoft YaHei UI'], ['Microsoft YaHei', 'PingFang SC', 'Heiti SC', 'STHeiti', 'Arial Unicode MS']],
      [['DengXian', '等线', 'DengXian Light'], ['DengXian', 'PingFang SC', 'Heiti SC', 'STHeiti']],
      [['KaiTi', '楷体', 'KaiTi_GB2312', '楷体_GB2312', 'DFKai-SB', '標楷體'], ['KaiTi', 'Kaiti SC', 'STKaiti', 'Kai', 'Songti SC']],
      [['FangSong', '仿宋', 'FangSong_GB2312', '仿宋_GB2312'], ['FangSong', 'STFangsong', 'Songti SC']],
      [['PMingLiU', 'MingLiU', '新細明體', '細明體'], ['Songti TC', 'PingFang TC', 'Heiti TC', 'Songti SC']],
      [['Calibri', 'Cambria', 'Arial', 'Tahoma', 'Segoe UI'], ['Helvetica Neue', 'PingFang SC', 'STHeiti', 'Arial Unicode MS']],
      [['Times New Roman', 'serif'], ['Times New Roman', 'Songti SC', 'STSong', 'STHeiti']],
      [['sans-serif'], ['Helvetica Neue', 'PingFang SC', 'Heiti SC', 'STHeiti', 'Arial Unicode MS']],
      [['monospace'], ['Menlo', 'PingFang SC', 'STHeiti']],
    ];

    const aliasXml = aliasPairs
      .flatMap(([families, prefers]) =>
        families.map(
          (fam) =>
            `  <alias>\n    <family>${escapeXml(fam)}</family>\n    <prefer>${prefers
              .map((p) => `<family>${escapeXml(p)}</family>`)
              .join('')}</prefer>\n  </alias>`
        )
      )
      .join('\n');

    const xml = `<?xml version="1.0"?>
<!DOCTYPE fontconfig SYSTEM "urn:fontconfig:fonts.dtd">
<fontconfig>
${dirXml}
  <cachedir>${escapeXml(fcCacheDir)}</cachedir>
${aliasXml}
</fontconfig>
`;
    writeFileSync(confPath, xml, 'utf-8');
  }
  return confPath;
}

export function buildSofficeEnv(cacheDir, workRoot) {
  const confPath = ensureSofficeFontconfig(cacheDir);
  return {
    ...process.env,
    HOME: workRoot,
    LANG: 'zh_CN.UTF-8',
    LC_ALL: 'zh_CN.UTF-8',
    LC_CTYPE: 'zh_CN.UTF-8',
    ...(confPath ? { FONTCONFIG_FILE: confPath } : {}),
  };
}

/**
 * Copy input document to `safeInputPath`, automatically transcoding GBK/GB18030 plain-text
 * or HTML-disguised-as-`.doc`/`.xls` files into UTF-8 so LibreOffice & textutil never misread
 * legacy Chinese non-Unicode text exports as Latin-1.
 */
function stageNormalizedOfficeInput(absPath, safeInputPath, ext) {
  if (ext === '.doc' || ext === '.xls' || ext === '.csv' || ext === '.tsv') {
    const raw = readFileSync(absPath);
    const isOle2 =
      raw.length >= 8 &&
      raw[0] === 0xd0 &&
      raw[1] === 0xcf &&
      raw[2] === 0x11 &&
      raw[3] === 0xe0;
    const isZip = raw.length >= 4 && raw[0] === 0x50 && raw[1] === 0x4b;
    const isRtf = raw.length >= 5 && raw.subarray(0, 5).toString('ascii') === '{\\rtf';
    const isUtf16Bom =
      raw.length >= 2 &&
      ((raw[0] === 0xff && raw[1] === 0xfe) || (raw[0] === 0xfe && raw[1] === 0xff));

    if (!isOle2 && !isZip && !isRtf && !isUtf16Bom && raw.length > 0 && !raw.subarray(0, 512).includes(0x00)) {
      let isValidUtf8 = true;
      try {
        new TextDecoder('utf-8', { fatal: true }).decode(raw);
      } catch {
        isValidUtf8 = false;
      }
      if (!isValidUtf8) {
        try {
          let decoded = new TextDecoder('gb18030').decode(raw);
          if (/<html/i.test(decoded) && !/charset\s*=/i.test(decoded)) {
            decoded = `<meta charset="utf-8">\n${decoded}`;
          } else if (/<meta[^>]+charset\s*=\s*["']?(?:gb2312|gbk|gb18030)/i.test(decoded)) {
            decoded = decoded.replace(/charset\s*=\s*["']?(?:gb2312|gbk|gb18030)/gi, 'charset=utf-8');
          }
          writeFileSync(safeInputPath, decoded, 'utf-8');
          return;
        } catch {}
      }
    }
  }
  copyFileSync(absPath, safeInputPath);
}

function touchFile(filePath) {
  try {
    const now = new Date();
    utimesSync(filePath, now, now);
  } catch {}
}

function pruneCacheDir(cacheDir) {
  try {
    const entries = readdirSync(cacheDir)
      .map((name) => {
        const full = join(cacheDir, name);
        try {
          const st = statSync(full);
          return st.isFile() ? { full, mtimeMs: st.mtimeMs } : null;
        } catch {
          return null;
        }
      })
      .filter(Boolean)
      .sort((a, b) => b.mtimeMs - a.mtimeMs);

    for (let i = MAX_CACHE_ENTRIES; i < entries.length; i++) {
      try {
        rmSync(entries[i].full, { force: true });
      } catch {}
    }
  } catch {}
}

function withInFlightDedup(key, fn) {
  if (inFlightJobs.has(key)) {
    return inFlightJobs.get(key);
  }
  const p = Promise.resolve()
    .then(fn)
    .finally(() => {
      inFlightJobs.delete(key);
    });
  inFlightJobs.set(key, p);
  return p;
}

/**
 * Convert any Office document (.ppt, .pptx, .doc, .docx, .xls, .xlsx, .rtf, .odt, .odp, .ods)
 * to a high-fidelity PDF via headless LibreOffice (`soffice`), using an isolated temporary
 * UserInstallation profile so concurrent conversions never collide or lock.
 */
export async function convertToPdf(
  inputPath,
  {
    cacheDir = getDefaultCacheDir(),
    timeoutMs = 90000,
    hashContents = false,
    explicitCacheKey,
    forceRefresh = false,
  } = {}
) {
  const absPath = resolve(inputPath);
  if (!existsSync(absPath)) {
    throw new Error(`File does not exist: ${absPath}`);
  }
  const ext = extname(absPath).toLowerCase();
  if (ext === '.pdf') {
    return { pdfPath: absPath, cached: false, converter: 'native-pdf' };
  }

  mkdirSync(cacheDir, { recursive: true });
  const cacheKey = explicitCacheKey || computeFileCacheKey(absPath, 'pdf-v2', hashContents);
  const cachedPdfPath = join(cacheDir, `${cacheKey}.pdf`);

  if (!forceRefresh && existsSync(cachedPdfPath) && statSync(cachedPdfPath).size > 0) {
    touchFile(cachedPdfPath);
    return { pdfPath: cachedPdfPath, cacheKey, cached: true, converter: 'soffice-cache' };
  }

  return withInFlightDedup(`pdf:${cacheKey}:${forceRefresh ? Date.now() : 0}`, async () => {
    if (!forceRefresh && existsSync(cachedPdfPath) && statSync(cachedPdfPath).size > 0) {
      touchFile(cachedPdfPath);
      return { pdfPath: cachedPdfPath, cacheKey, cached: true, converter: 'soffice-cache' };
    }

    const soffice = findSofficeBinary();
    if (!soffice) {
      throw new Error(
        'LibreOffice (soffice) 未安装或尚未就绪，无法使用高保真 PDF 转换模式。可切换极速前端模式或等待 LibreOffice 安装完成。'
      );
    }

    const workRoot = mkdtempSync(join(tmpdir(), 'agy-office-lo-'));
    const profileDir = join(workRoot, 'profile');
    const outDir = join(workRoot, 'out');
    const safeInputDir = join(workRoot, 'in');
    mkdirSync(profileDir, { recursive: true });
    mkdirSync(outDir, { recursive: true });
    mkdirSync(safeInputDir, { recursive: true });

    // Copy & normalize input to an ASCII filename inside safeInputDir (also auto-fixing GB18030 text/HTML .doc)
    const safeInputPath = join(safeInputDir, `source${ext || '.bin'}`);
    stageNormalizedOfficeInput(absPath, safeInputPath, ext);

    try {
      const profileUrl = pathToFileURL(profileDir).href;
      await execFileAsync(
        soffice,
        [
          `-env:UserInstallation=${profileUrl}`,
          '--headless',
          '--nologo',
          '--nodefault',
          '--nofirststartwizard',
          '--norestore',
          '--nolockcheck',
          '--convert-to',
          'pdf',
          '--outdir',
          outDir,
          safeInputPath,
        ],
        {
          cwd: workRoot,
          timeoutMs,
          env: buildSofficeEnv(cacheDir, workRoot),
        }
      );

      const producedPdf = join(outDir, 'source.pdf');
      if (!existsSync(producedPdf) || statSync(producedPdf).size === 0) {
        const files = readdirSync(outDir);
        const anyPdf = files.find((f) => f.toLowerCase().endsWith('.pdf'));
        if (!anyPdf) {
          throw new Error('LibreOffice 执行完成但未生成 PDF 输出文件');
        }
        copyFileSync(join(outDir, anyPdf), cachedPdfPath + `.tmp-${randomUUID()}`);
      } else {
        const tmpTarget = `${cachedPdfPath}.tmp-${randomUUID()}`;
        copyFileSync(producedPdf, tmpTarget);
        renameSync(tmpTarget, cachedPdfPath);
      }

      if (!existsSync(cachedPdfPath)) {
        const tmpFiles = readdirSync(cacheDir).filter((f) => f.startsWith(`${cacheKey}.pdf.tmp-`));
        if (tmpFiles.length > 0) {
          renameSync(join(cacheDir, tmpFiles[0]), cachedPdfPath);
        }
      }

      pruneCacheDir(cacheDir);
      return { pdfPath: cachedPdfPath, cacheKey, cached: false, converter: 'soffice' };
    } finally {
      try {
        rmSync(workRoot, { recursive: true, force: true });
      } catch {}
    }
  });
}

/**
 * Convert legacy binary `.doc` / `.rtf` to `.docx` using macOS built-in `/usr/bin/textutil`
 * (or LibreOffice fallback) so `docx-preview` can render it cleanly in pure DOM mode.
 */
export async function convertDocToDocx(
  inputPath,
  { cacheDir = getDefaultCacheDir(), timeoutMs = 30000, hashContents = false, explicitCacheKey } = {}
) {
  const absPath = resolve(inputPath);
  if (!existsSync(absPath)) {
    throw new Error(`File does not exist: ${absPath}`);
  }
  const ext = extname(absPath).toLowerCase();
  if (ext === '.docx') {
    return { docxPath: absPath, cached: false, converter: 'native-docx' };
  }

  mkdirSync(cacheDir, { recursive: true });
  const cacheKey = explicitCacheKey || computeFileCacheKey(absPath, 'docx-v2', hashContents);
  const cachedDocxPath = join(cacheDir, `${cacheKey}.docx`);

  if (existsSync(cachedDocxPath) && statSync(cachedDocxPath).size > 0) {
    touchFile(cachedDocxPath);
    return { docxPath: cachedDocxPath, cacheKey, cached: true, converter: 'docx-cache' };
  }

  return withInFlightDedup(`docx:${cacheKey}`, async () => {
    if (existsSync(cachedDocxPath) && statSync(cachedDocxPath).size > 0) {
      touchFile(cachedDocxPath);
      return { docxPath: cachedDocxPath, cacheKey, cached: true, converter: 'docx-cache' };
    }

    const caps = detectCapabilities();
    if (caps.textutilPath && (ext === '.doc' || ext === '.rtf')) {
      const workRoot = mkdtempSync(join(tmpdir(), 'agy-office-tu-'));
      const safeInputPath = join(workRoot, `source${ext}`);
      const tmpTarget = `${cachedDocxPath}.tmp-${randomUUID()}.docx`;
      try {
        stageNormalizedOfficeInput(absPath, safeInputPath, ext);
        await execFileAsync(caps.textutilPath, ['-convert', 'docx', '-output', tmpTarget, safeInputPath], {
          cwd: workRoot,
          timeoutMs,
          env: { ...process.env, LANG: 'zh_CN.UTF-8', LC_ALL: 'zh_CN.UTF-8' },
        });
        if (!existsSync(tmpTarget) || statSync(tmpTarget).size === 0) {
          throw new Error('textutil 未生成有效的 docx 文件');
        }
        renameSync(tmpTarget, cachedDocxPath);
        pruneCacheDir(cacheDir);
        return { docxPath: cachedDocxPath, cacheKey, cached: false, converter: 'textutil' };
      } finally {
        try {
          rmSync(workRoot, { recursive: true, force: true });
          if (existsSync(tmpTarget)) rmSync(tmpTarget, { force: true });
        } catch {}
      }
    }

    if (caps.sofficePath) {
      const workRoot = mkdtempSync(join(tmpdir(), 'agy-office-docx-'));
      const profileDir = join(workRoot, 'profile');
      const outDir = join(workRoot, 'out');
      const safeInputPath = join(workRoot, `source${ext || '.doc'}`);
      mkdirSync(profileDir, { recursive: true });
      mkdirSync(outDir, { recursive: true });
      stageNormalizedOfficeInput(absPath, safeInputPath, ext);
      try {
        await execFileAsync(
          caps.sofficePath,
          [
            `-env:UserInstallation=${pathToFileURL(profileDir).href}`,
            '--headless',
            '--nologo',
            '--nofirststartwizard',
            '--norestore',
            '--nolockcheck',
            '--convert-to',
            'docx',
            '--outdir',
            outDir,
            safeInputPath,
          ],
          { cwd: workRoot, timeoutMs, env: buildSofficeEnv(cacheDir, workRoot) }
        );
        const produced = join(outDir, 'source.docx');
        if (!existsSync(produced)) {
          throw new Error('soffice 未生成有效的 docx 文件');
        }
        const tmpTarget = `${cachedDocxPath}.tmp-${randomUUID()}`;
        copyFileSync(produced, tmpTarget);
        renameSync(tmpTarget, cachedDocxPath);
        pruneCacheDir(cacheDir);
        return { docxPath: cachedDocxPath, cacheKey, cached: false, converter: 'soffice-docx' };
      } finally {
        try {
          rmSync(workRoot, { recursive: true, force: true });
        } catch {}
      }
    }

    throw new Error('当前系统缺少 textutil 或 LibreOffice，无法转换老版本 .doc 文件');
  });
}

/**
 * Convert an in-memory Buffer (e.g. from Remote SSH `antigravity-file://` blob)
 * into a cached `.pdf` or `.docx` file on disk and return its cache key + path.
 */
export async function convertBuffer(
  buffer,
  { fileName = 'document.bin', target = 'pdf', cacheDir = getDefaultCacheDir() } = {}
) {
  const ext = extname(fileName).toLowerCase() || '.bin';
  const sha = createHash('sha256')
    .update(buffer)
    .update(`\0${ext}\0${target}-v2`)
    .digest('hex')
    .slice(0, 32);

  const cachedPath = join(cacheDir, `${sha}.${target}`);
  if (existsSync(cachedPath) && statSync(cachedPath).size > 0) {
    touchFile(cachedPath);
    return {
      outputPath: cachedPath,
      cacheKey: `${sha}.${target}`,
      size: statSync(cachedPath).size,
      cached: true,
    };
  }

  const workDir = mkdtempSync(join(tmpdir(), 'agy-office-blob-'));
  const tempInput = join(workDir, `blob${ext}`);
  writeFileSync(tempInput, buffer);
  try {
    if (target === 'docx') {
      const res = await convertDocToDocx(tempInput, { cacheDir, explicitCacheKey: sha });
      return {
        outputPath: res.docxPath,
        cacheKey: `${sha}.docx`,
        size: statSync(res.docxPath).size,
        cached: res.cached,
        converter: res.converter,
      };
    }
    const res = await convertToPdf(tempInput, { cacheDir, explicitCacheKey: sha });
    return {
      outputPath: res.pdfPath,
      cacheKey: `${sha}.pdf`,
      size: statSync(res.pdfPath).size,
      cached: res.cached,
      converter: res.converter,
    };
  } finally {
    try {
      rmSync(workDir, { recursive: true, force: true });
    } catch {}
  }
}

/**
 * Fallback QuickLook PNG thumbnail generator on macOS if LibreOffice is unavailable.
 */
export async function generateQuickLookPreviewPng(
  inputPath,
  { cacheDir = getDefaultCacheDir(), size = 1600 } = {}
) {
  const caps = detectCapabilities();
  if (!caps.qlmanagePath) {
    throw new Error('QuickLook (qlmanage) 不可用');
  }
  const absPath = resolve(inputPath);
  const cacheKey = computeFileCacheKey(absPath, `ql-${size}-v1`);
  const cachedPng = join(cacheDir, `${cacheKey}.png`);
  if (existsSync(cachedPng) && statSync(cachedPng).size > 0) {
    return { pngPath: cachedPng, cached: true };
  }

  const workDir = mkdtempSync(join(tmpdir(), 'agy-office-ql-'));
  try {
    await execFileAsync(caps.qlmanagePath, ['-t', '-s', String(size), '-o', workDir, absPath], {
      timeoutMs: 20000,
    });
    const pngFile = readdirSync(workDir).find((f) => f.toLowerCase().endsWith('.png'));
    if (!pngFile) {
      throw new Error('QuickLook 未能为该文件生成缩略图');
    }
    const tmpTarget = `${cachedPng}.tmp-${randomUUID()}`;
    copyFileSync(join(workDir, pngFile), tmpTarget);
    renameSync(tmpTarget, cachedPng);
    return { pngPath: cachedPng, cached: false };
  } finally {
    try {
      rmSync(workDir, { recursive: true, force: true });
    } catch {}
  }
}

/**
 * Launch macOS QuickLook floating window, Reveal in Finder, or Open in default app.
 */
export function triggerSystemAction(action, filePath) {
  if (!filePath || typeof filePath !== 'string' || !isAbsolute(filePath)) {
    throw new Error('需要有效的本地绝对文件路径');
  }
  const absPath = resolve(filePath);
  if (!existsSync(absPath)) {
    throw new Error(`文件不存在: ${absPath}`);
  }
  if (platform() !== 'darwin') {
    throw new Error('系统快捷操作当前仅支持 macOS');
  }

  if (action === 'quicklook') {
    const child = spawn('/usr/bin/qlmanage', ['-p', absPath], {
      detached: true,
      stdio: 'ignore',
    });
    child.unref();
    return { ok: true, action: 'quicklook' };
  }
  if (action === 'reveal') {
    const child = spawn('/usr/bin/open', ['-R', absPath], {
      detached: true,
      stdio: 'ignore',
    });
    child.unref();
    return { ok: true, action: 'reveal' };
  }
  if (action === 'open') {
    const child = spawn('/usr/bin/open', [absPath], {
      detached: true,
      stdio: 'ignore',
    });
    child.unref();
    return { ok: true, action: 'open' };
  }
  throw new Error(`未知操作: ${action}`);
}

export function normalizeFileUriOrPath(input) {
  if (!input || typeof input !== 'string') return '';
  let trimmed = input.trim();
  if (trimmed.startsWith('file://')) {
    try {
      const u = new URL(trimmed);
      trimmed = decodeURIComponent(u.pathname);
    } catch {
      trimmed = decodeURIComponent(trimmed.replace(/^file:\/\//i, ''));
    }
  } else if (trimmed.startsWith('~/')) {
    trimmed = join(homedir(), trimmed.slice(2));
  }
  return trimmed;
}

/**
 * List Office and PDF documents inside one or more workspace folders, newest first.
 */
export function listWorkspaceOfficeFiles(workspaceInputs = [], { maxFiles = 180, maxDepth = 5 } = {}) {
  const roots = [];
  for (const raw of workspaceInputs) {
    const p = normalizeFileUriOrPath(raw);
    if (!p) continue;
    try {
      if (existsSync(p) && statSync(p).isDirectory()) {
        roots.push(resolve(p));
      }
    } catch {}
  }

  const found = [];
  const seen = new Set();

  function walk(dir, rootDir, depth) {
    if (depth > maxDepth || found.length >= maxFiles * 3) return;
    let entries;
    try {
      entries = readdirSync(dir, { withFileTypes: true });
    } catch {
      return;
    }
    for (const entry of entries) {
      const name = entry.name;
      if (!name || name.startsWith('.')) continue;
      const full = join(dir, name);
      if (entry.isDirectory()) {
        if (SKIP_SCAN_DIRS.has(name)) continue;
        walk(full, rootDir, depth + 1);
      } else if (entry.isFile()) {
        const ext = extname(name).toLowerCase();
        if (!ALL_VIEWABLE_EXTENSIONS.has(ext)) continue;
        if (seen.has(full)) continue;
        seen.add(full);
        try {
          const st = statSync(full);
          const info = classifyExtension(name);
          found.push({
            path: full,
            name,
            relPath: roots.length > 1 ? `${basename(rootDir)}/${relative(rootDir, full)}` : relative(rootDir, full),
            ext,
            family: info.family,
            label: info.label,
            size: st.size,
            mtimeMs: st.mtimeMs,
          });
        } catch {}
      }
    }
  }

  for (const r of roots) {
    walk(r, r, 0);
  }

  found.sort((a, b) => b.mtimeMs - a.mtimeMs);
  return found.slice(0, maxFiles);
}
