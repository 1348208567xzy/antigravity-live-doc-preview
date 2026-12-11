import { execFile } from 'node:child_process';
import { createHash } from 'node:crypto';
import { existsSync, mkdirSync, readFileSync, statSync } from 'node:fs';
import fs from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { promisify } from 'node:util';
import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import {
  RESOURCE_MIME_TYPE,
  registerAppResource,
  registerAppTool,
} from '@modelcontextprotocol/ext-apps/server';
import { z } from 'zod';

const execFileAsync = promisify(execFile);

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const PLUGIN_ROOT = path.resolve(__dirname, '..');

function parseCliArgs(argv) {
  let dataDir = '';
  let htmlPath = '';
  for (let i = 0; i < argv.length; i += 1) {
    const arg = argv[i];
    if (arg.startsWith('--data-dir=')) {
      dataDir = arg.slice('--data-dir='.length);
    } else if (arg === '--data-dir' && argv[i + 1]) {
      dataDir = argv[++i];
    } else if (arg.startsWith('--app-html=')) {
      htmlPath = arg.slice('--app-html='.length);
    }
  }
  return {
    dataDir:
      dataDir && !dataDir.includes('${')
        ? dataDir
        : path.join(os.tmpdir(), 'antigravity-live-doc-preview-data'),
    htmlPath:
      htmlPath ||
      process.env.LIVE_PREVIEW_APP_HTML ||
      path.join(PLUGIN_ROOT, 'dist', 'app.html'),
  };
}

const { dataDir: DATA_DIR, htmlPath: APP_HTML_PATH } = parseCliArgs(process.argv.slice(2));
const PDF_CACHE_DIR = path.join(DATA_DIR, 'office-pdf-cache');
const STATE_FILE = path.join(DATA_DIR, 'last-preview.json');

mkdirSync(PDF_CACHE_DIR, { recursive: true });

const APP_URI = 'ui://live-doc-preview/app.html';
const CHUNK_SIZE_BYTES = 384 * 1024;

const OFFICE_WORD_EXTS = new Set(['.docx', '.doc', '.rtf']);
const OFFICE_PPT_EXTS = new Set(['.pptx', '.ppt']);
const OFFICE_EXCEL_EXTS = new Set(['.xlsx', '.xls', '.xlsm', '.xlsb', '.ods']);
const SPREADSHEET_TEXT_EXTS = new Set(['.csv', '.tsv']);
const IMAGE_EXTS = new Set(['.png', '.jpg', '.jpeg', '.gif', '.webp', '.bmp', '.ico', '.avif', '.svg']);
const AUDIO_EXTS = new Set(['.mp3', '.wav', '.ogg', '.m4a', '.flac', '.aac']);
const VIDEO_EXTS = new Set(['.mp4', '.webm', '.mov', '.m4v']);
const MARKDOWN_EXTS = new Set(['.md', '.markdown', '.mdx']);
const HTML_EXTS = new Set(['.html', '.htm']);
const ARCHIVE_EXTS = new Set(['.zip', '.jar', '.vsix', '.whl', '.apk', '.epub']);

const TEXT_EXTS = new Set([
  '.txt', '.log', '.json', '.jsonc', '.jsonl', '.yaml', '.yml', '.toml', '.ini', '.conf', '.cfg',
  '.env', '.xml', '.xsl', '.xslt', '.xsd', '.css', '.scss', '.less', '.js', '.mjs', '.cjs',
  '.jsx', '.ts', '.mts', '.cts', '.tsx', '.py', '.pyw', '.java', '.kt', '.kts', '.c', '.h',
  '.cpp', '.hpp', '.cc', '.cs', '.go', '.rs', '.rb', '.php', '.swift', '.dart', '.lua', '.r',
  '.sql', '.sh', '.bash', '.zsh', '.ps1', '.psm1', '.bat', '.cmd', '.tex', '.bib', '.vue',
  '.svelte', '.astro', '.graphql', '.gql', '.proto', '.dockerfile', '.gitignore', '.gitattributes',
  '.editorconfig', '.ipynb', '.srt', '.vtt',
]);

function detectOfficeApps() {
  if (process.platform !== 'win32') {
    return { word: false, powerpoint: false, excel: false };
  }
  const roots = [
    'C:\\Program Files\\Microsoft Office\\Root\\Office16',
    'C:\\Program Files (x86)\\Microsoft Office\\Root\\Office16',
    'C:\\Program Files\\Microsoft Office\\Office16',
    'C:\\Program Files (x86)\\Microsoft Office\\Office16',
  ];
  const findExe = (exe) => roots.some((dir) => existsSync(path.join(dir, exe)));
  return {
    word: findExe('WINWORD.EXE'),
    powerpoint: findExe('POWERPNT.EXE'),
    excel: findExe('EXCEL.EXE'),
  };
}

const OFFICE_CAPS = detectOfficeApps();

function categorizeFile(filePath, isBinarySample = false) {
  const ext = path.extname(filePath).toLowerCase();
  const base = path.basename(filePath).toLowerCase();
  if (ext === '.docx') return 'docx';
  if (OFFICE_WORD_EXTS.has(ext)) return 'office_legacy_word';
  if (ext === '.pptx') return 'pptx';
  if (OFFICE_PPT_EXTS.has(ext)) return 'office_legacy_ppt';
  if (OFFICE_EXCEL_EXTS.has(ext) || SPREADSHEET_TEXT_EXTS.has(ext)) return 'spreadsheet';
  if (ext === '.pdf') return 'pdf';
  if (MARKDOWN_EXTS.has(ext)) return 'markdown';
  if (HTML_EXTS.has(ext)) return 'html';
  if (ext === '.ipynb') return 'ipynb';
  if (IMAGE_EXTS.has(ext)) return ext === '.svg' ? 'svg' : 'image';
  if (AUDIO_EXTS.has(ext)) return 'audio';
  if (VIDEO_EXTS.has(ext)) return 'video';
  if (ARCHIVE_EXTS.has(ext)) return 'archive';
  if (TEXT_EXTS.has(ext) || base === 'dockerfile' || base === 'makefile' || base === 'license' || base === 'readme') {
    return 'text';
  }
  return isBinarySample ? 'binary' : 'text';
}

function supportsOfficePdf(ext) {
  const lower = ext.toLowerCase();
  if (OFFICE_WORD_EXTS.has(lower)) return OFFICE_CAPS.word;
  if (OFFICE_PPT_EXTS.has(lower)) return OFFICE_CAPS.powerpoint;
  if (OFFICE_EXCEL_EXTS.has(lower)) return OFFICE_CAPS.excel;
  return false;
}

async function sampleIsBinary(filePath) {
  const fh = await fs.open(filePath, 'r');
  try {
    const buf = Buffer.alloc(4096);
    const { bytesRead } = await fh.read(buf, 0, 4096, 0);
    if (bytesRead === 0) return false;
    let nonPrintable = 0;
    for (let i = 0; i < bytesRead; i += 1) {
      const b = buf[i];
      if (b === 0) return true;
      if (b < 7 || (b > 13 && b < 32)) nonPrintable += 1;
    }
    return nonPrintable / bytesRead > 0.15;
  } finally {
    await fh.close();
  }
}

function detectMagic(buf) {
  if (!buf || buf.length < 4) return 'Unknown / Empty';
  if (buf[0] === 0x25 && buf[1] === 0x50 && buf[2] === 0x44 && buf[3] === 0x46) return 'PDF Document (%PDF)';
  if (buf[0] === 0x50 && buf[1] === 0x4b && buf[2] === 0x03 && buf[3] === 0x04) return 'ZIP / OOXML Archive (PK)';
  if (buf[0] === 0x89 && buf[1] === 0x50 && buf[2] === 0x4e && buf[3] === 0x47) return 'PNG Image';
  if (buf[0] === 0xff && buf[1] === 0xd8 && buf[2] === 0xff) return 'JPEG Image';
  if (buf[0] === 0x47 && buf[1] === 0x49 && buf[2] === 0x46 && buf[3] === 0x38) return 'GIF Image';
  if (buf[0] === 0x4d && buf[1] === 0x5a) return 'Windows PE / Executable (MZ)';
  if (buf[0] === 0x7f && buf[1] === 0x45 && buf[2] === 0x4c && buf[3] === 0x46) return 'ELF Binary';
  if (buf.subarray(0, 15).toString('ascii') === 'SQLite format 3') return 'SQLite 3 Database';
  if (buf[0] === 0xd0 && buf[1] === 0xcf && buf[2] === 0x11 && buf[3] === 0xe0) return 'OLE2 Compound Document';
  return 'Binary / Custom Data';
}

function decodeTextSmart(buf) {
  if (buf.length >= 3 && buf[0] === 0xef && buf[1] === 0xbb && buf[2] === 0xbf) {
    return { text: buf.subarray(3).toString('utf8'), encoding: 'utf-8-bom' };
  }
  if (buf.length >= 2 && buf[0] === 0xff && buf[1] === 0xfe) {
    return { text: buf.subarray(2).toString('utf16le'), encoding: 'utf-16le' };
  }
  try {
    return { text: new TextDecoder('utf-8', { fatal: true }).decode(buf), encoding: 'utf-8' };
  } catch {
    try {
      return { text: new TextDecoder('gb18030', { fatal: false }).decode(buf), encoding: 'gb18030' };
    } catch {
      return { text: buf.toString('latin1'), encoding: 'latin1' };
    }
  }
}

async function saveLastPreviewState(state) {
  try {
    await fs.writeFile(STATE_FILE, JSON.stringify(state, null, 2), 'utf8');
  } catch {}
}

function loadLastPreviewStateSync() {
  try {
    if (!existsSync(STATE_FILE)) return null;
    return JSON.parse(readFileSync(STATE_FILE, 'utf8'));
  } catch {
    return null;
  }
}

async function getFileMeta(targetPath) {
  const resolved = path.resolve(targetPath);
  const st = await fs.stat(resolved);
  if (!st.isFile()) {
    throw new Error(`Not a file: ${resolved}`);
  }
  const ext = path.extname(resolved).toLowerCase();
  let isBinary = false;
  if (!TEXT_EXTS.has(ext) && ext !== '.docx' && ext !== '.pptx' && ext !== '.pdf' && !OFFICE_EXCEL_EXTS.has(ext) && !IMAGE_EXTS.has(ext)) {
    isBinary = await sampleIsBinary(resolved);
  }
  const category = categorizeFile(resolved, isBinary);
  return {
    filePath: resolved,
    fileName: path.basename(resolved),
    dirPath: path.dirname(resolved),
    ext,
    size: st.size,
    mtimeMs: st.mtimeMs,
    category,
    supportsOfficePdf: supportsOfficePdf(ext),
    officeCaps: OFFICE_CAPS,
  };
}

async function findRecentFiles(dirPath, limit = 40) {
  const resolvedDir = path.resolve(dirPath || process.cwd());
  const entries = await fs.readdir(resolvedDir, { withFileTypes: true });
  const items = [];
  for (const entry of entries) {
    if (entry.name.startsWith('.') || entry.name === 'node_modules') continue;
    const full = path.join(resolvedDir, entry.name);
    try {
      const st = await fs.stat(full);
      items.push({
        name: entry.name,
        path: full,
        isDir: entry.isDirectory(),
        size: st.size,
        mtimeMs: st.mtimeMs,
        ext: entry.isDirectory() ? '' : path.extname(entry.name).toLowerCase(),
      });
    } catch {}
  }
  items.sort((a, b) => {
    if (a.isDir !== b.isDir) return a.isDir ? -1 : 1;
    return b.mtimeMs - a.mtimeMs;
  });
  return {
    dirPath: resolvedDir,
    parentPath: path.dirname(resolvedDir) !== resolvedDir ? path.dirname(resolvedDir) : null,
    items: items.slice(0, limit),
  };
}

const conversionLocks = new Map();

async function convertOfficeToPdf(sourcePath) {
  const resolved = path.resolve(sourcePath);
  const st = await fs.stat(resolved);
  const ext = path.extname(resolved).toLowerCase();
  if (!supportsOfficePdf(ext)) {
    throw new Error(`No local Microsoft Office handler for ${ext}`);
  }

  const key = createHash('sha1').update(`${resolved}|${st.mtimeMs}|${st.size}`).digest('hex').slice(0, 16);
  const pdfPath = path.join(PDF_CACHE_DIR, `${key}.pdf`);
  if (existsSync(pdfPath)) return pdfPath;
  if (conversionLocks.has(pdfPath)) return conversionLocks.get(pdfPath);

  const job = (async () => {
    const tmpIn = path.join(PDF_CACHE_DIR, `${key}_in_${process.pid}${ext}`);
    const tmpOut = `${pdfPath}.tmp-${process.pid}.pdf`;
    await fs.copyFile(resolved, tmpIn);
    const esc = (s) => s.replace(/'/g, "''");
    const inPs = esc(tmpIn);
    const outPs = esc(tmpOut);
    let script = '';

    if (OFFICE_WORD_EXTS.has(ext)) {
      script = `$ErrorActionPreference='Stop';$w=$null;$d=$null;try{$w=New-Object -ComObject Word.Application;$w.Visible=$false;$w.DisplayAlerts=0;$d=$w.Documents.Open('${inPs}',$false,$true,$false,'','',$false,'','',0,0,$false,$true,0,$true);$d.ExportAsFixedFormat('${outPs}',17)}finally{if($d){try{$d.Close([ref]$false)}catch{};[System.Runtime.Interopservices.Marshal]::ReleaseComObject($d)|Out-Null};if($w){try{$w.Quit([ref]$false)}catch{};[System.Runtime.Interopservices.Marshal]::ReleaseComObject($w)|Out-Null}}`;
    } else if (OFFICE_PPT_EXTS.has(ext)) {
      script = `$ErrorActionPreference='Stop';$p=$null;$r=$null;try{$p=New-Object -ComObject PowerPoint.Application;$p.DisplayAlerts=1;$r=$p.Presentations.Open('${inPs}',-1,0,0);$r.ExportAsFixedFormat('${outPs}',2)}finally{if($r){try{$r.Close()}catch{};[System.Runtime.Interopservices.Marshal]::ReleaseComObject($r)|Out-Null};if($p){try{$p.Quit()}catch{};[System.Runtime.Interopservices.Marshal]::ReleaseComObject($p)|Out-Null}}`;
    } else if (OFFICE_EXCEL_EXTS.has(ext)) {
      script = `$ErrorActionPreference='Stop';$e=$null;$b=$null;try{$e=New-Object -ComObject Excel.Application;$e.Visible=$false;$e.DisplayAlerts=$false;$b=$e.Workbooks.Open('${inPs}',0,$true);$b.ExportAsFixedFormat(0,'${outPs}')}finally{if($b){try{$b.Close($false)}catch{};[System.Runtime.Interopservices.Marshal]::ReleaseComObject($b)|Out-Null};if($e){try{$e.Quit()}catch{};[System.Runtime.Interopservices.Marshal]::ReleaseComObject($e)|Out-Null}}`;
    }

    try {
      const encoded = Buffer.from(script, 'utf16le').toString('base64');
      await execFileAsync(
        'powershell.exe',
        ['-NoProfile', '-NonInteractive', '-ExecutionPolicy', 'Bypass', '-EncodedCommand', encoded],
        { timeout: 60000, windowsHide: true }
      );
      if (!existsSync(tmpOut)) throw new Error('Office PDF export produced no output.');
      await fs.rename(tmpOut, pdfPath);
      return pdfPath;
    } finally {
      try { await fs.unlink(tmpIn); } catch {}
      try { if (existsSync(tmpOut)) await fs.unlink(tmpOut); } catch {}
    }
  })();

  conversionLocks.set(pdfPath, job);
  try {
    return await job;
  } finally {
    conversionLocks.delete(pdfPath);
  }
}

const server = new McpServer({
  name: 'live-doc-preview',
  version: '1.0.0',
});

registerAppResource(
  server,
  'Live Doc Preview UI',
  APP_URI,
  {
    description: 'Universal real-time file preview and review side pane',
    _meta: { ui: { prefersBorder: false } },
  },
  async () => {
    const html = await fs.readFile(APP_HTML_PATH, 'utf8');
    return {
      contents: [{ uri: APP_URI, mimeType: RESOURCE_MIME_TYPE, text: html }],
    };
  }
);

registerAppTool(
  server,
  'preview_file',
  {
    title: '实时文件预览',
    description:
      'Open or update the Live Doc Preview side pane for any local file (.docx, .pptx, .xlsx, .pdf, .md, .html, images, archives, code, binary). Call with {} to open workspace browser.',
    inputSchema: z.object({
      path: z.string().optional(),
      mode: z.enum(['auto', 'office_pdf', 'raw', 'hex']).optional(),
      page: z.number().int().min(1).optional(),
      note: z.string().optional(),
    }),
    _meta: {
      ui: { resourceUri: APP_URI },
      'com.google.antigravity/ui': {
        entrypoints: [
          { type: 'aux_pane', title: '实时预览' },
          { type: 'global', title: '实时预览' },
        ],
      },
    },
  },
  async (args = {}) => {
    const requestedPath = args?.path?.trim();
    const mode = args?.mode || 'auto';
    const page = args?.page;
    const note = args?.note || '';

    const lastState = loadLastPreviewStateSync();
    const targetPath = requestedPath || lastState?.filePath || '';

    if (targetPath && existsSync(targetPath)) {
      const st = statSync(targetPath);
      if (st.isDirectory()) {
        const listing = await findRecentFiles(targetPath, 40);
        return {
          content: [{ type: 'text', text: `Opened folder in Live Doc Preview: ${listing.dirPath}` }],
          structuredContent: { view: 'browser', dirPath: listing.dirPath, listing, officeCaps: OFFICE_CAPS, note },
        };
      }
      const meta = await getFileMeta(targetPath);
      await saveLastPreviewState({ filePath: meta.filePath, updatedAt: Date.now() });
      return {
        content: [{ type: 'text', text: `Live Doc Preview opened for ${meta.fileName} (${meta.category}, ${meta.size} bytes).` }],
        structuredContent: { view: 'file', ...meta, requestedMode: mode, requestedPage: page || 1, note },
      };
    }

    const cwdListing = await findRecentFiles(process.cwd(), 40);
    return {
      content: [{ type: 'text', text: `Opened Live Doc Preview browser at ${cwdListing.dirPath}.` }],
      structuredContent: {
        view: 'browser',
        dirPath: cwdListing.dirPath,
        listing: cwdListing,
        missingPath: requestedPath || '',
        officeCaps: OFFICE_CAPS,
        note,
      },
    };
  }
);

registerAppTool(
  server,
  'app_list_dir',
  {
    title: 'List directory',
    description: 'Browse files and folders from the preview UI.',
    inputSchema: z.object({ dirPath: z.string().optional(), limit: z.number().int().min(1).max(200).optional() }),
    _meta: { ui: { resourceUri: APP_URI, visibility: ['app'] } },
  },
  async ({ dirPath, limit = 80 } = {}) => {
    const listing = await findRecentFiles(dirPath?.trim() || os.homedir(), limit);
    return { content: [{ type: 'text', text: 'ok' }], structuredContent: listing };
  }
);

registerAppTool(
  server,
  'app_poll_file',
  {
    title: 'Poll file changes',
    description: 'Check file mtime/size changes or newer sibling file.',
    inputSchema: z.object({ filePath: z.string(), autoFollowLatest: z.boolean().optional() }),
    _meta: { ui: { resourceUri: APP_URI, visibility: ['app'] } },
  },
  async ({ filePath, autoFollowLatest = false }) => {
    const resolved = path.resolve(filePath);
    let exists = false;
    let mtimeMs = 0;
    let size = 0;
    try {
      const st = await fs.stat(resolved);
      exists = st.isFile();
      mtimeMs = st.mtimeMs;
      size = st.size;
    } catch {}

    let newerSibling = null;
    if (autoFollowLatest) {
      try {
        const dir = path.dirname(resolved);
        const entries = await fs.readdir(dir, { withFileTypes: true });
        let bestMtime = mtimeMs;
        for (const e of entries) {
          if (!e.isFile() || e.name.startsWith('~$') || e.name.startsWith('.')) continue;
          const full = path.join(dir, e.name);
          const st = await fs.stat(full);
          if (st.mtimeMs > bestMtime + 300 && full !== resolved) {
            const cat = categorizeFile(full, false);
            if (cat !== 'binary') {
              bestMtime = st.mtimeMs;
              newerSibling = { filePath: full, fileName: e.name, mtimeMs: st.mtimeMs, size: st.size };
            }
          }
        }
      } catch {}
    }

    return { content: [{ type: 'text', text: 'ok' }], structuredContent: { filePath: resolved, exists, mtimeMs, size, newerSibling } };
  }
);

registerAppTool(
  server,
  'app_get_file_info',
  {
    title: 'Get file metadata',
    description: 'Read metadata, chunk count, and magic header.',
    inputSchema: z.object({ filePath: z.string() }),
    _meta: { ui: { resourceUri: APP_URI, visibility: ['app'] } },
  },
  async ({ filePath }) => {
    const meta = await getFileMeta(filePath);
    await saveLastPreviewState({ filePath: meta.filePath, updatedAt: Date.now() });
    const fh = await fs.open(meta.filePath, 'r');
    let magic = 'Empty File';
    try {
      const head = Buffer.alloc(Math.min(64, meta.size));
      if (head.length > 0) {
        await fh.read(head, 0, head.length, 0);
        magic = detectMagic(head);
      }
    } finally {
      await fh.close();
    }
    return {
      content: [{ type: 'text', text: meta.fileName }],
      structuredContent: { ...meta, magic, chunkSize: CHUNK_SIZE_BYTES, totalChunks: Math.max(1, Math.ceil(meta.size / CHUNK_SIZE_BYTES)) },
    };
  }
);

registerAppTool(
  server,
  'app_read_chunk',
  {
    title: 'Read file chunk',
    description: 'Read base64 chunk or decoded text preview.',
    inputSchema: z.object({
      filePath: z.string(),
      chunkIndex: z.number().int().min(0).optional(),
      asText: z.boolean().optional(),
      maxTextBytes: z.number().int().min(1024).max(400 * 1024).optional(),
    }),
    _meta: { ui: { resourceUri: APP_URI, visibility: ['app'] } },
  },
  async ({ filePath, chunkIndex = 0, asText = false, maxTextBytes = 360 * 1024 }) => {
    const resolved = path.resolve(filePath);
    const st = await fs.stat(resolved);
    if (asText) {
      const readLen = Math.min(st.size, maxTextBytes);
      const fh = await fs.open(resolved, 'r');
      try {
        const buf = Buffer.alloc(readLen);
        if (readLen > 0) await fh.read(buf, 0, readLen, 0);
        const { text, encoding } = decodeTextSmart(buf);
        return { content: [{ type: 'text', text: 'ok' }], structuredContent: { text, encoding, truncated: st.size > readLen, totalBytes: st.size } };
      } finally {
        await fh.close();
      }
    }
    const offset = chunkIndex * CHUNK_SIZE_BYTES;
    const length = Math.max(0, Math.min(CHUNK_SIZE_BYTES, st.size - offset));
    const fh = await fs.open(resolved, 'r');
    try {
      const buf = Buffer.alloc(length);
      if (length > 0) await fh.read(buf, 0, length, offset);
      return { content: [{ type: 'text', text: 'ok' }], structuredContent: { chunkIndex, offset, length, totalBytes: st.size, base64: buf.toString('base64') } };
    } finally {
      await fh.close();
    }
  }
);

registerAppTool(
  server,
  'app_convert_office_pdf',
  {
    title: 'Convert Office file to PDF',
    description: 'Uses local Microsoft Word/PowerPoint/Excel silently to export a layout-accurate PDF.',
    inputSchema: z.object({ filePath: z.string() }),
    _meta: { ui: { resourceUri: APP_URI, visibility: ['app'] } },
  },
  async ({ filePath }) => {
    const pdfPath = await convertOfficeToPdf(filePath);
    const st = await fs.stat(pdfPath);
    return {
      content: [{ type: 'text', text: `Exported PDF: ${pdfPath}` }],
      structuredContent: { pdfPath, size: st.size, totalChunks: Math.max(1, Math.ceil(st.size / CHUNK_SIZE_BYTES)), chunkSize: CHUNK_SIZE_BYTES },
    };
  }
);

async function main() {
  const transport = new StdioServerTransport();
  await server.connect(transport);
}

main().catch((err) => {
  console.error('[live-doc-preview] fatal error:', err);
  process.exit(1);
});
