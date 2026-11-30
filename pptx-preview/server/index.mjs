import { execFile } from 'node:child_process';
import fs from 'node:fs/promises';
import fsSync from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { promisify } from 'node:util';
import { z } from 'zod';
import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import { createRenderer, listSortedImages } from './renderer.mjs';
import { createHistoryStore } from './history.mjs';

const execFileAsync = promisify(execFile);

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const PLUGIN_ROOT = path.resolve(__dirname, '..');

// Parse --data-dir=... (ignore empty expansion e.g. "--data-dir=")
let DATA_DIR = path.join(os.homedir(), '.gemini', 'antigravity', 'plugin_data', 'pptx-preview');
for (const arg of process.argv.slice(2)) {
  if (arg.startsWith('--data-dir=')) {
    const val = arg.slice('--data-dir='.length).trim();
    if (val) {
      DATA_DIR = val;
    }
  }
}
const STATE_FILE = path.join(DATA_DIR, 'state.json');
const APP_HTML_PATH = process.env.PPTX_PREVIEW_APP_HTML || path.join(PLUGIN_ROOT, 'dist', 'app.html');
const APP_URI = 'ui://pptx-preview/app.html';

const SKIP_DIRS = new Set([
  'node_modules', '.git', '.hg', '.svn', '.venv', 'venv', '__pycache__',
  'dist', 'build', '.next', '.nuxt', '.cache', 'Library', 'Applications',
]);

// ---------------------------------------------------------------------------
// Persistent State Helpers
// ---------------------------------------------------------------------------
async function ensureDir(dir) {
  await fs.mkdir(dir, { recursive: true });
}

async function readState() {
  try {
    const raw = await fs.readFile(STATE_FILE, 'utf8');
    return JSON.parse(raw);
  } catch {
    return { lastFile: null, recentFiles: [], recentDirs: [] };
  }
}

async function writeState(patch) {
  await ensureDir(DATA_DIR);
  const prev = await readState();
  const next = { ...prev, ...patch };
  await fs.writeFile(STATE_FILE, JSON.stringify(next, null, 2), 'utf8');
  return next;
}

async function recordOpenedFile(filePath) {
  const abs = path.resolve(filePath);
  const dir = path.dirname(abs);
  const st = await readState();
  const recentFiles = [abs, ...(st.recentFiles || []).filter((f) => f !== abs)].slice(0, 20);
  const recentDirs = [dir, ...(st.recentDirs || []).filter((d) => d !== dir)].slice(0, 12);
  await writeState({ lastFile: abs, recentFiles, recentDirs });
}

async function recordPreviewCommand(filePath, slide = null) {
  const abs = path.resolve(filePath);
  const st = await readState();
  const seq = Number(st.previewSeq || 0) + 1;
  const previewCommand = {
    seq,
    path: abs,
    slide: typeof slide === 'number' && slide >= 1 ? slide : null,
    ts: Date.now(),
  };
  await writeState({ previewSeq: seq, previewCommand });
  return previewCommand;
}

// ---------------------------------------------------------------------------
// PPTX Rendering + Incremental Caching Engine
// ---------------------------------------------------------------------------
let sofficeQueue = Promise.resolve();

function runSofficeSerialized(fn) {
  const next = sofficeQueue.then(fn, fn);
  sofficeQueue = next.catch(() => {});
  return next;
}

const { renderDeck } = createRenderer({
  dataDir: DATA_DIR,
  runSofficeSerialized,
});

const historyStore = createHistoryStore({ dataDir: DATA_DIR });

async function readLatestCachedMeta(absPath) {
  try {
    const idxRaw = await fs.readFile(path.join(DATA_DIR, 'latest_by_path.json'), 'utf8');
    const idx = JSON.parse(idxRaw);
    const entry = idx?.[absPath];
    if (!entry?.cacheDir) return null;
    const readyRaw = await fs.readFile(path.join(entry.cacheDir, 'ready.json'), 'utf8');
    return JSON.parse(readyRaw);
  } catch {
    return null;
  }
}

// ---------------------------------------------------------------------------
// PPTX Discovery
// ---------------------------------------------------------------------------
async function scanDirForPptx(rootDir, maxDepth = 4, found = [], depth = 0) {
  if (depth > maxDepth || found.length >= 60) return found;
  let entries;
  try {
    entries = await fs.readdir(rootDir, { withFileTypes: true });
  } catch {
    return found;
  }
  for (const ent of entries) {
    if (ent.name.startsWith('~$') || ent.name.startsWith('.~')) continue; // skip Office/WPS temp lock files
    const full = path.join(rootDir, ent.name);
    if (ent.isDirectory()) {
      if (ent.name.startsWith('.') || SKIP_DIRS.has(ent.name)) continue;
      await scanDirForPptx(full, maxDepth, found, depth + 1);
    } else if (ent.isFile() && /\.(pptx|ppt)$/i.test(ent.name)) {
      try {
        const st = await fs.stat(full);
        found.push({
          path: full,
          name: ent.name,
          dir: path.dirname(full),
          size: st.size,
          mtimeMs: st.mtimeMs,
        });
      } catch {
        // ignore unreadable file
      }
    }
  }
  return found;
}

async function getClientRoots(mcpServer) {
  try {
    const res = await Promise.race([
      mcpServer.server.listRoots(),
      new Promise((_, rej) => setTimeout(() => rej(new Error('roots timeout')), 800)),
    ]);
    if (res && Array.isArray(res.roots)) {
      return res.roots
        .map((r) => r.uri)
        .filter((u) => typeof u === 'string' && u.startsWith('file://'))
        .map((u) => fileURLToPath(u));
    }
  } catch {
    // client may not support roots
  }
  return [];
}

async function discoverPptxFiles(mcpServer, extraDir = null) {
  const roots = await getClientRoots(mcpServer);
  const state = await readState();

  const searchDirs = new Set();
  if (extraDir) {
    try {
      const st = await fs.stat(extraDir);
      searchDirs.add(st.isDirectory() ? path.resolve(extraDir) : path.dirname(path.resolve(extraDir)));
    } catch {
      // ignore
    }
  }
  for (const r of roots) searchDirs.add(path.resolve(r));

  const cwd = process.cwd();
  if (cwd && cwd !== '/' && cwd !== os.homedir() && cwd !== PLUGIN_ROOT) {
    searchDirs.add(path.resolve(cwd));
  }
  for (const d of state.recentDirs || []) {
    if (fsSync.existsSync(d)) searchDirs.add(path.resolve(d));
  }

  // Fallback: scan ~/Documents/antigravity if nothing else found yet
  if (searchDirs.size === 0) {
    const agyDocs = path.join(os.homedir(), 'Documents', 'antigravity');
    if (fsSync.existsSync(agyDocs)) searchDirs.add(agyDocs);
  }

  const byPath = new Map();

  // Include existing recent files first
  for (const f of state.recentFiles || []) {
    try {
      const st = await fs.stat(f);
      if (st.isFile()) {
        byPath.set(f, {
          path: f,
          name: path.basename(f),
          dir: path.dirname(f),
          size: st.size,
          mtimeMs: st.mtimeMs,
        });
      }
    } catch {
      // file deleted
    }
  }

  for (const dir of searchDirs) {
    const list = await scanDirForPptx(dir, 4);
    for (const item of list) {
      byPath.set(item.path, item);
    }
  }

  // If still empty, do a gentle scan of ~/Documents (depth 3)
  if (byPath.size === 0) {
    const docsDir = path.join(os.homedir(), 'Documents');
    const list = await scanDirForPptx(docsDir, 3);
    for (const item of list) byPath.set(item.path, item);
  }

  const files = Array.from(byPath.values()).sort((a, b) => b.mtimeMs - a.mtimeMs);
  return { files, roots: Array.from(searchDirs), lastFile: state.lastFile };
}

// ---------------------------------------------------------------------------
// Build MCP Server
// ---------------------------------------------------------------------------
const mcp = new McpServer(
  { name: 'pptx-preview', version: '1.0.0' },
  { capabilities: { resources: {}, tools: {} } }
);

// 1. UI HTML Resource (read fresh on open for easy iteration)
mcp.registerResource(
  'PPTX Preview App',
  APP_URI,
  {
    mimeType: 'text/html;profile=mcp-app',
    description: 'Interactive PPTX slide previewer UI',
    _meta: {
      ui: {
        prefersBorder: false,
      },
    },
  },
  async () => {
    const html = await fs.readFile(APP_HTML_PATH, 'utf8');
    return {
      contents: [
        {
          uri: APP_URI,
          mimeType: 'text/html;profile=mcp-app',
          text: html,
        },
      ],
    };
  }
);

// 2. Main Entrypoint Tool (appears in "+" -> Plugins -> PPT 预览 & sidebar)
mcp.registerTool(
  'preview_pptx',
  {
    title: 'PPT 预览',
    description:
      '打开本地 PPTX 幻灯片高清预览面板。可传入具体的 .pptx 文件路径或目录路径，并可附带本轮修订说明以展示在右侧修订历史中。',
    inputSchema: {
      path: z.string().optional().describe('可选：.pptx 文件绝对路径或所在目录路径'),
      slide: z.number().int().min(1).optional().describe('可选：打开后默认跳转到的页码（从 1 开始）'),
      revisionSummary: z.string().optional().describe('可选：本轮修改的整体修订说明（显示在右侧「修订历史」面板）'),
      revisionChanges: z
        .array(
          z.object({
            page: z.number().int().min(1),
            note: z.string(),
          })
        )
        .optional()
        .describe('可选：逐页修订说明列表（[{ page, note }]）'),
    },
    _meta: {
      ui: { resourceUri: APP_URI },
      'com.google.antigravity/ui': {
        entrypoints: [
          { type: 'aux_pane', title: 'PPT 预览' },
          { type: 'global', title: 'PPT 预览' },
        ],
      },
    },
  },
  async (args = {}) => {
    const inputPath = typeof args?.path === 'string' && args.path.trim() ? args.path.trim() : null;
    const requestedSlide = typeof args?.slide === 'number' && args.slide >= 1 ? args.slide : null;
    const revisionSummary = typeof args?.revisionSummary === 'string' ? args.revisionSummary.trim() : '';
    const revisionChanges = Array.isArray(args?.revisionChanges) ? args.revisionChanges : [];

    let selectedFile = null;
    let extraDir = null;
    let selectedStat = null;

    if (inputPath) {
      const resolved = path.resolve(inputPath.replace(/^file:\/\//, ''));
      try {
        const st = await fs.stat(resolved);
        if (st.isFile() && /\.(pptx|ppt)$/i.test(resolved)) {
          selectedFile = resolved;
          selectedStat = st;
          extraDir = path.dirname(resolved);
          await recordOpenedFile(resolved);
        } else if (st.isDirectory()) {
          extraDir = resolved;
        }
      } catch {
        // invalid path handled gracefully below
      }
    }

    const { files, roots, lastFile } = await discoverPptxFiles(mcp, extraDir);
    if (!selectedFile) {
      if (lastFile && files.some((f) => f.path === lastFile)) {
        selectedFile = lastFile;
      } else if (files.length > 0) {
        selectedFile = files[0].path;
      }
      if (selectedFile) {
        try {
          selectedStat = await fs.stat(selectedFile);
        } catch {
          selectedStat = null;
        }
      }
    }

    if (selectedFile && (revisionSummary || revisionChanges.length > 0)) {
      try {
        await historyStore.attachRevisionHint(
          selectedFile,
          { summary: revisionSummary, changes: revisionChanges },
          selectedStat
        );
      } catch {
        // non-fatal
      }
    }

    let previewCmd = null;
    if (selectedFile) {
      try {
        previewCmd = await recordPreviewCommand(selectedFile, requestedSlide);
      } catch {
        // non-fatal
      }
    }

    const summary = selectedFile
      ? `已在 PPT 预览面板中加载：${path.basename(selectedFile)}（共发现 ${files.length} 个 PPT 文件）。`
      : `已打开 PPT 预览面板，当前目录暂未发现 .pptx 文件，可在顶部输入框中填写本地文件路径。`;

    return {
      content: [{ type: 'text', text: summary }],
      structuredContent: {
        selectedFile,
        requestedSlide,
        previewSeq: previewCmd?.seq || 0,
        previewCommand: previewCmd,
        revisionHintApplied: Boolean(revisionSummary || revisionChanges.length > 0),
        files,
        roots,
      },
    };
  }
);

// 3. App-only Tool: List PPTX files in workspace or specified directory
mcp.registerTool(
  'pptx_list_files',
  {
    title: 'List PPTX Files',
    description: 'Scan workspace roots or a specified directory for PPTX files.',
    inputSchema: {
      dir: z.string().optional(),
    },
    _meta: { ui: { visibility: ['app'] } },
  },
  async (args = {}) => {
    const dir = typeof args?.dir === 'string' && args.dir.trim() ? args.dir.trim() : null;
    const { files, roots, lastFile } = await discoverPptxFiles(mcp, dir);
    const state = await readState();
    return {
      content: [{ type: 'text', text: `Found ${files.length} files` }],
      structuredContent: {
        files,
        roots,
        lastFile,
        previewCommand: state.previewCommand || null,
      },
    };
  }
);

// 4. App-only Tool: Render/Load a PPTX deck and return slide metadata
mcp.registerTool(
  'pptx_load_deck',
  {
    title: 'Load PPTX Deck',
    description: 'Render (or hit cache for) a PPTX file and return slide count, titles, and speaker notes.',
    inputSchema: {
      path: z.string(),
      force: z.boolean().optional(),
      targetSlide: z.number().int().min(1).optional(),
    },
    _meta: { ui: { visibility: ['app'] } },
  },
  async ({ path: rawPath, force = false, targetSlide }) => {
    const absPath = path.resolve(rawPath.trim().replace(/^file:\/\//, ''));
    const deck = await renderDeck(absPath, {
      force: Boolean(force),
      targetSlide: typeof targetSlide === 'number' ? targetSlide : null,
    });
    await recordOpenedFile(absPath);
    let revisionCount = 0;
    try {
      const hDoc = await historyStore.recordSnapshot(absPath, deck);
      revisionCount = hDoc?.revisions?.length || 0;
    } catch {
      // non-fatal
    }
    return {
      content: [{ type: 'text', text: `Loaded ${deck.name} (${deck.totalSlides} slides)` }],
      structuredContent: {
        path: deck.path,
        name: deck.name,
        dir: deck.dir,
        size: deck.size,
        mtimeMs: deck.mtimeMs,
        totalSlides: deck.totalSlides,
        slides: deck.slides,
        changedSlides: deck.changedSlides || [],
        autoJumpSlide: deck.autoJumpSlide ?? null,
        renderMode: deck.renderMode || 'full',
        workersUsed: deck.workersUsed ?? 1,
        cached: deck.cached,
        renderMs: deck.renderMs,
        revisionCount,
      },
    };
  }
);

// 5. App-only Tool: Fetch one high-res slide PNG as base64 data URL
mcp.registerTool(
  'pptx_get_slide',
  {
    title: 'Get Slide Image',
    description: 'Return base64 PNG data URL for a single slide.',
    inputSchema: {
      path: z.string(),
      slide: z.number().int().min(1),
    },
    _meta: { ui: { visibility: ['app'] } },
  },
  async ({ path: rawPath, slide }) => {
    const absPath = path.resolve(rawPath.trim().replace(/^file:\/\//, ''));
    const deck = await renderDeck(absPath, false);
    const slideImgs = await listSortedImages(deck.cacheDir, 'slide', 'png');
    const idx = Math.min(Math.max(1, slide), slideImgs.length) - 1;
    const buf = await fs.readFile(slideImgs[idx].full);
    const dataUrl = `data:image/png;base64,${buf.toString('base64')}`;
    const meta = deck.slides[idx] || { index: idx + 1, title: `第 ${idx + 1} 页`, notes: '' };
    return {
      content: [{ type: 'text', text: `Slide ${idx + 1}/${slideImgs.length}` }],
      structuredContent: {
        path: absPath,
        slide: idx + 1,
        totalSlides: slideImgs.length,
        dataUrl,
        title: meta.title,
        notes: meta.notes,
      },
    };
  }
);

// 6. App-only Tool: Fetch batch of lightweight JPEG thumbnails
mcp.registerTool(
  'pptx_get_thumbs',
  {
    title: 'Get Slide Thumbnails',
    description: 'Return lightweight JPEG thumbnail data URLs for a slice of slides.',
    inputSchema: {
      path: z.string(),
      start: z.number().int().min(1).optional(),
      count: z.number().int().min(1).max(16).optional(),
    },
    _meta: { ui: { visibility: ['app'] } },
  },
  async ({ path: rawPath, start = 1, count = 12 }) => {
    const absPath = path.resolve(rawPath.trim().replace(/^file:\/\//, ''));
    const deck = await renderDeck(absPath, false);
    const thumbImgs = await listSortedImages(deck.cacheDir, 'thumb', 'jpg');
    const begin = Math.max(0, start - 1);
    const slice = thumbImgs.slice(begin, begin + count);
    const thumbs = await Promise.all(
      slice.map(async (item, i) => {
        const buf = await fs.readFile(item.full);
        return {
          slide: begin + i + 1,
          dataUrl: `data:image/jpeg;base64,${buf.toString('base64')}`,
        };
      })
    );
    return {
      content: [{ type: 'text', text: `Returned ${thumbs.length} thumbnails` }],
      structuredContent: {
        path: absPath,
        totalSlides: thumbImgs.length,
        thumbs,
      },
    };
  }
);

// 7. App-only Tool: Export sibling PDF next to the PPTX
mcp.registerTool(
  'pptx_export_pdf',
  {
    title: 'Export PDF',
    description: 'Copy rendered PDF next to the PPTX file so it can be opened in native PDF viewer.',
    inputSchema: {
      path: z.string(),
    },
    _meta: { ui: { visibility: ['app'] } },
  },
  async ({ path: rawPath }) => {
    const absPath = path.resolve(rawPath.trim().replace(/^file:\/\//, ''));
    const deck = await renderDeck(absPath, false);
    const cachedPdf = path.join(deck.cacheDir, deck.pdfName);
    const outPdf = absPath.replace(/\.(pptx|ppt)$/i, '.pdf');
    await fs.copyFile(cachedPdf, outPdf);
    const pdfUri = `file://${encodeURI(outPdf)}`;
    return {
      content: [{ type: 'text', text: `Exported PDF to ${outPdf}` }],
      structuredContent: {
        pdfPath: outPdf,
        pdfUri,
      },
    };
  }
);

// 8. App-only Tool: Reveal the PPTX file in OS file manager
mcp.registerTool(
  'pptx_reveal_in_folder',
  {
    title: 'Reveal in Folder',
    description: 'Open the containing folder in Finder/Explorer and select the active PPTX file.',
    inputSchema: {
      path: z.string(),
    },
    _meta: { ui: { visibility: ['app'] } },
  },
  async ({ path: rawPath }) => {
    const absPath = path.resolve(rawPath.trim().replace(/^file:\/\//, ''));
    const dirPath = path.dirname(absPath);

    let targetExists = false;
    try {
      await fs.stat(absPath);
      targetExists = true;
    } catch {
      targetExists = false;
    }
    if (!targetExists) {
      await fs.stat(dirPath);
    }

    if (process.platform === 'darwin') {
      await execFileAsync('open', targetExists ? ['-R', absPath] : [dirPath]);
    } else if (process.platform === 'win32') {
      try {
        await execFileAsync('explorer.exe', targetExists ? [`/select,${absPath}`] : [dirPath]);
      } catch {
        // explorer.exe commonly returns exit code 1 even after opening the folder window
      }
    } else {
      await execFileAsync('xdg-open', [dirPath]);
    }

    const targetPath = targetExists ? absPath : dirPath;
    return {
      content: [{ type: 'text', text: `Revealed ${targetPath}` }],
      structuredContent: {
        dirPath,
        targetPath,
      },
    };
  }
);

// 9. App-only Tool: Get persisted revision history for a PPTX
mcp.registerTool(
  'pptx_get_history',
  {
    title: 'Get Revision History',
    description: 'Fetch revision history and per-slide change explanations for a PPTX file.',
    inputSchema: {
      path: z.string(),
    },
    _meta: { ui: { visibility: ['app'] } },
  },
  async ({ path: rawPath }) => {
    const absPath = path.resolve(rawPath.trim().replace(/^file:\/\//, ''));
    const latestMeta = await readLatestCachedMeta(absPath);
    const hist = await historyStore.getHistory(absPath, latestMeta);
    return {
      content: [{ type: 'text', text: `Loaded ${hist.totalRevisions} revisions` }],
      structuredContent: hist,
    };
  }
);

// 10. Model Tool: Record/attach AI-summarized revision notes for a PPTX batch
mcp.registerTool(
  'pptx_record_revision',
  {
    title: 'Record Revision Summary',
    description: '由 AI 为指定 PPTX 文件的当前或最近修订批次补充整体修改总结与逐页修订说明，展示在右侧「修订历史」面板中。',
    inputSchema: {
      path: z.string(),
      revisionSummary: z.string().describe('本轮修改的整体修订说明'),
      revisionChanges: z
        .array(
          z.object({
            page: z.number().int().min(1),
            note: z.string(),
          })
        )
        .optional()
        .describe('可选：按页码列出的逐页改动要点'),
    },
    _meta: { ui: { visibility: ['model'] } },
  },
  async ({ path: rawPath, revisionSummary, revisionChanges = [] }) => {
    const absPath = path.resolve(rawPath.trim().replace(/^file:\/\//, ''));
    let diskStat = null;
    try {
      diskStat = await fs.stat(absPath);
    } catch {
      diskStat = null;
    }
    const latestMeta = await readLatestCachedMeta(absPath);
    await historyStore.attachRevisionHint(
      absPath,
      { summary: revisionSummary, changes: revisionChanges },
      diskStat
    );
    const hist = await historyStore.getHistory(absPath, latestMeta);
    return {
      content: [{ type: 'text', text: `Recorded AI revision summary (total ${hist.totalRevisions} batches)` }],
      structuredContent: hist,
    };
  }
);

// Start stdio transport
const transport = new StdioServerTransport();
await mcp.connect(transport);
