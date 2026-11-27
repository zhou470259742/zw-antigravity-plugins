import crypto from 'node:crypto';
import { execFile } from 'node:child_process';
import fs from 'node:fs/promises';
import fsSync from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { promisify } from 'node:util';

const execFileAsync = promisify(execFile);

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

export const META_VERSION = 5;
export const HI_DPI = 216;
export const LO_DPI = 48;

function resolveBinary(name, candidates) {
  for (const c of candidates) {
    if (fsSync.existsSync(c)) return c;
  }
  return name;
}

export const SOFFICE_BIN = resolveBinary('soffice', [
  '/opt/homebrew/bin/soffice',
  '/usr/local/bin/soffice',
  '/Applications/LibreOffice.app/Contents/MacOS/soffice',
]);

export const PDFTOPPM_BIN = resolveBinary('pdftoppm', [
  '/opt/homebrew/bin/pdftoppm',
  '/usr/local/bin/pdftoppm',
  '/usr/bin/pdftoppm',
]);

export const PYTHON_BIN = resolveBinary('python3', [
  '/usr/bin/python3',
  '/opt/homebrew/bin/python3',
  '/usr/local/bin/python3',
]);

const ENGINE_PY = path.join(__dirname, 'ppt_engine.py');
const EXTRACT_META_PY = path.join(__dirname, 'extract_meta.py');

export function resolveNativeLibreOfficeProfile() {
  if (process.platform === 'darwin') {
    return path.join(os.homedir(), 'Library', 'Application Support', 'LibreOffice', '4');
  }
  if (process.platform === 'win32') {
    const appData = process.env.APPDATA || path.join(os.homedir(), 'AppData', 'Roaming');
    return path.join(appData, 'LibreOffice', '4');
  }
  return path.join(os.homedir(), '.config', 'libreoffice', '4');
}

export function getRecommendedWorkerCount() {
  const cpus = Math.max(2, os.cpus()?.length || 4);
  const memGb = Math.max(4, Math.floor(os.totalmem() / (1024 ** 3)));
  return Math.max(2, Math.min(4, Math.floor(cpus / 2), Math.floor(memGb / 4) || 3));
}

export function computeCacheKey(absPath, stat) {
  return crypto
    .createHash('sha256')
    .update(`${absPath}|${stat.size}|${Math.floor(stat.mtimeMs)}`)
    .digest('hex')
    .slice(0, 20);
}

export async function listSortedImages(dir, prefix, ext) {
  const entries = await fs.readdir(dir);
  const re = new RegExp(`^${prefix}-(\\d+)\\.${ext}$`);
  return entries
    .map((name) => {
      const m = name.match(re);
      return m ? { num: parseInt(m[1], 10), name, full: path.join(dir, name) } : null;
    })
    .filter(Boolean)
    .sort((a, b) => a.num - b.num);
}

/**
 * LPT (Longest Processing Time first) greedy bin-packing of slide indices across workers
 * using per-slide media weight so heavy media slides spread onto separate cores.
 */
export function packSlidesIntoChunks(slideIndices, slideWeights = [], maxWorkers = 4) {
  const uniq = Array.from(new Set(slideIndices)).sort((a, b) => a - b);
  if (uniq.length <= 1 || maxWorkers <= 1) {
    return uniq.length ? [uniq] : [];
  }
  const bucketCount = Math.min(maxWorkers, uniq.length);
  const weightOf = (idx) => {
    const raw = Number(slideWeights[idx - 1]);
    return Number.isFinite(raw) && raw > 0 ? Math.max(250_000, raw) : 250_000;
  };

  const buckets = Array.from({ length: bucketCount }, () => ({ slides: [], totalWeight: 0 }));
  const byWeightDesc = [...uniq].sort((a, b) => weightOf(b) - weightOf(a) || a - b);

  for (const sIdx of byWeightDesc) {
    let minBucket = buckets[0];
    for (let i = 1; i < buckets.length; i++) {
      if (buckets[i].totalWeight < minBucket.totalWeight) {
        minBucket = buckets[i];
      }
    }
    minBucket.slides.push(sIdx);
    minBucket.totalWeight += weightOf(sIdx);
  }

  return buckets
    .filter((b) => b.slides.length > 0)
    .map((b) => b.slides.sort((a, b) => a - b))
    .sort((a, b) => a[0] - b[0]);
}

/**
 * Pure diff planner between previous cached deck metadata and newly inspected deck.
 * Returns { changedSlides, autoJumpSlide, dirtySlides, mapping, canIncremental }.
 */
export function computeSlideDiff(prevMeta, inspected, prevFilesReady = false, targetSlide = null) {
  const totalSlides = inspected.totalSlides || 0;
  const newHashes = inspected.slideHashes || [];
  const slideHasSlideNum = inspected.slideHasSlideNum || [];

  const fullFallback = (changedSlides = [], autoJumpSlide = null) => ({
    changedSlides,
    autoJumpSlide: targetSlide ?? autoJumpSlide ?? (changedSlides[0] ?? null),
    dirtySlides: Array.from({ length: totalSlides }, (_, i) => i + 1),
    mapping: Array.from({ length: totalSlides }, (_, i) => ({ source: 'sub', subIndex: i + 1 })),
    canIncremental: false,
  });

  if (
    !inspected.isPptx ||
    !prevMeta ||
    !Array.isArray(prevMeta.slideHashes) ||
    prevMeta.slideHashes.length === 0
  ) {
    return fullFallback(targetSlide ? [targetSlide] : [], targetSlide);
  }

  const prevHashes = prevMeta.slideHashes;
  const prevTotal = prevHashes.length;
  const sameCount = totalSlides === prevTotal;
  const globalMatches = Boolean(inspected.globalHash && prevMeta.globalHash === inspected.globalHash);

  const prevBuckets = new Map();
  for (let i = 0; i < prevTotal; i++) {
    const h = prevHashes[i];
    if (!prevBuckets.has(h)) prevBuckets.set(h, []);
    prevBuckets.get(h).push(i + 1);
  }

  const matchedOldIdx = new Array(totalSlides).fill(null);
  const usedPrev = new Set();

  // Pass 1: exact same index matches first
  const minLen = Math.min(totalSlides, prevTotal);
  for (let i = 0; i < minLen; i++) {
    if (newHashes[i] === prevHashes[i]) {
      matchedOldIdx[i] = i + 1;
      usedPrev.add(i + 1);
    }
  }

  // Pass 2: match moved slides if slide does NOT contain dynamic slidenum
  for (let i = 0; i < totalSlides; i++) {
    if (matchedOldIdx[i] !== null) continue;
    if (slideHasSlideNum[i]) continue;
    const candidates = prevBuckets.get(newHashes[i]) || [];
    const freeIdx = candidates.find((c) => !usedPrev.has(c));
    if (freeIdx !== undefined) {
      matchedOldIdx[i] = freeIdx;
      usedPrev.add(freeIdx);
    }
  }

  // Identify changedSlides for UI auto-jump & thumbnail highlight
  const changedSlides = [];
  for (let i = 0; i < totalSlides; i++) {
    if (sameCount) {
      if (newHashes[i] !== prevHashes[i]) changedSlides.push(i + 1);
    } else {
      if (matchedOldIdx[i] === null) changedSlides.push(i + 1);
    }
  }
  if (targetSlide && targetSlide >= 1 && targetSlide <= totalSlides && !changedSlides.includes(targetSlide)) {
    changedSlides.push(targetSlide);
    changedSlides.sort((a, b) => a - b);
  }

  let firstPosDiff = null;
  for (let i = 0; i < minLen; i++) {
    if (newHashes[i] !== prevHashes[i]) {
      firstPosDiff = i + 1;
      break;
    }
  }
  if (firstPosDiff === null && totalSlides !== prevTotal) {
    firstPosDiff = Math.min(minLen + 1, totalSlides);
  }

  const autoJumpSlide =
    targetSlide && targetSlide >= 1 && targetSlide <= totalSlides
      ? targetSlide
      : changedSlides.length > 0
        ? changedSlides[0]
        : firstPosDiff !== null && totalSlides > 0
          ? Math.min(firstPosDiff, totalSlides)
          : null;

  if (!globalMatches || !prevFilesReady || totalSlides === 0) {
    return fullFallback(changedSlides, autoJumpSlide);
  }

  // Any unmatched slide, shifted slidenum, or explicitly forced targetSlide is dirty
  const dirtySlides = [];
  let hasSlideNumInDirty = false;
  for (let i = 0; i < totalSlides; i++) {
    const newIdx = i + 1;
    const oldIdx = matchedOldIdx[i];
    const forcedThis = targetSlide === newIdx;
    if (oldIdx === null || (slideHasSlideNum[i] && oldIdx !== newIdx) || forcedThis) {
      dirtySlides.push(newIdx);
      if (slideHasSlideNum[i]) hasSlideNumInDirty = true;
    }
  }

  if (hasSlideNumInDirty) {
    return fullFallback(changedSlides, autoJumpSlide);
  }

  // If literally every slide needs re-rendering, use full parallel path directly
  if (dirtySlides.length >= totalSlides && totalSlides > 1) {
    return fullFallback(changedSlides, autoJumpSlide);
  }

  const mapping = [];
  let subSeq = 0;
  const dirtySet = new Set(dirtySlides);
  for (let i = 0; i < totalSlides; i++) {
    const newIdx = i + 1;
    if (dirtySet.has(newIdx)) {
      subSeq += 1;
      mapping.push({ source: 'sub', subIndex: subSeq });
    } else {
      mapping.push({ source: 'prev', prevIndex: matchedOldIdx[i] });
    }
  }

  return {
    changedSlides,
    autoJumpSlide,
    dirtySlides,
    mapping,
    canIncremental: true,
  };
}

export function createRenderer({ dataDir, runSofficeSerialized }) {
  const cacheRoot = path.join(dataDir, 'cache');
  const latestIndexFile = path.join(dataDir, 'latest_by_path.json');
  const profilesRoot = path.join(dataDir, 'lo_profiles');
  const poolSize = getRecommendedWorkerCount();
  const inFlightByCacheKey = new Map();
  let indexWriteQueue = Promise.resolve();

  // Fixed-capacity worker slot pool for parallel LibreOffice instances
  const slotBusy = new Array(poolSize).fill(false);
  const slotWaiters = [];

  async function acquireWorkerSlot() {
    for (let i = 0; i < poolSize; i++) {
      if (!slotBusy[i]) {
        slotBusy[i] = true;
        return i;
      }
    }
    return new Promise((resolve) => {
      slotWaiters.push(resolve);
    });
  }

  function releaseWorkerSlot(slot) {
    const nextWaiter = slotWaiters.shift();
    if (nextWaiter) {
      nextWaiter(slot);
    } else {
      slotBusy[slot] = false;
    }
  }

  async function getNativeProfileSig(nativeDir) {
    try {
      const stDir = await fs.stat(nativeDir);
      if (!stDir.isDirectory()) return null;
      const regFile = path.join(nativeDir, 'user', 'registrymodifications.xcu');
      try {
        const stReg = await fs.stat(regFile);
        return `reg:${Math.floor(stReg.mtimeMs)}:${stReg.size}`;
      } catch {
        return `dir:${Math.floor(stDir.mtimeMs)}`;
      }
    } catch {
      return null;
    }
  }

  async function prepareClonedWorkerProfile(slot) {
    const nativeDir = resolveNativeLibreOfficeProfile();
    const nativeSig = await getNativeProfileSig(nativeDir);
    if (!nativeSig) return null;

    await fs.mkdir(profilesRoot, { recursive: true });
    const workerDir = path.join(profilesRoot, `worker-${slot}`);
    const sigFile = path.join(workerDir, '.cloned_sig.json');

    let curSig = null;
    try {
      const parsed = JSON.parse(await fs.readFile(sigFile, 'utf8'));
      curSig = parsed?.nativeSig || null;
    } catch {
      curSig = null;
    }

    if (curSig !== nativeSig) {
      const stagingDir = `${workerDir}.__staging_${Date.now()}`;
      await fs.rm(stagingDir, { recursive: true, force: true }).catch(() => {});
      await fs.cp(nativeDir, stagingDir, {
        recursive: true,
        filter: (src) => {
          const base = path.basename(src);
          return base !== '.lock' && !base.endsWith('.tmp');
        },
      });
      await fs.writeFile(path.join(stagingDir, '.cloned_sig.json'), JSON.stringify({ nativeSig }), 'utf8');
      await fs.rm(workerDir, { recursive: true, force: true }).catch(() => {});
      await fs.rename(stagingDir, workerDir);
    }

    // Clear any stale lock left by a crash before launching LibreOffice
    await fs.rm(path.join(workerDir, '.lock'), { force: true }).catch(() => {});
    return workerDir;
  }

  async function ensureDir(dir) {
    await fs.mkdir(dir, { recursive: true });
  }

  async function readLatestIndex() {
    try {
      const raw = await fs.readFile(latestIndexFile, 'utf8');
      const parsed = JSON.parse(raw);
      return parsed && typeof parsed === 'object' ? parsed : {};
    } catch {
      return {};
    }
  }

  function updateLatestIndex(absPath, entry) {
    indexWriteQueue = indexWriteQueue
      .then(async () => {
        await ensureDir(dataDir);
        const cur = await readLatestIndex();
        cur[absPath] = entry;
        const tmp = `${latestIndexFile}.tmp`;
        await fs.writeFile(tmp, JSON.stringify(cur, null, 2), 'utf8');
        await fs.rename(tmp, latestIndexFile);
      })
      .catch(() => {});
    return indexWriteQueue;
  }

  async function cleanupOldCaches(maxUnpinnedDirs = 12) {
    try {
      const index = await readLatestIndex();
      const pinnedKeys = new Set(Object.values(index).map((v) => v?.key).filter(Boolean));
      const entries = await fs.readdir(cacheRoot, { withFileTypes: true }).catch(() => []);
      const dirs = [];
      for (const ent of entries) {
        if (!ent.isDirectory()) continue;
        const full = path.join(cacheRoot, ent.name);
        try {
          const st = await fs.stat(full);
          dirs.push({ key: ent.name, full, mtimeMs: st.mtimeMs });
        } catch {
          // ignore
        }
      }
      dirs.sort((a, b) => b.mtimeMs - a.mtimeMs);
      let unpinnedSeen = 0;
      for (const d of dirs) {
        if (pinnedKeys.has(d.key)) continue;
        unpinnedSeen += 1;
        if (unpinnedSeen > maxUnpinnedDirs) {
          await fs.rm(d.full, { recursive: true, force: true }).catch(() => {});
        }
      }
    } catch {
      // non-fatal GC
    }
  }

  async function inspectDeck(absPath) {
    const { stdout } = await execFileAsync(PYTHON_BIN, [ENGINE_PY, 'inspect', absPath], {
      timeout: 30000,
      maxBuffer: 8 * 1024 * 1024,
    });
    return JSON.parse(stdout.trim());
  }

  async function extractLegacyMeta(absPath) {
    try {
      const { stdout } = await execFileAsync(PYTHON_BIN, [EXTRACT_META_PY, absPath], {
        timeout: 15000,
        maxBuffer: 4 * 1024 * 1024,
      });
      const parsed = JSON.parse(stdout.trim() || '[]');
      return Array.isArray(parsed) ? parsed : [];
    } catch {
      return [];
    }
  }

  async function convertToPdfSerialized(srcPath, outDir) {
    await runSofficeSerialized(async () => {
      await execFileAsync(
        SOFFICE_BIN,
        ['--headless', '--nologo', '--nofirststartwizard', '--convert-to', 'pdf', '--outdir', outDir, srcPath],
        {
          timeout: 180000,
          maxBuffer: 8 * 1024 * 1024,
          env: {
            ...process.env,
            HOME: process.env.HOME || os.homedir(),
            LANG: 'zh_CN.UTF-8',
            LC_ALL: 'zh_CN.UTF-8',
          },
        }
      );
    });
    const files = await fs.readdir(outDir);
    const pdfName = files.find((f) => f.toLowerCase().endsWith('.pdf'));
    if (!pdfName) {
      throw new Error('LibreOffice 未能生成 PDF 文件，请确认文件未损坏且 LibreOffice 可正常运行。');
    }
    return pdfName;
  }

  async function convertToPdfWithWorker(srcPath, outDir) {
    const slot = await acquireWorkerSlot();
    try {
      const clonedProfile = await prepareClonedWorkerProfile(slot);
      if (!clonedProfile) {
        return await convertToPdfSerialized(srcPath, outDir);
      }

      const args = [
        '--headless',
        '--nologo',
        '--nofirststartwizard',
        `-env:UserInstallation=${pathToFileURL(clonedProfile).href}`,
        '--convert-to',
        'pdf',
        '--outdir',
        outDir,
        srcPath,
      ];

      await execFileAsync(SOFFICE_BIN, args, {
        timeout: 180000,
        maxBuffer: 8 * 1024 * 1024,
        env: {
          ...process.env,
          HOME: process.env.HOME || os.homedir(),
          LANG: 'zh_CN.UTF-8',
          LC_ALL: 'zh_CN.UTF-8',
        },
      });

      const files = await fs.readdir(outDir);
      const pdfName = files.find((f) => f.toLowerCase().endsWith('.pdf'));
      if (!pdfName) {
        throw new Error(`Worker-${slot} 未能生成 PDF 文件`);
      }
      return pdfName;
    } finally {
      releaseWorkerSlot(slot);
    }
  }

  async function linkOrCopy(src, dst) {
    if (src === dst) return;
    try {
      await fs.link(src, dst);
    } catch {
      await fs.copyFile(src, dst);
    }
  }

  async function verifyPrevCacheFiles(prevCacheDir, prevMeta) {
    try {
      if (!prevCacheDir || !prevMeta?.pdfName) return null;
      const prevPdfPath = path.join(prevCacheDir, prevMeta.pdfName);
      if (!fsSync.existsSync(prevPdfPath)) return null;
      const slideImgs = await listSortedImages(prevCacheDir, 'slide', 'png');
      const thumbImgs = await listSortedImages(prevCacheDir, 'thumb', 'jpg');
      if (slideImgs.length !== prevMeta.totalSlides || thumbImgs.length !== prevMeta.totalSlides) {
        return null;
      }
      const slideByIdx = new Map(slideImgs.map((x) => [x.num, x.full]));
      const thumbByIdx = new Map(thumbImgs.map((x) => [x.num, x.full]));
      return { prevPdfPath, slideByIdx, thumbByIdx };
    } catch {
      return null;
    }
  }

  function hasDynamicSlideNumbers(inspected) {
    return Boolean(inspected.globalHasSlideNum || (inspected.slideHasSlideNum || []).some(Boolean));
  }

  /**
   * Render arbitrary set of slide indices in parallel across LPT-balanced worker chunks.
   * Returns { slidePdfLoc: Map<slideNum, { file, page }>, workersUsed }.
   */
  async function renderSlideSetParallel({ absPath, cacheDir, tmpSubDir, inspected, slideIndices }) {
    const padWidth = inspected.padWidth || 2;
    const allowParallel =
      inspected.isPptx &&
      !hasDynamicSlideNumbers(inspected) &&
      slideIndices.length >= 2 &&
      Boolean(await getNativeProfileSig(resolveNativeLibreOfficeProfile()));

    const chunks = allowParallel
      ? packSlidesIntoChunks(slideIndices, inspected.slideWeights || [], poolSize)
      : [Array.from(new Set(slideIndices)).sort((a, b) => a - b)];

    const slidePdfLoc = new Map();

    await Promise.all(
      chunks.map(async (bucketSlides, bIdx) => {
        const chunkDir = path.join(tmpSubDir, `w_${bIdx}`);
        await ensureDir(chunkDir);
        const subPptx = path.join(chunkDir, `chunk_${bIdx}.pptx`);
        const bucketCsv = bucketSlides.join(',');

        await execFileAsync(PYTHON_BIN, [ENGINE_PY, 'prepare_subset', absPath, subPptx, bucketCsv], {
          timeout: 30000,
        });

        const chunkPdfName = await convertToPdfWithWorker(subPptx, chunkDir);
        const chunkPdfPath = path.join(chunkDir, chunkPdfName);

        const { stdout: cntOut } = await execFileAsync(PYTHON_BIN, [ENGINE_PY, 'pdf_count', chunkPdfPath], {
          timeout: 15000,
        });
        const pages = JSON.parse(cntOut.trim()).pages;
        if (pages !== bucketSlides.length) {
          throw new Error(`Chunk PDF pages ${pages} !== expected ${bucketSlides.length}`);
        }

        await execFileAsync(
          PYTHON_BIN,
          [
            ENGINE_PY,
            'rasterize_pdf',
            chunkPdfPath,
            cacheDir,
            String(HI_DPI),
            String(LO_DPI),
            `--map-indices=${bucketCsv}`,
            `--pad=${padWidth}`,
          ],
          { timeout: 120000 }
        );

        bucketSlides.forEach((sNum, posZero) => {
          slidePdfLoc.set(sNum, { file: chunkPdfPath, page: posZero + 1 });
        });
      })
    );

    return { slidePdfLoc, workersUsed: chunks.length };
  }

  async function runIncremental({
    absPath,
    cacheDir,
    inspected,
    diff,
    prevFiles,
    sameCacheDir = false,
  }) {
    const { totalSlides, padWidth } = inspected;
    const { dirtySlides, mapping } = diff;
    const basePdfName = `${path.basename(absPath, path.extname(absPath))}.pdf`;
    const outPdfPath = path.join(cacheDir, basePdfName);

    const tmpSubDir = path.join(cacheDir, `__inc_tmp_${Date.now()}`);
    await ensureDir(tmpSubDir);

    let workersUsed = 0;
    try {
      // Snapshot previous PDF into tmpSubDir when mutating the same cacheDir in-place
      let prevPdfForMerge = prevFiles.prevPdfPath;
      if (sameCacheDir) {
        prevPdfForMerge = path.join(tmpSubDir, '__prev_snapshot.pdf');
        await fs.copyFile(prevFiles.prevPdfPath, prevPdfForMerge);
      } else {
        // 1. Link/copy unchanged PNGs and thumbnails into new cacheDir
        for (let i = 0; i < mapping.length; i++) {
          const m = mapping[i];
          if (m.source !== 'prev') continue;
          const newIdx = i + 1;
          const tag = String(newIdx).padStart(padWidth, '0');
          const srcSlide = prevFiles.slideByIdx.get(m.prevIndex);
          const srcThumb = prevFiles.thumbByIdx.get(m.prevIndex);
          if (!srcSlide || !srcThumb) {
            throw new Error(`Missing cached asset for old slide ${m.prevIndex}`);
          }
          await Promise.all([
            linkOrCopy(srcSlide, path.join(cacheDir, `slide-${tag}.png`)),
            linkOrCopy(srcThumb, path.join(cacheDir, `thumb-${tag}.jpg`)),
          ]);
        }
      }

      // 2. Render dirty slides (1 slide or LPT-parallel multi-worker)
      let slidePdfLoc = new Map();
      if (dirtySlides.length > 0) {
        const res = await renderSlideSetParallel({
          absPath,
          cacheDir,
          tmpSubDir,
          inspected,
          slideIndices: dirtySlides,
        });
        slidePdfLoc = res.slidePdfLoc;
        workersUsed = res.workersUsed;
      }

      // 3. Splice complete up-to-date PDF via PyMuPDF
      const mergeMap = mapping.map((m, i) => {
        const slideNum = i + 1;
        if (m.source === 'prev') return m;
        const loc = slidePdfLoc.get(slideNum);
        if (!loc) {
          throw new Error(`Missing rendered chunk PDF mapping for slide ${slideNum}`);
        }
        return { source: 'file', file: loc.file, page: loc.page };
      });

      const mapFile = path.join(tmpSubDir, 'mapping.json');
      await fs.writeFile(mapFile, JSON.stringify(mergeMap), 'utf8');
      await execFileAsync(
        PYTHON_BIN,
        [ENGINE_PY, 'merge_pdf', prevPdfForMerge, '', outPdfPath, mapFile],
        { timeout: 45000 }
      );
    } finally {
      await fs.rm(tmpSubDir, { recursive: true, force: true }).catch(() => {});
    }

    const slideImgs = await listSortedImages(cacheDir, 'slide', 'png');
    if (slideImgs.length !== totalSlides) {
      throw new Error(`Incremental slide count mismatch: ${slideImgs.length} !== ${totalSlides}`);
    }
    return { pdfName: basePdfName, slideImgs, workersUsed };
  }

  async function runFullParallel({ absPath, cacheDir, inspected }) {
    const padWidth = inspected?.padWidth || 2;
    const totalSlides = inspected?.totalSlides || 0;
    const hasSlideNum = hasDynamicSlideNumbers(inspected || {});
    const hasNative = Boolean(await getNativeProfileSig(resolveNativeLibreOfficeProfile()));

    if (inspected?.isPptx && totalSlides >= 2 && !hasSlideNum && hasNative) {
      const basePdfName = `${path.basename(absPath, path.extname(absPath))}.pdf`;
      const outPdfPath = path.join(cacheDir, basePdfName);
      const tmpSubDir = path.join(cacheDir, `__full_tmp_${Date.now()}`);
      await ensureDir(tmpSubDir);

      try {
        const allSlides = Array.from({ length: totalSlides }, (_, i) => i + 1);
        const { slidePdfLoc, workersUsed } = await renderSlideSetParallel({
          absPath,
          cacheDir,
          tmpSubDir,
          inspected,
          slideIndices: allSlides,
        });

        const mergeMap = allSlides.map((sNum) => {
          const loc = slidePdfLoc.get(sNum);
          if (!loc) throw new Error(`Missing parallel chunk for slide ${sNum}`);
          return { source: 'file', file: loc.file, page: loc.page };
        });
        const mapFile = path.join(tmpSubDir, 'mapping.json');
        await fs.writeFile(mapFile, JSON.stringify(mergeMap), 'utf8');
        await execFileAsync(PYTHON_BIN, [ENGINE_PY, 'merge_pdf', '', '', outPdfPath, mapFile], {
          timeout: 45000,
        });

        const slideImgs = await listSortedImages(cacheDir, 'slide', 'png');
        if (slideImgs.length !== totalSlides) {
          throw new Error(`Parallel full slide count mismatch: ${slideImgs.length} !== ${totalSlides}`);
        }
        return { pdfName: basePdfName, slideImgs, workersUsed };
      } finally {
        await fs.rm(tmpSubDir, { recursive: true, force: true }).catch(() => {});
      }
    }

    // Fallback: single-process full conversion (e.g. .ppt, 1-slide, dynamic slideNum, or no native profile)
    const pdfName = await convertToPdfWithWorker(absPath, cacheDir);
    const pdfPath = path.join(cacheDir, pdfName);

    try {
      await execFileAsync(
        PYTHON_BIN,
        [ENGINE_PY, 'rasterize_pdf', pdfPath, cacheDir, String(HI_DPI), String(LO_DPI), `--pad=${padWidth}`],
        { timeout: 120000 }
      );
    } catch {
      await Promise.all([
        execFileAsync(PDFTOPPM_BIN, ['-png', '-r', String(HI_DPI), pdfPath, path.join(cacheDir, 'slide')], { timeout: 120000 }),
        execFileAsync(PDFTOPPM_BIN, ['-jpeg', '-jpegopt', 'quality=72', '-r', String(LO_DPI), pdfPath, path.join(cacheDir, 'thumb')], {
          timeout: 120000,
        }),
      ]);
    }

    const slideImgs = await listSortedImages(cacheDir, 'slide', 'png');
    if (slideImgs.length === 0) {
      throw new Error('未能渲染幻灯片图片。');
    }
    return { pdfName, slideImgs, workersUsed: 1 };
  }

  async function renderDeck(absPath, opts = false) {
    const force = typeof opts === 'boolean' ? opts : Boolean(opts?.force);
    const rawTarget = typeof opts === 'object' && opts !== null ? opts.targetSlide : null;
    const targetSlide =
      typeof rawTarget === 'number' && Number.isInteger(rawTarget) && rawTarget >= 1 ? rawTarget : null;

    const stat = await fs.stat(absPath);
    if (!stat.isFile()) throw new Error(`Not a file: ${absPath}`);

    const key = computeCacheKey(absPath, stat);
    const cacheDir = path.join(cacheRoot, key);
    const readyMarker = path.join(cacheDir, 'ready.json');

    // Only short-circuit cache when neither full force nor single targetSlide refresh is requested
    if (!force && targetSlide === null && fsSync.existsSync(readyMarker)) {
      try {
        const cachedMeta = JSON.parse(await fs.readFile(readyMarker, 'utf8'));
        const slideImgs = await listSortedImages(cacheDir, 'slide', 'png');
        if (
          slideImgs.length > 0 &&
          (cachedMeta.metaVersion || 1) >= META_VERSION &&
          (cachedMeta.hiDpi || 135) >= HI_DPI
        ) {
          await updateLatestIndex(absPath, { key, cacheDir, mtimeMs: stat.mtimeMs, size: stat.size });
          return {
            ...cachedMeta,
            cacheDir,
            cached: true,
            renderMs: 0,
            workersUsed: 0,
          };
        }
      } catch {
        // re-render cleanly
      }
    }

    // Serialize concurrent requests on the same cacheDir key so force/targetSlide/auto never race
    const prior = inFlightByCacheKey.get(key);
    const job = (async () => {
      if (prior) {
        await prior.catch(() => {});
        // Re-check cache for normal read requests after prior completes
        if (!force && targetSlide === null && fsSync.existsSync(readyMarker)) {
          try {
            const cachedMeta = JSON.parse(await fs.readFile(readyMarker, 'utf8'));
            const slideImgs = await listSortedImages(cacheDir, 'slide', 'png');
            if (
              slideImgs.length > 0 &&
              (cachedMeta.metaVersion || 1) >= META_VERSION &&
              (cachedMeta.hiDpi || 135) >= HI_DPI
            ) {
              return { ...cachedMeta, cacheDir, cached: true, renderMs: 0, workersUsed: 0 };
            }
          } catch {
            // proceed
          }
        }
      }

      const t0 = Date.now();
      await ensureDir(cacheDir);

      // Fast-path: upgrade existing cached PDF from lower DPI (e.g. 135 -> 216) without re-running LibreOffice
      if (!force && targetSlide === null && fsSync.existsSync(readyMarker)) {
        try {
          const cachedMeta = JSON.parse(await fs.readFile(readyMarker, 'utf8'));
          const cachedPdfPath = cachedMeta?.pdfName ? path.join(cacheDir, cachedMeta.pdfName) : '';
          if (
            (cachedMeta.metaVersion || 1) >= 4 &&
            (cachedMeta.hiDpi || 135) < HI_DPI &&
            cachedPdfPath &&
            fsSync.existsSync(cachedPdfPath)
          ) {
            await execFileAsync(
              PYTHON_BIN,
              [ENGINE_PY, 'rasterize_pdf', cachedPdfPath, cacheDir, String(HI_DPI), String(LO_DPI), `--pad=${cachedMeta.padWidth || 2}`],
              { timeout: 120000 }
            );
            const upgradedMeta = {
              ...cachedMeta,
              metaVersion: META_VERSION,
              hiDpi: HI_DPI,
              renderMode: 'hd-upgrade',
              workersUsed: 1,
            };
            const tmpReady = `${readyMarker}.tmp`;
            await fs.writeFile(tmpReady, JSON.stringify(upgradedMeta, null, 2), 'utf8');
            await fs.rename(tmpReady, readyMarker);
            await updateLatestIndex(absPath, { key, cacheDir, mtimeMs: stat.mtimeMs, size: stat.size });
            return {
              ...upgradedMeta,
              cacheDir,
              cached: false,
              renderMs: Date.now() - t0,
            };
          }
        } catch {
          // Fall through cleanly to normal render
        }
      }
      if (force) {
        const old = await fs.readdir(cacheDir).catch(() => []);
        await Promise.all(old.map((f) => fs.rm(path.join(cacheDir, f), { recursive: true, force: true })));
      }

      // Inspect previous cache (same cacheDir for single-slide refresh on unchanged file, or prevEntry)
      const latestIndex = await readLatestIndex();
      const prevEntry = latestIndex[absPath];
      let prevMeta = null;
      let prevFiles = null;
      let sameCacheDir = false;

      if (!force && targetSlide !== null && fsSync.existsSync(readyMarker)) {
        try {
          prevMeta = JSON.parse(await fs.readFile(readyMarker, 'utf8'));
          if ((prevMeta?.hiDpi || 135) >= HI_DPI) {
            prevFiles = await verifyPrevCacheFiles(cacheDir, prevMeta);
            if (prevFiles) sameCacheDir = true;
          } else {
            prevMeta = null;
          }
        } catch {
          prevMeta = null;
          prevFiles = null;
        }
      }

      if (!prevFiles && !force && prevEntry && prevEntry.cacheDir && prevEntry.cacheDir !== cacheDir) {
        try {
          const prevReadyPath = path.join(prevEntry.cacheDir, 'ready.json');
          if (fsSync.existsSync(prevReadyPath)) {
            const candMeta = JSON.parse(await fs.readFile(prevReadyPath, 'utf8'));
            if ((candMeta?.hiDpi || 135) >= HI_DPI) {
              prevMeta = candMeta;
              prevFiles = await verifyPrevCacheFiles(prevEntry.cacheDir, prevMeta);
            }
          }
        } catch {
          prevMeta = null;
          prevFiles = null;
        }
      }

      const inspected = await inspectDeck(absPath);
      const effectiveTarget =
        targetSlide && inspected.totalSlides > 0 ? Math.min(targetSlide, inspected.totalSlides) : null;
      const diff = computeSlideDiff(prevMeta, inspected, Boolean(prevFiles), effectiveTarget);

      let pdfName;
      let slideImgs;
      let renderMode = 'full';
      let workersUsed = 1;

      if (!force && diff.canIncremental) {
        try {
          const incRes = await runIncremental({
            absPath,
            cacheDir,
            inspected,
            diff,
            prevFiles,
            sameCacheDir,
          });
          pdfName = incRes.pdfName;
          slideImgs = incRes.slideImgs;
          workersUsed = incRes.workersUsed;
          renderMode =
            diff.dirtySlides.length === 0
              ? 'reused'
              : effectiveTarget !== null && diff.dirtySlides.length === 1
                ? 'single-slide'
                : 'incremental';
        } catch (incErr) {
          console.error(`[pptx-preview] incremental fallback for ${path.basename(absPath)}: ${incErr?.message || incErr}`);
          const stale = await fs.readdir(cacheDir).catch(() => []);
          await Promise.all(stale.map((f) => fs.rm(path.join(cacheDir, f), { recursive: true, force: true })));
          const fullRes = await runFullParallel({ absPath, cacheDir, inspected });
          pdfName = fullRes.pdfName;
          slideImgs = fullRes.slideImgs;
          workersUsed = fullRes.workersUsed;
          renderMode = workersUsed > 1 ? 'full-parallel' : 'full';
        }
      } else {
        const fullRes = await runFullParallel({ absPath, cacheDir, inspected });
        pdfName = fullRes.pdfName;
        slideImgs = fullRes.slideImgs;
        workersUsed = fullRes.workersUsed;
        renderMode = workersUsed > 1 ? 'full-parallel' : 'full';
      }

      const totalSlides = slideImgs.length;
      let slidesMeta = inspected.slides;
      if (!inspected.isPptx || !slidesMeta || slidesMeta.length !== totalSlides) {
        const legacy = await extractLegacyMeta(absPath);
        slidesMeta = Array.from({ length: totalSlides }, (_, i) => {
          const m = legacy[i] || slidesMeta?.[i] || {};
          return {
            index: i + 1,
            title: m.title || `第 ${i + 1} 页`,
            notes: m.notes || '',
            elements: Array.isArray(m.elements) ? m.elements : [],
          };
        });
      }

      const resultMeta = {
        metaVersion: META_VERSION,
        hiDpi: HI_DPI,
        path: absPath,
        name: path.basename(absPath),
        dir: path.dirname(absPath),
        size: stat.size,
        mtimeMs: stat.mtimeMs,
        pdfName,
        totalSlides,
        padWidth: inspected.padWidth || Math.max(2, String(totalSlides).length),
        globalHash: inspected.globalHash || '',
        slideHashes: inspected.slideHashes || [],
        slideWeights: inspected.slideWeights || [],
        changedSlides: diff.changedSlides,
        autoJumpSlide: diff.autoJumpSlide,
        renderMode,
        workersUsed,
        slides: slidesMeta,
      };

      const tmpReady = `${readyMarker}.tmp`;
      await fs.writeFile(tmpReady, JSON.stringify(resultMeta, null, 2), 'utf8');
      await fs.rename(tmpReady, readyMarker);
      await updateLatestIndex(absPath, { key, cacheDir, mtimeMs: stat.mtimeMs, size: stat.size });
      void cleanupOldCaches(12);

      return {
        ...resultMeta,
        cacheDir,
        cached: false,
        renderMs: Date.now() - t0,
      };
    })();

    inFlightByCacheKey.set(key, job);
    try {
      return await job;
    } finally {
      if (inFlightByCacheKey.get(key) === job) {
        inFlightByCacheKey.delete(key);
      }
    }
  }

  return {
    renderDeck,
    cleanupOldCaches,
    inspectDeck,
  };
}
