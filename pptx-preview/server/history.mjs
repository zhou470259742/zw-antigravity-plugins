import crypto from 'node:crypto';
import fs from 'node:fs/promises';
import fsSync from 'node:fs';
import path from 'node:path';

export function computeHistoryKey(absPath) {
  return crypto.createHash('sha256').update(path.resolve(absPath)).digest('hex').slice(0, 20);
}

export function buildContentSignature(meta) {
  if (!meta) return '';
  const gh = String(meta.globalHash || '');
  const sh = Array.isArray(meta.slideHashes) ? meta.slideHashes.join(',') : '';
  return `${gh}|${sh}|n=${meta.totalSlides || 0}`;
}

function shortText(s, maxLen = 22) {
  const clean = String(s || '').replace(/\s+/g, ' ').trim();
  if (clean.length <= maxLen) return clean;
  return clean.slice(0, maxLen - 1) + '…';
}

function stripSectionPrefix(title) {
  return String(title || '')
    .trim()
    .replace(/^(?:\d+(?:\.\d+)*\s*[：:.\-、]?\s*|part\s*\d+\s*[-–—:：]?\s*)/i, '')
    .trim();
}

function titleSimilarity(a, b) {
  const sa = stripSectionPrefix(a);
  const sb = stripSectionPrefix(b);
  if (!sa || !sb) return 0;
  if (sa === sb) return 1;
  const bigrams = (s) => {
    const out = new Map();
    const chars = Array.from(s);
    if (chars.length === 1) {
      out.set(chars[0], 1);
      return out;
    }
    for (let i = 0; i < chars.length - 1; i++) {
      const bg = chars[i] + chars[i + 1];
      out.set(bg, (out.get(bg) || 0) + 1);
    }
    return out;
  };
  const ba = bigrams(sa);
  const bb = bigrams(sb);
  let inter = 0;
  let totalA = 0;
  let totalB = 0;
  for (const v of ba.values()) totalA += v;
  for (const v of bb.values()) totalB += v;
  for (const [k, v] of ba.entries()) {
    if (bb.has(k)) inter += Math.min(v, bb.get(k));
  }
  return totalA + totalB > 0 ? (2 * inter) / (totalA + totalB) : 0;
}

export function toCompactSnapshot(meta) {
  const slides = Array.isArray(meta?.slides) ? meta.slides : [];
  const slideHashes = Array.isArray(meta?.slideHashes) ? [...meta.slideHashes] : [];
  const compactSlides = slides.map((s, idx) => {
    const elems = Array.isArray(s?.elements) ? s.elements : [];
    const seen = new Set();
    const texts = [];
    let imageCount = 0;
    const geomParts = [];
    for (const el of elems) {
      if (el?.kind === '图片') imageCount += 1;
      const t = String(el?.text || '').replace(/\s+/g, ' ').trim();
      if (t && !seen.has(t) && texts.length < 40) {
        seen.add(t);
        texts.push(t.slice(0, 120));
      }
      if (typeof el?.x === 'number') {
        geomParts.push(`${el.kind || ''}:${Math.round(el.x * 100)},${Math.round(el.y * 100)},${Math.round((el.w || 0) * 100)},${Math.round((el.h || 0) * 100)}`);
      }
    }
    const geomSig = crypto.createHash('sha1').update(geomParts.join(';')).digest('hex').slice(0, 12);
    return {
      index: s?.index || idx + 1,
      title: String(s?.title || `第 ${idx + 1} 页`).slice(0, 100),
      notes: String(s?.notes || '').slice(0, 300),
      texts,
      imageCount,
      elemCount: elems.length,
      geomSig,
      hash: slideHashes[idx] || '',
    };
  });

  return {
    mtimeMs: Number(meta?.mtimeMs || 0),
    size: Number(meta?.size || 0),
    totalSlides: Number(meta?.totalSlides || compactSlides.length),
    globalHash: String(meta?.globalHash || ''),
    slideHashes,
    slides: compactSlides,
  };
}

function summarizeModifiedSlide(prevSlide, curSlide) {
  const parts = [];
  if (prevSlide && curSlide && prevSlide.index !== curSlide.index) {
    parts.push(`页序原 P${prevSlide.index} → P${curSlide.index}`);
  }
  const prevTitle = String(prevSlide?.title || '').trim();
  const curTitle = String(curSlide?.title || '').trim();
  if (prevTitle !== curTitle && curTitle) {
    parts.push(`标题更新为「${shortText(curTitle, 24)}」`);
  }

  const prevSet = new Set(prevSlide?.texts || []);
  const curSet = new Set(curSlide?.texts || []);
  const added = (curSlide?.texts || []).filter((t) => !prevSet.has(t) && t !== curTitle);
  const removed = (prevSlide?.texts || []).filter((t) => !curSet.has(t) && t !== prevTitle);

  if (added.length > 0 && removed.length > 0) {
    parts.push(`调整文案（新增「${shortText(added[0], 18)}」等 ${added.length} 处，替换 ${removed.length} 处）`);
  } else if (added.length > 0) {
    parts.push(`新增「${shortText(added[0], 20)}」${added.length > 1 ? `等 ${added.length} 处文案` : ''}`);
  } else if (removed.length > 0) {
    parts.push(`精简移除「${shortText(removed[0], 20)}」${removed.length > 1 ? `等 ${removed.length} 处` : ''}`);
  }

  const prevImgs = prevSlide?.imageCount || 0;
  const curImgs = curSlide?.imageCount || 0;
  if (prevImgs !== curImgs) {
    parts.push(`图片数量 ${prevImgs}→${curImgs} 张`);
  }

  if ((prevSlide?.notes || '') !== (curSlide?.notes || '')) {
    parts.push('更新演讲备注');
  }

  if (parts.length === 0 || (parts.length === 1 && parts[0].startsWith('页序原'))) {
    if (prevSlide?.geomSig && curSlide?.geomSig && prevSlide.geomSig !== curSlide.geomSig) {
      parts.push('调整元素排版与位置尺寸');
    } else {
      parts.push('调整视觉样式、图层层级或图片内容');
    }
  }

  return parts.slice(0, 3).join('；');
}

/**
 * Longest increasing subsequence over matched anchor pairs [(oldIdx, newIdx)] sorted by newIdx.
 */
function monotonicAnchors(pairs) {
  const n = pairs.length;
  if (n === 0) return [];
  const dp = new Array(n).fill(1);
  const parent = new Array(n).fill(-1);
  let best = 0;
  for (let i = 0; i < n; i++) {
    for (let j = 0; j < i; j++) {
      if (pairs[j].oldIdx < pairs[i].oldIdx && dp[j] + 1 > dp[i]) {
        dp[i] = dp[j] + 1;
        parent[i] = j;
      }
    }
    if (dp[i] > dp[best]) best = i;
  }
  const lis = [];
  for (let k = best; k !== -1; k = parent[k]) {
    lis.push(pairs[k]);
  }
  return lis.reverse();
}

export function diffSnapshots(prevSnap, curSnap) {
  const curSlides = curSnap?.slides || [];
  if (!prevSnap || !Array.isArray(prevSnap.slides) || prevSnap.slides.length === 0) {
    return {
      isBaseline: true,
      prevTotalSlides: curSnap?.totalSlides || 0,
      changedPages: [],
      autoSummary: `首次建档基准版本（共 ${curSnap?.totalSlides || 0} 页）`,
    };
  }

  const prevSlides = prevSnap.slides;
  const prevTotal = prevSlides.length;
  const curTotal = curSlides.length;

  // Match identical hashes preferring exact same position first
  const prevBuckets = new Map();
  for (let i = 0; i < prevTotal; i++) {
    const h = prevSlides[i]?.hash || prevSnap.slideHashes?.[i] || '';
    if (!h) continue;
    if (!prevBuckets.has(h)) prevBuckets.set(h, []);
    prevBuckets.get(h).push(i + 1);
  }

  const usedPrev = new Set();
  const matchedCurToPrev = new Map();

  for (let i = 0; i < Math.min(prevTotal, curTotal); i++) {
    const ph = prevSlides[i]?.hash || prevSnap.slideHashes?.[i] || '';
    const ch = curSlides[i]?.hash || curSnap.slideHashes?.[i] || '';
    if (ch && ch === ph) {
      matchedCurToPrev.set(i + 1, i + 1);
      usedPrev.add(i + 1);
    }
  }

  for (let i = 0; i < curTotal; i++) {
    if (matchedCurToPrev.has(i + 1)) continue;
    const ch = curSlides[i]?.hash || curSnap.slideHashes?.[i] || '';
    const cand = (ch && prevBuckets.get(ch)) || [];
    const free = cand.find((oldIdx) => !usedPrev.has(oldIdx));
    if (free !== undefined) {
      matchedCurToPrev.set(i + 1, free);
      usedPrev.add(free);
    }
  }

  const allAnchors = Array.from(matchedCurToPrev.entries())
    .map(([newIdx, oldIdx]) => ({ oldIdx, newIdx }))
    .sort((a, b) => a.newIdx - b.newIdx);
  const lisAnchors = monotonicAnchors(allAnchors);
  const lisNewSet = new Set(lisAnchors.map((a) => a.newIdx));
  const lisOldSet = new Set(lisAnchors.map((a) => a.oldIdx));

  // Reverted non-LIS exact matches back to moved status
  const changedPages = [];
  for (const a of allAnchors) {
    if (!lisNewSet.has(a.newIdx)) {
      const curS = curSlides[a.newIdx - 1];
      changedPages.push({
        page: a.newIdx,
        prevPage: a.oldIdx,
        kind: 'moved',
        slideHash: curS?.hash || '',
        title: curS?.title || `第 ${a.newIdx} 页`,
        autoSummary: `调整页序：原第 ${a.oldIdx} 页 → 第 ${a.newIdx} 页`,
        note: '',
      });
    }
  }

  // Partition gaps between monotonic anchors so insertions/deletions align cleanly without shifting false diffs
  const sentinels = [
    { oldIdx: 0, newIdx: 0 },
    ...lisAnchors,
    { oldIdx: prevTotal + 1, newIdx: curTotal + 1 },
  ];

  for (let g = 0; g < sentinels.length - 1; g++) {
    const startA = sentinels[g];
    const endB = sentinels[g + 1];
    const gapOld = [];
    for (let o = startA.oldIdx + 1; o < endB.oldIdx; o++) {
      if (!lisOldSet.has(o) && !allAnchors.some((a) => !lisNewSet.has(a.newIdx) && a.oldIdx === o)) {
        gapOld.push(o);
      }
    }
    const gapCur = [];
    for (let c = startA.newIdx + 1; c < endB.newIdx; c++) {
      if (!allAnchors.some((a) => a.newIdx === c)) {
        gapCur.push(c);
      }
    }

    if (gapOld.length === 0 && gapCur.length === 0) continue;

    // Pair old<->cur inside the gap: first by high stripped-title similarity, then sequentially
    const pairedOld = new Set();
    const pairedCur = new Set();
    const pairs = [];

    if (gapOld.length > 0 && gapCur.length > 0 && gapOld.length !== gapCur.length) {
      const scored = [];
      for (const o of gapOld) {
        for (const c of gapCur) {
          const sim = titleSimilarity(prevSlides[o - 1]?.title, curSlides[c - 1]?.title);
          if (sim >= 0.45) {
            scored.push({ o, c, sim, dist: Math.abs(o - c) });
          }
        }
      }
      scored.sort((x, y) => y.sim - x.sim || x.dist - y.dist);
      for (const item of scored) {
        if (!pairedOld.has(item.o) && !pairedCur.has(item.c)) {
          pairedOld.add(item.o);
          pairedCur.add(item.c);
          pairs.push({ o: item.o, c: item.c });
        }
      }
    }

    const remOld = gapOld.filter((o) => !pairedOld.has(o));
    const remCur = gapCur.filter((c) => !pairedCur.has(c));
    const seqCount = Math.min(remOld.length, remCur.length);
    for (let k = 0; k < seqCount; k++) {
      pairs.push({ o: remOld[k], c: remCur[k] });
      pairedOld.add(remOld[k]);
      pairedCur.add(remCur[k]);
    }

    for (const { o, c } of pairs) {
      const prevS = prevSlides[o - 1];
      const curS = curSlides[c - 1];
      changedPages.push({
        page: c,
        prevPage: o,
        kind: 'modified',
        slideHash: curS?.hash || '',
        title: curS?.title || `第 ${c} 页`,
        autoSummary: summarizeModifiedSlide(prevS, curS),
        note: '',
      });
    }

    for (const c of gapCur) {
      if (pairedCur.has(c)) continue;
      const curS = curSlides[c - 1];
      changedPages.push({
        page: c,
        prevPage: null,
        kind: 'added',
        slideHash: curS?.hash || '',
        title: curS?.title || `第 ${c} 页`,
        autoSummary: `新增幻灯片「${shortText(curS?.title || '', 24)}」（含 ${curS?.elemCount || 0} 个元素）`,
        note: '',
      });
    }

    for (const o of gapOld) {
      if (pairedOld.has(o)) continue;
      const prevS = prevSlides[o - 1];
      changedPages.push({
        page: o,
        prevPage: o,
        kind: 'removed',
        slideHash: '',
        title: prevS?.title || `原第 ${o} 页`,
        autoSummary: `精简移除原第 ${o} 页「${shortText(prevS?.title || '', 24)}」`,
        note: '',
      });
    }
  }

  changedPages.sort((a, b) => a.page - b.page || (a.kind === 'removed' ? 1 : -1));

  // Compose readable batch-level autoSummary
  const modPages = changedPages.filter((x) => x.kind === 'modified').map((x) => `P${x.page}`);
  const addPages = changedPages.filter((x) => x.kind === 'added').map((x) => `P${x.page}`);
  const remPages = changedPages.filter((x) => x.kind === 'removed').map((x) => `原P${x.prevPage}`);
  const movPages = changedPages.filter((x) => x.kind === 'moved').map((x) => `P${x.page}`);

  const segments = [];
  if (modPages.length) segments.push(`修改 ${modPages.slice(0, 5).join('、')}${modPages.length > 5 ? ` 等 ${modPages.length} 页` : ''}`);
  if (addPages.length) segments.push(`新增 ${addPages.slice(0, 4).join('、')}`);
  if (remPages.length) segments.push(`移除 ${remPages.slice(0, 4).join('、')}`);
  if (movPages.length) segments.push(`调序 ${movPages.slice(0, 4).join('、')}`);

  let autoSummary;
  if (segments.length === 0) {
    autoSummary = curTotal !== prevTotal
      ? `调整了页面顺序/总数（${prevTotal} → ${curTotal} 页）`
      : '更新了母版/全局样式或文件元数据';
  } else {
    const countNote = curTotal !== prevTotal ? `（总页数 ${prevTotal} → ${curTotal}）` : '';
    autoSummary = `${segments.join('；')}${countNote}`;
  }

  return {
    isBaseline: false,
    prevTotalSlides: prevTotal,
    changedPages,
    autoSummary,
  };
}

function applyRevisionHint(rev, hint) {
  if (!hint) return rev;
  if (typeof hint.summary === 'string' && hint.summary.trim()) {
    rev.summary = hint.summary.trim();
  }
  if (Array.isArray(hint.changes) && hint.changes.length > 0) {
    const byPage = new Map();
    for (const c of hint.changes) {
      if (c && typeof c.page === 'number' && typeof c.note === 'string' && c.note.trim()) {
        byPage.set(c.page, c.note.trim());
      }
    }
    if (byPage.size > 0) {
      const existingPages = new Set(rev.changedPages.map((p) => p.page));
      for (const item of rev.changedPages) {
        if (item.kind !== 'removed' && byPage.has(item.page)) {
          item.note = byPage.get(item.page);
        }
      }
      // If AI mentioned a page note that didn't appear in diff (e.g. baseline or style tweak), attach gracefully
      for (const [pg, note] of byPage.entries()) {
        if (!existingPages.has(pg)) {
          rev.changedPages.push({
            page: pg,
            prevPage: pg,
            kind: 'modified',
            slideHash: '',
            title: `第 ${pg} 页`,
            autoSummary: '',
            note,
          });
        }
      }
      rev.changedPages.sort((a, b) => a.page - b.page);
    }
  }
  return rev;
}

export function createHistoryStore({ dataDir }) {
  const historyRoot = path.join(dataDir, 'history');
  const cacheRoot = path.join(dataDir, 'cache');
  const locks = new Map();

  function withLock(key, fn) {
    const prev = locks.get(key) || Promise.resolve();
    const next = prev.then(fn, fn);
    locks.set(
      key,
      next.catch(() => {}).finally(() => {
        if (locks.get(key) === next) locks.delete(key);
      })
    );
    return next;
  }

  async function readFileJson(absPath) {
    const key = computeHistoryKey(absPath);
    const file = path.join(historyRoot, `${key}.json`);
    try {
      const parsed = JSON.parse(await fs.readFile(file, 'utf8'));
      if (parsed && Array.isArray(parsed.revisions)) return parsed;
    } catch {
      // missing or corrupt
    }
    return {
      version: 1,
      path: path.resolve(absPath),
      nextBatchNo: 1,
      latestSnapshot: null,
      pendingHint: null,
      revisions: [],
    };
  }

  async function writeFileJson(absPath, doc) {
    await fs.mkdir(historyRoot, { recursive: true });
    const key = computeHistoryKey(absPath);
    const file = path.join(historyRoot, `${key}.json`);
    const tmp = `${file}.tmp`;
    await fs.writeFile(tmp, JSON.stringify(doc, null, 2), 'utf8');
    await fs.rename(tmp, file);
  }

  /**
   * One-time backfill from existing DATA_DIR/cache/<key>/ready.json entries for this PPTX
   * so already-iterated decks show their recent historical batches immediately.
   */
  async function seedFromCachesIfEmpty(absPath, doc) {
    if (doc.revisions.length > 0 || !fsSync.existsSync(cacheRoot)) return doc;
    const targetAbs = path.resolve(absPath);
    let entries = [];
    try {
      entries = await fs.readdir(cacheRoot, { withFileTypes: true });
    } catch {
      return doc;
    }

    const candidates = [];
    for (const ent of entries) {
      if (!ent.isDirectory()) continue;
      const readyPath = path.join(cacheRoot, ent.name, 'ready.json');
      try {
        const meta = JSON.parse(await fs.readFile(readyPath, 'utf8'));
        if (meta && meta.path && path.resolve(meta.path) === targetAbs && Array.isArray(meta.slides)) {
          candidates.push(meta);
        }
      } catch {
        // skip
      }
    }

    if (candidates.length === 0) return doc;
    candidates.sort((a, b) => (a.mtimeMs || 0) - (b.mtimeMs || 0) || (a.size || 0) - (b.size || 0));

    let prevSnap = null;
    let prevSig = '';
    const seeded = [];
    let batchNo = 1;

    for (const meta of candidates) {
      const sig = buildContentSignature(meta);
      if (sig === prevSig) continue;
      const curSnap = toCompactSnapshot(meta);
      const d = diffSnapshots(prevSnap, curSnap);
      seeded.unshift({
        id: `rev_${batchNo}`,
        batchNo,
        timestampMs: Number(meta.mtimeMs || Date.now()),
        mtimeMs: Number(meta.mtimeMs || 0),
        size: Number(meta.size || 0),
        totalSlides: curSnap.totalSlides,
        prevTotalSlides: d.prevTotalSlides,
        contentSig: sig,
        renderMode: meta.renderMode || 'full',
        isBaseline: d.isBaseline,
        summary: '',
        autoSummary: d.autoSummary,
        changedPages: d.changedPages,
      });
      prevSnap = curSnap;
      prevSig = sig;
      batchNo += 1;
    }

    doc.revisions = seeded.slice(0, 60);
    doc.nextBatchNo = batchNo;
    doc.latestSnapshot = prevSnap;
    return doc;
  }

  async function recordSnapshot(absPath, resultMeta, opts = {}) {
    const resolved = path.resolve(absPath);
    const key = computeHistoryKey(resolved);
    return withLock(key, async () => {
      let doc = await readFileJson(resolved);
      doc = await seedFromCachesIfEmpty(resolved, doc);

      const curSig = buildContentSignature(resultMeta);
      const curSnap = toCompactSnapshot(resultMeta);
      const latest = doc.revisions[0] || null;
      const explicitHint = opts.hint || null;

      // Consume pendingHint if it is fresh (< 10 minutes old)
      let activeHint = explicitHint;
      if (!activeHint && doc.pendingHint && Date.now() - (doc.pendingHint.createdAt || 0) < 10 * 60 * 1000) {
        activeHint = doc.pendingHint;
      }

      if (latest && latest.contentSig === curSig) {
        // Content didn't change vs latest revision: update timestamps / merge hint without creating duplicate batch!
        if (activeHint) {
          applyRevisionHint(latest, activeHint);
          doc.pendingHint = null;
        }
        latest.mtimeMs = Number(resultMeta?.mtimeMs || latest.mtimeMs);
        latest.size = Number(resultMeta?.size || latest.size);
        doc.latestSnapshot = curSnap;
        await writeFileJson(resolved, doc);
        return doc;
      }

      const d = diffSnapshots(doc.latestSnapshot, curSnap);
      const batchNo = doc.nextBatchNo || doc.revisions.length + 1;
      const rev = {
        id: `rev_${batchNo}`,
        batchNo,
        timestampMs: Number(resultMeta?.mtimeMs || Date.now()),
        mtimeMs: Number(resultMeta?.mtimeMs || 0),
        size: Number(resultMeta?.size || 0),
        totalSlides: curSnap.totalSlides,
        prevTotalSlides: d.prevTotalSlides,
        contentSig: curSig,
        renderMode: resultMeta?.renderMode || 'full',
        isBaseline: d.isBaseline,
        summary: '',
        autoSummary: d.autoSummary,
        changedPages: d.changedPages,
      };
      if (activeHint) {
        applyRevisionHint(rev, activeHint);
        doc.pendingHint = null;
      }

      doc.revisions.unshift(rev);
      if (doc.revisions.length > 60) {
        doc.revisions = doc.revisions.slice(0, 60);
      }
      doc.nextBatchNo = batchNo + 1;
      doc.latestSnapshot = curSnap;
      await writeFileJson(resolved, doc);
      return doc;
    });
  }

  /**
   * Attach an AI/user revision summary either immediately onto the latest matching revision
   * (if disk stat already matches or matches latest snapshot) OR queue into pendingHint for next render.
   */
  async function attachRevisionHint(absPath, hint, diskStat = null) {
    const resolved = path.resolve(absPath);
    const hasSummary = typeof hint?.summary === 'string' && hint.summary.trim().length > 0;
    const hasChanges = Array.isArray(hint?.changes) && hint.changes.length > 0;
    if (!hasSummary && !hasChanges) return null;

    const key = computeHistoryKey(resolved);
    return withLock(key, async () => {
      let doc = await readFileJson(resolved);
      doc = await seedFromCachesIfEmpty(resolved, doc);
      const latest = doc.revisions[0] || null;
      const diskMatchesLatest =
        latest &&
        diskStat &&
        Math.floor(Number(diskStat.mtimeMs || 0)) === Math.floor(Number(latest.mtimeMs || 0)) &&
        Number(diskStat.size || 0) === Number(latest.size || 0);

      if (latest && (diskMatchesLatest || !diskStat)) {
        applyRevisionHint(latest, hint);
        doc.pendingHint = null;
      } else {
        doc.pendingHint = {
          summary: typeof hint.summary === 'string' ? hint.summary.trim() : '',
          changes: Array.isArray(hint.changes) ? hint.changes : [],
          createdAt: Date.now(),
        };
      }
      await writeFileJson(resolved, doc);
      return doc;
    });
  }

  async function updateRevisionNote(absPath, { revId, page = null, note = '' }) {
    const resolved = path.resolve(absPath);
    const key = computeHistoryKey(resolved);
    return withLock(key, async () => {
      const doc = await readFileJson(resolved);
      const rev = doc.revisions.find((r) => r.id === revId);
      if (!rev) throw new Error(`未找到修订批次：${revId}`);

      const cleanNote = String(note || '').trim();
      if (page === null || page === undefined) {
        rev.summary = cleanNote;
      } else {
        let item = rev.changedPages.find((p) => p.page === page);
        if (!item) {
          item = {
            page,
            prevPage: page,
            kind: 'modified',
            slideHash: '',
            title: doc.latestSnapshot?.slides?.[page - 1]?.title || `第 ${page} 页`,
            autoSummary: '',
            note: cleanNote,
          };
          rev.changedPages.push(item);
          rev.changedPages.sort((a, b) => a.page - b.page);
        } else {
          item.note = cleanNote;
        }
      }
      await writeFileJson(resolved, doc);
      return doc;
    });
  }

  async function addManualRevision(absPath, { summary, page = null, pageNote = '' }, activeMeta = null) {
    const resolved = path.resolve(absPath);
    const key = computeHistoryKey(resolved);
    return withLock(key, async () => {
      let doc = await readFileJson(resolved);
      doc = await seedFromCachesIfEmpty(resolved, doc);
      const batchNo = doc.nextBatchNo || doc.revisions.length + 1;
      const curTotal = activeMeta?.totalSlides || doc.latestSnapshot?.totalSlides || 0;
      const changedPages = [];
      if (typeof page === 'number' && page >= 1) {
        changedPages.push({
          page,
          prevPage: page,
          kind: 'modified',
          slideHash: activeMeta?.slideHashes?.[page - 1] || '',
          title: activeMeta?.slides?.[page - 1]?.title || `第 ${page} 页`,
          autoSummary: '手动标记修订页',
          note: String(pageNote || summary || '').trim(),
        });
      }
      const rev = {
        id: `rev_${batchNo}`,
        batchNo,
        timestampMs: Date.now(),
        mtimeMs: Number(activeMeta?.mtimeMs || 0),
        size: Number(activeMeta?.size || 0),
        totalSlides: curTotal,
        prevTotalSlides: curTotal,
        contentSig: activeMeta ? buildContentSignature(activeMeta) : `manual_${Date.now()}`,
        renderMode: 'manual',
        isBaseline: false,
        summary: String(summary || '').trim(),
        autoSummary: typeof page === 'number' ? `人工标注第 ${page} 页修订说明` : '人工补充修订说明',
        changedPages,
      };
      doc.revisions.unshift(rev);
      doc.nextBatchNo = batchNo + 1;
      await writeFileJson(resolved, doc);
      return doc;
    });
  }

  async function getHistory(absPath, activeDeckMeta = null) {
    const resolved = path.resolve(absPath);
    const key = computeHistoryKey(resolved);
    return withLock(key, async () => {
      let doc = await readFileJson(resolved);
      const hadEntries = doc.revisions.length > 0;
      doc = await seedFromCachesIfEmpty(resolved, doc);
      if (!hadEntries && doc.revisions.length > 0) {
        await writeFileJson(resolved, doc);
      }

      // Build current hash -> live slide index map so historical page links resolve accurately even after page inserts/deletes
      const liveHashes = activeDeckMeta?.slideHashes || doc.latestSnapshot?.slideHashes || [];
      const hashToLivePages = new Map();
      liveHashes.forEach((h, i) => {
        if (!h) return;
        if (!hashToLivePages.has(h)) hashToLivePages.set(h, []);
        hashToLivePages.get(h).push(i + 1);
      });
      const liveTotal = liveHashes.length || activeDeckMeta?.totalSlides || doc.latestSnapshot?.totalSlides || 0;

      const revisions = doc.revisions.map((r) => ({
        ...r,
        changedPages: (r.changedPages || []).map((p) => {
          let currentPage = p.page;
          if (p.kind === 'removed') {
            currentPage = null;
          } else if (p.slideHash && hashToLivePages.has(p.slideHash)) {
            const matches = hashToLivePages.get(p.slideHash);
            currentPage = matches.includes(p.page) ? p.page : matches[0];
          } else if (liveTotal > 0 && p.page > liveTotal) {
            currentPage = null;
          }
          return { ...p, currentPage };
        }),
      }));

      return {
        path: resolved,
        totalRevisions: revisions.length,
        revisions,
      };
    });
  }

  return {
    recordSnapshot,
    attachRevisionHint,
    updateRevisionNote,
    addManualRevision,
    getHistory,
  };
}
