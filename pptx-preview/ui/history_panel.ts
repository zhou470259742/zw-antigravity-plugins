export type HistoryKind = 'modified' | 'added' | 'removed' | 'moved';

export interface RevisionPageChange {
  page: number;
  prevPage: number | null;
  currentPage: number | null;
  kind: HistoryKind;
  slideHash?: string;
  title: string;
  autoSummary: string;
  note: string;
}

export interface RevisionBatch {
  id: string;
  batchNo: number;
  timestampMs: number;
  mtimeMs: number;
  size: number;
  totalSlides: number;
  prevTotalSlides: number;
  contentSig?: string;
  renderMode?: string;
  isBaseline?: boolean;
  summary: string;
  autoSummary: string;
  changedPages: RevisionPageChange[];
}

export interface DeckHistoryResponse {
  path: string;
  totalRevisions: number;
  revisions: RevisionBatch[];
}

export type HistoryVisibility = 'open' | 'collapsed' | 'hidden';
export type HistoryMode = 'docked' | 'floating';

interface HistoryPrefs {
  visibility: HistoryVisibility;
  mode: HistoryMode;
  width: number;
}

const PREFS_KEY = 'pptx_preview_history_prefs_v1';

const ICON_FLOAT = `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><rect x="3" y="4" width="14" height="14" rx="2"/><path d="M9 10h11a1 1 0 0 1 1 1v9a1 1 0 0 1-1 1H10a1 1 0 0 1-1-1v-2"/></svg>`;
const ICON_PIN = `<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M12 17v5"/><path d="M9 10.76a2 2 0 0 1-1.11 1.79l-1.78.9A2 2 0 0 0 5 15.24V16a1 1 0 0 0 1 1h12a1 1 0 0 0 1-1v-.76a2 2 0 0 0-1.11-1.79l-1.78-.9A2 2 0 0 1 15 10.76V7a1 1 0 0 1 1-1 2 2 0 0 0 0-4H8a2 2 0 0 0 0 4 1 1 0 0 1 1 1z"/></svg>`;
const ICON_CHEVRON = `<svg class="rev-chevron" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><polyline points="6 9 12 15 18 9"/></svg>`;

function escapeHtml(s: string): string {
  return String(s || '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function formatBatchTime(ts: number): string {
  if (!ts) return '';
  const d = new Date(ts);
  const now = new Date();
  const hh = String(d.getHours()).padStart(2, '0');
  const mm = String(d.getMinutes()).padStart(2, '0');
  const sameDay =
    d.getFullYear() === now.getFullYear() &&
    d.getMonth() === now.getMonth() &&
    d.getDate() === now.getDate();
  if (sameDay) return `${hh}:${mm}`;
  const mo = String(d.getMonth() + 1).padStart(2, '0');
  const day = String(d.getDate()).padStart(2, '0');
  return `${mo}-${day} ${hh}:${mm}`;
}

function clamp(v: number, lo: number, hi: number): number {
  return Math.min(hi, Math.max(lo, v));
}

function loadPrefs(): HistoryPrefs {
  const defaultVis: HistoryVisibility =
    typeof window !== 'undefined' && window.innerWidth < 640 ? 'collapsed' : 'open';
  const def: HistoryPrefs = { visibility: defaultVis, mode: 'docked', width: 308 };
  try {
    const raw = window.localStorage.getItem(PREFS_KEY);
    if (!raw) return def;
    const p = JSON.parse(raw);
    return {
      visibility: p.visibility === 'collapsed' || p.visibility === 'hidden' ? p.visibility : 'open',
      mode: p.mode === 'floating' ? 'floating' : 'docked',
      width: typeof p.width === 'number' ? clamp(p.width, 230, 480) : 308,
    };
  } catch {
    return def;
  }
}

function savePrefs(prefs: HistoryPrefs) {
  try {
    window.localStorage.setItem(PREFS_KEY, JSON.stringify(prefs));
  } catch {
    // ignore storage restriction inside sandboxed iframe
  }
}

export interface HistoryPanelHost {
  callTool: (name: string, args: Record<string, unknown>) => Promise<{ isError?: boolean; structuredContent?: unknown }>;
  onJumpToSlide: (slideNum: number) => Promise<void> | void;
  onHighlightPages: (pages: number[]) => void;
  onShowToast: (msg: string) => void;
  getCurrentSlide: () => number;
  getActiveDeckMeta: () => {
    path: string;
    totalSlides: number;
    mtimeMs: number;
    size: number;
    changedSlides?: number[];
    slides: Array<{ index: number; title: string }>;
  } | null;
}

export function createHistoryPanelController(host: HistoryPanelHost) {
  const workspaceRow = document.getElementById('workspaceRow') as HTMLDivElement;
  const panelEl = document.getElementById('historyPanel') as HTMLElement;
  const railEl = document.getElementById('historyCollapsedRail') as HTMLButtonElement;
  const resizeHandle = document.getElementById('historyResizeHandle') as HTMLDivElement;
  const headEl = document.getElementById('historyHead') as HTMLDivElement;

  const btnToggle = document.getElementById('btnHistoryToggle') as HTMLButtonElement;
  const btnBadge = document.getElementById('btnHistoryBadge') as HTMLSpanElement;
  const railBadge = document.getElementById('historyRailBadge') as HTMLSpanElement;
  const countPill = document.getElementById('historyCountPill') as HTMLSpanElement;

  const btnFloatPin = document.getElementById('btnHistoryFloatPin') as HTMLButtonElement;
  const btnCollapse = document.getElementById('btnHistoryCollapse') as HTMLButtonElement;
  const btnClose = document.getElementById('btnHistoryClose') as HTMLButtonElement;

  const filterInput = document.getElementById('historyFilterInput') as HTMLInputElement;
  const listEl = document.getElementById('historyList') as HTMLDivElement;
  const footStatus = document.getElementById('historyFootStatus') as HTMLSpanElement;
  const btnPrevDiff = document.getElementById('btnHistPrevDiff') as HTMLButtonElement;
  const btnNextDiff = document.getElementById('btnHistNextDiff') as HTMLButtonElement;

  const prefs = loadPrefs();
  let revisions: RevisionBatch[] = [];
  let selectedRevId: string | null = null;
  let activeDeckPath: string | null = null;
  let knownLatestRevId: string | null = null;
  const expandedRevIds = new Set<string>();
  let backendSupported = true;
  const fallbackSessions = new Map<string, RevisionBatch[]>();
  let floatCustomPos: { left: number; top: number; height: number } | null = null;

  function applyLayoutState() {
    panelEl.style.setProperty('--history-w', `${prefs.width}px`);

    const hasDeck = Boolean(host.getActiveDeckMeta());
    if (!hasDeck) {
      panelEl.style.display = 'none';
      railEl.style.display = 'none';
      btnToggle.classList.remove('active');
      return;
    }

    if (prefs.visibility === 'open') {
      panelEl.style.display = 'flex';
      railEl.style.display = 'none';
      btnToggle.classList.add('active');
    } else if (prefs.visibility === 'collapsed') {
      panelEl.style.display = 'none';
      railEl.style.display = 'flex';
      btnToggle.classList.remove('active');
    } else {
      panelEl.style.display = 'none';
      railEl.style.display = 'none';
      btnToggle.classList.remove('active');
    }

    const isFloat = prefs.mode === 'floating';
    panelEl.classList.toggle('mode-floating', isFloat);
    panelEl.classList.toggle('mode-docked', !isFloat);

    if (isFloat && floatCustomPos) {
      panelEl.classList.add('custom-pos');
      panelEl.style.left = `${floatCustomPos.left}px`;
      panelEl.style.top = `${floatCustomPos.top}px`;
      panelEl.style.height = `${floatCustomPos.height}px`;
      panelEl.style.right = 'auto';
      panelEl.style.bottom = 'auto';
    } else {
      panelEl.classList.remove('custom-pos');
      panelEl.style.left = '';
      panelEl.style.top = '';
      panelEl.style.height = '';
      panelEl.style.right = '';
      panelEl.style.bottom = '';
    }

    btnFloatPin.innerHTML = isFloat ? ICON_PIN : ICON_FLOAT;
    btnFloatPin.classList.toggle('active', isFloat);
    btnFloatPin.title = isFloat ? '切换为固定模式（停靠右侧不遮挡页面）' : '切换为悬浮模式（覆盖页面且可拖动）';
  }

  function updateCounters() {
    const total = revisions.length;
    countPill.textContent = `${total} 批`;
    railBadge.textContent = String(total);
    btnBadge.textContent = String(total);
    btnBadge.style.display = total > 0 ? 'inline-flex' : 'none';
  }

  function getSelectedBatch(): RevisionBatch | null {
    return revisions.find((r) => r.id === selectedRevId) || revisions[0] || null;
  }

  function getJumpablePages(rev: RevisionBatch | null): number[] {
    if (!rev) return [];
    const seen = new Set<number>();
    const out: number[] = [];
    for (const p of rev.changedPages || []) {
      const target = typeof p.currentPage === 'number' ? p.currentPage : p.kind !== 'removed' ? p.page : null;
      if (target && target >= 1 && !seen.has(target)) {
        seen.add(target);
        out.push(target);
      }
    }
    return out;
  }

  function updateFootNav() {
    const rev = getSelectedBatch();
    const pages = getJumpablePages(rev);
    btnPrevDiff.disabled = pages.length === 0;
    btnNextDiff.disabled = pages.length === 0;
    if (!rev) {
      footStatus.textContent = '暂无修订批次';
      return;
    }
    if (pages.length === 0) {
      footStatus.textContent = `第 ${rev.batchNo} 批 · ${rev.isBaseline ? '全稿基准快照' : '全局样式调整'}`;
      return;
    }
    const cur = host.getCurrentSlide();
    const pos = pages.indexOf(cur);
    footStatus.textContent =
      pos >= 0
        ? `第 ${rev.batchNo} 批：第 ${pos + 1}/${pages.length} 处改动 (P${cur})`
        : `第 ${rev.batchNo} 批：共 ${pages.length} 页可跳转`;
  }

  function stepDiffSlide(dir: -1 | 1) {
    const rev = getSelectedBatch();
    const pages = getJumpablePages(rev);
    if (pages.length === 0) return;
    const cur = host.getCurrentSlide();
    const idx = pages.indexOf(cur);
    let nextPage: number;
    if (idx === -1) {
      if (dir > 0) {
        nextPage = pages.find((p) => p > cur) ?? pages[0];
      } else {
        nextPage = [...pages].reverse().find((p) => p < cur) ?? pages[pages.length - 1];
      }
    } else {
      nextPage = pages[(idx + dir + pages.length) % pages.length];
    }
    host.onHighlightPages(pages);
    void host.onJumpToSlide(nextPage);
  }

  function matchesFilter(rev: RevisionBatch, q: string): { batchMatch: boolean; items: RevisionPageChange[] } {
    if (!q) return { batchMatch: true, items: rev.changedPages || [] };
    const clean = q.toLowerCase().trim();
    const pageNumQuery = /^p?(\d+)$/i.exec(clean)?.[1];
    const batchText = `${rev.summary || ''} ${rev.autoSummary || ''} 第${rev.batchNo}批`.toLowerCase();
    const batchTextHit = batchText.includes(clean);

    const matchingItems = (rev.changedPages || []).filter((item) => {
      if (pageNumQuery) {
        const qNum = Number(pageNumQuery);
        if (item.page === qNum || item.prevPage === qNum || item.currentPage === qNum) return true;
      }
      const hay = `p${item.page} ${item.prevPage || ''} ${item.currentPage || ''} ${item.title || ''} ${item.note || ''} ${item.autoSummary || ''}`.toLowerCase();
      return hay.includes(clean);
    });

    if (batchTextHit && matchingItems.length === 0) {
      return { batchMatch: true, items: rev.changedPages || [] };
    }
    return {
      batchMatch: batchTextHit || matchingItems.length > 0,
      items: matchingItems,
    };
  }

  function renderOutlinePills(deck: { totalSlides: number; slides: Array<{ index: number; title: string }> }, activeSlide: number) {
    const wrap = document.createElement('div');
    wrap.className = 'rev-outline-pills';
    for (let i = 1; i <= deck.totalSlides; i++) {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'rev-outline-pill' + (i === activeSlide ? ' active' : '');
      const title = deck.slides[i - 1]?.title || `第 ${i} 页`;
      btn.textContent = `P${i}`;
      btn.title = `P${i} · ${title}`;
      btn.addEventListener('click', (e) => {
        e.stopPropagation();
        void host.onJumpToSlide(i);
        renderList();
      });
      wrap.appendChild(btn);
    }
    return wrap;
  }

  function renderList() {
    updateCounters();
    const deck = host.getActiveDeckMeta();
    if (!deck) {
      listEl.innerHTML = `<div class="history-empty">打开或更新 PPT 后自动呈现各批次改动页与修订说明</div>`;
      updateFootNav();
      return;
    }

    const q = filterInput.value.trim();
    const visibleEntries: Array<{ rev: RevisionBatch; items: RevisionPageChange[] }> = [];
    for (const rev of revisions) {
      const m = matchesFilter(rev, q);
      if (m.batchMatch) visibleEntries.push({ rev, items: m.items });
    }

    listEl.innerHTML = '';

    if (!backendSupported) {
      const hint = document.createElement('div');
      hint.className = 'history-server-hint';
      hint.textContent =
        '服务端暂未重载：当前显示最近变动与页码索引。在 Plugins 中将「PPT 预览」关闭再重新开启一次，即可加载全部历史批次与 AI 完整修订摘要。';
      listEl.appendChild(hint);
    }

    if (visibleEntries.length === 0) {
      const empty = document.createElement('div');
      empty.className = 'history-empty';
      empty.textContent = q ? `没有匹配「${q}」的修订记录` : '暂无历史修订记录';
      listEl.appendChild(empty);
      updateFootNav();
      return;
    }

    const activeSlide = host.getCurrentSlide();

    visibleEntries.forEach(({ rev, items }, idx) => {
      const isSelected = rev.id === selectedRevId || (!selectedRevId && idx === 0);
      const isExpanded = Boolean(q) || expandedRevIds.has(rev.id);

      const card = document.createElement('div');
      card.className = 'rev-card' + (isSelected ? ' active' : '') + (isExpanded ? '' : ' collapsed');
      card.dataset.revId = rev.id;

      const head = document.createElement('div');
      head.className = 'rev-card-head';

      const badgeTag =
        idx === 0 && !q
          ? `<span class="rev-tag latest">最新</span>`
          : rev.isBaseline
            ? `<span class="rev-tag base">基准</span>`
            : '';

      const diffCount = rev.changedPages?.length || 0;
      const statText = rev.isBaseline
        ? `${rev.totalSlides} 页`
        : diffCount > 0
          ? `改 ${diffCount} 页`
          : rev.prevTotalSlides && rev.prevTotalSlides !== rev.totalSlides
            ? `${rev.prevTotalSlides}→${rev.totalSlides}页`
            : '样式调整';

      head.innerHTML = `
        <div class="rev-head-left">
          <span class="rev-ver">第 ${rev.batchNo} 批</span>
          ${badgeTag}
          <span class="rev-time">${escapeHtml(formatBatchTime(rev.timestampMs))}</span>
        </div>
        <div class="rev-head-right">
          <span class="rev-stat-pill">${escapeHtml(statText)}</span>
          ${ICON_CHEVRON}
        </div>
      `;

      head.addEventListener('click', () => {
        selectedRevId = rev.id;
        if (expandedRevIds.has(rev.id)) {
          expandedRevIds.delete(rev.id);
        } else {
          expandedRevIds.add(rev.id);
        }
        const jumpable = getJumpablePages(rev);
        if (jumpable.length > 0) host.onHighlightPages(jumpable);
        renderList();
      });

      const body = document.createElement('div');
      body.className = 'rev-card-body';

      // Pure AI-generated / auto summary display (zero manual editing UI!)
      const noteRow = document.createElement('div');
      noteRow.className = 'rev-note-row';
      const displaySummary = rev.summary || rev.autoSummary || '已完成页面更新';
      const txtDiv = document.createElement('div');
      txtDiv.className = 'rev-note-text' + (rev.summary ? '' : ' is-auto');
      txtDiv.textContent = displaySummary;
      noteRow.appendChild(txtDiv);
      body.appendChild(noteRow);

      // Clickable changed pages list (prominent & one-click jump)
      if (items.length > 0) {
        const pagesWrap = document.createElement('div');
        pagesWrap.className = 'rev-pages';

        for (const item of items) {
          const jumpPage =
            typeof item.currentPage === 'number'
              ? item.currentPage
              : item.kind !== 'removed'
                ? item.page
                : null;
          const isRemoved = item.kind === 'removed' || jumpPage === null;

          const row = document.createElement('button');
          row.type = 'button';
          row.className =
            'rev-page-item' +
            (jumpPage === activeSlide ? ' current-slide' : '') +
            (isRemoved ? ' is-removed' : '');
          row.title = isRemoved
            ? `原第 ${item.prevPage || item.page} 页已在后续修订中精简删除`
            : `点击跳转到第 ${jumpPage} 页`;

          const kindMap: Record<HistoryKind, string> = {
            modified: '改',
            added: '增',
            removed: '删',
            moved: '移',
          };
          const badgeLabel =
            item.kind === 'removed'
              ? `原P${item.prevPage || item.page} 删`
              : jumpPage && jumpPage !== item.page
                ? `P${jumpPage}(原${item.page})`
                : `P${item.page} ${kindMap[item.kind] || '改'}`;

          const badge = document.createElement('span');
          badge.className = `rev-page-badge kind-${item.kind}`;
          badge.textContent = badgeLabel;

          const main = document.createElement('div');
          main.className = 'rev-page-main';

          const titleEl = document.createElement('div');
          titleEl.className = 'rev-page-title';
          titleEl.textContent = item.title || `第 ${item.page} 页`;
          main.appendChild(titleEl);

          const desc = item.note || item.autoSummary || '';
          if (desc) {
            const descEl = document.createElement('div');
            descEl.className = 'rev-page-desc' + (item.note ? ' is-custom' : '');
            descEl.textContent = desc;
            main.appendChild(descEl);
          }

          row.appendChild(badge);
          row.appendChild(main);

          if (!isRemoved) {
            const goCue = document.createElement('span');
            goCue.className = 'rev-page-go';
            goCue.textContent = jumpPage === activeSlide ? '当前' : '跳转 ›';
            row.appendChild(goCue);
          }

          row.addEventListener('click', () => {
            selectedRevId = rev.id;
            const jumpable = getJumpablePages(rev);
            if (jumpable.length > 0) host.onHighlightPages(jumpable);
            if (isRemoved || jumpPage === null) {
              host.onShowToast(`原第 ${item.prevPage || item.page} 页在当前版本中已删除`);
              return;
            }
            void host.onJumpToSlide(jumpPage);
            renderList();
          });

          pagesWrap.appendChild(row);
        }
        body.appendChild(pagesWrap);
      } else if (rev.isBaseline || idx === visibleEntries.length - 1) {
        // Baseline card still provides instant clickable P1..PN pills for fast page jumping
        body.appendChild(renderOutlinePills(deck, activeSlide));
      }

      card.appendChild(head);
      card.appendChild(body);
      listEl.appendChild(card);
    });

    updateFootNav();
  }

  async function refreshFromBackend(deckMeta?: {
    path: string;
    totalSlides: number;
    mtimeMs: number;
    size: number;
    changedSlides?: number[];
    slides: Array<{ index: number; title: string }>;
  }) {
    const deck = deckMeta || host.getActiveDeckMeta();
    if (!deck) {
      revisions = [];
      activeDeckPath = null;
      knownLatestRevId = null;
      expandedRevIds.clear();
      applyLayoutState();
      renderList();
      return;
    }

    const deckSwitched = deck.path !== activeDeckPath;
    if (deckSwitched) {
      activeDeckPath = deck.path;
      knownLatestRevId = null;
      selectedRevId = null;
      expandedRevIds.clear();
    }

    if (backendSupported) {
      try {
        const res = await host.callTool('pptx_get_history', { path: deck.path });
        const sc = res.structuredContent as DeckHistoryResponse | undefined;
        if (sc && Array.isArray(sc.revisions)) {
          revisions = sc.revisions;
          const latestId = revisions[0]?.id || null;
          if (latestId && latestId !== knownLatestRevId) {
            knownLatestRevId = latestId;
            selectedRevId = latestId;
            expandedRevIds.clear();
            expandedRevIds.add(latestId);
          } else if (!selectedRevId || !revisions.some((r) => r.id === selectedRevId)) {
            selectedRevId = latestId;
          }
          applyLayoutState();
          renderList();
          return;
        }
      } catch {
        backendSupported = false;
      }
    }

    // Session fallback (pre-restart): preserve any changedSlides detected on latest render!
    const list = fallbackSessions.get(deck.path) || [];
    const curSig = `${deck.mtimeMs}:${deck.size}:${deck.totalSlides}`;
    if (!list[0] || list[0].contentSig !== curSig) {
      const changed = deck.changedSlides || [];
      const batchNo = (list[0]?.batchNo || 0) + 1;
      const isBase = list.length === 0 && changed.length === 0;
      const entry: RevisionBatch = {
        id: `local_${batchNo}`,
        batchNo,
        timestampMs: deck.mtimeMs || Date.now(),
        mtimeMs: deck.mtimeMs,
        size: deck.size,
        totalSlides: deck.totalSlides,
        prevTotalSlides: list[0]?.totalSlides || deck.totalSlides,
        contentSig: curSig,
        isBaseline: isBase,
        summary: '',
        autoSummary: changed.length > 0
          ? `检测到第 ${changed.join('、')} 页发生修订（共 ${deck.totalSlides} 页）`
          : `当前加载版本（共 ${deck.totalSlides} 页，点击下方页码快速定位）`,
        changedPages: changed.map((pg) => ({
          page: pg,
          prevPage: pg,
          currentPage: pg,
          kind: 'modified' as const,
          title: deck.slides[pg - 1]?.title || `第 ${pg} 页`,
          autoSummary: '检测到本页已更新',
          note: '',
        })),
      };
      list.unshift(entry);
      fallbackSessions.set(deck.path, list);
    }
    revisions = list;
    const fallbackLatestId = revisions[0]?.id || null;
    if (fallbackLatestId && fallbackLatestId !== knownLatestRevId) {
      knownLatestRevId = fallbackLatestId;
      selectedRevId = fallbackLatestId;
      expandedRevIds.clear();
      expandedRevIds.add(fallbackLatestId);
    } else if (!selectedRevId || !revisions.some((r) => r.id === selectedRevId)) {
      selectedRevId = fallbackLatestId;
    }
    applyLayoutState();
    renderList();
  }

  function toggleVisibility() {
    if (!host.getActiveDeckMeta()) return;
    prefs.visibility = prefs.visibility === 'open' ? 'collapsed' : 'open';
    savePrefs(prefs);
    applyLayoutState();
  }

  function wireInteractions() {
    btnToggle.addEventListener('click', toggleVisibility);
    railEl.addEventListener('click', () => {
      prefs.visibility = 'open';
      savePrefs(prefs);
      applyLayoutState();
    });
    btnCollapse.addEventListener('click', () => {
      prefs.visibility = 'collapsed';
      savePrefs(prefs);
      applyLayoutState();
    });
    btnClose.addEventListener('click', () => {
      prefs.visibility = 'hidden';
      savePrefs(prefs);
      applyLayoutState();
    });
    btnFloatPin.addEventListener('click', () => {
      prefs.mode = prefs.mode === 'floating' ? 'docked' : 'floating';
      if (prefs.mode === 'docked') floatCustomPos = null;
      savePrefs(prefs);
      applyLayoutState();
    });

    filterInput.addEventListener('input', () => renderList());
    btnPrevDiff.addEventListener('click', () => stepDiffSlide(-1));
    btnNextDiff.addEventListener('click', () => stepDiffSlide(1));

    // Left-edge drag resize (both docked & floating)
    resizeHandle.addEventListener('mousedown', (e) => {
      e.preventDefault();
      const startX = e.clientX;
      const startW = panelEl.getBoundingClientRect().width;
      const startLeft = floatCustomPos ? floatCustomPos.left : 0;
      resizeHandle.classList.add('dragging');
      const onMove = (mv: MouseEvent) => {
        const dx = startX - mv.clientX;
        const maxW = Math.min(500, Math.max(280, workspaceRow.clientWidth - 220));
        const nextW = clamp(Math.round(startW + dx), 230, maxW);
        prefs.width = nextW;
        panelEl.style.setProperty('--history-w', `${nextW}px`);
        if (prefs.mode === 'floating' && floatCustomPos) {
          floatCustomPos.left = clamp(startLeft - (nextW - startW), 8, Math.max(8, workspaceRow.clientWidth - nextW - 8));
          panelEl.style.left = `${floatCustomPos.left}px`;
        }
      };
      const onUp = () => {
        resizeHandle.classList.remove('dragging');
        savePrefs(prefs);
        window.removeEventListener('mousemove', onMove);
        window.removeEventListener('mouseup', onUp);
      };
      window.addEventListener('mousemove', onMove);
      window.addEventListener('mouseup', onUp);
    });

    // Header dragging when in floating mode (+ double-click to snap right)
    headEl.addEventListener('mousedown', (e) => {
      if (prefs.mode !== 'floating' || e.button !== 0) return;
      if ((e.target as HTMLElement).closest('button')) return;
      e.preventDefault();
      const wsRect = workspaceRow.getBoundingClientRect();
      const pRect = panelEl.getBoundingClientRect();
      const offX = e.clientX - pRect.left;
      const offY = e.clientY - pRect.top;
      const curH = pRect.height;

      const onMove = (mv: MouseEvent) => {
        const left = clamp(mv.clientX - wsRect.left - offX, 8, Math.max(8, wsRect.width - pRect.width - 8));
        const top = clamp(mv.clientY - wsRect.top - offY, 6, Math.max(6, wsRect.height - curH - 6));
        floatCustomPos = { left, top, height: curH };
        applyLayoutState();
      };
      const onUp = () => {
        window.removeEventListener('mousemove', onMove);
        window.removeEventListener('mouseup', onUp);
      };
      window.addEventListener('mousemove', onMove);
      window.addEventListener('mouseup', onUp);
    });

    headEl.addEventListener('dblclick', (e) => {
      if (prefs.mode !== 'floating') return;
      if ((e.target as HTMLElement).closest('button')) return;
      floatCustomPos = null;
      applyLayoutState();
    });

    applyLayoutState();
  }

  wireInteractions();

  return {
    refreshFromBackend,
    onSlideChanged: () => renderList(),
    toggleVisibility,
    applyLayoutState,
  };
}
