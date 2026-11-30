import {
  App,
  applyDocumentTheme,
  applyHostStyleVariables,
} from '@modelcontextprotocol/ext-apps';
import { z } from 'zod';
import { createHistoryPanelController } from './history_panel';

interface PptxFileItem {
  path: string;
  name: string;
  dir: string;
  size: number;
  mtimeMs: number;
}

interface SlideElementBox {
  id: number;
  kind: string;
  name: string;
  text: string;
  x: number;
  y: number;
  w: number;
  h: number;
}

interface SlideMeta {
  index: number;
  title: string;
  notes: string;
  elements?: SlideElementBox[];
}

interface DeckInfo {
  path: string;
  name: string;
  dir: string;
  size: number;
  mtimeMs: number;
  totalSlides: number;
  slides: SlideMeta[];
  changedSlides?: number[];
  autoJumpSlide?: number | null;
  renderMode?: 'full' | 'full-parallel' | 'incremental' | 'single-slide' | 'reused' | 'hd-upgrade';
  workersUsed?: number;
  cached?: boolean;
  renderMs?: number;
}

interface SlideAnnotation {
  id: string;
  mode: 'element' | 'region';
  kind: string;
  label: string;
  text: string;
  x: number;
  y: number;
  w: number;
  h: number;
  note: string;
}

const app = new App({ name: 'PPT 预览', version: '1.1.0' }, {});

const ZOOM_BASE_W = 960;
const ZOOM_MIN = 0.35;
const ZOOM_MAX = 3.0;

// State
let files: PptxFileItem[] = [];
let activeDeck: DeckInfo | null = null;
let currentSlide = 1;
let zoomMode: 'fit' | number = 'fit';
let panX = 0;
let panY = 0;
let spacePressed = false;
let isPanning = false;
let panStartX = 0;
let panStartY = 0;
let panOriginX = 0;
let panOriginY = 0;
let showNotes = false;
let showFilmstrip = true;
let canSendMessage = false;

// Edit / Annotation mode state
let editMode = false;
let focusedAnnotId: string | null = null;
let annotCounter = 0;
const annotationsBySlide = new Map<string, SlideAnnotation[]>(); // `${path}#${slide}` -> list
const overallNoteBySlide = new Map<string, string>();            // `${path}#${slide}` -> text

const slideImageCache = new Map<string, string>();
const thumbCache = new Map<string, string>();
const inFlightSlideFetches = new Map<string, Promise<string>>();
let changedSlideSet = new Set<number>();
let activeLoadToken = 0;
let flashNextSlide = false;
let historyPanel: ReturnType<typeof createHistoryPanelController> | null = null;

// Host enforces at most 4 concurrent app.callServerTool() calls per MCP App view.
// Keep our own priority queue capped at 3 to prevent "Too many concurrent tool calls".
const MAX_CONCURRENT_TOOL_CALLS = 3;
let inFlightToolCalls = 0;
interface QueuedToolCall {
  params: { name: string; arguments: Record<string, unknown> };
  priority: number;
  shouldSkip?: () => boolean;
  resolve: (value: Awaited<ReturnType<typeof app.callServerTool>>) => void;
  reject: (reason?: unknown) => void;
}
const toolCallQueue: QueuedToolCall[] = [];

function drainToolQueue() {
  while (inFlightToolCalls < MAX_CONCURRENT_TOOL_CALLS && toolCallQueue.length > 0) {
    // Pick highest priority FIFO item
    let bestIdx = 0;
    for (let i = 1; i < toolCallQueue.length; i++) {
      if (toolCallQueue[i].priority > toolCallQueue[bestIdx].priority) {
        bestIdx = i;
      }
    }
    const item = toolCallQueue.splice(bestIdx, 1)[0];
    if (item.shouldSkip && item.shouldSkip()) {
      item.reject(new DOMException('Skipped stale tool call', 'AbortError'));
      continue;
    }
    inFlightToolCalls++;
    app
      .callServerTool(item.params, { timeout: 180000 })
      .then(item.resolve, item.reject)
      .finally(() => {
        inFlightToolCalls = Math.max(0, inFlightToolCalls - 1);
        drainToolQueue();
      });
  }
}

function callServerToolQueued(
  params: { name: string; arguments: Record<string, unknown> },
  opts: { priority?: number; shouldSkip?: () => boolean } = {}
): Promise<Awaited<ReturnType<typeof app.callServerTool>>> {
  return new Promise((resolve, reject) => {
    toolCallQueue.push({
      params,
      priority: opts.priority ?? 5,
      shouldSkip: opts.shouldSkip,
      resolve,
      reject,
    });
    drainToolQueue();
  });
}

// DOM refs
const appRoot = document.getElementById('app') as HTMLDivElement;
const fileSelect = document.getElementById('fileSelect') as HTMLSelectElement;
const btnPathToggle = document.getElementById('btnPathToggle') as HTMLButtonElement;
const pathBar = document.getElementById('pathBar') as HTMLDivElement;
const pathInput = document.getElementById('pathInput') as HTMLInputElement;
const btnPathOpen = document.getElementById('btnPathOpen') as HTMLButtonElement;
const btnRefreshSlide = document.getElementById('btnRefreshSlide') as HTMLButtonElement;
const btnRefreshAll = document.getElementById('btnRefreshAll') as HTMLButtonElement;
const btnExportPdf = document.getElementById('btnExportPdf') as HTMLButtonElement;
const btnRevealFolder = document.getElementById('btnRevealFolder') as HTMLButtonElement;
const btnAskAi = document.getElementById('btnAskAi') as HTMLButtonElement;

const editBanner = document.getElementById('editBanner') as HTMLDivElement;
const btnEditBannerClose = document.getElementById('btnEditBannerClose') as HTMLButtonElement;
const editDrawer = document.getElementById('editDrawer') as HTMLDivElement;
const editPageContext = document.getElementById('editPageContext') as HTMLSpanElement;
const editCountBadge = document.getElementById('editCountBadge') as HTMLSpanElement;
const annotListEl = document.getElementById('annotList') as HTMLDivElement;
const editOverallInput = document.getElementById('editOverallInput') as HTMLTextAreaElement;
const btnClearAnnots = document.getElementById('btnClearAnnots') as HTMLButtonElement;
const btnCancelEdit = document.getElementById('btnCancelEdit') as HTMLButtonElement;
const btnSendEdit = document.getElementById('btnSendEdit') as HTMLButtonElement;

const stageWrap = document.getElementById('stageWrap') as HTMLDivElement;
const btnPrev = document.getElementById('btnPrev') as HTMLButtonElement;
const btnNext = document.getElementById('btnNext') as HTMLButtonElement;

const pagePill = document.getElementById('pagePill') as HTMLSpanElement;
const slideTitleLabel = document.getElementById('slideTitleLabel') as HTMLSpanElement;
const btnZoomOut = document.getElementById('btnZoomOut') as HTMLButtonElement;
const zoomLabel = document.getElementById('zoomLabel') as HTMLSpanElement;
const btnZoomIn = document.getElementById('btnZoomIn') as HTMLButtonElement;
const btnZoomFit = document.getElementById('btnZoomFit') as HTMLButtonElement;
const btnNotesToggle = document.getElementById('btnNotesToggle') as HTMLButtonElement;
const btnStripToggle = document.getElementById('btnStripToggle') as HTMLButtonElement;

const notesDrawer = document.getElementById('notesDrawer') as HTMLDivElement;
const notesText = document.getElementById('notesText') as HTMLDivElement;
const filmstrip = document.getElementById('filmstrip') as HTMLDivElement;
const toastEl = document.getElementById('toast') as HTMLDivElement;

let toastTimer: number | null = null;
function showToast(msg: string) {
  toastEl.textContent = msg;
  toastEl.classList.add('show');
  if (toastTimer !== null) window.clearTimeout(toastTimer);
  toastTimer = window.setTimeout(() => toastEl.classList.remove('show'), 3800);
}

function escapeHtml(s: string): string {
  return s
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function formatDirShort(dir: string): string {
  const parts = dir.split('/').filter(Boolean);
  if (parts.length <= 2) return dir;
  return '…/' + parts.slice(-2).join('/');
}

function slideKey(): string {
  return activeDeck ? `${activeDeck.path}#${currentSlide}` : '';
}

function getCurrentAnnotations(): SlideAnnotation[] {
  const k = slideKey();
  if (!k) return [];
  let list = annotationsBySlide.get(k);
  if (!list) {
    list = [];
    annotationsBySlide.set(k, list);
  }
  return list;
}

function getCurrentElements(): SlideElementBox[] {
  if (!activeDeck) return [];
  return activeDeck.slides[currentSlide - 1]?.elements || [];
}

function pct(v: number): string {
  return `${Math.round(v * 100)}%`;
}

function shortText(s: string, maxLen = 28): string {
  const clean = s.trim();
  if (clean.length <= maxLen) return clean;
  return clean.slice(0, maxLen - 1) + '…';
}

function renderFileOptions(selectedPath: string | null) {
  fileSelect.innerHTML = '';
  if (files.length === 0) {
    const opt = document.createElement('option');
    opt.value = '';
    opt.textContent = '未发现 .pptx 文件（可点“路径”输入）';
    fileSelect.appendChild(opt);
    return;
  }
  for (const f of files) {
    const opt = document.createElement('option');
    opt.value = f.path;
    opt.textContent = `${f.name}  (${formatDirShort(f.dir)})`;
    if (f.path === selectedPath) opt.selected = true;
    fileSelect.appendChild(opt);
  }
}

function renderLoadingState(message: string) {
  stageWrap.innerHTML = `
    <div class="center-state">
      <div class="spinner"></div>
      <div style="font-weight:500;">${escapeHtml(message)}</div>
    </div>
  `;
}

function renderErrorState(message: string) {
  stageWrap.innerHTML = `
    <div class="center-state">
      <div class="error-box">${escapeHtml(message)}</div>
    </div>
  `;
}

function renderEmptyState() {
  stageWrap.innerHTML = `
    <div class="center-state">
      <div style="font-size:28px;">📊</div>
      <div style="font-weight:600; color:var(--text-primary);">暂无选中的 PPT 文件</div>
      <div style="font-size:12px;">点击顶部“路径”输入本地 .pptx 绝对路径，或在对话中让 AI 调用 PPT 预览打开指定文件。</div>
    </div>
  `;
  pagePill.textContent = '0 / 0';
  slideTitleLabel.textContent = '';
  filmstrip.innerHTML = '';
  notesText.textContent = '暂无演讲备注';
  setEditMode(false);
  updateNavButtons();
  void historyPanel?.refreshFromBackend(undefined);
}

function updateNavButtons() {
  const total = activeDeck?.totalSlides || 0;
  btnPrev.disabled = !activeDeck || currentSlide <= 1;
  btnNext.disabled = !activeDeck || currentSlide >= total;
  btnRefreshSlide.disabled = !activeDeck;
  btnRefreshAll.disabled = !activeDeck;
  btnExportPdf.disabled = !activeDeck;
  btnRevealFolder.disabled = !activeDeck;
  btnAskAi.disabled = !activeDeck;
  const btnHist = document.getElementById('btnHistoryToggle') as HTMLButtonElement | null;
  if (btnHist) btnHist.disabled = !activeDeck;
  zoomLabel.textContent = zoomMode === 'fit' ? '适应' : `${Math.round(zoomMode * 100)}%`;
}

function isEditableTarget(el: EventTarget | Element | null): boolean {
  if (!el || !(el instanceof Element)) return false;
  const tag = el.tagName.toUpperCase();
  if (tag === 'INPUT' || tag === 'TEXTAREA' || tag === 'SELECT') return true;
  return (el as HTMLElement).isContentEditable === true;
}

function getEffectiveZoomRatio(): number {
  if (zoomMode !== 'fit') return zoomMode;
  const img = stageWrap.querySelector('.slide-frame img') as HTMLImageElement | null;
  const w = img?.getBoundingClientRect().width || 0;
  if (w > 40) {
    return Math.min(ZOOM_MAX, Math.max(ZOOM_MIN, w / ZOOM_BASE_W));
  }
  return 1.0;
}

function applyPanTransformOnly() {
  const frame = stageWrap.querySelector('.slide-frame') as HTMLDivElement | null;
  if (!frame) return;
  frame.style.transform =
    panX === 0 && panY === 0 ? '' : `translate3d(${Math.round(panX)}px, ${Math.round(panY)}px, 0)`;
}

function resetViewportToFit(apply = true) {
  zoomMode = 'fit';
  panX = 0;
  panY = 0;
  isPanning = false;
  stageWrap.classList.remove('panning');
  if (apply) applyZoomToFrame();
}

function endSpacePanMode() {
  spacePressed = false;
  isPanning = false;
  stageWrap.classList.remove('pan-ready', 'panning');
}

function applyZoomToFrame() {
  const frame = stageWrap.querySelector('.slide-frame') as HTMLDivElement | null;
  const img = frame?.querySelector('img') as HTMLImageElement | null;
  if (!frame || !img) {
    updateNavButtons();
    return;
  }
  if (zoomMode === 'fit') {
    frame.classList.add('fit');
    img.style.width = '';
    img.style.height = '';
  } else {
    frame.classList.remove('fit');
    img.style.width = `${Math.round(ZOOM_BASE_W * zoomMode)}px`;
    img.style.height = 'auto';
  }
  frame.style.transform =
    panX === 0 && panY === 0 ? '' : `translate3d(${Math.round(panX)}px, ${Math.round(panY)}px, 0)`;
  updateNavButtons();
}

function zoomAtPoint(nextZoom: number, clientX?: number, clientY?: number) {
  const clamped = Math.min(ZOOM_MAX, Math.max(ZOOM_MIN, Math.round(nextZoom * 1000) / 1000));
  const frame = stageWrap.querySelector('.slide-frame') as HTMLDivElement | null;
  if (!frame || clientX === undefined || clientY === undefined) {
    zoomMode = clamped;
    applyZoomToFrame();
    return;
  }
  const before = frame.getBoundingClientRect();
  const oldW = before.width;
  const cx = before.left + before.width / 2;
  const cy = before.top + before.height / 2;
  const offsetX = clientX - cx;
  const offsetY = clientY - cy;

  zoomMode = clamped;
  applyZoomToFrame();

  const after = frame.getBoundingClientRect();
  if (oldW > 0 && after.width > 0) {
    const scaleRatio = after.width / oldW;
    panX += offsetX * (1 - scaleRatio);
    panY += offsetY * (1 - scaleRatio);
    applyPanTransformOnly();
  }
}

// ---------------------------------------------------------------------------
// Visual Element Annotation & Edit Drawer
// ---------------------------------------------------------------------------
function setEditMode(next: boolean) {
  editMode = next && Boolean(activeDeck);
  appRoot.classList.toggle('edit-mode', editMode);
  editBanner.classList.toggle('open', editMode);
  editDrawer.classList.toggle('open', editMode);
  const askLabel = btnAskAi.querySelector('.btn-label');
  if (askLabel) {
    askLabel.textContent = editMode ? '退出标注' : 'AI改此页';
  } else {
    btnAskAi.textContent = editMode ? '退出标注' : 'AI改此页';
  }
  if (editMode) {
    // Collapse notes drawer so stage remains generous
    if (showNotes) {
      showNotes = false;
      notesDrawer.classList.remove('open');
      btnNotesToggle.classList.remove('active');
    }
    syncEditDrawer();
    renderOverlayAnnotations();
  } else {
    focusedAnnotId = null;
    renderOverlayAnnotations();
  }
}

function updateSendButtonState() {
  const annots = getCurrentAnnotations();
  const overall = (overallNoteBySlide.get(slideKey()) || '').trim();
  btnSendEdit.disabled = !activeDeck || (annots.length === 0 && overall.length === 0);
  btnClearAnnots.disabled = annots.length === 0 && overall.length === 0;
  editCountBadge.textContent = `已标注 ${annots.length} 处`;
}

function syncEditDrawer() {
  if (!activeDeck) return;
  const meta = activeDeck.slides[currentSlide - 1];
  editPageContext.textContent = `第 ${currentSlide} 页 · ${shortText(meta?.title || '', 26)}`;
  const k = slideKey();
  editOverallInput.value = overallNoteBySlide.get(k) || '';

  const annots = getCurrentAnnotations();
  annotListEl.innerHTML = '';

  annots.forEach((a, idx) => {
    const row = document.createElement('div');
    row.className = 'annot-row' + (a.id === focusedAnnotId ? ' focused' : '');
    row.dataset.id = a.id;

    const numEl = document.createElement('span');
    numEl.className = 'annot-row-num';
    numEl.textContent = String(idx + 1);

    const targetEl = document.createElement('span');
    targetEl.className = 'annot-row-target';
    targetEl.textContent = a.label;
    targetEl.title = a.text ? `${a.label}：${a.text}` : a.label;

    const inp = document.createElement('input');
    inp.type = 'text';
    inp.className = 'annot-row-input';
    inp.placeholder = '输入此处修改意见（如：精简文案、改色、放大字号…）';
    inp.value = a.note;
    inp.addEventListener('focus', () => {
      focusedAnnotId = a.id;
      highlightFocusedAnnotation();
    });
    inp.addEventListener('input', () => {
      a.note = inp.value;
      updateSendButtonState();
    });
    inp.addEventListener('keydown', (e) => {
      if ((e.metaKey || e.ctrlKey) && e.key === 'Enter') {
        e.preventDefault();
        void handleSendEditRequest();
      }
    });

    const delBtn = document.createElement('button');
    delBtn.type = 'button';
    delBtn.className = 'annot-row-del';
    delBtn.title = '移除此标注';
    delBtn.textContent = '×';
    delBtn.addEventListener('click', () => {
      const list = getCurrentAnnotations();
      const pos = list.findIndex((item) => item.id === a.id);
      if (pos >= 0) list.splice(pos, 1);
      if (focusedAnnotId === a.id) focusedAnnotId = null;
      syncEditDrawer();
      renderOverlayAnnotations();
    });

    row.appendChild(numEl);
    row.appendChild(targetEl);
    row.appendChild(inp);
    row.appendChild(delBtn);
    annotListEl.appendChild(row);
  });

  updateSendButtonState();
}

function highlightFocusedAnnotation() {
  annotListEl.querySelectorAll('.annot-row').forEach((el) => {
    el.classList.toggle('focused', (el as HTMLElement).dataset.id === focusedAnnotId);
  });
  const overlay = stageWrap.querySelector('.annot-overlay');
  overlay?.querySelectorAll('.annot-pin-box').forEach((el) => {
    el.classList.toggle('focused', (el as HTMLElement).dataset.id === focusedAnnotId);
  });
}

function focusAnnotationInput(id: string) {
  focusedAnnotId = id;
  highlightFocusedAnnotation();
  const inp = annotListEl.querySelector(`.annot-row[data-id="${id}"] .annot-row-input`) as HTMLInputElement | null;
  if (inp) {
    inp.focus();
    inp.scrollIntoView({ behavior: 'smooth', block: 'nearest' });
  }
}

function renderOverlayAnnotations() {
  const overlay = stageWrap.querySelector('.annot-overlay') as HTMLDivElement | null;
  if (!overlay) return;
  overlay.querySelectorAll('.annot-pin-box').forEach((n) => n.remove());

  const annots = getCurrentAnnotations();
  if (!editMode && annots.length === 0) return;

  annots.forEach((a, idx) => {
    const box = document.createElement('div');
    box.className = 'annot-pin-box' + (a.id === focusedAnnotId ? ' focused' : '');
    box.dataset.id = a.id;
    box.style.left = `${(a.x * 100).toFixed(2)}%`;
    box.style.top = `${(a.y * 100).toFixed(2)}%`;
    box.style.width = `${(a.w * 100).toFixed(2)}%`;
    box.style.height = `${(a.h * 100).toFixed(2)}%`;
    box.title = `#${idx + 1} ${a.label}${a.note ? `：${a.note}` : ''}`;

    const badge = document.createElement('span');
    badge.className = 'annot-pin-num';
    badge.textContent = String(idx + 1);
    box.appendChild(badge);

    box.addEventListener('mousedown', (e) => {
      e.stopPropagation();
    });
    box.addEventListener('click', (e) => {
      e.stopPropagation();
      if (!editMode) setEditMode(true);
      focusAnnotationInput(a.id);
    });
    overlay.appendChild(box);
  });
}

function findElementAt(nx: number, ny: number): SlideElementBox | null {
  const elems = getCurrentElements();
  const hits = elems.filter(
    (el) => nx >= el.x && nx <= el.x + el.w && ny >= el.y && ny <= el.y + el.h
  );
  if (hits.length === 0) return null;
  // Prefer text/image/table over bare shape containers, then smallest area first
  hits.sort((a, b) => {
    const pa = a.kind === '形状' ? 1 : 0;
    const pb = b.kind === '形状' ? 1 : 0;
    if (pa !== pb) return pa - pb;
    return a.w * a.h - b.w * b.h;
  });
  return hits[0];
}

function findOverlappingElements(rx: number, ry: number, rw: number, rh: number): SlideElementBox[] {
  const elems = getCurrentElements();
  const rx2 = rx + rw;
  const ry2 = ry + rh;
  return elems.filter((el) => {
    const ix1 = Math.max(rx, el.x);
    const iy1 = Math.max(ry, el.y);
    const ix2 = Math.min(rx2, el.x + el.w);
    const iy2 = Math.min(ry2, el.y + el.h);
    if (ix2 <= ix1 || iy2 <= iy1) return false;
    const interArea = (ix2 - ix1) * (iy2 - iy1);
    const elArea = Math.max(1e-6, el.w * el.h);
    return interArea / elArea >= 0.35 || interArea / Math.max(1e-6, rw * rh) >= 0.25;
  });
}

function attachOverlayInteractions(overlay: HTMLDivElement) {
  const hoverBox = overlay.querySelector('.annot-hover-box') as HTMLDivElement;
  const hoverTip = hoverBox.querySelector('.annot-hover-tip') as HTMLDivElement;
  const draftBox = overlay.querySelector('.annot-draft-box') as HTMLDivElement;

  let dragging = false;
  let startPxX = 0;
  let startPxY = 0;
  let startNx = 0;
  let startNy = 0;
  let curNx = 0;
  let curNy = 0;

  function toNorm(e: MouseEvent) {
    const rect = overlay.getBoundingClientRect();
    const nx = Math.min(1, Math.max(0, (e.clientX - rect.left) / Math.max(1, rect.width)));
    const ny = Math.min(1, Math.max(0, (e.clientY - rect.top) / Math.max(1, rect.height)));
    return { nx, ny, rect };
  }

  overlay.addEventListener('mousemove', (e) => {
    if (!editMode || spacePressed || isPanning) {
      hoverBox.style.display = 'none';
      return;
    }
    const { nx, ny } = toNorm(e);
    if (dragging) {
      hoverBox.style.display = 'none';
      curNx = nx;
      curNy = ny;
      const x = Math.min(startNx, curNx);
      const y = Math.min(startNy, curNy);
      const w = Math.abs(curNx - startNx);
      const h = Math.abs(curNy - startNy);
      draftBox.style.display = 'block';
      draftBox.style.left = `${(x * 100).toFixed(2)}%`;
      draftBox.style.top = `${(y * 100).toFixed(2)}%`;
      draftBox.style.width = `${(w * 100).toFixed(2)}%`;
      draftBox.style.height = `${(h * 100).toFixed(2)}%`;
      return;
    }

    const hit = findElementAt(nx, ny);
    if (hit) {
      hoverBox.style.display = 'block';
      hoverBox.style.left = `${(hit.x * 100).toFixed(2)}%`;
      hoverBox.style.top = `${(hit.y * 100).toFixed(2)}%`;
      hoverBox.style.width = `${(hit.w * 100).toFixed(2)}%`;
      hoverBox.style.height = `${(hit.h * 100).toFixed(2)}%`;
      hoverTip.textContent = hit.text ? `${hit.kind}：${shortText(hit.text, 24)}` : `${hit.kind}：${hit.name}`;
      hoverTip.style.top = hit.y < 0.08 ? 'calc(100% + 4px)' : '-22px';
    } else {
      hoverBox.style.display = 'none';
    }
  });

  overlay.addEventListener('mouseleave', () => {
    hoverBox.style.display = 'none';
  });

  overlay.addEventListener('mousedown', (e) => {
    if (!editMode || spacePressed || isPanning || e.button !== 0) return;
    e.preventDefault();
    const { nx, ny } = toNorm(e);
    dragging = true;
    startPxX = e.clientX;
    startPxY = e.clientY;
    startNx = nx;
    startNy = ny;
    curNx = nx;
    curNy = ny;
  });

  const handleMouseUp = (e: MouseEvent) => {
    if (!dragging) return;
    dragging = false;
    draftBox.style.display = 'none';

    const dist = Math.hypot(e.clientX - startPxX, e.clientY - startPxY);
    const list = getCurrentAnnotations();

    if (dist >= 12) {
      // Custom drag-box region
      const { nx, ny } = toNorm(e);
      const x = Math.min(startNx, nx);
      const y = Math.min(startNy, ny);
      const w = Math.max(0.02, Math.abs(nx - startNx));
      const h = Math.max(0.02, Math.abs(ny - startNy));
      const inside = findOverlappingElements(x, y, w, h).filter((el) => el.text);
      const insidePreview = inside.slice(0, 3).map((el) => shortText(el.text, 20)).join(' / ');
      const id = `a_${++annotCounter}`;
      list.push({
        id,
        mode: 'region',
        kind: '框选区域',
        label: insidePreview ? `框选：${shortText(insidePreview, 18)}` : `框选区域 (${pct(x)},${pct(y)})`,
        text: insidePreview,
        x,
        y,
        w,
        h,
        note: '',
      });
      syncEditDrawer();
      renderOverlayAnnotations();
      focusAnnotationInput(id);
    } else {
      // Click-to-pick underlying PPT element (or drop a small point box if empty background)
      const hit = findElementAt(startNx, startNy);
      if (hit) {
        const existing = list.find(
          (a) =>
            a.mode === 'element' &&
            Math.abs(a.x - hit.x) < 0.002 &&
            Math.abs(a.y - hit.y) < 0.002 &&
            Math.abs(a.w - hit.w) < 0.002
        );
        if (existing) {
          focusAnnotationInput(existing.id);
          return;
        }
        const id = `a_${++annotCounter}`;
        list.push({
          id,
          mode: 'element',
          kind: hit.kind,
          label: hit.text ? `${hit.kind}：${shortText(hit.text, 16)}` : `${hit.kind}：${hit.name}`,
          text: hit.text || hit.name,
          x: hit.x,
          y: hit.y,
          w: hit.w,
          h: hit.h,
          note: '',
        });
        syncEditDrawer();
        renderOverlayAnnotations();
        focusAnnotationInput(id);
      } else {
        const w = 0.08;
        const h = 0.08;
        const x = Math.min(1 - w, Math.max(0, startNx - w / 2));
        const y = Math.min(1 - h, Math.max(0, startNy - h / 2));
        const id = `a_${++annotCounter}`;
        list.push({
          id,
          mode: 'region',
          kind: '标记位置',
          label: `位置 (${pct(startNx)}, ${pct(startNy)})`,
          text: '',
          x,
          y,
          w,
          h,
          note: '',
        });
        syncEditDrawer();
        renderOverlayAnnotations();
        focusAnnotationInput(id);
      }
    }
  };

  window.addEventListener('mouseup', handleMouseUp, { passive: true });
  // Cleanup listener when overlay is removed on slide switch
  const observer = new MutationObserver(() => {
    if (!document.body.contains(overlay)) {
      window.removeEventListener('mouseup', handleMouseUp);
      observer.disconnect();
    }
  });
  observer.observe(stageWrap, { childList: true });
}

async function handleSendEditRequest() {
  if (!activeDeck || !canSendMessage) return;
  const k = slideKey();
  const annots = getCurrentAnnotations();
  const overall = (overallNoteBySlide.get(k) || '').trim();
  if (annots.length === 0 && !overall) {
    showToast('请先在页面上标记元素，或输入修改说明');
    return;
  }

  const meta = activeDeck.slides[currentSlide - 1];
  const lines: string[] = [
    `请帮我修改 PPT：\`${activeDeck.path}\` 的 **第 ${currentSlide} 页**（标题：“${meta?.title || `第 ${currentSlide} 页`}”）：`,
  ];

  if (annots.length > 0) {
    lines.push('');
    lines.push('**标记位置与具体修改要求：**');
    annots.forEach((a, idx) => {
      const pos = `区域 x=${pct(a.x)}~${pct(a.x + a.w)}, y=${pct(a.y)}~${pct(a.y + a.h)}`;
      const contentDesc = a.text ? `，原内容：“${a.text}”` : '';
      const req = a.note.trim() ? a.note.trim() : '请优化此处的排版或文案';
      lines.push(`${idx + 1}. 【${a.kind}｜${pos}${contentDesc}】→ ${req}`);
    });
  }

  if (overall) {
    lines.push('');
    lines.push(`**整页修改说明：** ${overall}`);
  }

  lines.push('');
  lines.push('修改完成后请同步导出同名 PDF 并刷新右侧 PPT 预览。');

  btnSendEdit.disabled = true;
  try {
    await app.sendMessage({
      role: 'user',
      content: [{ type: 'text', text: lines.join('\n') }],
    });
    // Clear sent annotations for this slide & exit edit mode
    annotationsBySlide.set(k, []);
    overallNoteBySlide.delete(k);
    setEditMode(false);
    showToast('已将修改标注与说明发送给 AI');
  } catch (err) {
    showToast(`发送失败：${err instanceof Error ? err.message : String(err)}`);
    updateSendButtonState();
  }
}

// ---------------------------------------------------------------------------
// Filmstrip & Slide Loading
// ---------------------------------------------------------------------------
function deckVersionTag(deck: Pick<DeckInfo, 'path' | 'mtimeMs' | 'size'>): string {
  return `${deck.path}@${Math.floor(deck.mtimeMs)}:${deck.size}`;
}

function slideImgKey(deck: Pick<DeckInfo, 'path' | 'mtimeMs' | 'size'>, slideNum: number): string {
  return `${deckVersionTag(deck)}#${slideNum}`;
}

function evictDeckCaches(filePath: string, keepVersionTag?: string) {
  for (const k of Array.from(slideImageCache.keys())) {
    if (k.startsWith(`${filePath}@`) && (!keepVersionTag || !k.startsWith(`${keepVersionTag}#`))) {
      slideImageCache.delete(k);
    }
  }
  for (const k of Array.from(thumbCache.keys())) {
    if (k.startsWith(`${filePath}@`) && (!keepVersionTag || !k.startsWith(`${keepVersionTag}#`))) {
      thumbCache.delete(k);
    }
  }
}

function evictSlideCaches(filePath: string, slideNums: number[]) {
  if (!slideNums.length) return;
  const suffixSet = new Set(slideNums.map((n) => `#${n}`));
  for (const k of Array.from(slideImageCache.keys())) {
    if (k.startsWith(`${filePath}@`)) {
      const hashIdx = k.lastIndexOf('#');
      if (hashIdx >= 0 && suffixSet.has(k.slice(hashIdx))) {
        slideImageCache.delete(k);
      }
    }
  }
  for (const k of Array.from(thumbCache.keys())) {
    if (k.startsWith(`${filePath}@`)) {
      const hashIdx = k.lastIndexOf('#');
      if (hashIdx >= 0 && suffixSet.has(k.slice(hashIdx))) {
        thumbCache.delete(k);
      }
    }
  }
}

function renderFilmstripShell() {
  filmstrip.innerHTML = '';
  if (!activeDeck) return;
  for (let i = 1; i <= activeDeck.totalSlides; i++) {
    const item = document.createElement('button');
    item.type = 'button';
    const isChanged = changedSlideSet.has(i);
    item.className = 'thumb-item' + (i === currentSlide ? ' active' : '') + (isChanged ? ' changed' : '');
    item.dataset.slide = String(i);
    const baseTitle = activeDeck.slides[i - 1]?.title || `第 ${i} 页`;
    item.title = isChanged ? `${baseTitle}（本轮已更新）` : baseTitle;

    const cachedThumb = thumbCache.get(slideImgKey(activeDeck, i));
    if (cachedThumb) {
      item.innerHTML = `<img src="${cachedThumb}" alt="Slide ${i}" /><span class="thumb-num">${i}</span>`;
    } else {
      item.innerHTML = `<span class="thumb-placeholder">P${i}</span><span class="thumb-num">${i}</span>`;
    }
    item.addEventListener('click', () => {
      void goToSlide(i);
    });
    filmstrip.appendChild(item);
  }
}

function highlightActiveThumb() {
  const items = filmstrip.querySelectorAll('.thumb-item');
  items.forEach((el) => {
    const s = Number((el as HTMLElement).dataset.slide);
    const isAct = s === currentSlide;
    el.classList.toggle('active', isAct);
    if (isAct) {
      el.scrollIntoView({ behavior: 'smooth', block: 'nearest', inline: 'center' });
    }
  });
}

function updateFilmstripChangedMarks(pages: number[]) {
  changedSlideSet = new Set(pages);
  filmstrip.querySelectorAll('.thumb-item').forEach((el) => {
    const s = Number((el as HTMLElement).dataset.slide);
    el.classList.toggle('changed', changedSlideSet.has(s));
  });
}

async function fetchThumbnailsInBatches(deck: DeckInfo, token: number) {
  const batchSize = 10;
  for (let start = 1; start <= deck.totalSlides; start += batchSize) {
    if (token !== activeLoadToken) return;
    let needsFetch = false;
    for (let s = start; s < Math.min(start + batchSize, deck.totalSlides + 1); s++) {
      if (!thumbCache.has(slideImgKey(deck, s))) {
        needsFetch = true;
        break;
      }
    }
    if (!needsFetch) continue;
    try {
      const res = await callServerToolQueued(
        {
          name: 'pptx_get_thumbs',
          arguments: { path: deck.path, start, count: batchSize },
        },
        { priority: 3, shouldSkip: () => token !== activeLoadToken }
      );
      if (token !== activeLoadToken) return;
      const sc = res.structuredContent as { thumbs?: Array<{ slide: number; dataUrl: string }> } | undefined;
      for (const th of sc?.thumbs || []) {
        thumbCache.set(slideImgKey(deck, th.slide), th.dataUrl);
        const btn = filmstrip.querySelector(`.thumb-item[data-slide="${th.slide}"]`);
        if (btn) {
          btn.innerHTML = `<img src="${th.dataUrl}" alt="Slide ${th.slide}" /><span class="thumb-num">${th.slide}</span>`;
        }
      }
    } catch {
      // ignore thumbnail batch failure
    }
  }
}

async function fetchSlideImage(
  deck: DeckInfo,
  slideNum: number,
  priority = 10,
  shouldSkip?: () => boolean
): Promise<string> {
  const key = slideImgKey(deck, slideNum);
  const existing = slideImageCache.get(key);
  if (existing) return existing;
  const pending = inFlightSlideFetches.get(key);
  if (pending) {
    try {
      return await pending;
    } catch (err) {
      if (!(err instanceof DOMException && err.name === 'AbortError') || shouldSkip?.()) {
        throw err;
      }
    }
  }

  const p = callServerToolQueued(
    {
      name: 'pptx_get_slide',
      arguments: { path: deck.path, slide: slideNum },
    },
    { priority, shouldSkip }
  )
    .then((res) => {
      const sc = res.structuredContent as { dataUrl?: string } | undefined;
      if (!sc?.dataUrl) throw new Error('未能获取到幻灯片渲染图片');
      slideImageCache.set(key, sc.dataUrl);
      return sc.dataUrl;
    })
    .finally(() => {
      if (inFlightSlideFetches.get(key) === p) {
        inFlightSlideFetches.delete(key);
      }
    });

  inFlightSlideFetches.set(key, p);
  return p;
}

let isDeckLoading = false;
let isCheckingWatch = false;
let seenPreviewSeq = 0;
let previewCmdInitialized = false;

async function goToSlide(slideNum: number, silent = false) {
  if (!activeDeck) return;
  const deck = activeDeck;
  const prevSlide = currentSlide;
  const target = Math.min(Math.max(1, slideNum), deck.totalSlides);
  if (target !== prevSlide && (zoomMode !== 'fit' || panX !== 0 || panY !== 0)) {
    resetViewportToFit(false);
  }
  currentSlide = target;
  focusedAnnotId = null;
  const token = activeLoadToken;

  const meta = deck.slides[target - 1] || { index: target, title: `第 ${target} 页`, notes: '' };
  pagePill.textContent = `${target} / ${deck.totalSlides}`;
  slideTitleLabel.textContent = meta.title;
  notesText.textContent = meta.notes ? meta.notes : '（当前页无演讲备注）';
  updateNavButtons();
  highlightActiveThumb();
  historyPanel?.onSlideChanged();
  if (editMode) syncEditDrawer();

  const cachedUrl = slideImageCache.get(slideImgKey(deck, target));
  if (!cachedUrl && !silent) {
    renderLoadingState(`正在加载第 ${target} 页…`);
  }

  try {
    const dataUrl = await fetchSlideImage(
      deck,
      target,
      10,
      () => token !== activeLoadToken || currentSlide !== target
    );
    if (token !== activeLoadToken || currentSlide !== target) return;
    stageWrap.innerHTML = `
      <div class="slide-frame ${zoomMode === 'fit' ? 'fit' : ''}">
        <img src="${dataUrl}" alt="Slide ${target}" />
        <div class="annot-overlay">
          <div class="annot-hover-box"><div class="annot-hover-tip"></div></div>
          <div class="annot-draft-box"></div>
        </div>
      </div>
    `;
    const overlay = stageWrap.querySelector('.annot-overlay') as HTMLDivElement | null;
    if (overlay) {
      attachOverlayInteractions(overlay);
      renderOverlayAnnotations();
    }
    applyZoomToFrame();
    if (flashNextSlide) {
      flashNextSlide = false;
      const frame = stageWrap.querySelector('.slide-frame') as HTMLElement | null;
      if (frame) {
        frame.classList.remove('stage-flash');
        void frame.offsetWidth;
        frame.classList.add('stage-flash');
      }
    }

    if (target < deck.totalSlides && !slideImageCache.has(slideImgKey(deck, target + 1))) {
      void fetchSlideImage(
        deck,
        target + 1,
        4,
        () => token !== activeLoadToken || currentSlide !== target
      ).catch(() => {});
    }
  } catch (err) {
    if (token !== activeLoadToken || currentSlide !== target) return;
    if (err instanceof DOMException && err.name === 'AbortError') return;
    renderErrorState(`加载第 ${target} 页失败：${err instanceof Error ? err.message : String(err)}`);
  }
}

interface LoadDeckOptions {
  force?: boolean;
  targetSlide?: number | null;
  silent?: boolean;
}

async function loadDeck(
  filePath: string,
  initialSlide: number | null = null,
  forceOrOpts: boolean | LoadDeckOptions = false,
  silentLegacy = false
) {
  const opts: LoadDeckOptions =
    typeof forceOrOpts === 'boolean'
      ? { force: forceOrOpts, silent: silentLegacy }
      : { ...(forceOrOpts || {}) };
  const force = Boolean(opts.force);
  const targetSlide =
    typeof opts.targetSlide === 'number' && Number.isInteger(opts.targetSlide) && opts.targetSlide >= 1
      ? opts.targetSlide
      : null;
  const silent = Boolean(opts.silent);

  const token = ++activeLoadToken;
  const prevPath = activeDeck?.path || null;
  const prevTag = activeDeck ? deckVersionTag(activeDeck) : null;
  const prevSlide = currentSlide;

  isDeckLoading = true;
  if (force) {
    evictDeckCaches(filePath);
  } else if (targetSlide !== null) {
    evictSlideCaches(filePath, [targetSlide]);
  }

  if (!silent) {
    const loadingMsg =
      targetSlide !== null
        ? `正在单独刷新第 ${targetSlide} 页…`
        : force
          ? '正在多核并行全量重渲全部幻灯片…'
          : prevPath === filePath
            ? '正在检测变更页并并行增量渲染…'
            : '正在解析并多核并行渲染 PPT（大文件首次约需 10–30 秒，后续支持秒级增量更新）…';
    renderLoadingState(loadingMsg);
    pagePill.textContent = '加载中';
    slideTitleLabel.textContent = filePath.split('/').pop() || '';
    updateNavButtons();
  }

  try {
    let res: Awaited<ReturnType<typeof app.callServerTool>> | null = null;
    let lastErr: unknown = null;
    for (let attempt = 0; attempt < 3; attempt++) {
      try {
        const loadArgs: Record<string, unknown> = {
          path: filePath,
          force: attempt === 0 ? force : false,
        };
        if (attempt === 0 && targetSlide !== null) {
          loadArgs.targetSlide = targetSlide;
        }
        res = await callServerToolQueued(
          {
            name: 'pptx_load_deck',
            arguments: loadArgs,
          },
          { priority: 10, shouldSkip: () => token !== activeLoadToken }
        );
        if (token !== activeLoadToken) return;
        if (!res.isError && (res.structuredContent as DeckInfo | undefined)?.totalSlides) {
          break;
        }
      } catch (err) {
        if (token !== activeLoadToken) return;
        if (err instanceof DOMException && err.name === 'AbortError') return;
        lastErr = err;
        const msg = err instanceof Error ? err.message : String(err);
        if (!/timed?\s*out/i.test(msg) || attempt === 2) {
          throw err;
        }
      }
      if (attempt < 2) {
        if (!silent) {
          renderLoadingState(`文件较大，后台仍在渲染中，正在自动重试 (${attempt + 1}/2)…`);
        }
        await new Promise((r) => setTimeout(r, 4000));
        if (token !== activeLoadToken) return;
      }
    }

    if (!res) {
      throw lastErr instanceof Error ? lastErr : new Error('PPT 解析失败');
    }

    if (res.isError) {
      const firstText = res.content?.find((c) => c.type === 'text');
      const errMsg = firstText && 'text' in firstText ? String(firstText.text) : '服务端渲染返回错误';
      throw new Error(errMsg);
    }

    const sc = res.structuredContent as DeckInfo | undefined;
    if (!sc || !sc.totalSlides) {
      throw new Error('PPT 解析返回为空，请检查文件是否有效。');
    }

    const newTag = deckVersionTag(sc);
    const isNewVersionOrDeck = !sc.cached || prevPath !== sc.path || prevTag !== newTag;
    const changedSlides = Array.isArray(sc.changedSlides) ? sc.changedSlides : [];

    // Evict stale versions OR any slide specifically re-rendered in-place under same mtime/size
    if (force || sc.renderMode === 'full' || sc.renderMode === 'full-parallel' || sc.renderMode === 'hd-upgrade') {
      if (!sc.cached) evictDeckCaches(sc.path);
    } else {
      evictDeckCaches(sc.path, newTag);
      if (!sc.cached) {
        const forceEvict = new Set<number>(changedSlides);
        if (targetSlide !== null) forceEvict.add(targetSlide);
        evictSlideCaches(sc.path, Array.from(forceEvict));
      }
    }

    if (isNewVersionOrDeck || changedSlideSet.size === 0) {
      changedSlideSet = new Set(changedSlides);
    }

    // Decide target slide:
    // 1. Explicit requested slide always wins
    // 2. Otherwise if file updated/changed, auto-jump to first changed slide (or deletion point)
    // 3. Otherwise stay on current slide if same file, or slide 1
    let chosenTarget: number;
    if (initialSlide !== null && Number.isFinite(initialSlide)) {
      chosenTarget = initialSlide;
    } else if (isNewVersionOrDeck && sc.autoJumpSlide && sc.autoJumpSlide >= 1) {
      chosenTarget = sc.autoJumpSlide;
    } else if (isNewVersionOrDeck && changedSlides.length > 0) {
      chosenTarget = changedSlides[0];
    } else if (prevPath === sc.path) {
      chosenTarget = prevSlide;
    } else {
      chosenTarget = 1;
    }
    const safeSlide = Math.min(Math.max(1, chosenTarget), sc.totalSlides);
    if (prevPath !== sc.path) {
      resetViewportToFit(false);
    }

    activeDeck = sc;
    if (!files.some((f) => f.path === sc.path)) {
      files = [
        { path: sc.path, name: sc.name, dir: sc.dir, size: sc.size, mtimeMs: sc.mtimeMs },
        ...files,
      ];
    }
    renderFileOptions(sc.path);
    renderFilmstripShell();

    const changedDesc =
      changedSlides.length > 0
        ? changedSlides.slice(0, 4).join('、') + (changedSlides.length > 4 ? ` 等 ${changedSlides.length} 页` : '')
        : '';
    const secStr = typeof sc.renderMs === 'number' && sc.renderMs > 0 ? `${(sc.renderMs / 1000).toFixed(2)}s` : '';
    const workerTag = sc.workersUsed && sc.workersUsed > 1 ? ` · ${sc.workersUsed}进程并行` : '';

    if (silent) {
      if (changedDesc) {
        const modeLabel = sc.renderMode === 'incremental' ? '增量刷新' : sc.renderMode === 'reused' ? '秒级复用' : '重渲完成';
        showToast(`检测到第 ${changedDesc} 页修改（${modeLabel}${secStr ? ` ${secStr}` : ''}${workerTag}），已跳转第 ${safeSlide} 页`);
      } else {
        showToast(`检测到文件已更新，已刷新（共 ${sc.totalSlides} 页）`);
      }
    } else if (sc.renderMode === 'single-slide') {
      showToast(`第 ${safeSlide} 页超清刷新完成（${secStr || '0.00s'}）`);
    } else if (sc.renderMode === 'hd-upgrade') {
      showToast(`已升级为 Retina 超清画质（${sc.totalSlides} 页，${secStr || '0.00s'}）`);
    } else if (force || sc.renderMode === 'full-parallel') {
      showToast(`全部 ${sc.totalSlides} 页渲染完成${secStr ? `（${secStr}${workerTag}）` : ''}`);
    } else if (!sc.cached && secStr) {
      if (sc.renderMode === 'incremental' && changedDesc) {
        showToast(`第 ${changedDesc} 页增量渲染完成（${secStr}${workerTag}），已跳转第 ${safeSlide} 页`);
      } else if (sc.renderMode === 'reused') {
        showToast(`页面快速复用完成（${secStr}），已跳转第 ${safeSlide} 页`);
      } else {
        showToast(`渲染完成，共 ${sc.totalSlides} 页（${secStr}${workerTag}）`);
      }
    }

    await goToSlide(safeSlide, silent);
    void fetchThumbnailsInBatches(sc, token);
    void historyPanel?.refreshFromBackend(sc);
  } catch (err) {
    if (token !== activeLoadToken) return;
    if (err instanceof DOMException && err.name === 'AbortError') return;
    if (!silent) {
      renderErrorState(`无法预览此 PPT：${err instanceof Error ? err.message : String(err)}`);
    }
  } finally {
    if (token === activeLoadToken) {
      isDeckLoading = false;
    }
  }
}

interface PreviewCommand {
  seq?: number;
  path?: string;
  slide?: number | null;
  ts?: number;
}

async function checkActiveFileChanged() {
  if (!activeDeck || isDeckLoading || isCheckingWatch) return;
  if (inFlightToolCalls >= 2 || toolCallQueue.length > 0) return;
  if (document.visibilityState === 'hidden') return;
  const deck = activeDeck;
  isCheckingWatch = true;
  try {
    const res = await callServerToolQueued(
      {
        name: 'pptx_list_files',
        arguments: { dir: deck.dir },
      },
      { priority: 1 }
    );
    const sc = res.structuredContent as
      | { files?: PptxFileItem[]; lastFile?: string | null; previewCommand?: PreviewCommand | null }
      | undefined;
    if (!activeDeck || activeDeck.path !== deck.path) return;

    if (Array.isArray(sc?.files) && sc.files.length > 0) {
      const prevSig = files.map((f) => f.path).join('\n');
      const nextSig = sc.files.map((f) => f.path).join('\n');
      if (prevSig !== nextSig) {
        files = sc.files;
        renderFileOptions(activeDeck.path);
      }
    }

    const cmd = sc?.previewCommand;
    if (!previewCmdInitialized) {
      seenPreviewSeq = Math.max(seenPreviewSeq, Number(cmd?.seq || 0));
      previewCmdInitialized = true;
    } else if (cmd && typeof cmd.seq === 'number' && cmd.seq > seenPreviewSeq && cmd.path) {
      seenPreviewSeq = cmd.seq;
      if (cmd.path !== deck.path) {
        showToast(`已切换预览文件：${cmd.path.split('/').pop() || cmd.path}`);
        await loadDeck(cmd.path, typeof cmd.slide === 'number' ? cmd.slide : null, false, true);
        return;
      }
      if (typeof cmd.slide === 'number' && cmd.slide >= 1 && cmd.slide !== currentSlide) {
        await loadDeck(deck.path, cmd.slide, false, true);
        return;
      }
    }

    const latest = sc?.files?.find((f) => f.path === deck.path);
    if (!latest) {
      const fallbackInDir =
        sc?.lastFile && sc.files?.some((f) => f.path === sc.lastFile && f.dir === deck.dir)
          ? sc.lastFile
          : null;
      if (fallbackInDir && fallbackInDir !== deck.path) {
        showToast(`原文件已更名或移除，已自动切换至：${fallbackInDir.split('/').pop()}`);
        await loadDeck(fallbackInDir, 1, false, true);
      }
      return;
    }
    if (
      Math.floor(latest.mtimeMs) !== Math.floor(activeDeck.mtimeMs) ||
      latest.size !== activeDeck.size
    ) {
      // Short settle delay so in-progress writes finish cleanly
      await new Promise((r) => setTimeout(r, 250));
      if (!activeDeck || activeDeck.path !== deck.path || isDeckLoading) return;
      await loadDeck(deck.path, null, false, true);
    }
  } catch {
    // ignore transient poll errors
  } finally {
    isCheckingWatch = false;
  }
}

function startLiveFileWatcher() {
  window.setInterval(() => {
    void checkActiveFileChanged();
  }, 2000);
  window.addEventListener('focus', () => {
    void checkActiveFileChanged();
  });
  document.addEventListener('visibilitychange', () => {
    if (document.visibilityState === 'visible') {
      void checkActiveFileChanged();
    }
  });
}

async function handleOpenPathInput() {
  const raw = pathInput.value.trim();
  if (!raw) return;
  if (/\.(pptx|ppt)$/i.test(raw)) {
    pathBar.classList.remove('open');
    await loadDeck(raw, null, false);
  } else {
    try {
      const res = await callServerToolQueued(
        {
          name: 'pptx_list_files',
          arguments: { dir: raw },
        },
        { priority: 10 }
      );
      const sc = res.structuredContent as { files?: PptxFileItem[] } | undefined;
      files = sc?.files || [];
      renderFileOptions(files[0]?.path || null);
      pathBar.classList.remove('open');
      if (files.length > 0) {
        showToast(`在目录中发现 ${files.length} 个 PPT 文件`);
        await loadDeck(files[0].path, null, false);
      } else {
        showToast('该目录下未找到 .pptx 文件');
      }
    } catch (err) {
      showToast(`扫描目录失败：${err instanceof Error ? err.message : String(err)}`);
    }
  }
}

// ---------------------------------------------------------------------------
// Wire UI Events
// ---------------------------------------------------------------------------
fileSelect.addEventListener('change', () => {
  const val = fileSelect.value;
  if (val) void loadDeck(val, null, false);
});

btnPathToggle.addEventListener('click', () => {
  pathBar.classList.toggle('open');
  if (pathBar.classList.contains('open')) {
    pathInput.value = activeDeck?.path || '';
    pathInput.focus();
    pathInput.select();
  }
});

btnPathOpen.addEventListener('click', () => void handleOpenPathInput());
pathInput.addEventListener('keydown', (e) => {
  if (e.key === 'Enter') void handleOpenPathInput();
});

btnRefreshSlide.addEventListener('click', async () => {
  if (!activeDeck || isDeckLoading) return;
  const deck = activeDeck;
  const slideTarget = currentSlide;
  btnRefreshSlide.classList.add('is-spinning');
  btnRefreshSlide.disabled = true;
  btnRefreshAll.disabled = true;
  try {
    await loadDeck(deck.path, slideTarget, { targetSlide: slideTarget });
  } finally {
    btnRefreshSlide.classList.remove('is-spinning');
    updateNavButtons();
  }
});

btnRefreshAll.addEventListener('click', async () => {
  if (!activeDeck || isDeckLoading) return;
  const deck = activeDeck;
  const slideKeep = currentSlide;
  btnRefreshAll.classList.add('is-spinning');
  btnRefreshSlide.disabled = true;
  btnRefreshAll.disabled = true;
  try {
    await loadDeck(deck.path, slideKeep, { force: true });
  } finally {
    btnRefreshAll.classList.remove('is-spinning');
    updateNavButtons();
  }
});

btnExportPdf.addEventListener('click', async () => {
  if (!activeDeck) return;
  btnExportPdf.disabled = true;
  try {
    const res = await callServerToolQueued(
      {
        name: 'pptx_export_pdf',
        arguments: { path: activeDeck.path },
      },
      { priority: 10 }
    );
    const sc = res.structuredContent as { pdfPath?: string; pdfUri?: string } | undefined;
    if (sc?.pdfUri) {
      try {
        await app.request(
          {
            method: 'com.google.antigravity/toggle-aux-pane',
            params: { tabType: 'fileView', uri: sc.pdfUri },
          },
          z.object({ isError: z.boolean().optional() }).passthrough()
        );
        showToast('已导出 PDF 并在侧边栏打开');
      } catch {
        showToast(`已导出 PDF：${sc.pdfPath}`);
      }
    }
  } catch (err) {
    showToast(`导出失败：${err instanceof Error ? err.message : String(err)}`);
  } finally {
    btnExportPdf.disabled = false;
  }
});

btnRevealFolder.addEventListener('click', async () => {
  if (!activeDeck) return;
  btnRevealFolder.disabled = true;
  try {
    const res = await callServerToolQueued(
      {
        name: 'pptx_reveal_in_folder',
        arguments: { path: activeDeck.path },
      },
      { priority: 10 }
    );
    if (res.isError) {
      const firstText = res.content?.find((c) => c.type === 'text');
      const msg = firstText && 'text' in firstText ? String(firstText.text) : '打开失败';
      showToast(`打开文件夹失败：${msg}`);
      return;
    }
    const sc = res.structuredContent as { dirPath?: string; targetPath?: string } | undefined;
    showToast(sc?.dirPath ? `已在文件夹中打开：${sc.dirPath}` : '已在文件夹中打开');
  } catch (err) {
    showToast(`打开文件夹失败：${err instanceof Error ? err.message : String(err)}`);
  } finally {
    btnRevealFolder.disabled = !activeDeck;
  }
});

btnAskAi.addEventListener('click', () => {
  if (!activeDeck || !canSendMessage) return;
  setEditMode(!editMode);
  if (editMode) {
    editOverallInput.focus();
  }
});

btnEditBannerClose.addEventListener('click', () => setEditMode(false));
btnCancelEdit.addEventListener('click', () => setEditMode(false));

btnClearAnnots.addEventListener('click', () => {
  const k = slideKey();
  if (!k) return;
  annotationsBySlide.set(k, []);
  overallNoteBySlide.delete(k);
  focusedAnnotId = null;
  syncEditDrawer();
  renderOverlayAnnotations();
});

btnSendEdit.addEventListener('click', () => void handleSendEditRequest());

editOverallInput.addEventListener('input', () => {
  const k = slideKey();
  if (k) overallNoteBySlide.set(k, editOverallInput.value);
  updateSendButtonState();
});

editOverallInput.addEventListener('keydown', (e) => {
  if ((e.metaKey || e.ctrlKey) && e.key === 'Enter') {
    e.preventDefault();
    void handleSendEditRequest();
  }
});

btnPrev.addEventListener('click', () => void goToSlide(currentSlide - 1));
btnNext.addEventListener('click', () => void goToSlide(currentSlide + 1));

btnZoomOut.addEventListener('click', () => {
  const cur = getEffectiveZoomRatio();
  zoomAtPoint(Math.max(ZOOM_MIN, Math.round((cur - 0.15) * 100) / 100));
});

btnZoomIn.addEventListener('click', () => {
  const cur = getEffectiveZoomRatio();
  zoomAtPoint(Math.min(ZOOM_MAX, Math.round((cur + 0.15) * 100) / 100));
});

btnZoomFit.addEventListener('click', () => {
  resetViewportToFit(true);
});

// Focus stage on click & handle Space+Drag panning (capture phase so Space+drag works even over annotation pins)
stageWrap.addEventListener(
  'mousedown',
  (e) => {
    if (!isEditableTarget(e.target)) {
      stageWrap.focus({ preventScroll: true });
    }
    if (!activeDeck) return;
    if (spacePressed && e.button === 0) {
      e.preventDefault();
      e.stopPropagation();
      isPanning = true;
      panStartX = e.clientX;
      panStartY = e.clientY;
      panOriginX = panX;
      panOriginY = panY;
      stageWrap.classList.add('panning');
    }
  },
  true
);

window.addEventListener('mousemove', (e) => {
  if (!isPanning) return;
  panX = panOriginX + (e.clientX - panStartX);
  panY = panOriginY + (e.clientY - panStartY);
  applyPanTransformOnly();
});

window.addEventListener('mouseup', () => {
  if (!isPanning) return;
  isPanning = false;
  stageWrap.classList.remove('panning');
});

// Hold Ctrl / Win(Cmd) + Mouse Wheel over preview stage to zoom smoothly at cursor
stageWrap.addEventListener(
  'wheel',
  (e) => {
    if (!activeDeck || !(e.ctrlKey || e.metaKey)) return;
    e.preventDefault();
    stageWrap.focus({ preventScroll: true });
    const raw =
      e.deltaMode === 1
        ? e.deltaY * 32
        : e.deltaMode === 2
          ? e.deltaY * 320
          : e.deltaY;
    if (raw === 0) return;
    const clampedDelta = Math.max(-120, Math.min(120, raw));
    const cur = getEffectiveZoomRatio();
    const factor = Math.exp(-clampedDelta * 0.0018);
    let next = Math.min(ZOOM_MAX, Math.max(ZOOM_MIN, cur * factor));
    if (Math.abs(next - cur) < 0.005) {
      next = Math.min(ZOOM_MAX, Math.max(ZOOM_MIN, cur + (clampedDelta < 0 ? 0.02 : -0.02)));
    }
    zoomAtPoint(next, e.clientX, e.clientY);
  },
  { passive: false }
);

btnNotesToggle.addEventListener('click', () => {
  showNotes = !showNotes;
  notesDrawer.classList.toggle('open', showNotes);
  btnNotesToggle.classList.toggle('active', showNotes);
});

btnStripToggle.addEventListener('click', () => {
  showFilmstrip = !showFilmstrip;
  filmstrip.classList.toggle('hidden', !showFilmstrip);
  btnStripToggle.classList.toggle('active', showFilmstrip);
});

// Translate vertical mouse wheel over the filmstrip into smooth horizontal scrolling
filmstrip.addEventListener(
  'wheel',
  (e) => {
    const lineFactor = e.deltaMode === 1 ? 28 : e.deltaMode === 2 ? filmstrip.clientWidth : 1;
    const dx = e.deltaX * lineFactor;
    const dy = e.deltaY * lineFactor;
    if (dy !== 0 && Math.abs(dy) >= Math.abs(dx)) {
      e.preventDefault();
      filmstrip.scrollLeft += dy;
    }
  },
  { passive: false }
);

// Keyboard shortcuts (paused only while typing inside editable fields)
window.addEventListener('keydown', (e) => {
  if (e.key === 'Escape' && editMode) {
    setEditMode(false);
    return;
  }
  if (isEditableTarget(document.activeElement) || isEditableTarget(e.target)) return;
  if (!activeDeck) return;

  if (e.code === 'Space' || e.key === ' ') {
    e.preventDefault();
    if (!spacePressed) {
      spacePressed = true;
      stageWrap.classList.add('pan-ready');
      if (document.activeElement instanceof HTMLButtonElement) {
        document.activeElement.blur();
      }
    }
    return;
  }

  if (e.key === 'ArrowRight' || e.key === 'PageDown') {
    e.preventDefault();
    void goToSlide(currentSlide + 1);
  } else if (e.key === 'ArrowLeft' || e.key === 'PageUp') {
    e.preventDefault();
    void goToSlide(currentSlide - 1);
  } else if (e.key === 'Home') {
    e.preventDefault();
    void goToSlide(1);
  } else if (e.key === 'End') {
    e.preventDefault();
    void goToSlide(activeDeck.totalSlides);
  } else if (e.key === '=' || e.key === '+') {
    e.preventDefault();
    btnZoomIn.click();
  } else if (e.key === '-') {
    e.preventDefault();
    btnZoomOut.click();
  } else if (e.key === '0') {
    e.preventDefault();
    btnZoomFit.click();
  } else if (e.key === 'h' || e.key === 'H') {
    historyPanel?.toggleVisibility();
  }
});

window.addEventListener('keyup', (e) => {
  if (e.code === 'Space' || e.key === ' ') {
    endSpacePanMode();
  }
});

window.addEventListener('blur', () => {
  endSpacePanMode();
});

// ---------------------------------------------------------------------------
// MCP Apps SDK Lifecycle (Register handlers BEFORE connect!)
// ---------------------------------------------------------------------------
app.ontoolinput = () => {
  renderLoadingState('正在扫描工作区 PPT 文件…');
};

app.ontoolresult = (result) => {
  const sc = result.structuredContent as
    | {
        selectedFile?: string | null;
        requestedSlide?: number | null;
        previewSeq?: number;
        previewCommand?: PreviewCommand | null;
        files?: PptxFileItem[];
      }
    | undefined;
  const incomingSeq = Number(sc?.previewSeq || sc?.previewCommand?.seq || 0);
  if (incomingSeq > seenPreviewSeq) seenPreviewSeq = incomingSeq;
  previewCmdInitialized = true;
  files = sc?.files || [];
  const chosen = sc?.selectedFile || files[0]?.path || null;
  const slide = typeof sc?.requestedSlide === 'number' && sc.requestedSlide >= 1 ? sc.requestedSlide : null;
  renderFileOptions(chosen);

  if (chosen) {
    void loadDeck(chosen, slide, false);
  } else {
    renderEmptyState();
  }
};

app.onhostcontextchanged = (ctx) => {
  if (ctx.theme) applyDocumentTheme(ctx.theme);
  if (ctx.styles?.variables) applyHostStyleVariables(ctx.styles.variables);
};

async function init() {
  btnStripToggle.classList.add('active');
  historyPanel = createHistoryPanelController({
    callTool: (name, args) => callServerToolQueued({ name, arguments: args }, { priority: 9 }),
    onJumpToSlide: async (slideNum) => {
      flashNextSlide = true;
      await goToSlide(slideNum);
    },
    onHighlightPages: (pages) => updateFilmstripChangedMarks(pages),
    onShowToast: (msg) => showToast(msg),
    getCurrentSlide: () => currentSlide,
    getActiveDeckMeta: () =>
      activeDeck
        ? {
            path: activeDeck.path,
            totalSlides: activeDeck.totalSlides,
            mtimeMs: activeDeck.mtimeMs,
            size: activeDeck.size,
            changedSlides: activeDeck.changedSlides,
            slides: activeDeck.slides,
          }
        : null,
  });
  window.addEventListener('resize', () => historyPanel?.applyLayoutState());

  await app.connect();

  const ctx = app.getHostContext();
  if (ctx?.theme) applyDocumentTheme(ctx.theme);
  if (ctx?.styles?.variables) applyHostStyleVariables(ctx.styles.variables);

  const caps = app.getHostCapabilities() as Record<string, unknown> | undefined;
  canSendMessage = Boolean(caps && caps.message);
  btnAskAi.style.display = canSendMessage ? '' : 'none';
  startLiveFileWatcher();
}

void init();
