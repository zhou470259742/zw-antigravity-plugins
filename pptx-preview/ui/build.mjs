import fs from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import esbuild from 'esbuild';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const ROOT = path.resolve(__dirname, '..');

async function build() {
  const [css, jsResult] = await Promise.all([
    fs.readFile(path.join(__dirname, 'styles.css'), 'utf8'),
    esbuild.build({
      entryPoints: [path.join(__dirname, 'app.ts')],
      bundle: true,
      format: 'iife',
      platform: 'browser',
      target: ['es2020'],
      minify: true,
      write: false,
    }),
  ]);

  const jsCode = jsResult.outputFiles[0].text;
  const html = `<!doctype html>
<html lang="zh-CN">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>PPT 预览</title>
  <style>${css}</style>
</head>
<body>
  <div id="app">
    <div class="toolbar">
      <span class="brand-dot" title="PPT 预览">PPT</span>
      <select id="fileSelect" class="file-select" title="选择要预览的 PPT 文件"></select>
      <div class="toolbar-group">
        <button id="btnPathToggle" class="btn" type="button" title="输入本地 PPT 路径或目录">
          <svg class="btn-svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
            <path d="M4 20h16a2 2 0 0 0 2-2V8a2 2 0 0 0-2-2h-7.93a2 2 0 0 1-1.66-.9l-.82-1.2A2 2 0 0 0 7.93 3H4a2 2 0 0 0-2 2v13c0 1.1.9 2 2 2Z"/>
            <circle cx="15" cy="13" r="2.2"/>
            <path d="m17 15 1.8 1.8"/>
          </svg>
          <span class="btn-label">路径</span>
        </button>
        <button id="btnAskAi" class="btn primary" type="button" title="标注页面元素并输入修改要求发给 AI">
          <svg class="btn-svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
            <path d="M12 3l1.9 4.7L18.6 9.6l-4.7 1.9L12 16.2l-1.9-4.7L5.4 9.6l4.7-1.9Z"/>
            <path d="M19 15l.9 2.1L22 18l-2.1.9L19 21l-.9-2.1L16 18l2.1-.9Z"/>
          </svg>
          <span class="btn-label">AI改此页</span>
        </button>
      </div>
      <span class="toolbar-spacer"></span>
      <div class="toolbar-group toolbar-actions-right">
        <button id="btnRefreshSlide" class="btn" type="button" title="仅重新渲染当前这一页（单页极速刷新）">
          <svg class="btn-svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
            <path d="M21 12a9 9 0 1 1-2.64-6.36"/>
            <polyline points="21 3 21 9 15 9"/>
          </svg>
          <span class="btn-label">刷新本页</span>
        </button>
        <button id="btnRefreshAll" class="btn" type="button" title="多核并行完整重渲全部幻灯片">
          <svg class="btn-svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
            <path d="M3 12a9 9 0 0 1 15-6.7L21 8"/>
            <path d="M21 3v5h-5"/>
            <path d="M21 12a9 9 0 0 1-15 6.7L3 16"/>
            <path d="M8 16H3v5"/>
          </svg>
          <span class="btn-label">全部刷新</span>
        </button>
        <button id="btnExportPdf" class="btn" type="button" title="导出同名 PDF 并打开">
          <svg class="btn-svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
            <path d="M14.5 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V7.5L14.5 2z"/>
            <polyline points="14 2 14 8 20 8"/>
            <path d="M12 18v-6"/>
            <path d="m9.5 15.5 2.5 2.5 2.5-2.5"/>
          </svg>
          <span class="btn-label">导出PDF</span>
        </button>
        <button id="btnRevealFolder" class="btn" type="button" title="在系统文件夹中打开并选中当前 PPT">
          <svg class="btn-svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
            <path d="m6 14 1.5-2.9A2 2 0 0 1 9.24 10H20a2 2 0 0 1 1.94 2.5l-1.54 6a2 2 0 0 1-1.95 1.5H4a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h3.9a2 2 0 0 1 1.69.9l.81 1.2a2 2 0 0 0 1.67.9H18a2 2 0 0 1 2 2v2"/>
          </svg>
          <span class="btn-label">在文件夹中打开</span>
        </button>
        <button id="btnHistoryToggle" class="btn" type="button" title="显示/隐藏右侧修订历史面板 (H)">
          <svg class="btn-svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
            <path d="M3 12a9 9 0 1 0 3-6.7L3 8"/><path d="M3 3v5h5"/><path d="M12 7v5l3 2"/>
          </svg>
          <span class="btn-label">修订历史</span>
          <span id="btnHistoryBadge" class="btn-count-badge" style="display:none;">0</span>
        </button>
      </div>
    </div>

    <div id="pathBar" class="path-bar">
      <input id="pathInput" class="path-input" type="text" placeholder="输入 .pptx 文件绝对路径或目录路径，按回车打开…" />
      <button id="btnPathOpen" class="btn primary" type="button">
        <svg class="btn-svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
          <polyline points="9 18 15 12 9 6"/>
        </svg>
        <span class="btn-label">打开</span>
      </button>
    </div>

    <div id="editBanner" class="edit-banner">
      <span class="edit-banner-dot"></span>
      <span><strong>AI 改此页 · 标注模式</strong>：点击页面元素直接选中，或按住鼠标拖动框选区域，再在下方填写修改说明</span>
      <button id="btnEditBannerClose" class="btn btn-xs" type="button">
        <svg class="btn-svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
          <line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/>
        </svg>
        <span class="btn-label">退出标注</span>
      </button>
    </div>

    <div id="workspaceRow" class="workspace-row">
      <div class="stage-column">
        <div class="main-area">
          <button id="btnPrev" class="nav-fab nav-prev" type="button" title="上一页 (←)">‹</button>
          <div id="stageWrap" class="stage-wrap" tabindex="-1">
            <div class="center-state">
              <div class="spinner"></div>
              <div>正在初始化 PPT 预览器…</div>
            </div>
          </div>
          <button id="btnNext" class="nav-fab nav-next" type="button" title="下一页 (→)">›</button>
        </div>

        <div id="editDrawer" class="edit-drawer">
          <div class="edit-drawer-head">
            <div class="edit-drawer-title">
              <span class="edit-tag">AI 修改单</span>
              <span id="editPageContext" class="edit-page-ctx">第 1 页</span>
              <span id="editCountBadge" class="edit-count-badge">已标注 0 处</span>
            </div>
            <div class="toolbar-group">
              <button id="btnClearAnnots" class="btn btn-xs" type="button">
                <svg class="btn-svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
                  <polyline points="3 6 5 6 21 6"/><path d="M19 6l-1 14a2 2 0 0 1-2 2H8a2 2 0 0 1-2-2L5 6"/>
                </svg>
                <span class="btn-label">清空标记</span>
              </button>
              <button id="btnCancelEdit" class="btn btn-xs" type="button">
                <svg class="btn-svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
                  <line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/>
                </svg>
                <span class="btn-label">取消</span>
              </button>
              <button id="btnSendEdit" class="btn primary btn-xs" type="button" title="发送修改要求到对话 (⌘+Enter)">
                <svg class="btn-svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
                  <line x1="22" y1="2" x2="11" y2="13"/><polygon points="22 2 15 22 11 13 2 9 22 2"/>
                </svg>
                <span class="btn-label">发送给 AI 修改</span>
              </button>
            </div>
          </div>
          <div id="annotList" class="annot-list"></div>
          <div class="edit-overall-row">
            <textarea id="editOverallInput" class="edit-overall-input" rows="2" placeholder="输入对当前页的整体修改说明（可不标注元素直接写，例如：精简文案、放大标题、右侧加示意图…；按 ⌘+Enter / Ctrl+Enter 发送）"></textarea>
          </div>
        </div>

        <div class="control-strip">
          <div class="slide-meta-left">
            <span id="pagePill" class="page-pill">0 / 0</span>
            <span id="slideTitleLabel" class="slide-title-label"></span>
          </div>
          <div class="toolbar-group">
            <button id="btnZoomOut" class="btn btn-icon" type="button" title="缩小 (- 或 Ctrl/Win+滚轮)">−</button>
            <span id="zoomLabel" class="zoom-label">适应</span>
            <button id="btnZoomIn" class="btn btn-icon" type="button" title="放大 (+ 或 Ctrl/Win+滚轮)">+</button>
            <button id="btnZoomFit" class="btn" type="button" title="适应窗口 (0，切换页面自动适应)">
              <svg class="btn-svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
                <path d="M15 3h6v6M9 21H3v-6M21 3l-7 7M3 21l7-7"/>
              </svg>
              <span class="btn-label">适应</span>
            </button>
            <button id="btnNotesToggle" class="btn" type="button" title="查看演讲备注">
              <svg class="btn-svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
                <path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/><line x1="16" y1="13" x2="8" y2="13"/><line x1="16" y1="17" x2="8" y2="17"/>
              </svg>
              <span class="btn-label">备注</span>
            </button>
            <button id="btnStripToggle" class="btn" type="button" title="显示/隐藏缩略图">
              <svg class="btn-svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
                <rect x="3" y="4" width="7" height="7" rx="1"/><rect x="14" y="4" width="7" height="7" rx="1"/><rect x="3" y="14" width="7" height="7" rx="1"/><rect x="14" y="14" width="7" height="7" rx="1"/>
              </svg>
              <span class="btn-label">缩略图</span>
            </button>
          </div>
        </div>

        <div id="notesDrawer" class="notes-drawer">
          <div class="notes-header">演讲者备注 (Speaker Notes)</div>
          <div id="notesText" class="notes-text"></div>
        </div>

        <div id="filmstrip" class="filmstrip"></div>
      </div>

      <button id="historyCollapsedRail" class="history-collapsed-rail" type="button" title="展开右侧修订历史面板" style="display:none;">
        <svg class="rail-chevron" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
          <polyline points="15 18 9 12 15 6"/>
        </svg>
        <span class="rail-text">修订历史</span>
        <span id="historyRailBadge" class="rail-badge">0</span>
      </button>

      <aside id="historyPanel" class="history-panel mode-docked" aria-label="修订历史" style="display:none;">
        <div id="historyResizeHandle" class="history-resize-handle" title="向左/右拖动调整面板宽度"></div>
        <div id="historyHead" class="history-head" title="悬浮模式下可拖动位置，双击还原右侧靠边">
          <div class="history-title-wrap">
            <svg class="history-title-svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
              <path d="M3 12a9 9 0 1 0 3-6.7L3 8"/><path d="M3 3v5h5"/><path d="M12 7v5l3 2"/>
            </svg>
            <span class="history-title">修订历史</span>
            <span id="historyCountPill" class="history-count-pill">0 批</span>
          </div>
          <div class="history-head-actions">
            <button id="btnHistoryFloatPin" class="hist-icon-btn" type="button" title="切换为悬浮模式"></button>
            <button id="btnHistoryCollapse" class="hist-icon-btn" type="button" title="收缩至右侧边栏">
              <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
                <polyline points="13 17 18 12 13 7"/><polyline points="6 17 11 12 6 7"/>
              </svg>
            </button>
            <button id="btnHistoryClose" class="hist-icon-btn" type="button" title="隐藏修订面板">
              <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
                <line x1="18" y1="6" x2="6" y2="18"/><line x1="6" y1="6" x2="18" y2="18"/>
              </svg>
            </button>
          </div>
        </div>

        <div class="history-subbar">
          <input id="historyFilterInput" class="history-filter-input" type="text" placeholder="按页码或关键词筛选改动（如 25、矿山）…" />
        </div>

        <div id="historyList" class="history-list">
          <div class="history-empty">打开或更新 PPT 后自动呈现各批次改动页与修订说明</div>
        </div>

        <div id="historyFoot" class="history-foot">
          <span id="historyFootStatus" class="history-foot-status">点击改动页可快速跳转</span>
          <div class="history-foot-nav">
            <button id="btnHistPrevDiff" class="btn btn-xs" type="button" title="上一处改动页">‹ 上处</button>
            <button id="btnHistNextDiff" class="btn btn-xs" type="button" title="下一处改动页">下处 ›</button>
          </div>
        </div>
      </aside>
    </div>
  </div>

  <div id="toast" class="toast"></div>
  <script>${jsCode}</script>
</body>
</html>
`;

  await fs.mkdir(path.join(ROOT, 'dist'), { recursive: true });
  const outPath = path.join(ROOT, 'dist', 'app.html');
  await fs.writeFile(outPath, html, 'utf8');
  console.log(`Built ${outPath} (${(Buffer.byteLength(html, 'utf8') / 1024).toFixed(1)} KiB)`);
}

build().catch((err) => {
  console.error(err);
  process.exit(1);
});
