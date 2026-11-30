# PPT 预览 (pptx-preview)

专为 Antigravity 打造的本地 PowerPoint (`.pptx` / `.ppt`) 高清交互预览插件（MCP App）。

## 核心特性
- **Retina 超清画质**：默认以 `216 DPI`（16:9 约 `2881 × 1620` 像素）导出高清预览图及 `48 DPI` 清晰缩略图，兼容旧缓存免 LibreOffice 秒级升采样升级（`hd-upgrade`）。
- **多进程并行与秒级增量引擎**：基于 Python (`lxml` + `PyMuPDF`) 做每页依赖图规范化指纹与媒体体积 LPT 负载均衡，复用克隆自原生环境的 `LibreOffice` 隔离配置池（最多 `4` 进程并发），单页修改约 `2~3s` 极速刷新，多页改动并行出图与合并 PDF。
- **双模式刷新与变更自动定位**：顶部工具栏右侧集成「刷新本页」（单页直刷）与「全部刷新」（全量多进程重渲）按钮；外部修改重新加载时自动定位到首个变更页并用 `改` 角标高亮。
- **右侧修订历史与页码跳转面板**：位于界面最右侧，支持**固定停靠 / 悬浮可拖拽 / 一键收缩为窄边栏**及左边框拖拽调宽；自动按批次对比并生成变动明细，支持 AI 写入与人工编辑批次/逐页修订说明，点击任意变更页即时跳转并高亮定位。
- **流畅阅览与框选批注**：支持工具栏全矢量图标、缩略图滚轮横向平滑滚动（无纵向滚动条）、画面缩放（`适应` / `50% ~ 220%`）、演讲备注抽屉，以及在侧边栏模式下点击/框选幻灯片元素直接发给 AI 定点修改。
- **一键导出 PDF 与定位文件夹**：将高质量渲染后的同名 PDF 同步输出到源 `.pptx` 同目录并在 Antigravity 查看器中打开。

## 运行环境依赖
- Node.js >= 18（构建与 MCP Server 运行时）
- Python 3 + `lxml`、`pymupdf`（可选回退 `pypdf` / `pdftoppm`）
- LibreOffice（`soffice` CLI）与 `poppler`（`pdftoppm`）

## 本地开发与构建
```bash
cd ~/.gemini/config/zw-antigravity-plugins/pptx-preview
npm install
npm run build   # 打包 ui/app.ts 与 ui/styles.css -> dist/app.html
```
