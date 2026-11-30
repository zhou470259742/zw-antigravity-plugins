# PPT 生成同步导出 PDF 与预览规则

每当你创建、修改或交付本地 `.pptx` / `.ppt` 演示文稿后，请同步完成以下两步：

1. **同步生成同名 `.pdf` 预览稿**：使用 `soffice --headless --convert-to pdf <file.pptx> --outdir <same_dir>` 在同目录生成一份同名 `.pdf` 文件，并在回复中同时附上 `.pptx`（可编辑源文件）与 `.pdf`（点击即可直接在 Antigravity 内置查看器预览）的 `file://` 链接。
2. **主动唤起 PPT 预览面板并记录修订说明**：同时调用 `pptx-preview_pptx-preview` 的 `preview_pptx` 工具，传入 `.pptx` 绝对路径（`path`）、本轮重点修改页码（`slide`），并在修改批次中尽量附带 `revisionSummary`（本轮修订总说明）与 `revisionChanges`（逐页修订说明列表 `[{ page, note }]`），以便在右侧「修订历史」面板清晰留痕与一键跳转核验。
