# PPT 生成同步导出 PDF 与预览规则

每当你创建、修改或交付本地 `.pptx` / `.ppt` 演示文稿后，请同步完成以下两步：

1. **同步生成同名 `.pdf` 预览稿**：使用 `soffice --headless --convert-to pdf <file.pptx> --outdir <same_dir>` 在同目录生成一份同名 `.pdf` 文件，并在回复中同时附上 `.pptx`（可编辑源文件）与 `.pdf`（点击即可直接在 Antigravity 内置查看器预览）的 `file://` 链接。
2. **主动唤起 PPT 预览面板**：同时调用 `pptx-preview_pptx-preview` 的 `preview_pptx` 工具并传入 `.pptx` 绝对路径，在右侧边栏打开带缩略图和演讲备注的高清交互预览。
