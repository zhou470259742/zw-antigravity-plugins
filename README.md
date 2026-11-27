# zw-antigravity-plugins

Antigravity 系统级自定义插件开发与统一管理仓库（**一个插件一个独立子目录**）。

- 仓库地址：`https://github.com/zhou470259742/zw-antigravity-plugins.git`
- 本地系统级工作空间路径：`~/.gemini/config/zw-antigravity-plugins/`
- 全局注册方式：通过 `~/.gemini/config/plugins.json` 挂载该工作空间目录（与 Antigravity 插件市场安装目录 `~/.gemini/config/plugins/` 解耦隔离）

## 目录结构约定

```text
zw-antigravity-plugins/
├── README.md                  # 仓库说明与插件索引
├── .gitignore                 # 忽略 node_modules / 运行时缓存 / OS 临时文件
└── <plugin-name>/             # 一个插件一个独立子文件夹
    ├── plugin.json            # 必填：插件声明（含 name / displayName / version / description）
    ├── README.md              # 插件说明文档
    ├── mcp_config.json        # 可选：MCP Server 启动配置
    ├── hooks.json             # 可选：生命周期 Hooks
    ├── assets/                # 可选：图标（logo.svg 等）
    ├── skills/<skill>/SKILL.md
    ├── agents/<agent>.md
    └── rules/AGENTS.md
```

## 已收录插件

| 插件目录 | 显示名称 | 说明 |
| :--- | :--- | :--- |
| [`pptx-preview`](./pptx-preview/) | PPT 预览 | 本地 `.pptx`/`.ppt` 高清交互预览（216 DPI Retina 画质、4 进程并行导出、单页/全量刷新、AI 框选批注直连与一键导出 PDF）。 |

## 本地快速接入（新设备 / 克隆后）

1. 克隆仓库到全局自定义插件目录：
   ```bash
   git clone https://github.com/zhou470259742/zw-antigravity-plugins.git ~/.gemini/config/zw-antigravity-plugins
   ```
2. 为带有 `package.json` 的插件安装依赖（例如 `pptx-preview`）：
   ```bash
   cd ~/.gemini/config/zw-antigravity-plugins/pptx-preview && npm install
   ```
3. 在 `~/.gemini/config/plugins.json` 中注册该目录：
   ```json
   {
     "entries": [
       {
         "path": "~/.gemini/config/zw-antigravity-plugins"
       }
     ]
   }
   ```
4. 在 Antigravity 插件管理页面中启用或重载对应插件即可生效。

## 新增插件规范

1. 在仓库根目录新建独立子文件夹 `~/.gemini/config/zw-antigravity-plugins/<plugin-name>/`（全小写 kebab-case，避免与已安装插件重名）。
2. 编写 `plugin.json` 及所需组件（`skills/`、`rules/AGENTS.md`、`mcp_config.json`、`hooks.json`、`assets/`）。
3. 将新插件索引补充到本 `README.md` 表格后统一提交推送到 `main`。
