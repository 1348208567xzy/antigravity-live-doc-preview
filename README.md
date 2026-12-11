# Antigravity Live Doc Preview

为 **Google Antigravity** 打造的**全格式文档实时预览与审阅插件**：在制作 Word、PPT、Excel、PDF、网页、代码或任何文件时，右侧边栏可实时同步展示最新渲染结果，并支持直接带页码/引用发回修改意见。

---

## 核心特性

1. **全格式支持，告别“此类文件暂不支持预览”**
   * **Word (`.docx` / `.doc` / `.rtf`)**：内置 `docx-preview` 极速本地分页渲染（含页眉页脚、表格、图片），并自动适配侧边栏宽度。
   * **PowerPoint (`.pptx` / `.ppt`)**：内置 OOXML 幻灯片渲染引擎，支持逐页切换、缩略底栏、表格、内嵌图片与演讲者备注。
   * **Excel / 表格 (`.xlsx` / `.xls` / `.xlsm` / `.xlsb` / `.ods` / `.csv` / `.tsv`)**：多工作表切换，点击任意单元格自动定位坐标（如 `Sheet1!B5`）带入反馈框。
   * **PDF (`.pdf`)**：内置 `pdfjs-dist` 离线高清画布渲染与缩放，支持逐页引用文本。
   * **文档 / 网页 / 归档 / 媒体**：支持 Markdown、HTML、Jupyter Notebook (`.ipynb`)、`.zip` / `.jar` / `.vsix` / `.whl` / `.epub` 内部目录浏览、图片、音视频及各种源代码（自动识别 UTF-8 / GB18030 中文编码）。
   * **任意未知二进制兜底**：自动识别文件头魔数并展示 Hex + ASCII 十六进制检视视图。

2. **Office 高保真模式（Windows + 本机 Microsoft Office）**
   * 查看 `.docx` / `.pptx` / `.xlsx` 时，可随时点击顶栏 **「📄 Office 高保真」**。
   * 后台静默复制副本后调用本机 Word / PowerPoint / Excel（启用 `OpenAndRepair` 容错与弹窗屏蔽）导出哈希缓存 PDF，并由内置 `pdfjs-dist` 直接在页面内渲染——与最终打印排版 100% 一致，且不锁死原文件。

3. **边做边实时刷新（⚡ 自动刷新）**
   * 默认开启轻量轮询（1.2–1.4 秒检查文件修改时间与大小），AI 或外部工具每次保存，预览区会自动刷新并尽量保留当前页/滚动位置。

4. **边看边提修改意见（审阅反馈栏）**
   * 预览区底部提供固定反馈栏：支持划选文字点 **「📌 引用选中」**（或 PDF 页顶 **「📌 引用本页」**）、输入意见后按 `Ctrl + Enter` 或点 **「直接发送修改」** / **「填入输入框」**。

---

## 两种安装模式（按需二选一）

前置依赖：**Node.js >= 20**（以及 Git）。

### 模式 1：配合 Obsidian Prism 原地接管（推荐，点击文件树立刻预览）
如果你已经安装了 [RMvdesi/obsidian-prism](https://github.com/RMvdesi/obsidian-prism)，本模式会增强它的 `omni-viewer` 模块，使你在右侧工作区文件树直接点击 `.docx` / `.pptx` / `.xlsx` 等任何文件时，**当前标签页立刻原地切换为实时预览**。

**Windows (PowerShell):**
```powershell
git clone https://github.com/1348208567xzy/antigravity-live-doc-preview.git
cd antigravity-live-doc-preview
.\install.ps1 -Mode prism
```

**macOS / Linux:**
```bash
git clone https://github.com/1348208567xzy/antigravity-live-doc-preview.git
cd antigravity-live-doc-preview
chmod +x ./install.sh
./install.sh --mode=prism
```

> 安装脚本会自动将原有 `omni-viewer` 文件备份至 `.backup-orig/`；如需还原，执行 `.\install.ps1 -Mode prism -Uninstall`（或 `npm run uninstall:prism`）即可。

---

### 模式 2：独立原生 Antigravity MCP App 插件（无需 Obsidian Prism）
如果你不想安装任何 UI 注入插件，可以使用纯官方 **MCP App** 模式：安装后可通过右侧栏 **`+` → 实时预览** 打开，或由 AI 调用 `preview_file` 工具自动弹出侧边栏并实时刷新。

**Windows (PowerShell):**
```powershell
git clone https://github.com/1348208567xzy/antigravity-live-doc-preview.git
cd antigravity-live-doc-preview
.\install.ps1 -Mode standalone
```

**macOS / Linux:**
```bash
./install.sh --mode=standalone
```

> 卸载命令：`.\install.ps1 -Mode standalone -Uninstall`（或 `npm run uninstall:standalone`）。

---

## 手动构建（开发者）

```bash
npm install
npm run build
```

构建后会在 `dist/` 下生成：
* `dist/office-bundle.js`（Obsidian Prism 模式的前端渲染包）
* `dist/app.html`（独立 MCP App 的单文件交互页面）
* `dist/server.mjs`（独立 MCP App 的服务端）

---

## 注意事项与开源协议

* **Office 高保真依赖**：仅在 **Windows** 且本机安装了 Microsoft Word / PowerPoint / Excel 时启用；未安装 Office 的系统上仍可使用内置纯前端极速预览。
* **开源协议**：本项目采用 **GPL-3.0-only** 协议（见 [`LICENSE`](./LICENSE) 与 [`NOTICE`](./NOTICE)）。`prism-patch/omni-viewer/` 基于 [RMvdesi/obsidian-prism](https://github.com/RMvdesi/obsidian-prism) 修改，保留完整原作者归属与 GPL-3.0 声明。
* **非官方声明**：本项目为独立社区开源工具，与 Google LLC 无关。
