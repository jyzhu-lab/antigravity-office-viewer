<div align="center">

<img src="assets/logo.svg" alt="Office Viewer Logo" width="88" height="88" />

<h1>Office Viewer</h1>

<p><strong>适用于 Google Antigravity 的离线 Microsoft Office 全能侧栏预览插件（MCP App）</strong></p>

<p><sub>100% 本地离线 &bull; 360 DPI MathType / WMF / EMF 公式直显 &bull; 突破 10 MiB 大文件限制 &bull; Word / Excel / PowerPoint &bull; 零 Node.js 配置</sub></p>

<p>
  <a href="https://github.com/jyzhu-lab/antigravity-office-viewer/releases/latest"><img src="https://img.shields.io/badge/version-v1.4.0-2563eb?style=flat-square" alt="Version v1.4.0" /></a>
  <img src="https://img.shields.io/badge/Antigravity_App-v2.34.0+-4285F4?style=flat-square" alt="Antigravity App v2.34.0+" />
  <img src="https://img.shields.io/badge/支持格式-Word_%7C_Excel_%7C_PowerPoint-15803d?style=flat-square" alt="Word | Excel | PowerPoint" />
  <img src="https://img.shields.io/badge/运行环境-内置_Node.js_%C2%B7_开箱即用-0f766e?style=flat-square" alt="内置 Node.js · 开箱即用" />
  <a href="./LICENSE"><img src="https://img.shields.io/badge/license-MIT-f59e0b?style=flat-square" alt="MIT License" /></a>
  <a href="https://github.com/jyzhu-lab/antigravity-office-viewer/stargazers"><img src="https://img.shields.io/github/stars/jyzhu-lab/antigravity-office-viewer?style=flat-square&color=eab308" alt="GitHub Stars" /></a>
</p>

<p><a href="./README.md">English</a> &middot; <strong>简体中文</strong></p>

<p>
  <a href="#核心特性">核心特性</a> &middot;
  <a href="#快速安装">快速安装</a> &middot;
  <a href="#使用指南">使用指南</a> &middot;
  <a href="#架构与原理">架构与原理</a> &middot;
  <a href="#平台兼容性">平台兼容性</a> &middot;
  <a href="#配置说明">配置说明</a> &middot;
  <a href="#常见问题">常见问题</a>
</p>

</div>

---

**Office Viewer** 为 **Google Antigravity** 补齐了原生离线 **Microsoft Word**（`.docx`、`.doc`）、**Excel**（`.xlsx`、`.xlsm`、`.xls`）与 **PowerPoint**（`.pptx`、`.ppt`）右侧栏预览能力。在工作区文件树或对话中点击任意 Office 文档，即可在 Antigravity 内部即时审阅含 MathType 公式的学术论文、多工作表数据与演示文稿，全程本地离线运行，零云端上传。

## 核心特性

| 格式 / 核心能力 | 功能亮点 |
| :--- | :--- |
| **Microsoft Word**<br/>`.docx` &bull; `.doc` | 分页 / 连续流式双视图、自动适宽缩放（`40%–220%`）、`Heading 1–6` 文档大纲侧边栏、`Ctrl+F` 实时搜索与高亮跳转、暗底护眼模式（保留正文插图原色并自动反色 MathType 黑色公式为清晰白字）、页眉/页脚/脚注/尾注/修订痕迹渲染、一键复制全文纯文本、旧版 `.doc` 自动转换、一键高保真 PDF 预览。 |
| **360 DPI MathType / WMF / EMF 公式直显** | 自动扫描 `.docx` 压缩包内嵌的 Windows WMF/EMF 矢量预览与 `<w:object>` OLE 公式对象（如 MathType 6/7），通过 Windows 内置 GDI+ 批量超采样渲染为 360 DPI 透明高清 PNG（常规文档约 `0.3–0.5 秒`，**无需启动 Microsoft Word**），并在内存中无损升级为标准 `<w:drawing><wp:inline>` 内嵌直显。 |
| **Microsoft Excel**<br/>`.xlsx` &bull; `.xlsm` &bull; `.xls` | 纯 JS 离线 SheetJS 引擎，支持多工作表标签切换、冻结列标与行号、合并单元格（`rowspan`/`colspan`）、可点击公式栏（同时显示 `=公式` 与格式化结果）、`Ctrl+F` 实时高亮与**「仅看匹配行」**筛选（自动保留表头行）、大表自动分页（`500 行/页`，最多显示 `120` 列）及一键复制 TSV。 |
| **Microsoft PowerPoint**<br/>`.pptx` &bull; `.ppt` | 调用本机 PowerPoint / WPS 演示 COM 接口 100% 原版画质导出 `1440 px` 高清幻灯片，并结合哈希本地缓存实现二次秒开（智能检测已有进程，绝不关闭你正在编辑的 PPT 窗口）；配备懒加载左侧缩略图栏、全页网格总览、键盘翻页、适屏与 `50%–250%` 缩放、底部**演讲者备注 + 本页/表格提取文本**抽屉、全套幻灯片搜索及一键高保真 PDF 预览。 |
| **&gt;10 MiB 大文件突破模式** | 当文件超出 Antigravity 默认 `10 MiB` 的 `antigravity-file://` 资源通道上限时自动激活：提供（1）工作区与锁定目录优先的同名大文件定位（自动优先筛 `>10 MiB`、完整展开路径不截断、突出末端目录与修改时间、支持路径关键词实时筛选及一键「锁定此目录」）、（2）手动粘贴文件路径或文件夹（自动去除首尾双引号与 `file:///` 前缀）、（3）本地拖拽 / 文件选择器（无 `10 MiB` 上限）；底层采用 `512 KiB` 分片 MCP 通道直读并实时展示进度条。 |
| **一键高保真 PDF 预览** | 针对复杂排版或超大 Word（`.docx`/`.doc`）与 PowerPoint（`.pptx`/`.ppt`）文件，一键调用本机 Microsoft Office / WPS 静默导出缓存 PDF，并自动通过 Antigravity 原生侧栏 PDF 视图打开（如工作区外路径受限，提供「原目录生成同名 PDF」与「系统阅读器打开」一键回退）。 |

### 核心工程细节

- **毫秒级 MathType 公式管线（免启动 Word）**：普通浏览器端 `.docx` 渲染器通常会忽略以 `<w:object>` 嵌入的 `.wmf`/`.emf` 公式预览图。在 Windows 上，Office Viewer 在内存中解析 `word/media/*.wmf|emf` 及正文、脚注、尾注、页眉页脚 XML，提取 VML 尺寸提示并通过系统自带 GDI+（`System.Drawing.Imaging.Metafile`）以 5 倍超采样（360 DPI，单边上限 `2200 px`）批量渲染透明 PNG（内置 800 条内存缓存），同步更新 `.rels` 与 `[Content_Types].xml` 后无压缩重打包（约 15 ms）。
- **智能磁盘缓存与自动清理**：PPT 逐页缓存、旧版 `.doc` 转换产物与导出 PDF 均按路径/大小/修改时间（或内容 SHA-256 哈希）建立缓存键，避免重复转换，并自动清理过期缓存（PDF/DOCX 最多保留 60 份、PPT 最多保留 25 套，超过 7 天自动过期；临时中转文件超过 2 小时自动清理）。

## 快速安装

> [!NOTE]
> **零外部 Node.js 与 `npm install` 依赖。** 本仓库已内置独立打包好的运行产物（`server/server.mjs` 与 `ui/*.html`），并在 `mcp_config.json` 中使用标准 `"command": "node"`，**Google Antigravity App（`v2.34.0+`）** 会自动调用其内置 Node.js 运行时直接运行。

### 方式 1：使用 `agy` CLI 或 Git 安装（推荐）

直接使用 Antigravity 命令行一键安装：

```bash
agy plugin install https://github.com/jyzhu-lab/antigravity-office-viewer
```

或者直接 `git clone` 到 Antigravity 用户插件目录：

**Windows（PowerShell）：**
```powershell
git clone https://github.com/jyzhu-lab/antigravity-office-viewer.git "$env:USERPROFILE\.gemini\config\plugins\office-viewer"
```

**macOS / Linux：**
```bash
git clone https://github.com/jyzhu-lab/antigravity-office-viewer.git ~/.gemini/config/plugins/office-viewer
```

> [!TIP]
> 通过 `git clone` 安装后，后续升级只需在 `office-viewer` 插件目录内执行 `git pull`，并在 Antigravity 左侧 **Customizations → Installed → Office Viewer** 中重启 MCP 即可生效。

### 方式 2：一键安装脚本（Windows / macOS / Linux）

1. 下载并完整解压 [`office-viewer-v1.4.0.zip`](https://github.com/jyzhu-lab/antigravity-office-viewer/releases/latest)（或克隆本仓库）。
2. 运行对应系统的一键脚本：
   - **Windows**：双击运行 [`install_windows.bat`](./install_windows.bat)（仅复制插件运行必需文件到 `%USERPROFILE%\.gemini\config\plugins\office-viewer`，若检测到 `agy` 将自动执行严格校验）。
   - **macOS / Linux**：运行 [`install_mac_linux.sh`](./install_mac_linux.sh)：
     ```bash
     bash install_mac_linux.sh
     ```

### 方式 3：便携压缩包手动复制（全局或工作区级）

下载并解压 [`office-viewer-v1.4.0.zip`](https://github.com/jyzhu-lab/antigravity-office-viewer/releases/latest)，将 `office-viewer/` 文件夹（包含 `plugin.json`、`mcp_config.json`、`assets/`、`server/`、`ui/`）复制到以下任意位置：

- **Windows（全局生效）**：`%USERPROFILE%\.gemini\config\plugins\office-viewer\`
- **macOS / Linux（全局生效）**：`~/.gemini/config/plugins/office-viewer/`
- **仅当前工作区生效（全平台）**：`<你的工作区>/.agents/plugins/office-viewer/`

### 启用与卸载

- **启用**：打开或切回 **Antigravity App（`v2.34.0+`）** 即可自动识别。若安装前已打开 Antigravity 且未立即生效，请在左侧 **Customizations → Installed → Office Viewer** 中点击重启 MCP，或重启一次 Antigravity。
- **卸载**：在 **Customizations → Installed** 中停用/移除 **Office Viewer**，或直接删除对应的 `office-viewer` 插件目录。

## 使用指南

### 点击文件自动侧栏预览

安装后，Office Viewer 会自动注册 `.docx`、`.doc`、`.xlsx`、`.xlsm`、`.xls`、`.pptx`、`.ppt` 文件预览入口。在 Antigravity 文件树或对话链接中**直接点击任意支持的 Office 文件**，即可在右侧栏即时预览。

### 对话快捷指令（Starter Prompts）

你也可以直接在对话中唤起对应预览器（即使未先选中文件，也会打开自动定位与本地拖拽面板）：

- *"Open the Word Document Viewer to preview a .docx or .doc file (including MathType equations or >10 MiB files)"*（打开 Word 预览器查看 `.docx`/`.doc`、MathType 公式或超 10 MiB 大文档）
- *"Open the Excel Spreadsheet Viewer to browse sheets, formulas, and filter rows in an .xlsx/.xlsm/.xls workbook"*（打开 Excel 预览器浏览多工作表、查看公式与筛选匹配行）
- *"Open the PowerPoint Viewer to inspect slides, speaker notes, and export a high-fidelity PDF from a .pptx/.ppt deck"*（打开 PowerPoint 预览器查看幻灯片、演讲者备注并导出高保真 PDF）

### 常用快捷键

| 预览器 | 快捷键 | 功能说明 |
| :--- | :--- | :--- |
| **全预览器通用** | `Ctrl+F` / `Cmd+F` | 聚焦预览器内置搜索框 |
| **Word** | `Enter` / `Shift+Enter` / `Esc` | 下一个匹配 / 上一个匹配 / 清除高亮 |
| **PowerPoint** | `→` `↓` `PageDown` `Space` | 下一页幻灯片 |
| **PowerPoint** | `←` `↑` `PageUp` | 上一页幻灯片 |
| **PowerPoint** | `Home` / `End` | 跳转到首页 / 末页 |
| **PowerPoint** | `Enter` / `Shift+Enter` / `Esc` | 在匹配页之间切换 / 清除全套搜索 |

## 架构与原理

Office Viewer 严格遵循 Antigravity 标准 [MCP Apps](https://github.com/modelcontextprotocol/ext-apps) 规范，由 3 个单文件沙箱 HTML 前端视图（`ui://office-viewer/*.html`）与 1 个本地 stdio MCP 服务（`server/server.mjs`）协同工作：

```mermaid
flowchart LR
    Host["Antigravity 桌面端<br/>(侧栏 + 文件树)"]
    UI["沙箱 MCP App 视图<br/>ui://office-viewer/<br/>docx / xlsx / ppt .html"]
    Server["本地 Stdio MCP 服务<br/>server/server.mjs<br/>(内置 Node.js)"]
    JS["纯 JS 离线解析引擎<br/>docx-preview · JSZip · SheetJS<br/>(Win / macOS / Linux)"]
    WinGDI["Windows 内置 GDI+<br/>System.Drawing.Metafile<br/>(360 DPI WMF/EMF 转 PNG)"]
    WinCOM["本机 Office / WPS COM<br/>Word / PowerPoint<br/>(.doc · PPT 逐页 · PDF)"]
    Cache["本地磁盘缓存<br/>PLUGIN_DATA/cache 或<br/>OFFICE_VIEWER_CACHE_DIR"]

    Host -- "点击 Office 文件<br/>(antigravity-file://)" --> UI
    UI -- "端侧直接渲染" --> JS
    UI <-- "应用内 MCP 工具<br/>(512 KiB 分片 / RPC)" --> Server
    Server -- "批量矢量栅格化" --> WinGDI
    Server -- "按需静默 COM 转换" --> WinCOM
    Server <--> Cache
    UI -. "toggle-aux-pane<br/>(高保真 PDF 侧栏预览)" .-> Host
```

## 平台兼容性

下表严格区分**全平台纯离线能力**与依赖 **Windows 内置 GDI+ / 本机 Office 或 WPS COM** 的增强能力：

| 功能模块 | Windows（未装 Office） | Windows + MS Office / WPS | macOS / Linux |
| :--- | :---: | :---: | :---: |
| **Word `.docx` 内联预览**（分页/连续、大纲、搜索、暗底、>10 MiB 分片/拖入） | ✅ 完整支持 | ✅ 完整支持 | ✅ 完整支持 |
| **MathType / WMF / EMF 360 DPI 公式直显**（调用 Windows 内置 GDI+，无需安装 Word） | ✅ 完整支持 | ✅ 完整支持 | ⚠️ 自动跳过（依赖 Windows GDI+） |
| **Excel `.xlsx` / `.xlsm` / `.xls`**（多表、合并单元格、公式栏、筛选、TSV、>10 MiB） | ✅ 完整支持 | ✅ 完整支持 | ✅ 完整支持 |
| **旧版 Word `.doc` 自动转换预览** | ❌ 需 Word/WPS COM | ✅ 完整支持（Word / WPS 文字） | ❌ 仅限 Windows COM |
| **Word 一键「高保真 PDF」预览** | ❌ 需 Word/WPS COM | ✅ 完整支持（Word / WPS 文字） | ❌ 仅限 Windows COM |
| **PowerPoint `.pptx` / `.ppt` 逐页渲染与 PDF** | ❌ 需 PPT/WPS COM | ✅ 完整支持（PowerPoint / WPS 演示） | ❌ 仅限 Windows COM |
| **调用系统默认程序打开**（`explorer.exe` / `open` / `xdg-open`） | ✅ 完整支持 | ✅ 完整支持 | ✅ 完整支持 |

> [!NOTE]
> 自定义 MCP App 侧栏预览界面需要 **Google Antigravity 桌面端（`v2.34.0+`）**；纯终端 CLI 环境不渲染 HTML 自定义界面。

## 配置说明

### 环境变量

| 环境变量 | 默认优先级与回退顺序 | 用途说明 |
| :--- | :--- | :--- |
| `OFFICE_VIEWER_CACHE_DIR` | 1. `OFFICE_VIEWER_CACHE_DIR`<br/>2. `--data-dir`（`${PLUGIN_DATA}/cache`）<br/>3. `<系统临时目录>/antigravity-office-viewer-cache` | 自定义导出 PDF、旧版 `.doc` 转换件、PPT 渲染帧缓存及 `_tmp/` 中转目录。Windows 用户可借此将全部缓存移出 `C:` 盘。 |
| `OFFICE_VIEWER_SEARCH_ROOTS` | 可选；优先于已存在的 `~/Desktop`、`~/Documents`、`~/Downloads`、`~/OneDrive` | 为「大文件自动定位器」追加优先搜索目录（Windows 用 `;` 分隔，macOS/Linux 用 `:` 分隔；最大深度 6，总搜索限时 2.5 秒）。 |

你可以在系统环境变量中设置，也可以直接在已安装插件的 `mcp_config.json` 的 `"env"` 字段中配置（无需重复填写 `PLUGIN_ROOT` 或 `PLUGIN_DATA`，Antigravity 会自动注入）：

```json
{
  "mcpServers": {
    "office-viewer": {
      "command": "node",
      "args": [
        "${PLUGIN_ROOT}/server/server.mjs",
        "--data-dir",
        "${PLUGIN_DATA}"
      ],
      "env": {
        "OFFICE_VIEWER_CACHE_DIR": "D:\\antigravity-cache\\office-viewer",
        "OFFICE_VIEWER_SEARCH_ROOTS": "D:\\Projects;D:\\Documents"
      }
    }
  }
}
```

### MCP 工具与 UI 资源清单

<details>
<summary><strong>点击展开全部 14 个 MCP 工具（3 个文件入口 + 11 个应用内辅助工具）与 3 个 UI 资源</strong></summary>

#### 文件预览入口工具（模型与文件树可见）
| 工具名称 | 绑定 UI 资源 | 注册文件后缀 |
| :--- | :--- | :--- |
| `view_docx` | `ui://office-viewer/docx-viewer.html` | `.docx`, `.doc` |
| `view_xlsx` | `ui://office-viewer/xlsx-viewer.html` | `.xlsx`, `.xlsm`, `.xls` |
| `view_ppt` | `ui://office-viewer/ppt-viewer.html` | `.pptx`, `.ppt` |

#### 应用内专用辅助工具（`ui.visibility: ["app"]`）
| 工具名称 | 功能说明 |
| :--- | :--- |
| `ov_locate_file` | 分级定位本地 Office 文件（活跃工作区 → 锁定项目目录 → 常用目录），支持 `>10 MiB` 自动筛选与末端路径摘要（跳过 `~$*`、`node_modules`、`.git`；限时 2.5 秒）。 |
| `ov_set_pinned_dir` | 锁定或清除当前优先项目目录，使后续同名大文件定位仅优先搜索该项目。 |
| `ov_read_file_chunk` | 以 `512 KiB` 分片（`base64`）读取本地大文件，突破 Antigravity 默认 `10 MiB` 单资源上限。 |
| `ov_stage_temp_chunk` | 将浏览器内存中的文件按 `480 KiB` 分片暂存至 `<cache>/_tmp`，供无磁盘路径时的本地 COM 引擎使用。 |
| `ov_convert_metafiles` | 调用 Windows GDI+ 批量将 `.docx` 内的 `.wmf`/`.emf` 矢量图（MathType/OLE 公式）渲染为 360 DPI 透明 PNG。 |
| `ov_convert_doc_to_docx` | 调用 Word / WPS 文字 COM 将旧版 `.doc` 静默转换为缓存 `.docx`。 |
| `ov_convert_docx_to_pdf` | 调用 Word / WPS 文字 COM 将 `.docx`/`.doc` 导出为缓存（或同目录）高保真 PDF。 |
| `ov_render_ppt_slides` | 调用 PowerPoint / WPS 演示 COM 逐页导出 `1440 px` 高清 PNG，并提取标题、正文/表格文本与演讲者备注。 |
| `ov_get_ppt_slide` | 按 `cacheKey` 与页码读取单页已缓存的 PPT 渲染 PNG。 |
| `ov_convert_ppt_to_pdf` | 调用 PowerPoint / WPS 演示 COM 将 `.pptx`/`.ppt` 导出为高保真 PDF。 |
| `ov_open_external` | 使用系统默认应用打开本地 Office 或 PDF 文件（`explorer.exe` / `open` / `xdg-open`）。 |

</details>

## 隐私与安全

> [!IMPORTANT]
> **100% 本地离线运行 — 零遥测、零云端上传、零客户端魔改。**
> - 所有文档解析、公式矢量栅格化与可选 Office COM 转换均完全在本地执行，不向任何外部服务器发送文档内容或统计数据。
> - 完全基于 Antigravity 官方标准沙箱插件机制，**不修改 `.asar` 客户端文件**、无需管理员权限、不包含任何预编译二进制可执行文件。
> - 文件读取与外部打开严格校验 Office/PDF 后缀白名单；为 COM 转换生成的临时中转副本在转换完成后立即删除。

## 常见问题

<details>
<summary><strong>为什么大于 10 MiB 的文件会进入「大文件突破模式」？</strong></summary>

Antigravity 内置的 `antigravity-file://` 资源通道对单次直传文件限制为 `10 MiB`。当点击超限文件时，Office Viewer 会自动捕获该限制并切换至大文件面板，支持（1）点击自动定位结果执行 `512 KiB` 分片直读或直接 Word/PowerPoint 转 PDF，（2）粘贴文件或目录路径快速定位，或（3）直接拖拽/选择本地文件（完全不受 `10 MiB` 限制）。

</details>

<details>
<summary><strong>预览 .docx 中的 MathType 公式必须安装 Microsoft Word 或 MathType 吗？</strong></summary>

**不需要。** Word/MathType 保存的 `.docx` 文档内部已经携带了每个公式的 `.wmf`/`.emf` 矢量预览图。在 Windows 上，Office Viewer 直接调用系统自带的 `.NET` GDI+（`System.Drawing`）将其无损渲染为 360 DPI 透明 PNG，无需安装或启动 Word/MathType。在 macOS/Linux 上因无系统 GDI+，会安全跳过 `.wmf`/`.emf` 而不影响正文其余内容渲染。

</details>

<details>
<summary><strong>点击「高保真 PDF」后，为什么有时提示可在原目录生成同名 PDF？</strong></summary>

Antigravity 的内置侧栏 PDF 视图（`com.google.antigravity/toggle-aux-pane`）可能会限制打开当前工作区外部的缓存路径。遇到该限制时，界面会自动提供两个一键选项：「在原目录生成同名 PDF 并侧栏打开」或「用系统 PDF 阅读器打开」。

</details>

<details>
<summary><strong>如何清理缓存或避免占用 C 盘空间？</strong></summary>

插件会自动执行缓存清理（保留最近 7 天内最多 60 份 PDF/DOCX 与 25 套 PPT 缓存）。如需将缓存完全迁移到其他盘符，请配置 `OFFICE_VIEWER_CACHE_DIR` 环境变量或在 `mcp_config.json` 中指定（参见[配置说明](#配置说明)）。缓存目录可随时安全删除。

</details>

<details>
<summary><strong>安装后点击 .docx / .xlsx / .pptx 没有触发 Office Viewer？</strong></summary>

1. 请确认 **Google Antigravity 桌面端版本为 `v2.34.0+`**。
2. 在 Antigravity 左侧打开 **Customizations → Installed**，确认 **Office Viewer** 已启用并点击 **重启 MCP**（或重启一次 Antigravity）。
3. 若已安装 `agy` CLI，可在终端执行严格校验排查配置：
   ```bash
   agy plugin validate ~/.gemini/config/plugins/office-viewer --strict
   ```

</details>

## 本地开发

<details>
<summary><strong>从源码构建与本地严格校验</strong></summary>

环境要求：Node.js `v20+` 与 `npm`。

```bash
git clone https://github.com/jyzhu-lab/antigravity-office-viewer.git
cd antigravity-office-viewer
npm install
npm run build
```

`build.mjs` 通过 `esbuild` 构建以下独立产物：
- `src/server.ts` → `server/server.mjs`（独立打包的 Node 20 ESM MCP 服务）
- `src/{docx,xlsx,ppt}-viewer.ts` + `src/{docx,xlsx,ppt}-viewer.html` → 单文件 `ui/{docx,xlsx,ppt}-viewer.html`

本地运行 Antigravity 严格插件规范校验：

```bash
agy plugin validate . --strict
```

</details>

## 开源协议

本项目基于 [MIT License](./LICENSE) 开源 — © 2026 [JY Zhu](https://github.com/jyzhu-lab)。

---

<div align="center">

如果 **Office Viewer** 提升了你在 Antigravity 中的文档阅读效率，欢迎到 [GitHub](https://github.com/jyzhu-lab/antigravity-office-viewer) 点一颗 ⭐ 支持！

</div>
