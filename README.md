<div align="center">

<img src="assets/logo.svg" alt="Office Viewer Logo" width="88" height="88" />

<h1>Office Viewer</h1>

<p><strong>Offline Microsoft Office File Viewer Plugin (MCP App) for Google Antigravity</strong></p>

<p><sub>100% Offline &bull; 360 DPI MathType / WMF / EMF Equations &bull; &gt;10 MiB Large-File Mode &bull; Word / Excel / PowerPoint &bull; Zero Node.js Setup</sub></p>

<p>
  <a href="https://github.com/jyzhu-lab/antigravity-office-viewer/releases/latest"><img src="https://img.shields.io/badge/version-v1.4.0-2563eb?style=flat-square" alt="Version v1.4.0" /></a>
  <img src="https://img.shields.io/badge/Antigravity_App-v2.34.0+-4285F4?style=flat-square" alt="Antigravity App v2.34.0+" />
  <img src="https://img.shields.io/badge/Formats-Word_%7C_Excel_%7C_PowerPoint-15803d?style=flat-square" alt="Word | Excel | PowerPoint" />
  <img src="https://img.shields.io/badge/Runtime-Bundled_Node.js_%C2%B7_Zero_Setup-0f766e?style=flat-square" alt="Bundled Node.js · Zero Setup" />
  <a href="./LICENSE"><img src="https://img.shields.io/badge/license-MIT-f59e0b?style=flat-square" alt="MIT License" /></a>
  <a href="https://github.com/jyzhu-lab/antigravity-office-viewer/stargazers"><img src="https://img.shields.io/github/stars/jyzhu-lab/antigravity-office-viewer?style=flat-square&color=eab308" alt="GitHub Stars" /></a>
</p>

<p><strong>English</strong> &middot; <a href="./README_ZH.md">简体中文</a></p>

<p>
  <a href="#features">Features</a> &middot;
  <a href="#installation">Installation</a> &middot;
  <a href="#usage">Usage</a> &middot;
  <a href="#how-it-works">How It Works</a> &middot;
  <a href="#platform-compatibility">Compatibility</a> &middot;
  <a href="#configuration">Configuration</a> &middot;
  <a href="#faq">FAQ</a>
</p>

</div>

---

**Office Viewer** adds native, offline preview for **Microsoft Word** (`.docx`, `.doc`), **Excel** (`.xlsx`, `.xlsm`, `.xls`), and **PowerPoint** (`.pptx`, `.ppt`) directly inside **Google Antigravity's side panel**. Click any Office file in your workspace or conversation to inspect documents, spreadsheets, academic manuscripts with MathType equations, and slide decks without leaving Antigravity or uploading a single byte to the cloud.

## Features

| Format / Capability | Highlights |
| :--- | :--- |
| **Microsoft Word**<br/>`.docx` &bull; `.doc` | Instant inline paginated & continuous-flow views, automatic fit-to-width zoom (`40%–220%`), interactive `Heading 1–6` outline sidebar, `Ctrl+F` live search & match navigation, dark-paper reading mode (preserves embedded figure colors while cleanly inverting black-ink MathType equation PNGs), headers/footers/footnotes/endnotes/tracked-changes rendering, one-click full-text copy, automatic legacy `.doc` conversion, and one-click high-fidelity PDF preview. |
| **360 DPI MathType / WMF / EMF Equations** | Automatically detects embedded Windows WMF/EMF vector previews & `<w:object>` OLE equations (such as MathType 6/7) inside `.docx` packages, batch-renders them to crisp 360 DPI transparent PNGs via built-in Windows GDI+ (`~0.3–0.5s` per document, **zero Word startup required**), and upgrades `<w:object>` inline to `<w:drawing><wp:inline>` in memory. |
| **Microsoft Excel**<br/>`.xlsx` &bull; `.xlsm` &bull; `.xls` | 100% pure-JS offline SheetJS engine with multi-sheet tabs, sticky column headers & row numbers, merged cell (`rowspan`/`colspan`) support, interactive formula bar showing both `=FORMULA` and formatted value, real-time `Ctrl+F` search with **matching-rows-only** filter (keeping the header row), automatic pagination (`500 rows/page`, up to `120` columns), and one-click TSV copy. |
| **Microsoft PowerPoint**<br/>`.pptx` &bull; `.ppt` | 100% print-fidelity `1440 px` slide rendering via local PowerPoint / WPS Presentation COM with local hash-keyed disk caching (instant reopen on cache hit; never closes your open PowerPoint window), lazy-loaded thumbnail filmstrip, responsive grid overview, keyboard slide navigation, fit-to-screen & `50%–250%` zoom, speaker notes + extracted slide/table text drawer, full-deck search, and one-click high-fidelity PDF preview. |
| **&gt;10 MiB Large-File Breakthrough Mode** | Automatically activates whenever a file exceeds Antigravity's built-in `10 MiB` `antigravity-file://` resource cap — providing (1) workspace-first &amp; pinned-folder auto-locator with automatic `&gt;10 MiB` filtering, full non-truncated paths + tail folder highlight + timestamp, live path keyword filtering, and 1-click folder pinning, (2) manual path/folder paste (auto-strips quotes &amp; `file:///` URIs), and (3) drag-and-drop / file picker with no `10 MiB` ceiling, powered by a `512 KiB` chunked MCP IPC reader with live progress feedback. |
| **One-Click High-Fidelity PDF Preview** | Converts complex Word (`.docx`/`.doc`) or PowerPoint (`.pptx`/`.ppt`) files silently via local Microsoft Office / WPS COM into a cached PDF and opens it directly in Antigravity's native PDF side pane (with fallback to save alongside the source file or open in your OS PDF reader). |

### Highlighted Engineering Details

- **Instant MathType Equation Pipeline (No Word Launch Needed)**: Standard browser `.docx` renderers skip `<w:object>` OLE equation previews stored as `.wmf`/`.emf`. On Windows, Office Viewer inspects `word/media/*.wmf|emf` plus `document.xml`, `footnotes.xml`, `endnotes.xml`, headers, and footers inside the `.docx` ZIP in memory, batch-rasterizes them at 5× supersampling (360 DPI, up to `2200 px`) through built-in Windows GDI+ with an 800-entry bounded in-memory cache, updates `.rels` and `[Content_Types].xml`, and repacks uncompressed in ~15 ms.
- **Smart Disk Cache & Auto-Pruning**: Rendered PPT slide decks, converted `.doc → .docx` files, and exported PDFs are keyed by file path/size/mtime (or SHA-256 content hash for staged buffers) and automatically pruned to keep disk usage tidy (up to 60 PDF/DOCX files and 25 PPT decks, expiring after 7 days; temp staging files cleaned after 2 hours).

## Installation

> [!NOTE]
> **Zero external Node.js or `npm install` required.** The repository ships prebuilt, self-contained runtime bundles (`server/server.mjs` and `ui/*.html`) and configures `"command": "node"` in `mcp_config.json`, so **Google Antigravity App (`v2.34.0+`)** automatically runs it using its bundled Node.js runtime.

### Method 1: Install via `agy` CLI or Git (Recommended)

Install directly from GitHub with the Antigravity CLI:

```bash
agy plugin install https://github.com/jyzhu-lab/antigravity-office-viewer
```

Or clone directly into Antigravity's user plugins directory:

**Windows (PowerShell):**
```powershell
git clone https://github.com/jyzhu-lab/antigravity-office-viewer.git "$env:USERPROFILE\.gemini\config\plugins\office-viewer"
```

**macOS / Linux:**
```bash
git clone https://github.com/jyzhu-lab/antigravity-office-viewer.git ~/.gemini/config/plugins/office-viewer
```

> [!TIP]
> If you installed via `git clone`, updating to the latest release is a single `git pull` inside your `office-viewer` plugin directory, followed by restarting the MCP server in **Customizations → Installed → Office Viewer**.

### Method 2: One-Click Install Scripts

1. Download and extract [`office-viewer-v1.4.0.zip`](https://github.com/jyzhu-lab/antigravity-office-viewer/releases/latest) (or clone this repository).
2. Run the script for your OS:
   - **Windows**: Double-click [`install_windows.bat`](./install_windows.bat) (copies only runtime files into `%USERPROFILE%\.gemini\config\plugins\office-viewer` and runs `agy plugin validate --strict` if `agy` is in `PATH`).
   - **macOS / Linux**: Run [`install_mac_linux.sh`](./install_mac_linux.sh):
     ```bash
     bash install_mac_linux.sh
     ```

### Method 3: Manual Copy (User-Level or Workspace-Level)

Download and extract [`office-viewer-v1.4.0.zip`](https://github.com/jyzhu-lab/antigravity-office-viewer/releases/latest), then copy the `office-viewer/` folder (containing `plugin.json`, `mcp_config.json`, `assets/`, `server/`, and `ui/`) into:

- **Windows (global)**: `%USERPROFILE%\.gemini\config\plugins\office-viewer\`
- **macOS / Linux (global)**: `~/.gemini/config/plugins/office-viewer/`
- **Workspace-only (any OS)**: `<your-workspace>/.agents/plugins/office-viewer/`

### Activating & Uninstalling

- **Activate**: Open or return to **Antigravity App (`v2.34.0+`)**. If Antigravity was already open, go to **Customizations → Installed → Office Viewer** and restart the MCP server (or restart Antigravity once).
- **Uninstall**: Disable/remove **Office Viewer** under **Customizations → Installed**, or delete the `office-viewer` plugin directory.

## Usage

### Automatic Click-to-Preview

Once installed, Office Viewer registers `file` entrypoints for `.docx`, `.doc`, `.xlsx`, `.xlsm`, `.xls`, `.pptx`, and `.ppt`. Simply **click any supported Office file** in Antigravity's workspace file tree or a clickable file link in chat — it opens automatically inside Antigravity's side panel.

### Starter Prompts

You can also invoke any viewer directly from chat (opening the interactive file locator & drag-and-drop dropzone even before selecting a workspace file):

- *"Open the Word Document Viewer to preview a .docx or .doc file (including MathType equations or >10 MiB files)"*
- *"Open the Excel Spreadsheet Viewer to browse sheets, formulas, and filter rows in an .xlsx/.xlsm/.xls workbook"*
- *"Open the PowerPoint Viewer to inspect slides, speaker notes, and export a high-fidelity PDF from a .pptx/.ppt deck"*

### Keyboard Shortcuts

| Viewer | Shortcut | Action |
| :--- | :--- | :--- |
| **All Viewers** | `Ctrl+F` / `Cmd+F` | Focus the in-viewer search box |
| **Word** | `Enter` / `Shift+Enter` / `Esc` | Next match / previous match / clear search highlights |
| **PowerPoint** | `→` `↓` `PageDown` `Space` | Next slide |
| **PowerPoint** | `←` `↑` `PageUp` | Previous slide |
| **PowerPoint** | `Home` / `End` | Jump to first / last slide |
| **PowerPoint** | `Enter` / `Shift+Enter` / `Esc` | Cycle matching slides / clear deck search |

## How It Works

Office Viewer follows the standard [MCP Apps](https://github.com/modelcontextprotocol/ext-apps) architecture inside Antigravity — pairing three single-file sandboxed HTML viewers (`ui://office-viewer/*.html`) with one local stdio MCP server (`server/server.mjs`):

```mermaid
flowchart LR
    Host["Antigravity Desktop App<br/>(Side Panel + File Tree)"]
    UI["Sandboxed MCP App UIs<br/>ui://office-viewer/<br/>docx / xlsx / ppt .html"]
    Server["Local Stdio MCP Server<br/>server/server.mjs<br/>(Bundled Node.js)"]
    JS["Pure-JS Offline Parsers<br/>docx-preview · JSZip · SheetJS<br/>(Win / macOS / Linux)"]
    WinGDI["Windows Built-in GDI+<br/>System.Drawing.Metafile<br/>(360 DPI WMF/EMF -> PNG)"]
    WinCOM["Local Office / WPS COM<br/>Word / PowerPoint<br/>(.doc · PPT Slides · PDF)"]
    Cache["Local Disk Cache<br/>PLUGIN_DATA/cache or<br/>OFFICE_VIEWER_CACHE_DIR"]

    Host -- "Click Office file<br/>(antigravity-file://)" --> UI
    UI -- "In-browser render" --> JS
    UI <-- "App-only MCP tools<br/>(512 KiB chunks / RPC)" --> Server
    Server -- "Batch WMF/EMF" --> WinGDI
    Server -- "Optional silent COM" --> WinCOM
    Server <--> Cache
    UI -. "toggle-aux-pane<br/>(High-Fidelity PDF)" .-> Host
```

## Platform Compatibility

Office Viewer clearly separates **pure offline cross-platform rendering** from **Windows-enhanced capabilities** that leverage built-in Windows GDI+ or locally installed Microsoft Office / WPS Office COM:

| Capability | Windows (No Office) | Windows + MS Office / WPS | macOS / Linux |
| :--- | :---: | :---: | :---: |
| **Word `.docx` inline preview** (paginated/flow, outline, search, dark paper, >10 MiB chunked/drop) | ✅ Full | ✅ Full | ✅ Full |
| **MathType / WMF / EMF 360 DPI inline rendering** (Windows built-in GDI+, no Word required) | ✅ Full | ✅ Full | ⚠️ Skipped (requires Windows GDI+) |
| **Excel `.xlsx` / `.xlsm` / `.xls`** (sheets, merges, formula bar, filter, TSV, >10 MiB) | ✅ Full | ✅ Full | ✅ Full |
| **Legacy Word `.doc` auto-conversion** | ❌ Requires Word/WPS COM | ✅ Full (Word / WPS Writer) | ❌ Windows COM only |
| **Word one-click High-Fidelity PDF** | ❌ Requires Word/WPS COM | ✅ Full (Word / WPS Writer) | ❌ Windows COM only |
| **PowerPoint `.pptx` / `.ppt` slide & PDF rendering** | ❌ Requires PPT/WPS COM | ✅ Full (PowerPoint / WPS Presentation) | ❌ Windows COM only |
| **Open file in system default app** (`explorer.exe` / `open` / `xdg-open`) | ✅ Full | ✅ Full | ✅ Full |

> [!NOTE]
> Antigravity's custom MCP App file viewer interface is rendered inside the **Antigravity Desktop App (`v2.34.0+`)**. Plain CLI sessions do not render interactive HTML side panels.

## Configuration

### Environment Variables

| Variable | Default Resolution Order | Purpose |
| :--- | :--- | :--- |
| `OFFICE_VIEWER_CACHE_DIR` | 1. `OFFICE_VIEWER_CACHE_DIR`<br/>2. `--data-dir` (`${PLUGIN_DATA}/cache`)<br/>3. `<os.tmpdir()>/antigravity-office-viewer-cache` | Custom directory for cached PDFs, converted `.docx` files, rendered PPT slide folders, and temporary `_tmp/` staging. Useful on Windows if you want to keep cache files off the `C:` drive. |
| `OFFICE_VIEWER_SEARCH_ROOTS` | Optional; prepended before existing `~/Desktop`, `~/Documents`, `~/Downloads`, and `~/OneDrive` | Extra root folders (separated by `;` on Windows or `:` on macOS/Linux) scanned by the Large-File Auto-Locator (up to depth 6, 2.5 s timeout). |

You can set these either as OS environment variables or inside your installed `mcp_config.json` under `"env"` (do not override `PLUGIN_ROOT` or `PLUGIN_DATA`, which Antigravity injects automatically):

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

### MCP Tools & UI Resources Reference

<details>
<summary><strong>Click to expand all 14 MCP tools (3 file entrypoints + 11 app-only helpers) and 3 UI resources</strong></summary>

#### File Entrypoint Tools (Model & File-Tree Visible)
| Tool | UI Resource | Registered Extensions |
| :--- | :--- | :--- |
| `view_docx` | `ui://office-viewer/docx-viewer.html` | `.docx`, `.doc` |
| `view_xlsx` | `ui://office-viewer/xlsx-viewer.html` | `.xlsx`, `.xlsm`, `.xls` |
| `view_ppt` | `ui://office-viewer/ppt-viewer.html` | `.pptx`, `.ppt` |

#### App-Only Helper Tools (`ui.visibility: ["app"]`)
| Tool | Role |
| :--- | :--- |
| `ov_locate_file` | Finds matching Office files with tiered scoping (active MCP workspace roots → pinned project directory → broad fallback) and optional `&gt;10 MiB` size filtering (skips `~$*`, `node_modules`, `.git`; 2.5 s budget). |
| `ov_set_pinned_dir` | Saves or clears a preferred project directory so future large-file lookups search only that project first. |
| `ov_read_file_chunk` | Reads local Office files in `512 KiB` chunks (`base64`) to bypass Antigravity's `10 MiB` single-resource cap. |
| `ov_stage_temp_chunk` | Streams in-memory file chunks (`480 KiB`) into `<cache>/_tmp` for local COM conversion when no disk path is known. |
| `ov_convert_metafiles` | Batch-converts `.wmf`/`.emf` vector metafiles (MathType/OLE equations) to 360 DPI transparent PNGs via Windows GDI+. |
| `ov_convert_doc_to_docx` | Converts legacy `.doc` to cached `.docx` via Word / WPS Writer COM. |
| `ov_convert_docx_to_pdf` | Exports `.docx`/`.doc` to cached (or beside-original) PDF via Word / WPS Writer COM. |
| `ov_render_ppt_slides` | Exports `.pptx`/`.ppt` slides (`1440 px` PNGs) plus titles, body/table text, and speaker notes via PowerPoint / WPS COM. |
| `ov_get_ppt_slide` | Serves one cached rendered slide PNG by `cacheKey` and 1-based slide `index`. |
| `ov_convert_ppt_to_pdf` | Exports `.pptx`/`.ppt` to cached (or beside-original) PDF via PowerPoint / WPS Presentation COM. |
| `ov_open_external` | Opens a local Office or PDF file in the user's default OS application (`explorer.exe` / `open` / `xdg-open`). |

</details>

## Privacy & Security

> [!IMPORTANT]
> **100% Local & Offline — Zero Telemetry, Zero Cloud Uploads, Zero App Patching.**
> - All parsing, metafile rendering, and optional Office COM conversion execute strictly on your local machine.
> - Office Viewer is a standard, sandboxed Antigravity plugin — it never modifies Antigravity binaries (`.asar`), never requires admin privileges, and ships zero precompiled native binaries.
> - File reads and external opens enforce strict Office/PDF extension allowlists; temporary staging copies created for COM conversion are deleted immediately after processing.

## FAQ

<details>
<summary><strong>Why do files over 10 MiB show the Large-File Breakthrough panel?</strong></summary>

Antigravity's built-in `antigravity-file://` resource bridge caps single-shot file payloads at `10 MiB`. When a larger file is clicked, Office Viewer automatically catches that limit and lets you either (1) click one of the auto-located local files for `512 KiB` chunked streaming (or direct Word/PowerPoint PDF export), (2) paste its local path/folder, or (3) drag and drop the file directly into the viewer with no `10 MiB` limit.

</details>

<details>
<summary><strong>Do MathType equations in .docx require Microsoft Word or MathType to be installed?</strong></summary>

**No.** On Windows, `.docx` files saved by Word/MathType already embed `.wmf`/`.emf` vector preview images for each equation. Office Viewer renders those metafiles directly to 360 DPI transparent PNGs using Windows' built-in `.NET` GDI+ (`System.Drawing`), with zero Word or MathType installation required. On macOS/Linux, GDI+ is unavailable so `.wmf`/`.emf` previews are skipped gracefully without breaking the rest of the document.

</details>

<details>
<summary><strong>When I click "High-Fidelity PDF", why does it sometimes ask to save beside the original file?</strong></summary>

Antigravity's side-pane PDF viewer (`com.google.antigravity/toggle-aux-pane`) can restrict opening files located outside your active workspace. If your cache directory is outside the current workspace, Office Viewer offers two one-click fallbacks: generate a sibling `.pdf` next to the original document (so Antigravity opens it in the side pane) or open the cached PDF in your system PDF reader.

</details>

<details>
<summary><strong>How do I clear cached files or move cache off the C: drive?</strong></summary>

Cache files are pruned automatically (7-day retention; max 60 PDF/DOCX files and 25 PPT decks). To move all cache files to another drive, set `OFFICE_VIEWER_CACHE_DIR` in your OS environment variables or in `mcp_config.json` (see [Configuration](#configuration)). You can safely delete the cache directory at any time.

</details>

<details>
<summary><strong>Installed the plugin, but clicking a .docx/.xlsx/.pptx does not open Office Viewer?</strong></summary>

1. Confirm you are running **Google Antigravity App `v2.34.0+`**.
2. Open **Customizations → Installed** in Antigravity, check that **Office Viewer** is enabled, and click **Restart MCP** (or restart Antigravity once).
3. If `agy` CLI is installed, verify the install folder with:
   ```bash
   agy plugin validate ~/.gemini/config/plugins/office-viewer --strict
   ```

</details>

## Development

<details>
<summary><strong>Build from source & validate locally</strong></summary>

Requirements: Node.js `v20+` and `npm`.

```bash
git clone https://github.com/jyzhu-lab/antigravity-office-viewer.git
cd antigravity-office-viewer
npm install
npm run build
```

`build.mjs` uses `esbuild` to bundle:
- `src/server.ts` → `server/server.mjs` (self-contained Node 20 ESM server)
- `src/{docx,xlsx,ppt}-viewer.ts` + `src/{docx,xlsx,ppt}-viewer.html` → single-file `ui/{docx,xlsx,ppt}-viewer.html`

Validate strict Antigravity plugin compliance:

```bash
agy plugin validate . --strict
```

</details>

## License

This project is licensed under the [MIT License](./LICENSE) — © 2026 [JY Zhu](https://github.com/jyzhu-lab).

---

<div align="center">

If **Office Viewer** saves you time inside Antigravity, consider giving the repo a ⭐ on [GitHub](https://github.com/jyzhu-lab/antigravity-office-viewer)!

</div>
