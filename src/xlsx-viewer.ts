import {
  App,
  applyDocumentTheme,
  applyHostStyleVariables,
} from "@modelcontextprotocol/ext-apps";
import * as XLSX from "xlsx";

interface FilePayload {
  name?: string;
  resourceUri?: string;
}

interface LocatedFile {
  path: string;
  name: string;
  dir: string;
  sizeBytes: number;
  mtimeMs: number;
  mtimeIso: string;
}

const ROWS_PER_PAGE = 500;
const MAX_COLS = 120;

const el = {
  fileName: document.getElementById("file-name") as HTMLSpanElement,
  fileMeta: document.getElementById("file-meta") as HTMLSpanElement,
  searchInput: document.getElementById("search-input") as HTMLInputElement,
  btnFilterOnly: document.getElementById("btn-filter-only") as HTMLButtonElement,
  btnCopyTsv: document.getElementById("btn-copy-tsv") as HTMLButtonElement,
  cellAddr: document.getElementById("cell-addr") as HTMLSpanElement,
  cellFormula: document.getElementById("cell-formula") as HTMLInputElement,
  sheetTabs: document.getElementById("sheet-tabs") as HTMLDivElement,
  tableHost: document.getElementById("table-host") as HTMLDivElement,
  pagerBar: document.getElementById("pager-bar") as HTMLDivElement,
  btnPrevPage: document.getElementById("btn-prev-page") as HTMLButtonElement,
  btnNextPage: document.getElementById("btn-next-page") as HTMLButtonElement,
  pageInfo: document.getElementById("page-info") as HTMLSpanElement,
  stateOverlay: document.getElementById("state-overlay") as HTMLDivElement,
  statusLeft: document.getElementById("status-left") as HTMLSpanElement,
  statusRight: document.getElementById("status-right") as HTMLSpanElement,
};

let connected = false;
let pendingFile: FilePayload | null = null;
let loadedUri: string | null = null;
let currentFileName = "";
let workbook: XLSX.WorkBook | null = null;
let activeSheetName = "";
let currentPage = 0;
let filterOnly = false;
let searchQuery = "";

function formatBytes(bytes: number): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

function formatTime(iso: string): string {
  try {
    const d = new Date(iso);
    const pad = (n: number) => String(n).padStart(2, "0");
    return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}`;
  } catch {
    return iso;
  }
}

function decodeBase64ToUint8Array(base64: string): Uint8Array {
  const bin = atob(base64);
  const len = bin.length;
  const out = new Uint8Array(len);
  for (let i = 0; i < len; i++) {
    out[i] = bin.charCodeAt(i);
  }
  return out;
}

function escapeHtml(s: string): string {
  return s
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function showLoading(title: string, subtitle = "", progressPct?: number) {
  el.stateOverlay.classList.remove("hidden");
  const progressHtml =
    typeof progressPct === "number"
      ? `<div class="progress-track"><div class="progress-fill" style="width:${Math.max(0, Math.min(100, progressPct))}%"></div></div>`
      : "";
  el.stateOverlay.innerHTML = `
    <div class="state-card">
      <div class="spinner"></div>
      <div class="state-title">${escapeHtml(title)}</div>
      ${subtitle ? `<div class="state-sub">${escapeHtml(subtitle)}</div>` : ""}
      ${progressHtml}
    </div>
  `;
}

function hideOverlay() {
  el.stateOverlay.classList.add("hidden");
}

async function callToolJson<T>(name: string, args: Record<string, unknown>): Promise<T> {
  const res = await app.callServerTool({ name, arguments: args });
  if (res.isError) {
    const msg =
      (res.structuredContent as { error?: string } | undefined)?.error ||
      (res.content?.[0] && "text" in res.content[0] ? res.content[0].text : "Tool call failed");
    throw new Error(msg);
  }
  return (res.structuredContent ?? {}) as T;
}

function renderSheetTabs() {
  el.sheetTabs.innerHTML = "";
  if (!workbook) return;
  for (const name of workbook.SheetNames) {
    const btn = document.createElement("button");
    btn.className = "sheet-tab" + (name === activeSheetName ? " active" : "");
    btn.textContent = name;
    btn.title = name;
    btn.addEventListener("click", () => {
      activeSheetName = name;
      currentPage = 0;
      renderSheetTabs();
      renderActiveSheet();
    });
    el.sheetTabs.appendChild(btn);
  }
}

function renderActiveSheet() {
  if (!workbook || !activeSheetName) return;
  const ws = workbook.Sheets[activeSheetName];
  if (!ws || !ws["!ref"]) {
    el.tableHost.innerHTML = `<div class="empty-sheet">此工作表为空</div>`;
    el.pagerBar.classList.add("hidden");
    el.statusLeft.textContent = `${activeSheetName} · 0 行 × 0 列`;
    return;
  }

  const range = XLSX.utils.decode_range(ws["!ref"]);
  const totalRows = range.e.r - range.s.r + 1;
  const totalCols = Math.min(MAX_COLS, range.e.c - range.s.c + 1);
  const colTruncated = range.e.c - range.s.c + 1 > MAX_COLS;

  const mergeSpan = new Map<string, { rs: number; cs: number }>();
  const mergeCovered = new Set<string>();
  const merges = ws["!merges"] || [];
  if (!filterOnly) {
    for (const m of merges) {
      mergeSpan.set(`${m.s.r}:${m.s.c}`, {
        rs: m.e.r - m.s.r + 1,
        cs: m.e.c - m.s.c + 1,
      });
      for (let r = m.s.r; r <= m.e.r; r++) {
        for (let c = m.s.c; c <= m.e.c; c++) {
          if (r === m.s.r && c === m.s.c) continue;
          mergeCovered.add(`${r}:${c}`);
        }
      }
    }
  }

  const qLower = searchQuery.trim().toLowerCase();
  const rowIndices: number[] = [];
  if (qLower && filterOnly) {
    for (let r = range.s.r; r <= range.e.r; r++) {
      let matched = false;
      for (let c = range.s.c; c < range.s.c + totalCols; c++) {
        const addr = XLSX.utils.encode_cell({ r, c });
        const cell = ws[addr];
        if (!cell) continue;
        const txt = XLSX.utils.format_cell(cell);
        if (txt.toLowerCase().includes(qLower)) {
          matched = true;
          break;
        }
      }
      if (matched || r === range.s.r) rowIndices.push(r);
    }
  } else {
    for (let r = range.s.r; r <= range.e.r; r++) {
      rowIndices.push(r);
    }
  }

  const totalPages = Math.max(1, Math.ceil(rowIndices.length / ROWS_PER_PAGE));
  if (currentPage >= totalPages) currentPage = totalPages - 1;
  const start = currentPage * ROWS_PER_PAGE;
  const pageRows = rowIndices.slice(start, start + ROWS_PER_PAGE);

  if (totalPages > 1) {
    el.pagerBar.classList.remove("hidden");
    el.pageInfo.textContent = `第 ${currentPage + 1} / ${totalPages} 页（显示 ${start + 1}–${start + pageRows.length} 行，共 ${rowIndices.length.toLocaleString()} 行）`;
    el.btnPrevPage.disabled = currentPage <= 0;
    el.btnNextPage.disabled = currentPage >= totalPages - 1;
  } else {
    el.pagerBar.classList.add("hidden");
  }

  const parts: string[] = ['<table class="xlsx-grid"><thead><tr><th class="corner-th"></th>'];
  for (let c = range.s.c; c < range.s.c + totalCols; c++) {
    parts.push(`<th>${XLSX.utils.encode_col(c)}</th>`);
  }
  parts.push("</tr></thead><tbody>");

  let matchCount = 0;
  for (const r of pageRows) {
    parts.push(`<tr><td class="row-num">${r + 1}</td>`);
    for (let c = range.s.c; c < range.s.c + totalCols; c++) {
      const key = `${r}:${c}`;
      if (mergeCovered.has(key)) continue;

      const span = mergeSpan.get(key);
      const addr = XLSX.utils.encode_cell({ r, c });
      const cell = ws[addr];
      const text = cell ? XLSX.utils.format_cell(cell) : "";
      const isNum = cell && cell.t === "n";
      const isMatch = qLower && text.toLowerCase().includes(qLower);
      if (isMatch) matchCount++;

      const classes: string[] = [];
      if (isNum) classes.push("num");
      if (isMatch) classes.push("match");
      const spanAttrs =
        span
          ? (span.rs > 1 ? ` rowspan="${span.rs}"` : "") +
            (span.cs > 1 ? ` colspan="${span.cs}"` : "")
          : "";
      const clsAttr = classes.length ? ` class="${classes.join(" ")}"` : "";
      parts.push(`<td data-addr="${addr}"${clsAttr}${spanAttrs}>${escapeHtml(text)}</td>`);
    }
    parts.push("</tr>");
  }
  parts.push("</tbody></table>");
  el.tableHost.innerHTML = parts.join("");

  const matchSuffix = qLower ? ` · 本页匹配 ${matchCount} 处` : "";
  const truncSuffix = colTruncated ? `（仅显示前 ${MAX_COLS} 列）` : "";
  el.statusLeft.textContent = `${activeSheetName} · ${totalRows.toLocaleString()} 行 × ${(range.e.c - range.s.c + 1).toLocaleString()} 列${truncSuffix}${matchSuffix}`;
}

function applyWorkbookBytes(bytes: Uint8Array, displayName: string) {
  currentFileName = displayName;
  el.fileName.textContent = displayName;
  el.fileMeta.textContent = formatBytes(bytes.byteLength);
  workbook = XLSX.read(bytes, { type: "array", cellFormula: true, cellDates: true });
  if (!workbook.SheetNames.length) {
    throw new Error("工作簿中不包含任何工作表。");
  }
  activeSheetName = workbook.SheetNames[0];
  currentPage = 0;
  hideOverlay();
  renderSheetTabs();
  renderActiveSheet();
}

async function loadLocalFileChunked(filePath: string) {
  showLoading("正在分片读取大工作簿…", filePath, 0);
  try {
    const first = await callToolJson<{
      fileName: string;
      totalSize: number;
      done: boolean;
      base64: string;
    }>("ov_read_file_chunk", { filePath, offset: 0 });

    const totalSize = first.totalSize;
    currentFileName = first.fileName || currentFileName;
    el.fileName.textContent = currentFileName;
    el.fileName.title = filePath;
    el.fileMeta.textContent = formatBytes(totalSize);

    const assembled = new Uint8Array(totalSize);
    let offset = 0;
    const firstBytes = decodeBase64ToUint8Array(first.base64);
    assembled.set(firstBytes, offset);
    offset += firstBytes.byteLength;
    let done = first.done;

    while (!done && offset < totalSize) {
      const pct = Math.round((offset / totalSize) * 100);
      showLoading(
        "正在分片读取大工作簿…",
        `${formatBytes(offset)} / ${formatBytes(totalSize)} (${pct}%)`,
        pct
      );
      const chunk = await callToolJson<{ done: boolean; base64: string }>(
        "ov_read_file_chunk",
        { filePath, offset }
      );
      const b = decodeBase64ToUint8Array(chunk.base64);
      assembled.set(b, offset);
      offset += b.byteLength;
      done = chunk.done || b.byteLength === 0;
    }

    showLoading("正在解析工作表数据…", currentFileName);
    await new Promise((r) => setTimeout(r, 20));
    applyWorkbookBytes(assembled, currentFileName);
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    void showLargeFilePanel(`分片读取失败：${msg}`);
  }
}

async function loadBrowserFile(file: File) {
  showLoading("正在解析本地工作簿…", `${file.name} (${formatBytes(file.size)})`);
  try {
    const ab = await file.arrayBuffer();
    applyWorkbookBytes(new Uint8Array(ab), file.name);
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    void showLargeFilePanel(`解析失败：${msg}`);
  }
}

async function showLargeFilePanel(reasonText?: string, customSearchPath?: string) {
  el.stateOverlay.classList.remove("hidden");
  el.stateOverlay.innerHTML = `
    <div class="state-card large-card">
      <div class="state-badge">大文件突破模式（突破 10 MiB 限制）</div>
      <div class="state-title">${escapeHtml(currentFileName || "Excel 工作簿")}</div>
      <div class="state-detail">${escapeHtml(reasonText || "文件超出默认 10 MiB 通道上限，可通过分片直读或本地拖入预览。")}</div>

      <div class="lf-section">
        <div class="lf-label">1. 本机自动定位结果</div>
        <div id="lf-matches" class="lf-matches"><div class="lf-muted">正在搜索同名工作簿…</div></div>
      </div>

      <div class="lf-section">
        <div class="lf-label">2. 手动粘贴文件路径或所在文件夹</div>
        <div class="lf-path-row">
          <input id="lf-path-input" type="text" placeholder="例如 /path/to/Data.xlsx 或 D:\\Docs\\Data.xlsx" value="${escapeHtml(customSearchPath || "")}" />
          <button id="lf-path-go" class="btn-secondary">定位</button>
        </div>
      </div>

      <div class="lf-section">
        <div class="lf-label">3. 或直接拖入 / 选择本地 .xlsx / .xlsm / .xls（无 10 MiB 上限）</div>
        <label id="lf-dropzone" class="lf-dropzone">
          <input id="lf-file-input" type="file" accept=".xlsx,.xlsm,.xls" style="display:none" />
          <span>点击选择本地工作簿，或直接拖拽到此处</span>
        </label>
      </div>
    </div>
  `;

  const pathInput = document.getElementById("lf-path-input") as HTMLInputElement;
  const pathGo = document.getElementById("lf-path-go") as HTMLButtonElement;
  const dropzone = document.getElementById("lf-dropzone") as HTMLLabelElement;
  const fileInput = document.getElementById("lf-file-input") as HTMLInputElement;

  const triggerLocate = async (customPath?: string) => {
    const host = document.getElementById("lf-matches");
    if (!host) return;
    host.innerHTML = `<div class="lf-muted">正在搜索…</div>`;
    try {
      const res = await callToolJson<{ matches: LocatedFile[] }>("ov_locate_file", {
        filename: currentFileName || "",
        customPath: customPath || undefined,
      });
      const excelMatches = res.matches.filter((m) => /\.(xlsx|xlsm|xls)$/i.test(m.name));
      if (!excelMatches.length) {
        host.innerHTML = `<div class="lf-muted">未找到同名工作簿，请粘贴路径或直接拖入文件。</div>`;
        return;
      }
      host.innerHTML = "";
      for (const m of excelMatches) {
        const row = document.createElement("div");
        row.className = "lf-match-item";
        row.innerHTML = `
          <div class="lf-match-info">
            <div class="lf-match-name">${escapeHtml(m.name)} <span class="lf-size">${escapeHtml(formatBytes(m.sizeBytes))}</span></div>
            <div class="lf-match-path" title="${escapeHtml(m.path)}">${escapeHtml(m.dir)} · ${escapeHtml(formatTime(m.mtimeIso))}</div>
          </div>
          <div class="lf-match-btns">
            <button class="btn-primary act-chunk">分片直读渲染</button>
            <button class="btn-ghost act-ext">本机 Excel 打开</button>
          </div>
        `;
        row.querySelector(".act-chunk")?.addEventListener("click", () => {
          void loadLocalFileChunked(m.path);
        });
        row.querySelector(".act-ext")?.addEventListener("click", () => {
          void callToolJson("ov_open_external", { filePath: m.path });
        });
        host.appendChild(row);
      }
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      host.innerHTML = `<div class="lf-muted">自动搜索未就绪（${escapeHtml(msg)}），可直接使用下方本地拖入读取。</div>`;
    }
  };

  pathGo.addEventListener("click", () => void triggerLocate(pathInput.value.trim()));
  pathInput.addEventListener("keydown", (e) => {
    if (e.key === "Enter") void triggerLocate(pathInput.value.trim());
  });
  fileInput.addEventListener("change", () => {
    const f = fileInput.files?.[0];
    if (f) void loadBrowserFile(f);
  });
  dropzone.addEventListener("dragover", (e) => {
    e.preventDefault();
    dropzone.classList.add("drag-over");
  });
  dropzone.addEventListener("dragleave", () => dropzone.classList.remove("drag-over"));
  dropzone.addEventListener("drop", (e) => {
    e.preventDefault();
    dropzone.classList.remove("drag-over");
    const f = e.dataTransfer?.files?.[0];
    if (f) void loadBrowserFile(f);
  });

  void triggerLocate(customSearchPath);
}

el.tableHost.addEventListener("click", (e) => {
  const td = (e.target as HTMLElement).closest("td[data-addr]") as HTMLTableCellElement | null;
  if (!td || !workbook || !activeSheetName) return;
  for (const s of el.tableHost.querySelectorAll("td.selected")) {
    s.classList.remove("selected");
  }
  td.classList.add("selected");
  const addr = td.dataset.addr || "";
  const ws = workbook.Sheets[activeSheetName];
  const cell = ws?.[addr];
  el.cellAddr.textContent = addr;
  if (!cell) {
    el.cellFormula.value = "";
  } else if (cell.f) {
    el.cellFormula.value = `=${cell.f}   ➜   ${XLSX.utils.format_cell(cell)}`;
  } else {
    el.cellFormula.value = XLSX.utils.format_cell(cell);
  }
});

async function loadFile(file: FilePayload | null | undefined) {
  if (!file?.resourceUri) return;
  if (loadedUri === file.resourceUri && workbook) return;

  loadedUri = file.resourceUri;
  currentFileName = file.name || "workbook.xlsx";
  el.fileName.textContent = currentFileName;
  el.fileName.title = currentFileName;
  el.fileMeta.textContent = "读取中…";
  showLoading("正在解析 Excel 工作簿…", currentFileName);

  try {
    const result = await app.readServerResource({ uri: file.resourceUri });
    const first = result?.contents?.[0];
    if (!first) throw new Error("宿主未返回文件内容。");

    let bytes: Uint8Array;
    if ("blob" in first && typeof first.blob === "string") {
      bytes = decodeBase64ToUint8Array(first.blob);
    } else if ("text" in first && typeof first.text === "string") {
      bytes = new TextEncoder().encode(first.text);
    } else {
      throw new Error("宿主返回了不支持的资源内容格式。");
    }

    applyWorkbookBytes(bytes, currentFileName);
  } catch (err) {
    loadedUri = null;
    const msg = err instanceof Error ? err.message : String(err);
    const isTooLarge = /10\s*m|size|limit|large|exceed|too big/i.test(msg);
    el.fileMeta.textContent = isTooLarge ? "> 10 MiB" : "直读受限";
    void showLargeFilePanel(
      isTooLarge
        ? `该工作簿超过 Antigravity 默认 10 MiB 上限（${msg}）。可通过下方一键分片直读或本地拖入预览：`
        : `默认通道未能直接读取（${msg}）。你可以通过下方大文件通道继续预览：`
    );
  }
}

function extractFileFromInput(args: unknown): FilePayload | null {
  if (!args || typeof args !== "object") return null;
  const rec = args as Record<string, unknown>;
  if (rec.file && typeof rec.file === "object") {
    const f = rec.file as Record<string, unknown>;
    if (typeof f.resourceUri === "string") {
      return {
        name: typeof f.name === "string" ? f.name : undefined,
        resourceUri: f.resourceUri,
      };
    }
  }
  return null;
}

function handleIncomingFile(file: FilePayload | null) {
  if (!file?.resourceUri) return;
  pendingFile = file;
  if (connected) {
    void loadFile(file);
  }
}

function applyTheme(ctx: ReturnType<App["getHostContext"]>) {
  if (!ctx) return;
  if (ctx.theme) applyDocumentTheme(ctx.theme);
  if (ctx.styles?.variables) applyHostStyleVariables(ctx.styles.variables);
}

let searchTimer: number | undefined;
el.searchInput.addEventListener("input", () => {
  window.clearTimeout(searchTimer);
  searchTimer = window.setTimeout(() => {
    searchQuery = el.searchInput.value;
    currentPage = 0;
    renderActiveSheet();
  }, 180);
});

el.btnFilterOnly.addEventListener("click", () => {
  filterOnly = !filterOnly;
  el.btnFilterOnly.classList.toggle("active", filterOnly);
  currentPage = 0;
  renderActiveSheet();
});

el.btnPrevPage.addEventListener("click", () => {
  if (currentPage > 0) {
    currentPage--;
    renderActiveSheet();
  }
});

el.btnNextPage.addEventListener("click", () => {
  currentPage++;
  renderActiveSheet();
});

el.btnCopyTsv.addEventListener("click", async () => {
  if (!workbook || !activeSheetName) return;
  const ws = workbook.Sheets[activeSheetName];
  if (!ws) return;
  const tsv = XLSX.utils.sheet_to_csv(ws, { FS: "\t" });
  let ok = false;
  try {
    await navigator.clipboard.writeText(tsv);
    ok = true;
  } catch {
    try {
      const ta = document.createElement("textarea");
      ta.value = tsv;
      ta.style.position = "fixed";
      ta.style.opacity = "0";
      document.body.appendChild(ta);
      ta.select();
      ok = document.execCommand("copy");
      ta.remove();
    } catch {
      ok = false;
    }
  }
  const prev = el.btnCopyTsv.textContent;
  el.btnCopyTsv.textContent = ok ? "已复制" : "复制失败";
  setTimeout(() => {
    el.btnCopyTsv.textContent = prev || "复制表格";
  }, 1500);
});

window.addEventListener("keydown", (e) => {
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "f") {
    e.preventDefault();
    el.searchInput.focus();
    el.searchInput.select();
  }
});

const app = new App(
  { name: "OfficeExcelViewer", version: "1.3.0" },
  {},
  { autoResize: false }
);

app.ontoolinput = (params) => {
  handleIncomingFile(extractFileFromInput(params?.arguments));
};

app.ontoolresult = (result) => {
  handleIncomingFile(extractFileFromInput(result?.structuredContent));
};

app.onhostcontextchanged = (ctx) => {
  applyTheme(ctx);
};

async function boot() {
  showLoading("正在连接 Antigravity…");
  try {
    await app.connect();
    connected = true;
    applyTheme(app.getHostContext());
    if (pendingFile) {
      await loadFile(pendingFile);
    } else {
      void showLargeFilePanel("点击文件树中的 .xlsx / .xlsm 自动预览，或直接在此选择/拖入大工作簿。");
    }
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    void showLargeFilePanel(`宿主连接异常：${msg}`);
  }
}

void boot();
