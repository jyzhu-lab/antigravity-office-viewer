import crypto from "node:crypto";
import { execFile, spawn } from "node:child_process";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";
import { promisify } from "node:util";
import { Server } from "@modelcontextprotocol/sdk/server/index.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import {
  CallToolRequestSchema,
  ListResourcesRequestSchema,
  ListToolsRequestSchema,
  ReadResourceRequestSchema,
} from "@modelcontextprotocol/sdk/types.js";

const execFileAsync = promisify(execFile);

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const UI_DIR = path.resolve(__dirname, "..", "ui");

function getArgValue(flag: string): string | undefined {
  const idx = process.argv.indexOf(flag);
  if (idx !== -1 && idx + 1 < process.argv.length) return process.argv[idx + 1];
  const prefix = `${flag}=`;
  const hit = process.argv.find((a) => a.startsWith(prefix));
  return hit ? hit.slice(prefix.length) : undefined;
}

// Resolve cache dir portably across platforms:
// 1. OFFICE_VIEWER_CACHE_DIR env var -> 2. --data-dir (${PLUGIN_DATA}/cache) -> 3. OS temp dir
const PLUGIN_DATA_ARG = getArgValue("--data-dir");
const ENV_CACHE_DIR = process.env.OFFICE_VIEWER_CACHE_DIR?.trim();
const DEFAULT_CACHE_DIR = ENV_CACHE_DIR
  ? cleanUserPath(ENV_CACHE_DIR)
  : PLUGIN_DATA_ARG
  ? path.join(PLUGIN_DATA_ARG, "cache")
  : path.join(os.tmpdir(), "antigravity-office-viewer-cache");

const TMP_DIR = path.join(DEFAULT_CACHE_DIR, "_tmp");

const MIME_MCP_APP = "text/html;profile=mcp-app";
const DOCX_UI_URI = "ui://office-viewer/docx-viewer.html";
const XLSX_UI_URI = "ui://office-viewer/xlsx-viewer.html";
const PPT_UI_URI = "ui://office-viewer/ppt-viewer.html";

const ALLOWED_OFFICE_EXTS = new Set([".docx", ".doc", ".xlsx", ".xlsm", ".xls", ".pptx", ".ppt"]);
const ALLOWED_OPEN_EXTS = new Set([".docx", ".doc", ".xlsx", ".xlsm", ".xls", ".pptx", ".ppt", ".pdf"]);
const MAX_CHUNK_BYTES = 512 * 1024; // 512 KiB raw (~683 KiB base64), safely under 1 MiB RPC cap

const SKIP_DIR_NAMES = new Set([
  "node_modules",
  ".git",
  ".svn",
  ".hg",
  "$recycle.bin",
  "system volume information",
  "npm-cache",
  "office-viewer-build",
  "office-viewer-cache",
  "__pycache__",
  ".venv",
  "venv",
  "dist",
  ".next",
]);

function ensureCacheDirs() {
  fs.mkdirSync(DEFAULT_CACHE_DIR, { recursive: true });
  fs.mkdirSync(TMP_DIR, { recursive: true });
}

function cleanUserPath(raw: string): string {
  let s = raw.trim();
  if ((s.startsWith('"') && s.endsWith('"')) || (s.startsWith("'") && s.endsWith("'"))) {
    s = s.slice(1, -1).trim();
  }
  if (s.startsWith("file:///")) {
    try {
      return fileURLToPath(s);
    } catch {
      // fall through
    }
  }
  return path.normalize(s);
}

function assertAllowedExt(filePath: string, allowed: Set<string>) {
  const ext = path.extname(filePath).toLowerCase();
  if (!allowed.has(ext)) {
    throw new Error(`Unsupported file extension "${ext}". Allowed: ${[...allowed].join(", ")}`);
  }
}

function asciiSlug(name: string): string {
  const stem = path.basename(name, path.extname(name));
  const cleaned = stem.replace(/[^A-Za-z0-9_-]+/g, "_").replace(/^_+|_+$/g, "");
  return (cleaned || "document").slice(0, 48);
}

function runPowerShell(psScript: string, extraEnv: Record<string, string>, timeoutMs = 150_000): Promise<string> {
  const encoded = Buffer.from(psScript, "utf16le").toString("base64");
  return execFileAsync(
    "powershell.exe",
    ["-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-OutputFormat", "Text", "-EncodedCommand", encoded],
    {
      env: { ...process.env, ...extraEnv },
      timeout: timeoutMs,
      windowsHide: true,
      maxBuffer: 8 * 1024 * 1024,
    }
  )
    .then((res) => res.stdout || "")
    .catch((execErr: unknown) => {
      const e = execErr as { stdout?: string; stderr?: string; message?: string };
      const out = (e.stdout || "").trim();
      const errLine = out.split(/\r?\n/).find((l) => l.startsWith("ERR:"));
      throw new Error(errLine ? errLine.slice(4).trim() : e.message || "Office COM execution failed");
    });
}

interface LocatedFile {
  path: string;
  name: string;
  dir: string;
  shortDir: string;
  sizeBytes: number;
  mtimeMs: number;
  mtimeIso: string;
}

interface LocateOptions {
  filename: string;
  customPath?: string;
  scope?: "auto" | "all";
  minSizeBytes?: number;
}

interface LocateResult {
  matches: LocatedFile[];
  hiddenSmallCount: number;
  scopeUsed: "custom" | "workspace" | "pinned" | "all";
  pinnedDir: string | null;
  activeWorkspaceRoots: string[];
  searchedRoots: string[];
}

function getPrefsPath(): string {
  ensureCacheDirs();
  return path.join(DEFAULT_CACHE_DIR, "_prefs.json");
}

function loadPinnedDir(): string | null {
  try {
    const p = getPrefsPath();
    if (!fs.existsSync(p)) return null;
    const raw = JSON.parse(fs.readFileSync(p, "utf8")) as { pinnedDir?: string };
    if (raw.pinnedDir && typeof raw.pinnedDir === "string") {
      const cleaned = cleanUserPath(raw.pinnedDir);
      if (fs.existsSync(cleaned) && fs.statSync(cleaned).isDirectory()) {
        return cleaned;
      }
    }
  } catch {
    // ignore corrupt prefs
  }
  return null;
}

function savePinnedDir(rawDir: string | null): string | null {
  const p = getPrefsPath();
  if (!rawDir || !rawDir.trim()) {
    try {
      fs.writeFileSync(p, JSON.stringify({ pinnedDir: null }, null, 2), "utf8");
    } catch {
      // ignore
    }
    return null;
  }
  const cleaned = cleanUserPath(rawDir);
  if (!fs.existsSync(cleaned)) {
    throw new Error(`Directory does not exist: ${cleaned}`);
  }
  const st = fs.statSync(cleaned);
  const resolved = st.isFile() ? path.dirname(cleaned) : cleaned;
  fs.writeFileSync(p, JSON.stringify({ pinnedDir: resolved }, null, 2), "utf8");
  return resolved;
}

function makeShortDir(dirPath: string): string {
  const parts = dirPath.split(/[\\/]+/).filter(Boolean);
  if (parts.length <= 3) return dirPath;
  return `…${path.sep}${parts.slice(-3).join(path.sep)}`;
}

async function getActiveWorkspaceRoots(): Promise<string[]> {
  try {
    const caps = server.getClientCapabilities();
    if (!caps?.roots) return [];
    const res = await Promise.race([
      server.listRoots(),
      new Promise<null>((resolve) => setTimeout(() => resolve(null), 600)),
    ]);
    if (!res || !Array.isArray(res.roots)) return [];
    const dirs: string[] = [];
    for (const r of res.roots) {
      if (!r?.uri || !r.uri.startsWith("file://")) continue;
      try {
        const local = fileURLToPath(r.uri);
        if (fs.existsSync(local) && fs.statSync(local).isDirectory()) {
          dirs.push(path.resolve(local));
        }
      } catch {
        // ignore invalid URI
      }
    }
    return dirs;
  } catch {
    return [];
  }
}

function scanRootsForFilename(
  roots: { dir: string; maxDepth: number }[],
  targetName: string,
  maxMatches = 40,
  budgetMs = 2500
): { matches: LocatedFile[]; searchedRoots: string[] } {
  const matches: LocatedFile[] = [];
  const seen = new Set<string>();
  const searchedRoots: string[] = [];

  const pushIfValid = (fullPath: string) => {
    const key = fullPath.toLowerCase();
    if (seen.has(key)) return;
    try {
      const base = path.basename(fullPath);
      if (base.startsWith("~$")) return;
      const st = fs.statSync(fullPath);
      if (!st.isFile()) return;
      const ext = path.extname(fullPath).toLowerCase();
      if (!ALLOWED_OFFICE_EXTS.has(ext)) return;
      seen.add(key);
      const dir = path.dirname(fullPath);
      matches.push({
        path: fullPath,
        name: base,
        dir,
        shortDir: makeShortDir(dir),
        sizeBytes: st.size,
        mtimeMs: st.mtimeMs,
        mtimeIso: new Date(st.mtimeMs).toISOString(),
      });
    } catch {
      // ignore inaccessible
    }
  };

  const deadline = Date.now() + budgetMs;
  for (const root of roots) {
    if (Date.now() > deadline || matches.length >= maxMatches) break;
    searchedRoots.push(root.dir);

    const queue: { dir: string; depth: number }[] = [{ dir: root.dir, depth: 0 }];
    while (queue.length > 0 && Date.now() <= deadline && matches.length < maxMatches) {
      const cur = queue.shift()!;
      let entries: fs.Dirent[];
      try {
        entries = fs.readdirSync(cur.dir, { withFileTypes: true });
      } catch {
        continue;
      }
      for (const entry of entries) {
        if (Date.now() > deadline || matches.length >= maxMatches) break;
        const lower = entry.name.toLowerCase();
        if (entry.isFile()) {
          if (entry.name.startsWith("~$")) continue;
          if (!targetName || lower === targetName) {
            pushIfValid(path.join(cur.dir, entry.name));
          }
        } else if (entry.isDirectory() && cur.depth < root.maxDepth) {
          if (SKIP_DIR_NAMES.has(lower) || lower.startsWith(".")) continue;
          queue.push({ dir: path.join(cur.dir, entry.name), depth: cur.depth + 1 });
        }
      }
    }
  }

  matches.sort((a, b) => b.mtimeMs - a.mtimeMs);
  return { matches, searchedRoots };
}

function getBroadSearchRoots(): { dir: string; maxDepth: number }[] {
  const home = os.homedir();
  const candidates: { dir: string; maxDepth: number }[] = [];
  const envRoots = process.env.OFFICE_VIEWER_SEARCH_ROOTS;
  if (envRoots && envRoots.trim()) {
    for (const rawRoot of envRoots.split(path.delimiter)) {
      const cleaned = cleanUserPath(rawRoot);
      if (cleaned) candidates.push({ dir: cleaned, maxDepth: 6 });
    }
  }
  candidates.push(
    { dir: path.join(home, "Desktop"), maxDepth: 3 },
    { dir: path.join(home, "Documents"), maxDepth: 3 },
    { dir: path.join(home, "Downloads"), maxDepth: 2 },
    { dir: path.join(home, "OneDrive"), maxDepth: 3 }
  );
  const roots: { dir: string; maxDepth: number }[] = [];
  const seenRoots = new Set<string>();
  for (const c of candidates) {
    const resolved = path.resolve(c.dir);
    const key = resolved.toLowerCase();
    if (seenRoots.has(key)) continue;
    if (fs.existsSync(resolved)) {
      seenRoots.add(key);
      roots.push({ dir: resolved, maxDepth: c.maxDepth });
    }
  }
  return roots;
}

function applySizeFilter(
  rawMatches: LocatedFile[],
  minSizeBytes?: number
): { matches: LocatedFile[]; hiddenSmallCount: number } {
  if (!minSizeBytes || minSizeBytes <= 0) {
    return { matches: rawMatches.slice(0, 24), hiddenSmallCount: 0 };
  }
  const large = rawMatches.filter((m) => m.sizeBytes >= minSizeBytes);
  const smallCount = rawMatches.length - large.length;
  if (large.length > 0) {
    return { matches: large.slice(0, 24), hiddenSmallCount: smallCount };
  }
  // If no file meets minSizeBytes, return all rather than hiding everything
  return { matches: rawMatches.slice(0, 24), hiddenSmallCount: 0 };
}

async function locateFilesAsync(opts: LocateOptions): Promise<LocateResult> {
  const targetName = path.basename((opts.filename || "").trim()).toLowerCase();
  const pinnedDir = loadPinnedDir();
  const activeWorkspaceRoots = await getActiveWorkspaceRoots();

  // Case 1: explicit customPath provided by user
  if (opts.customPath && opts.customPath.trim()) {
    const cleaned = cleanUserPath(opts.customPath);
    if (fs.existsSync(cleaned)) {
      const st = fs.statSync(cleaned);
      if (st.isFile()) {
        const ext = path.extname(cleaned).toLowerCase();
        const matches: LocatedFile[] = [];
        if (ALLOWED_OFFICE_EXTS.has(ext) && !path.basename(cleaned).startsWith("~$")) {
          const dir = path.dirname(cleaned);
          matches.push({
            path: cleaned,
            name: path.basename(cleaned),
            dir,
            shortDir: makeShortDir(dir),
            sizeBytes: st.size,
            mtimeMs: st.mtimeMs,
            mtimeIso: new Date(st.mtimeMs).toISOString(),
          });
        }
        return {
          matches,
          hiddenSmallCount: 0,
          scopeUsed: "custom",
          pinnedDir,
          activeWorkspaceRoots,
          searchedRoots: [cleaned],
        };
      }
      if (st.isDirectory()) {
        const scan = scanRootsForFilename([{ dir: cleaned, maxDepth: 6 }], targetName);
        const filtered = applySizeFilter(scan.matches, opts.minSizeBytes);
        return {
          ...filtered,
          scopeUsed: "custom",
          pinnedDir,
          activeWorkspaceRoots,
          searchedRoots: scan.searchedRoots,
        };
      }
    }
    return {
      matches: [],
      hiddenSmallCount: 0,
      scopeUsed: "custom",
      pinnedDir,
      activeWorkspaceRoots,
      searchedRoots: [cleaned],
    };
  }

  // Case 2: Tier 1 — Active MCP workspace roots (when host supports roots/list)
  if (opts.scope !== "all" && activeWorkspaceRoots.length > 0) {
    const scan = scanRootsForFilename(
      activeWorkspaceRoots.map((dir) => ({ dir, maxDepth: 6 })),
      targetName
    );
    const filtered = applySizeFilter(scan.matches, opts.minSizeBytes);
    if (filtered.matches.length > 0) {
      return {
        ...filtered,
        scopeUsed: "workspace",
        pinnedDir,
        activeWorkspaceRoots,
        searchedRoots: scan.searchedRoots,
      };
    }
  }

  // Case 3: Tier 2 — User's pinned project directory
  if (opts.scope !== "all" && pinnedDir) {
    const scan = scanRootsForFilename([{ dir: pinnedDir, maxDepth: 6 }], targetName);
    const filtered = applySizeFilter(scan.matches, opts.minSizeBytes);
    if (filtered.matches.length > 0) {
      return {
        ...filtered,
        scopeUsed: "pinned",
        pinnedDir,
        activeWorkspaceRoots,
        searchedRoots: scan.searchedRoots,
      };
    }
  }

  // Case 4: Tier 3 — Broad fallback search
  const broadRoots = getBroadSearchRoots();
  const scan = scanRootsForFilename(broadRoots, targetName);
  const filtered = applySizeFilter(scan.matches, opts.minSizeBytes);
  return {
    ...filtered,
    scopeUsed: "all",
    pinnedDir,
    activeWorkspaceRoots,
    searchedRoots: scan.searchedRoots,
  };
}

function pruneOldCache() {
  try {
    ensureCacheDirs();
    const now = Date.now();
    const maxAgeMs = 7 * 24 * 3600 * 1000;

    // Prune cached PDFs & converted DOCX files
    const cachedFiles = fs
      .readdirSync(DEFAULT_CACHE_DIR, { withFileTypes: true })
      .filter((e) => e.isFile() && /\.(pdf|docx)$/i.test(e.name))
      .map((e) => {
        const full = path.join(DEFAULT_CACHE_DIR, e.name);
        const st = fs.statSync(full);
        return { full, mtimeMs: st.mtimeMs };
      })
      .sort((a, b) => b.mtimeMs - a.mtimeMs);

    cachedFiles.forEach((f, idx) => {
      if (idx >= 60 || now - f.mtimeMs > maxAgeMs) {
        try {
          fs.unlinkSync(f.full);
        } catch {
          // ignore
        }
      }
    });

    // Prune cached PPT slide folders (keep latest 25 or < 7 days)
    const pptDirs = fs
      .readdirSync(DEFAULT_CACHE_DIR, { withFileTypes: true })
      .filter((e) => e.isDirectory() && e.name.startsWith("ppt_"))
      .map((e) => {
        const full = path.join(DEFAULT_CACHE_DIR, e.name);
        const st = fs.statSync(full);
        return { full, mtimeMs: st.mtimeMs };
      })
      .sort((a, b) => b.mtimeMs - a.mtimeMs);

    pptDirs.forEach((d, idx) => {
      if (idx >= 25 || now - d.mtimeMs > maxAgeMs) {
        try {
          fs.rmSync(d.full, { recursive: true, force: true });
        } catch {
          // ignore
        }
      }
    });

    // Clean old temp staging files (> 2 hours)
    for (const e of fs.readdirSync(TMP_DIR, { withFileTypes: true })) {
      if (!e.isFile()) continue;
      const full = path.join(TMP_DIR, e.name);
      try {
        const st = fs.statSync(full);
        if (now - st.mtimeMs > 2 * 3600 * 1000) fs.unlinkSync(full);
      } catch {
        // ignore
      }
    }
  } catch {
    // ignore pruning errors
  }
}

async function convertWordViaCom(srcDoc: string, dstOut: string, mode: "pdf" | "docx"): Promise<string> {
  if (process.platform !== "win32") {
    throw new Error("Word COM conversion is only available on Windows with Microsoft Word or WPS Writer installed.");
  }
  ensureCacheDirs();
  const ext = path.extname(srcDoc).toLowerCase() || ".docx";
  const tmpCopy = path.join(TMP_DIR, `work_${crypto.randomBytes(6).toString("hex")}${ext}`);
  fs.copyFileSync(srcDoc, tmpCopy);

  const exportCmd =
    mode === "pdf"
      ? "$doc.ExportAsFixedFormat($dst, 17, $false, 0, 0, 1, 1, 0, $true, $true, 1, $true, $true, $false)"
      : "$doc.SaveAs2($dst, 16)"; // 16 = wdFormatXMLDocument (.docx)

  const psScript = `
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$src = $env:OV_SRC_DOC
$dst = $env:OV_DST_OUT
$word = $null
$doc = $null
$engine = 'Microsoft Word'
try {
  try {
    $word = New-Object -ComObject Word.Application
  } catch {
    $word = New-Object -ComObject Kwps.Application
    $engine = 'WPS Writer'
  }
  $word.Visible = $false
  try { $word.DisplayAlerts = 0 } catch {}
  try { $word.AutomationSecurity = 3 } catch {}
  try { $word.Options.ConfirmConversions = $false } catch {}
  $doc = $word.Documents.Open($src, $false, $true, $false)
  ${exportCmd}
  Write-Output "OK:$engine"
} catch {
  Write-Output ("ERR:" + $_.Exception.Message)
  exit 2
} finally {
  if ($doc -ne $null) {
    try { $doc.Close(0) } catch {}
    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($doc) } catch {}
  }
  if ($word -ne $null) {
    try { $word.Quit(0) } catch {}
    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) } catch {}
  }
  [GC]::Collect()
  [GC]::WaitForPendingFinalizers()
}
`;

  try {
    const stdout = await runPowerShell(psScript, { OV_SRC_DOC: tmpCopy, OV_DST_OUT: dstOut }, 120_000);
    if (!fs.existsSync(dstOut) || fs.statSync(dstOut).size === 0) {
      throw new Error(`Word COM finished without producing a valid ${mode.toUpperCase()} file.`);
    }
    const line = stdout.trim().split(/\r?\n/).pop() || "OK:Microsoft Word";
    return line.startsWith("OK:") ? line.slice(3) : "Microsoft Word";
  } finally {
    try {
      fs.unlinkSync(tmpCopy);
    } catch {
      // ignore
    }
  }
}

interface PptSlideMeta {
  index: number;
  file: string;
  title: string;
  text: string;
  notes: string;
}

interface PptManifest {
  cacheKey: string;
  fileName: string;
  slideCount: number;
  widthPx: number;
  heightPx: number;
  engine: string;
  slides: PptSlideMeta[];
}

async function convertPptToSlidesViaCom(srcPpt: string, outDir: string, cacheKey: string, fileName: string): Promise<PptManifest> {
  if (process.platform !== "win32") {
    throw new Error("PowerPoint COM rendering is only available on Windows with Microsoft PowerPoint or WPS Presentation installed.");
  }
  ensureCacheDirs();
  fs.mkdirSync(outDir, { recursive: true });
  const ext = path.extname(srcPpt).toLowerCase() || ".pptx";
  const tmpCopy = path.join(TMP_DIR, `work_${crypto.randomBytes(6).toString("hex")}${ext}`);
  fs.copyFileSync(srcPpt, tmpCopy);

  const manifestPath = path.join(outDir, "manifest.json");

  // Note: PowerPoint COM does NOT allow $ppt.Visible = $false; instead open with WithWindow = 0 (msoFalse).
  // Also check if POWERPNT was already running so we NEVER quit the user's own open PowerPoint window!
  const psScript = `
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$src = $env:OV_SRC_PPT
$outDir = $env:OV_OUT_DIR
$manifestPath = $env:OV_MANIFEST
$cacheKey = $env:OV_CACHE_KEY
$fileName = $env:OV_FILE_NAME

$hadPpt = (@(Get-Process -Name POWERPNT -ErrorAction SilentlyContinue).Count -gt 0)
$hadWps = (@(Get-Process -Name wpp -ErrorAction SilentlyContinue).Count -gt 0)
$ppt = $null
$pres = $null
$engine = 'Microsoft PowerPoint'

try {
  try {
    $ppt = New-Object -ComObject PowerPoint.Application
  } catch {
    $ppt = New-Object -ComObject Kwpp.Application
    $engine = 'WPS Presentation'
  }
  try { $ppt.DisplayAlerts = 1 } catch {}
  try { $ppt.AutomationSecurity = 3 } catch {}

  # Open(FileName, ReadOnly=-1, Untitled=0, WithWindow=0)
  $pres = $ppt.Presentations.Open($src, -1, 0, 0)

  $slideW = [double]$pres.PageSetup.SlideWidth
  $slideH = [double]$pres.PageSetup.SlideHeight
  if ($slideW -le 0) { $slideW = 960 }
  if ($slideH -le 0) { $slideH = 540 }

  $pxW = 1440
  $pxH = [int][Math]::Max(360, [Math]::Round($pxW * $slideH / $slideW))
  $count = [int]$pres.Slides.Count
  $slides = New-Object System.Collections.ArrayList

  for ($i = 1; $i -le $count; $i++) {
    $slide = $pres.Slides.Item($i)
    $fname = ('slide_{0:D3}.png' -f $i)
    $pngPath = Join-Path $outDir $fname
    $slide.Export($pngPath, 'PNG', $pxW, $pxH)

    $title = ''
    $texts = New-Object System.Collections.ArrayList
    try {
      foreach ($sh in $slide.Shapes) {
        try {
          if ($sh.HasTextFrame -eq -1 -and $sh.TextFrame.HasText -eq -1) {
            $t = ($sh.TextFrame.TextRange.Text -replace "\`r", "\`n").Trim()
            if ($t) {
              if (-not $title) {
                try {
                  if ($sh.Type -eq 14 -and ($sh.PlaceholderFormat.Type -eq 1 -or $sh.PlaceholderFormat.Type -eq 3)) {
                    $title = ($t -split "\`n")[0].Trim()
                  }
                } catch {}
              }
              [void]$texts.Add($t)
            }
          } elseif ($sh.HasTable -eq -1) {
            $tbl = $sh.Table
            $rows = New-Object System.Collections.ArrayList
            for ($r = 1; $r -le $tbl.Rows.Count; $r++) {
              $cols = New-Object System.Collections.ArrayList
              for ($c = 1; $c -le $tbl.Columns.Count; $c++) {
                try {
                  $ct = ($tbl.Cell($r, $c).Shape.TextFrame.TextRange.Text -replace "\`r|\`n", ' ').Trim()
                  [void]$cols.Add($ct)
                } catch { [void]$cols.Add('') }
              }
              [void]$rows.Add(($cols -join " | "))
            }
            if ($rows.Count -gt 0) { [void]$texts.Add(($rows -join "\`n")) }
          }
        } catch {}
      }
    } catch {}

    if (-not $title -and $texts.Count -gt 0) {
      $firstLine = ($texts[0] -split "\`n")[0].Trim()
      if ($firstLine.Length -gt 80) { $title = $firstLine.Substring(0, 80) + '…' } else { $title = $firstLine }
    }

    $notesText = ''
    try {
      if ($slide.HasNotesPage -eq -1) {
        $nParts = New-Object System.Collections.ArrayList
        foreach ($nsh in $slide.NotesPage.Shapes) {
          try {
            if ($nsh.Type -eq 14 -and $nsh.PlaceholderFormat.Type -eq 2 -and $nsh.HasTextFrame -eq -1 -and $nsh.TextFrame.HasText -eq -1) {
              $nt = ($nsh.TextFrame.TextRange.Text -replace "\`r", "\`n").Trim()
              if ($nt) { [void]$nParts.Add($nt) }
            }
          } catch {}
        }
        $notesText = ($nParts -join "\`n")
      }
    } catch {}

    [void]$slides.Add([ordered]@{
      index = $i
      file = $fname
      title = $title
      text = ($texts -join "\`n")
      notes = $notesText
    })
  }

  $manifest = [ordered]@{
    cacheKey = $cacheKey
    fileName = $fileName
    slideCount = $count
    widthPx = $pxW
    heightPx = $pxH
    engine = $engine
    slides = $slides
  }
  $json = $manifest | ConvertTo-Json -Depth 6
  [System.IO.File]::WriteAllText($manifestPath, $json, [System.Text.UTF8Encoding]::new($false))
  Write-Output "OK:$engine"
} catch {
  Write-Output ("ERR:" + $_.Exception.Message)
  exit 2
} finally {
  if ($pres -ne $null) {
    try { $pres.Close() } catch {}
    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($pres) } catch {}
  }
  if ($ppt -ne $null) {
    $shouldQuit = $false
    try {
      $wasRunning = if ($engine -eq 'Microsoft PowerPoint') { $hadPpt } else { $hadWps }
      if (-not $wasRunning -and $ppt.Presentations.Count -eq 0) {
        $shouldQuit = $true
      }
    } catch {}
    if ($shouldQuit) {
      try { $ppt.Quit() } catch {}
    }
    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($ppt) } catch {}
  }
  [GC]::Collect()
  [GC]::WaitForPendingFinalizers()
}
`;

  try {
    await runPowerShell(
      psScript,
      {
        OV_SRC_PPT: tmpCopy,
        OV_OUT_DIR: outDir,
        OV_MANIFEST: manifestPath,
        OV_CACHE_KEY: cacheKey,
        OV_FILE_NAME: fileName,
      },
      180_000
    );
    if (!fs.existsSync(manifestPath)) {
      throw new Error("PowerPoint COM finished without writing manifest.json.");
    }
    return JSON.parse(fs.readFileSync(manifestPath, "utf8")) as PptManifest;
  } finally {
    try {
      fs.unlinkSync(tmpCopy);
    } catch {
      // ignore
    }
  }
}

async function convertPptToPdfViaCom(srcPpt: string, dstPdf: string): Promise<string> {
  if (process.platform !== "win32") {
    throw new Error("PowerPoint COM PDF export is only available on Windows with Microsoft PowerPoint or WPS Presentation installed.");
  }
  ensureCacheDirs();
  const ext = path.extname(srcPpt).toLowerCase() || ".pptx";
  const tmpCopy = path.join(TMP_DIR, `work_${crypto.randomBytes(6).toString("hex")}${ext}`);
  fs.copyFileSync(srcPpt, tmpCopy);

  const psScript = `
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$src = $env:OV_SRC_PPT
$dst = $env:OV_DST_PDF
$hadPpt = (@(Get-Process -Name POWERPNT -ErrorAction SilentlyContinue).Count -gt 0)
$hadWps = (@(Get-Process -Name wpp -ErrorAction SilentlyContinue).Count -gt 0)
$ppt = $null
$pres = $null
$engine = 'Microsoft PowerPoint'

try {
  try {
    $ppt = New-Object -ComObject PowerPoint.Application
  } catch {
    $ppt = New-Object -ComObject Kwpp.Application
    $engine = 'WPS Presentation'
  }
  try { $ppt.DisplayAlerts = 1 } catch {}
  try { $ppt.AutomationSecurity = 3 } catch {}
  $pres = $ppt.Presentations.Open($src, -1, 0, 0)
  # 32 = ppSaveAsPDF
  $pres.SaveAs($dst, 32)
  Write-Output "OK:$engine"
} catch {
  Write-Output ("ERR:" + $_.Exception.Message)
  exit 2
} finally {
  if ($pres -ne $null) {
    try { $pres.Close() } catch {}
    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($pres) } catch {}
  }
  if ($ppt -ne $null) {
    $shouldQuit = $false
    try {
      $wasRunning = if ($engine -eq 'Microsoft PowerPoint') { $hadPpt } else { $hadWps }
      if (-not $wasRunning -and $ppt.Presentations.Count -eq 0) {
        $shouldQuit = $true
      }
    } catch {}
    if ($shouldQuit) {
      try { $ppt.Quit() } catch {}
    }
    try { [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($ppt) } catch {}
  }
  [GC]::Collect()
  [GC]::WaitForPendingFinalizers()
}
`;

  try {
    const stdout = await runPowerShell(psScript, { OV_SRC_PPT: tmpCopy, OV_DST_PDF: dstPdf }, 150_000);
    if (!fs.existsSync(dstPdf) || fs.statSync(dstPdf).size === 0) {
      throw new Error("PowerPoint COM finished without producing a valid PDF file.");
    }
    const line = stdout.trim().split(/\r?\n/).pop() || "OK:Microsoft PowerPoint";
    return line.startsWith("OK:") ? line.slice(3) : "Microsoft PowerPoint";
  } finally {
    try {
      fs.unlinkSync(tmpCopy);
    } catch {
      // ignore
    }
  }
}

const METAFILE_CACHE = new Map<string, { pngBase64: string; widthPt: number; heightPt: number }>();

interface MetafileInput {
  id: string;
  ext: string;
  base64: string;
  widthPt?: number;
  heightPt?: number;
}

interface MetafileOutput {
  id: string;
  ok: boolean;
  pngBase64?: string;
  widthPt?: number;
  heightPt?: number;
  error?: string;
}

async function convertMetafilesBatchViaGdi(items: MetafileInput[]): Promise<MetafileOutput[]> {
  if (process.platform !== "win32") {
    return items.map((it) => ({
      id: it.id,
      ok: false,
      error: "GDI+ metafile rendering requires Windows.",
    }));
  }

  const results = new Map<string, MetafileOutput>();
  const toConvert: Array<MetafileInput & { hash: string }> = [];

  for (const it of items) {
    const hash = crypto
      .createHash("sha256")
      .update(`${it.ext}|${it.widthPt ?? ""}|${it.heightPt ?? ""}|${it.base64}`)
      .digest("hex")
      .slice(0, 24);
    const hit = METAFILE_CACHE.get(hash);
    if (hit) {
      results.set(it.id, { id: it.id, ok: true, ...hit });
    } else {
      toConvert.push({ ...it, hash });
    }
  }

  if (toConvert.length > 0) {
    ensureCacheDirs();
    const token = crypto.randomBytes(6).toString("hex");
    const inJson = path.join(TMP_DIR, `mf_in_${token}.json`);
    const outJson = path.join(TMP_DIR, `mf_out_${token}.json`);

    fs.writeFileSync(
      inJson,
      JSON.stringify(
        toConvert.map(({ id, ext, base64, widthPt, heightPt }) => ({
          id,
          ext,
          base64,
          widthPt: widthPt ?? 0,
          heightPt: heightPt ?? 0,
        }))
      ),
      "utf8"
    );

    const psScript = `
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
Add-Type -AssemblyName System.Drawing
$inPath = $env:OV_MF_IN
$outPath = $env:OV_MF_OUT
$items = [System.IO.File]::ReadAllText($inPath, [System.Text.Encoding]::UTF8) | ConvertFrom-Json
if ($items -isnot [System.Array]) { $items = @($items) }
$outList = New-Object System.Collections.ArrayList

foreach ($it in $items) {
  $ms = $null
  $mf = $null
  $bmp = $null
  $g = $null
  $outMs = $null
  try {
    $raw = [Convert]::FromBase64String([string]$it.base64)
    $ms = New-Object System.IO.MemoryStream(,$raw)
    $mf = New-Object System.Drawing.Imaging.Metafile($ms)
    $hRes = [double]$mf.HorizontalResolution
    $vRes = [double]$mf.VerticalResolution
    if ($hRes -le 0) { $hRes = 96.0 }
    if ($vRes -le 0) { $vRes = 96.0 }
    $natWpt = ([double]$mf.Width / $hRes) * 72.0
    $natHpt = ([double]$mf.Height / $vRes) * 72.0
    if ($natWpt -le 0) { $natWpt = 60.0 }
    if ($natHpt -le 0) { $natHpt = 20.0 }

    $useWpt = if ([double]$it.widthPt -gt 0.5) { [double]$it.widthPt } else { $natWpt }
    $useHpt = if ([double]$it.heightPt -gt 0.5) { [double]$it.heightPt } else { $natHpt }

    # 360 DPI (5x supersampled) for razor-sharp equation strokes and subscripts
    $scale = 5.0
    $maxDim = 2200.0
    if (($useWpt * $scale) -gt $maxDim) { $scale = $maxDim / $useWpt }
    if (($useHpt * $scale) -gt $maxDim) { $scale = [Math]::Min($scale, $maxDim / $useHpt) }
    $pxW = [Math]::Max(8, [int][Math]::Ceiling($useWpt * $scale))
    $pxH = [Math]::Max(8, [int][Math]::Ceiling($useHpt * $scale))

    $bmp = New-Object System.Drawing.Bitmap($pxW, $pxH, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
    $g.PixelOffsetMode = [System.Drawing.Drawing2D.PixelOffsetMode]::HighQuality
    $g.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::AntiAliasGridFit
    $g.Clear([System.Drawing.Color]::Transparent)
    $g.DrawImage($mf, 0, 0, $pxW, $pxH)

    $outMs = New-Object System.IO.MemoryStream
    $bmp.Save($outMs, [System.Drawing.Imaging.ImageFormat]::Png)
    $pngB64 = [Convert]::ToBase64String($outMs.ToArray())
    [void]$outList.Add([ordered]@{
      id = [string]$it.id
      ok = $true
      pngBase64 = $pngB64
      widthPt = [Math]::Round($useWpt, 2)
      heightPt = [Math]::Round($useHpt, 2)
    })
  } catch {
    [void]$outList.Add([ordered]@{
      id = [string]$it.id
      ok = $false
      error = $_.Exception.Message
    })
  } finally {
    if ($outMs -ne $null) { $outMs.Dispose() }
    if ($g -ne $null) { $g.Dispose() }
    if ($bmp -ne $null) { $bmp.Dispose() }
    if ($mf -ne $null) { $mf.Dispose() }
    if ($ms -ne $null) { $ms.Dispose() }
  }
}

$json = ConvertTo-Json -InputObject @($outList) -Depth 4 -Compress
[System.IO.File]::WriteAllText($outPath, $json, [System.Text.UTF8Encoding]::new($false))
Write-Output "OK"
`;

    try {
      await runPowerShell(psScript, { OV_MF_IN: inJson, OV_MF_OUT: outJson }, 60_000);
      if (fs.existsSync(outJson)) {
        const parsed = JSON.parse(fs.readFileSync(outJson, "utf8")) as MetafileOutput[];
        const byId = new Map(toConvert.map((x) => [x.id, x]));
        for (const r of parsed) {
          results.set(r.id, r);
          const orig = byId.get(r.id);
          if (r.ok && r.pngBase64 && orig) {
            if (METAFILE_CACHE.size >= 800) {
              const firstKey = METAFILE_CACHE.keys().next().value;
              if (firstKey) METAFILE_CACHE.delete(firstKey);
            }
            METAFILE_CACHE.set(orig.hash, {
              pngBase64: r.pngBase64,
              widthPt: r.widthPt || 60,
              heightPt: r.heightPt || 20,
            });
          }
        }
      }
    } finally {
      try {
        fs.unlinkSync(inJson);
      } catch {}
      try {
        fs.unlinkSync(outJson);
      } catch {}
    }
  }

  return items.map(
    (it) =>
      results.get(it.id) || {
        id: it.id,
        ok: false,
        error: "Metafile conversion returned no result.",
      }
  );
}

function resolveStagedFile(token: string): string {
  if (!/^[a-f0-9]{12,40}$/i.test(token)) {
    throw new Error("Invalid stagedToken.");
  }
  const entries = fs.readdirSync(TMP_DIR);
  const match = entries.find((e) => e.startsWith(`stage_${token}.`));
  if (!match) throw new Error("Staged temporary file not found.");
  return path.join(TMP_DIR, match);
}

const RESOURCES = [
  {
    uri: DOCX_UI_URI,
    name: "Word Document Viewer",
    description: "Offline self-contained Microsoft Word (.docx/.doc) viewer for Antigravity.",
    mimeType: MIME_MCP_APP,
    filePath: path.join(UI_DIR, "docx-viewer.html"),
  },
  {
    uri: XLSX_UI_URI,
    name: "Excel Spreadsheet Viewer",
    description: "Offline self-contained Microsoft Excel (.xlsx/.xlsm/.xls) viewer for Antigravity.",
    mimeType: MIME_MCP_APP,
    filePath: path.join(UI_DIR, "xlsx-viewer.html"),
  },
  {
    uri: PPT_UI_URI,
    name: "PowerPoint Presentation Viewer",
    description: "Offline Microsoft PowerPoint (.pptx/.ppt) high-fidelity slide viewer for Antigravity.",
    mimeType: MIME_MCP_APP,
    filePath: path.join(UI_DIR, "ppt-viewer.html"),
  },
];

const APP_ONLY_META = {
  ui: { visibility: ["app"] },
};

const FILE_INPUT_SCHEMA = {
  type: "object",
  properties: {
    file: {
      type: "object",
      properties: {
        name: { type: "string" },
        resourceUri: { type: "string" },
      },
    },
  },
};

const TOOLS = [
  {
    name: "view_docx",
    title: "Word Document Viewer",
    description: "Preview Microsoft Word (.docx, .doc) documents inside Antigravity's side panel.",
    inputSchema: FILE_INPUT_SCHEMA,
    _meta: {
      ui: { resourceUri: DOCX_UI_URI },
      "ui/resourceUri": DOCX_UI_URI,
      "com.google.antigravity/ui": {
        entrypoints: [
          {
            type: "file",
            title: "Word Document Viewer",
            extensions: [".docx", ".doc"],
          },
        ],
      },
    },
  },
  {
    name: "view_xlsx",
    title: "Excel Spreadsheet Viewer",
    description: "Preview Microsoft Excel (.xlsx, .xlsm, .xls) workbooks inside Antigravity's side panel.",
    inputSchema: FILE_INPUT_SCHEMA,
    _meta: {
      ui: { resourceUri: XLSX_UI_URI },
      "ui/resourceUri": XLSX_UI_URI,
      "com.google.antigravity/ui": {
        entrypoints: [
          {
            type: "file",
            title: "Excel Spreadsheet Viewer",
            extensions: [".xlsx", ".xlsm", ".xls"],
          },
        ],
      },
    },
  },
  {
    name: "view_ppt",
    title: "PowerPoint Presentation Viewer",
    description: "Preview Microsoft PowerPoint (.pptx, .ppt) presentations inside Antigravity's side panel.",
    inputSchema: FILE_INPUT_SCHEMA,
    _meta: {
      ui: { resourceUri: PPT_UI_URI },
      "ui/resourceUri": PPT_UI_URI,
      "com.google.antigravity/ui": {
        entrypoints: [
          {
            type: "file",
            title: "PowerPoint Viewer",
            extensions: [".pptx", ".ppt"],
          },
        ],
      },
    },
  },
  {
    name: "ov_locate_file",
    title: "Locate local Office file",
    description: "App-only helper to locate matching local Office files with workspace/pinned-folder scoping and size filtering.",
    inputSchema: {
      type: "object",
      properties: {
        filename: { type: "string" },
        customPath: { type: "string" },
        scope: { type: "string", enum: ["auto", "all"] },
        minSizeBytes: { type: "number" },
      },
      required: ["filename"],
    },
    _meta: APP_ONLY_META,
  },
  {
    name: "ov_set_pinned_dir",
    title: "Pin or clear preferred project directory",
    description: "App-only helper to pin a local project folder so large-file lookups search only that project first.",
    inputSchema: {
      type: "object",
      properties: {
        dir: { type: ["string", "null"] },
      },
    },
    _meta: APP_ONLY_META,
  },
  {
    name: "ov_read_file_chunk",
    title: "Read Office file chunk",
    description: "App-only chunked reader for large (>10 MiB) Office files.",
    inputSchema: {
      type: "object",
      properties: {
        filePath: { type: "string" },
        offset: { type: "number" },
        chunkSize: { type: "number" },
      },
      required: ["filePath"],
    },
    _meta: APP_ONLY_META,
  },
  {
    name: "ov_stage_temp_chunk",
    title: "Stage temporary Office chunk",
    description: "App-only helper to stage in-memory Office bytes into local cache for local Office COM rendering.",
    inputSchema: {
      type: "object",
      properties: {
        token: { type: "string" },
        ext: { type: "string" },
        base64: { type: "string" },
        reset: { type: "boolean" },
      },
      required: ["token", "base64"],
    },
    _meta: APP_ONLY_META,
  },
  {
    name: "ov_convert_docx_to_pdf",
    title: "Convert Word (.docx/.doc) to high-fidelity PDF via Microsoft Word",
    description: "App-only helper to convert a Word document via local Word COM to cached PDF.",
    inputSchema: {
      type: "object",
      properties: {
        filePath: { type: "string" },
        stagedToken: { type: "string" },
        fileName: { type: "string" },
        saveBesideOriginal: { type: "boolean" },
      },
    },
    _meta: APP_ONLY_META,
  },
  {
    name: "ov_convert_doc_to_docx",
    title: "Convert legacy .doc to cached .docx via Microsoft Word",
    description: "App-only helper to convert legacy .doc to cached .docx for inline preview.",
    inputSchema: {
      type: "object",
      properties: {
        filePath: { type: "string" },
        stagedToken: { type: "string" },
        fileName: { type: "string" },
      },
    },
    _meta: APP_ONLY_META,
  },
  {
    name: "ov_render_ppt_slides",
    title: "Render PowerPoint slides to cached high-res PNGs via PowerPoint COM",
    description: "App-only helper to render .pptx/.ppt slides to cached PNGs plus text and speaker notes.",
    inputSchema: {
      type: "object",
      properties: {
        filePath: { type: "string" },
        stagedToken: { type: "string" },
        fileName: { type: "string" },
      },
    },
    _meta: APP_ONLY_META,
  },
  {
    name: "ov_get_ppt_slide",
    title: "Fetch one rendered PowerPoint slide image",
    description: "App-only helper returning a cached slide PNG as base64.",
    inputSchema: {
      type: "object",
      properties: {
        cacheKey: { type: "string" },
        index: { type: "number" },
      },
      required: ["cacheKey", "index"],
    },
    _meta: APP_ONLY_META,
  },
  {
    name: "ov_convert_ppt_to_pdf",
    title: "Convert PowerPoint (.pptx/.ppt) to high-fidelity PDF via PowerPoint COM",
    description: "App-only helper to convert a PowerPoint deck to cached PDF for native side-pane preview.",
    inputSchema: {
      type: "object",
      properties: {
        filePath: { type: "string" },
        stagedToken: { type: "string" },
        fileName: { type: "string" },
        saveBesideOriginal: { type: "boolean" },
      },
    },
    _meta: APP_ONLY_META,
  },
  {
    name: "ov_convert_metafiles",
    title: "Convert WMF/EMF metafiles (MathType equations) to high-DPI PNGs",
    description: "App-only batch converter turning Windows WMF/EMF vector previews inside .docx into crisp transparent PNGs.",
    inputSchema: {
      type: "object",
      properties: {
        items: {
          type: "array",
          items: {
            type: "object",
            properties: {
              id: { type: "string" },
              ext: { type: "string" },
              base64: { type: "string" },
              widthPt: { type: "number" },
              heightPt: { type: "number" },
            },
            required: ["id", "ext", "base64"],
          },
        },
      },
      required: ["items"],
    },
    _meta: APP_ONLY_META,
  },
  {
    name: "ov_open_external",
    title: "Open Office or PDF file externally",
    description: "App-only helper to open a local Office or PDF file in the user's default system application.",
    inputSchema: {
      type: "object",
      properties: {
        filePath: { type: "string" },
      },
      required: ["filePath"],
    },
    _meta: APP_ONLY_META,
  },
];

const server = new Server(
  {
    name: "office-viewer",
    version: "1.4.0",
  },
  {
    capabilities: {
      tools: {},
      resources: {},
    },
  }
);

server.setRequestHandler(ListToolsRequestSchema, async () => {
  return { tools: TOOLS };
});

server.setRequestHandler(CallToolRequestSchema, async (request) => {
  const { name, arguments: rawArgs } = request.params;
  const args = (rawArgs && typeof rawArgs === "object" ? rawArgs : {}) as Record<string, unknown>;

  try {
    if (name === "view_docx" || name === "view_xlsx" || name === "view_ppt") {
      const fileArg =
        args.file && typeof args.file === "object"
          ? (args.file as { name?: string; resourceUri?: string })
          : null;
      const fallbackLabel =
        name === "view_docx" ? "document.docx" : name === "view_xlsx" ? "workbook.xlsx" : "presentation.pptx";
      const viewerTitle =
        name === "view_docx"
          ? "Word Document Viewer"
          : name === "view_xlsx"
          ? "Excel Spreadsheet Viewer"
          : "PowerPoint Viewer";
      return {
        content: [{ type: "text", text: `Opened ${fileArg?.name || fallbackLabel} in ${viewerTitle}.` }],
        structuredContent: { file: fileArg },
      };
    }

    if (name === "ov_locate_file") {
      const filename = typeof args.filename === "string" ? args.filename : "";
      const customPath = typeof args.customPath === "string" ? args.customPath : undefined;
      const scope = args.scope === "all" ? "all" : "auto";
      const minSizeBytes =
        typeof args.minSizeBytes === "number" && Number.isFinite(args.minSizeBytes)
          ? args.minSizeBytes
          : undefined;
      const result = await locateFilesAsync({ filename, customPath, scope, minSizeBytes });
      return {
        content: [{ type: "text", text: `Found ${result.matches.length} matching file(s) (scope=${result.scopeUsed}).` }],
        structuredContent: result,
      };
    }

    if (name === "ov_set_pinned_dir") {
      const rawDir = typeof args.dir === "string" ? args.dir : null;
      const pinnedDir = savePinnedDir(rawDir);
      return {
        content: [{ type: "text", text: pinnedDir ? `Pinned directory: ${pinnedDir}` : "Cleared pinned directory." }],
        structuredContent: { pinnedDir },
      };
    }

    if (name === "ov_read_file_chunk") {
      const rawPath = typeof args.filePath === "string" ? args.filePath : "";
      if (!rawPath) throw new Error("filePath is required.");
      const filePath = cleanUserPath(rawPath);
      assertAllowedExt(filePath, ALLOWED_OFFICE_EXTS);
      const st = fs.statSync(filePath);
      if (!st.isFile()) throw new Error("Target path is not a file.");

      const offset = Math.max(0, Math.floor(Number(args.offset) || 0));
      const reqSize = Math.floor(Number(args.chunkSize) || MAX_CHUNK_BYTES);
      const chunkSize = Math.max(4096, Math.min(MAX_CHUNK_BYTES, reqSize));
      const remaining = Math.max(0, st.size - offset);
      const toRead = Math.min(chunkSize, remaining);

      const buf = Buffer.alloc(toRead);
      if (toRead > 0) {
        const fd = fs.openSync(filePath, "r");
        try {
          fs.readSync(fd, buf, 0, toRead, offset);
        } finally {
          fs.closeSync(fd);
        }
      }
      const nextOffset = offset + toRead;
      return {
        content: [{ type: "text", text: `Read ${toRead} bytes from offset ${offset}.` }],
        structuredContent: {
          filePath,
          fileName: path.basename(filePath),
          totalSize: st.size,
          offset,
          bytesRead: toRead,
          nextOffset,
          done: nextOffset >= st.size,
          base64: buf.toString("base64"),
        },
      };
    }

    if (name === "ov_stage_temp_chunk") {
      const token = typeof args.token === "string" ? args.token : "";
      const base64 = typeof args.base64 === "string" ? args.base64 : "";
      const reset = Boolean(args.reset);
      const rawExt = typeof args.ext === "string" ? args.ext.toLowerCase().trim() : ".docx";
      const ext = ALLOWED_OFFICE_EXTS.has(rawExt) ? rawExt : ".docx";
      if (!/^[a-f0-9]{12,40}$/i.test(token)) {
        throw new Error("Invalid staging token.");
      }
      ensureCacheDirs();
      const tmpPath = path.join(TMP_DIR, `stage_${token}${ext}`);
      const buf = Buffer.from(base64, "base64");
      if (reset) {
        fs.writeFileSync(tmpPath, buf);
      } else {
        fs.appendFileSync(tmpPath, buf);
      }
      const st = fs.statSync(tmpPath);
      return {
        content: [{ type: "text", text: `Staged ${st.size} bytes.` }],
        structuredContent: { token, sizeBytes: st.size },
      };
    }

    if (name === "ov_convert_docx_to_pdf") {
      ensureCacheDirs();
      pruneOldCache();

      const rawPath = typeof args.filePath === "string" ? args.filePath.trim() : "";
      const stagedToken = typeof args.stagedToken === "string" ? args.stagedToken.trim() : "";
      const fileName = typeof args.fileName === "string" ? args.fileName : "document.docx";
      const saveBesideOriginal = Boolean(args.saveBesideOriginal);

      let srcPath = "";
      let cacheKey = "";
      let displayStemName = fileName;

      if (rawPath) {
        srcPath = cleanUserPath(rawPath);
        assertAllowedExt(srcPath, new Set([".docx", ".doc"]));
        const st = fs.statSync(srcPath);
        if (!st.isFile()) throw new Error("Source Word file does not exist.");
        displayStemName = path.basename(srcPath);
        cacheKey = crypto
          .createHash("sha256")
          .update(`${srcPath.toLowerCase()}|${st.size}|${st.mtimeMs}`)
          .digest("hex")
          .slice(0, 16);
      } else if (stagedToken) {
        srcPath = resolveStagedFile(stagedToken);
        const fileBuf = fs.readFileSync(srcPath);
        cacheKey = crypto.createHash("sha256").update(fileBuf).digest("hex").slice(0, 16);
      } else {
        throw new Error("Either filePath or stagedToken is required.");
      }

      const dstPdf =
        saveBesideOriginal && rawPath
          ? path.join(path.dirname(srcPath), `${path.basename(srcPath, path.extname(srcPath))}.pdf`)
          : path.join(DEFAULT_CACHE_DIR, `${cacheKey}_${asciiSlug(displayStemName)}.pdf`);

      let cached = false;
      let engine = "cache";
      if (fs.existsSync(dstPdf) && fs.statSync(dstPdf).size > 0) {
        const srcMtime = fs.statSync(srcPath).mtimeMs;
        const dstMtime = fs.statSync(dstPdf).mtimeMs;
        if (!saveBesideOriginal || dstMtime >= srcMtime) {
          cached = true;
        }
      }

      if (!cached) {
        engine = await convertWordViaCom(srcPath, dstPdf, "pdf");
      }

      if (stagedToken) {
        try {
          fs.unlinkSync(srcPath);
        } catch {
          // ignore
        }
      }

      const pdfStat = fs.statSync(dstPdf);
      return {
        content: [{ type: "text", text: `PDF ready: ${dstPdf}` }],
        structuredContent: {
          pdfPath: dstPdf,
          pdfUri: pathToFileURL(dstPdf).href,
          sizeBytes: pdfStat.size,
          cached,
          engine,
        },
      };
    }

    if (name === "ov_convert_doc_to_docx") {
      ensureCacheDirs();
      pruneOldCache();

      const rawPath = typeof args.filePath === "string" ? args.filePath.trim() : "";
      const stagedToken = typeof args.stagedToken === "string" ? args.stagedToken.trim() : "";
      const fileName = typeof args.fileName === "string" ? args.fileName : "document.doc";

      let srcPath = "";
      let cacheKey = "";
      if (rawPath) {
        srcPath = cleanUserPath(rawPath);
        assertAllowedExt(srcPath, new Set([".doc", ".docx"]));
        const st = fs.statSync(srcPath);
        cacheKey = crypto
          .createHash("sha256")
          .update(`doc2docx|${srcPath.toLowerCase()}|${st.size}|${st.mtimeMs}`)
          .digest("hex")
          .slice(0, 16);
      } else if (stagedToken) {
        srcPath = resolveStagedFile(stagedToken);
        const fileBuf = fs.readFileSync(srcPath);
        cacheKey = crypto.createHash("sha256").update(fileBuf).digest("hex").slice(0, 16);
      } else {
        throw new Error("Either filePath or stagedToken is required.");
      }

      const dstDocx = path.join(DEFAULT_CACHE_DIR, `conv_${cacheKey}_${asciiSlug(fileName)}.docx`);
      let cached = false;
      let engine = "cache";
      if (fs.existsSync(dstDocx) && fs.statSync(dstDocx).size > 0) {
        cached = true;
      } else {
        engine = await convertWordViaCom(srcPath, dstDocx, "docx");
      }

      if (stagedToken) {
        try {
          fs.unlinkSync(srcPath);
        } catch {
          // ignore
        }
      }

      const st = fs.statSync(dstDocx);
      return {
        content: [{ type: "text", text: `Converted .doc to cached .docx: ${dstDocx}` }],
        structuredContent: {
          docxPath: dstDocx,
          sizeBytes: st.size,
          cached,
          engine,
        },
      };
    }

    if (name === "ov_render_ppt_slides") {
      ensureCacheDirs();
      pruneOldCache();

      const rawPath = typeof args.filePath === "string" ? args.filePath.trim() : "";
      const stagedToken = typeof args.stagedToken === "string" ? args.stagedToken.trim() : "";
      const fileName = typeof args.fileName === "string" ? args.fileName : "presentation.pptx";

      let srcPath = "";
      let cacheKey = "";
      let displayName = fileName;

      if (rawPath) {
        srcPath = cleanUserPath(rawPath);
        assertAllowedExt(srcPath, new Set([".pptx", ".ppt"]));
        const st = fs.statSync(srcPath);
        if (!st.isFile()) throw new Error("Source PowerPoint file does not exist.");
        displayName = path.basename(srcPath);
        cacheKey = crypto
          .createHash("sha256")
          .update(`ppt|${srcPath.toLowerCase()}|${st.size}|${st.mtimeMs}`)
          .digest("hex")
          .slice(0, 16);
      } else if (stagedToken) {
        srcPath = resolveStagedFile(stagedToken);
        const fileBuf = fs.readFileSync(srcPath);
        cacheKey = crypto.createHash("sha256").update(fileBuf).digest("hex").slice(0, 16);
      } else {
        throw new Error("Either filePath or stagedToken is required.");
      }

      const outDir = path.join(DEFAULT_CACHE_DIR, `ppt_${cacheKey}`);
      const manifestPath = path.join(outDir, "manifest.json");
      let cached = false;
      let manifest: PptManifest;

      if (fs.existsSync(manifestPath)) {
        manifest = JSON.parse(fs.readFileSync(manifestPath, "utf8")) as PptManifest;
        cached = true;
      } else {
        manifest = await convertPptToSlidesViaCom(srcPath, outDir, cacheKey, displayName);
      }

      if (stagedToken) {
        try {
          fs.unlinkSync(srcPath);
        } catch {
          // ignore
        }
      }

      return {
        content: [{ type: "text", text: `Rendered ${manifest.slideCount} slides for ${displayName}.` }],
        structuredContent: {
          ...manifest,
          cached,
          sourcePath: rawPath ? srcPath : null,
        },
      };
    }

    if (name === "ov_get_ppt_slide") {
      const cacheKey = typeof args.cacheKey === "string" ? args.cacheKey : "";
      const index = Math.floor(Number(args.index) || 0);
      if (!/^[a-f0-9]{16}$/i.test(cacheKey)) {
        throw new Error("Invalid cacheKey.");
      }
      if (index < 1 || index > 2000) {
        throw new Error("Invalid slide index.");
      }
      const fname = `slide_${String(index).padStart(3, "0")}.png`;
      const pngPath = path.join(DEFAULT_CACHE_DIR, `ppt_${cacheKey}`, fname);
      if (!fs.existsSync(pngPath)) {
        throw new Error(`Slide image not found: ${fname}`);
      }
      const buf = fs.readFileSync(pngPath);
      return {
        content: [{ type: "text", text: `Slide ${index} (${buf.byteLength} bytes)` }],
        structuredContent: {
          index,
          mimeType: "image/png",
          sizeBytes: buf.byteLength,
          base64: buf.toString("base64"),
        },
      };
    }

    if (name === "ov_convert_ppt_to_pdf") {
      ensureCacheDirs();
      pruneOldCache();

      const rawPath = typeof args.filePath === "string" ? args.filePath.trim() : "";
      const stagedToken = typeof args.stagedToken === "string" ? args.stagedToken.trim() : "";
      const fileName = typeof args.fileName === "string" ? args.fileName : "presentation.pptx";
      const saveBesideOriginal = Boolean(args.saveBesideOriginal);

      let srcPath = "";
      let cacheKey = "";
      let displayStemName = fileName;

      if (rawPath) {
        srcPath = cleanUserPath(rawPath);
        assertAllowedExt(srcPath, new Set([".pptx", ".ppt"]));
        const st = fs.statSync(srcPath);
        if (!st.isFile()) throw new Error("Source PowerPoint file does not exist.");
        displayStemName = path.basename(srcPath);
        cacheKey = crypto
          .createHash("sha256")
          .update(`pptpdf|${srcPath.toLowerCase()}|${st.size}|${st.mtimeMs}`)
          .digest("hex")
          .slice(0, 16);
      } else if (stagedToken) {
        srcPath = resolveStagedFile(stagedToken);
        const fileBuf = fs.readFileSync(srcPath);
        cacheKey = crypto.createHash("sha256").update(fileBuf).digest("hex").slice(0, 16);
      } else {
        throw new Error("Either filePath or stagedToken is required.");
      }

      const dstPdf =
        saveBesideOriginal && rawPath
          ? path.join(path.dirname(srcPath), `${path.basename(srcPath, path.extname(srcPath))}.pdf`)
          : path.join(DEFAULT_CACHE_DIR, `${cacheKey}_${asciiSlug(displayStemName)}.pdf`);

      let cached = false;
      let engine = "cache";
      if (fs.existsSync(dstPdf) && fs.statSync(dstPdf).size > 0) {
        const srcMtime = fs.statSync(srcPath).mtimeMs;
        const dstMtime = fs.statSync(dstPdf).mtimeMs;
        if (!saveBesideOriginal || dstMtime >= srcMtime) {
          cached = true;
        }
      }

      if (!cached) {
        engine = await convertPptToPdfViaCom(srcPath, dstPdf);
      }

      if (stagedToken) {
        try {
          fs.unlinkSync(srcPath);
        } catch {
          // ignore
        }
      }

      const pdfStat = fs.statSync(dstPdf);
      return {
        content: [{ type: "text", text: `PPT PDF ready: ${dstPdf}` }],
        structuredContent: {
          pdfPath: dstPdf,
          pdfUri: pathToFileURL(dstPdf).href,
          sizeBytes: pdfStat.size,
          cached,
          engine,
        },
      };
    }

    if (name === "ov_convert_metafiles") {
      const rawItems = Array.isArray(args.items) ? (args.items as MetafileInput[]) : [];
      if (rawItems.length === 0) {
        return {
          content: [{ type: "text", text: "No metafiles provided." }],
          structuredContent: { results: [] },
        };
      }
      const results = await convertMetafilesBatchViaGdi(rawItems.slice(0, 60));
      const okCount = results.filter((r) => r.ok).length;
      return {
        content: [{ type: "text", text: `Converted ${okCount}/${results.length} metafiles to PNG.` }],
        structuredContent: { results },
      };
    }

    if (name === "ov_open_external") {
      const rawPath = typeof args.filePath === "string" ? args.filePath : "";
      if (!rawPath) throw new Error("filePath is required.");
      const filePath = cleanUserPath(rawPath);
      assertAllowedExt(filePath, ALLOWED_OPEN_EXTS);
      if (!fs.existsSync(filePath)) throw new Error(`File not found: ${filePath}`);

      const cmd =
        process.platform === "win32"
          ? "explorer.exe"
          : process.platform === "darwin"
          ? "open"
          : "xdg-open";
      const child = spawn(cmd, [filePath], {
        detached: true,
        stdio: "ignore",
        windowsHide: true,
      });
      child.unref();

      return {
        content: [{ type: "text", text: `Launched externally: ${filePath}` }],
        structuredContent: { opened: true, filePath },
      };
    }

    return {
      isError: true,
      content: [{ type: "text", text: `Unknown tool: ${name}` }],
    };
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    return {
      isError: true,
      content: [{ type: "text", text: msg }],
      structuredContent: { error: msg },
    };
  }
});

server.setRequestHandler(ListResourcesRequestSchema, async () => {
  return {
    resources: RESOURCES.map(({ uri, name, description, mimeType }) => ({
      uri,
      name,
      description,
      mimeType,
      _meta: { ui: { prefersBorder: false } },
    })),
  };
});

server.setRequestHandler(ReadResourceRequestSchema, async (request) => {
  const { uri } = request.params;
  const match = RESOURCES.find((r) => r.uri === uri);
  if (!match) {
    throw new Error(`Resource not found: ${uri}`);
  }
  const html = fs.readFileSync(match.filePath, "utf8");
  return {
    contents: [
      {
        uri: match.uri,
        mimeType: match.mimeType,
        text: html,
        _meta: { ui: { prefersBorder: false } },
      },
    ],
  };
});

async function main() {
  const transport = new StdioServerTransport();
  await server.connect(transport);
}

main().catch((err) => {
  console.error("[office-viewer] Fatal error:", err);
  process.exit(1);
});
