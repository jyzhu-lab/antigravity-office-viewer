import {
  App,
  applyDocumentTheme,
  applyHostStyleVariables,
} from "@modelcontextprotocol/ext-apps";
import { renderAsync } from "docx-preview";
import JSZip from "jszip";
import { z } from "zod/v4";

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

interface OutlineItem {
  level: number;
  text: string;
  el: HTMLElement;
}

const ToggleAuxPaneResultSchema = z
  .object({ isError: z.boolean().optional() })
  .passthrough();

const el = {
  fileName: document.getElementById("file-name") as HTMLSpanElement,
  fileMeta: document.getElementById("file-meta") as HTMLSpanElement,
  btnOutline: document.getElementById("btn-outline") as HTMLButtonElement,
  btnMode: document.getElementById("btn-mode") as HTMLButtonElement,
  btnZoomOut: document.getElementById("btn-zoom-out") as HTMLButtonElement,
  btnZoomReset: document.getElementById("btn-zoom-reset") as HTMLButtonElement,
  btnZoomIn: document.getElementById("btn-zoom-in") as HTMLButtonElement,
  btnZoomFit: document.getElementById("btn-zoom-fit") as HTMLButtonElement,
  btnDarkPaper: document.getElementById("btn-dark-paper") as HTMLButtonElement,
  btnCopyText: document.getElementById("btn-copy-text") as HTMLButtonElement,
  btnWordPdf: document.getElementById("btn-word-pdf") as HTMLButtonElement,
  searchInput: document.getElementById("search-input") as HTMLInputElement,
  searchCount: document.getElementById("search-count") as HTMLSpanElement,
  btnSearchPrev: document.getElementById("btn-search-prev") as HTMLButtonElement,
  btnSearchNext: document.getElementById("btn-search-next") as HTMLButtonElement,
  noticeBanner: document.getElementById("notice-banner") as HTMLDivElement,
  noticeText: document.getElementById("notice-text") as HTMLSpanElement,
  noticeActions: document.getElementById("notice-actions") as HTMLSpanElement,
  noticeClose: document.getElementById("notice-close") as HTMLButtonElement,
  outlineSidebar: document.getElementById("outline-sidebar") as HTMLElement,
  outlineList: document.getElementById("outline-list") as HTMLDivElement,
  viewport: document.getElementById("viewport") as HTMLDivElement,
  stateOverlay: document.getElementById("state-overlay") as HTMLDivElement,
  docStyleHost: document.getElementById("docx-style-host") as HTMLDivElement,
  docBodyHost: document.getElementById("docx-body-host") as HTMLDivElement,
  statusLeft: document.getElementById("status-left") as HTMLSpanElement,
  statusRight: document.getElementById("status-right") as HTMLSpanElement,
};

let connected = false;
let pendingFile: FilePayload | null = null;
let loadedUri: string | null = null;
let currentBytes: Uint8Array | null = null;
let preparedRenderBuffer: ArrayBuffer | null = null;
let convertedEqCount = 0;
let convertedEqSignatures = new Set<string>();
let currentFileName = "";
let currentLocalPath: string | null = null;
let layoutMode: "paginated" | "flow" = "paginated";
let zoomPct = 100;
let darkPaper = false;
let outlineOpen = false;
let pdfBusy = false;

let searchMarks: HTMLElement[] = [];
let searchIdx = -1;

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

function encodeUint8ArrayToBase64(bytes: Uint8Array): string {
  let bin = "";
  const step = 0x8000;
  for (let i = 0; i < bytes.length; i += step) {
    const slice = bytes.subarray(i, Math.min(i + step, bytes.length));
    bin += String.fromCharCode(...slice);
  }
  return btoa(bin);
}

function randomHex(len = 24): string {
  const arr = new Uint8Array(len / 2);
  crypto.getRandomValues(arr);
  return [...arr].map((b) => b.toString(16).padStart(2, "0")).join("");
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

function showNotice(
  message: string,
  actions: { label: string; primary?: boolean; onClick: () => void }[] = [],
  tone: "warn" | "info" | "success" = "warn"
) {
  el.noticeBanner.dataset.tone = tone;
  el.noticeText.textContent = message;
  el.noticeActions.innerHTML = "";
  for (const act of actions) {
    const btn = document.createElement("button");
    btn.className = act.primary ? "notice-btn primary" : "notice-btn";
    btn.textContent = act.label;
    btn.addEventListener("click", act.onClick);
    el.noticeActions.appendChild(btn);
  }
  el.noticeBanner.classList.remove("hidden");
}

function hideNotice() {
  el.noticeBanner.classList.add("hidden");
}

function updatePdfButtonState() {
  el.btnWordPdf.disabled = pdfBusy || (!currentBytes && !currentLocalPath);
  el.btnWordPdf.textContent = pdfBusy ? "转换中…" : "高保真 PDF";
}

function applyZoom(pct: number) {
  zoomPct = Math.max(40, Math.min(220, Math.round(pct)));
  el.btnZoomReset.textContent = `${zoomPct}%`;
  (el.docBodyHost.style as CSSStyleDeclaration & { zoom?: string }).zoom =
    `${zoomPct}%`;
}

function fitToWidth() {
  if (layoutMode === "flow") {
    applyZoom(100);
    return;
  }
  const page = el.docBodyHost.querySelector(
    "section.docx, article.docx, .docx"
  ) as HTMLElement | null;
  if (!page) {
    applyZoom(100);
    return;
  }
  const prevZoom = (
    el.docBodyHost.style as CSSStyleDeclaration & { zoom?: string }
  ).zoom;
  (el.docBodyHost.style as CSSStyleDeclaration & { zoom?: string }).zoom =
    "100%";
  const pageWidth = page.getBoundingClientRect().width;
  (el.docBodyHost.style as CSSStyleDeclaration & { zoom?: string }).zoom =
    prevZoom || "100%";

  const avail = el.viewport.clientWidth - 40;
  if (pageWidth > 100 && avail > 100) {
    const fitted = Math.min(100, Math.max(45, Math.floor((avail / pageWidth) * 100)));
    applyZoom(fitted);
  } else {
    applyZoom(100);
  }
}

function buildOutline() {
  const items: OutlineItem[] = [];
  const candidates = el.docBodyHost.querySelectorAll<HTMLElement>(
    "h1, h2, h3, h4, h5, h6, p"
  );
  for (const node of candidates) {
    const text = (node.textContent || "").replace(/\s+/g, " ").trim();
    if (!text || text.length > 180) continue;

    let level = 0;
    const tag = node.tagName.toLowerCase();
    if (tag.startsWith("h") && tag.length === 2) {
      level = Number(tag[1]);
    } else {
      const cls = (node.className || "").toLowerCase();
      const m = cls.match(/heading[_-]?([1-6])/);
      if (m) {
        level = Number(m[1]);
      } else if (/\bdocx[_-]title\b/.test(cls)) {
        level = 1;
      } else if (/\bdocx[_-]subtitle\b/.test(cls)) {
        level = 2;
      }
    }
    if (level > 0) {
      items.push({ level, text, el: node });
    }
  }

  el.outlineList.innerHTML = "";
  if (items.length === 0) {
    el.outlineList.innerHTML = `<div class="outline-empty">未检测到 Word 标题样式（Heading 1–6）</div>`;
    return;
  }

  for (const item of items) {
    const btn = document.createElement("button");
    btn.className = `outline-item lvl-${Math.min(4, item.level)}`;
    btn.textContent = item.text;
    btn.title = item.text;
    btn.addEventListener("click", () => {
      item.el.scrollIntoView({ behavior: "smooth", block: "start" });
      for (const b of el.outlineList.querySelectorAll(".outline-item.active")) {
        b.classList.remove("active");
      }
      btn.classList.add("active");
    });
    el.outlineList.appendChild(btn);
  }
}

function clearSearchHighlights() {
  for (const mark of searchMarks) {
    const parent = mark.parentNode;
    if (parent) {
      parent.replaceChild(document.createTextNode(mark.textContent || ""), mark);
      parent.normalize();
    }
  }
  searchMarks = [];
  searchIdx = -1;
  el.searchCount.textContent = "";
}

function runSearch(query: string) {
  clearSearchHighlights();
  const q = query.trim();
  if (!q) return;

  const lowerQ = q.toLowerCase();
  const walker = document.createTreeWalker(el.docBodyHost, NodeFilter.SHOW_TEXT);
  const textNodes: Text[] = [];
  let cur: Node | null;
  while ((cur = walker.nextNode())) {
    const t = cur as Text;
    if (!t.nodeValue || !t.nodeValue.toLowerCase().includes(lowerQ)) continue;
    const pTag = t.parentElement?.tagName.toLowerCase();
    if (pTag === "style" || pTag === "script") continue;
    textNodes.push(t);
  }

  for (const node of textNodes) {
    const text = node.nodeValue || "";
    const lower = text.toLowerCase();
    let idx = 0;
    let pos = lower.indexOf(lowerQ, idx);
    if (pos === -1) continue;

    const frag = document.createDocumentFragment();
    while (pos !== -1) {
      if (pos > idx) {
        frag.appendChild(document.createTextNode(text.slice(idx, pos)));
      }
      const mark = document.createElement("mark");
      mark.className = "ov-hl";
      mark.textContent = text.slice(pos, pos + q.length);
      frag.appendChild(mark);
      searchMarks.push(mark);
      idx = pos + q.length;
      pos = lower.indexOf(lowerQ, idx);
    }
    if (idx < text.length) {
      frag.appendChild(document.createTextNode(text.slice(idx)));
    }
    node.parentNode?.replaceChild(frag, node);
  }

  if (searchMarks.length > 0) {
    jumpSearch(0);
  } else {
    el.searchCount.textContent = "0 / 0";
  }
}

function jumpSearch(nextIndex: number) {
  if (searchMarks.length === 0) return;
  if (searchIdx >= 0 && searchMarks[searchIdx]) {
    searchMarks[searchIdx].classList.remove("active");
  }
  searchIdx = (nextIndex + searchMarks.length) % searchMarks.length;
  const target = searchMarks[searchIdx];
  target.classList.add("active");
  target.scrollIntoView({ behavior: "smooth", block: "center" });
  el.searchCount.textContent = `${searchIdx + 1} / ${searchMarks.length}`;
}

function parseCssDimToPt(raw: string | null | undefined): number {
  if (!raw) return 0;
  const m = raw.trim().match(/^([0-9]+(?:\.[0-9]+)?)\s*(pt|in|cm|mm|px)?$/i);
  if (!m) return 0;
  const v = Number(m[1]);
  if (!Number.isFinite(v) || v <= 0) return 0;
  const unit = (m[2] || "pt").toLowerCase();
  if (unit === "pt") return v;
  if (unit === "in") return v * 72;
  if (unit === "cm") return (v * 72) / 2.54;
  if (unit === "mm") return (v * 72) / 25.4;
  if (unit === "px") return (v * 72) / 96;
  return v;
}

function parseVmlStyleDimsPt(styleText: string | null): { w: number; h: number } {
  if (!styleText) return { w: 0, h: 0 };
  let w = 0;
  let h = 0;
  for (const part of styleText.split(";")) {
    const idx = part.indexOf(":");
    if (idx === -1) continue;
    const k = part.slice(0, idx).trim().toLowerCase();
    const v = part.slice(idx + 1).trim();
    if (k === "width") w = parseCssDimToPt(v);
    else if (k === "height") h = parseCssDimToPt(v);
  }
  return { w, h };
}

function normalizeWordTarget(target: string): string {
  const clean = target.replace(/\\/g, "/").replace(/^\/+/, "");
  if (clean.startsWith("word/")) return clean;
  if (clean.startsWith("../")) return clean.replace(/^\.\.\//, "");
  return `word/${clean}`;
}

function findFirstDescendantByLocalName(root: Element, localName: string): Element | null {
  const stack: Element[] = [root];
  while (stack.length > 0) {
    const cur = stack.shift()!;
    for (let i = 0; i < cur.children.length; i++) {
      const ch = cur.children[i];
      if (ch.localName === localName) return ch;
      stack.push(ch);
    }
  }
  return null;
}

function getRelIdAttr(elem: Element): string | null {
  for (let i = 0; i < elem.attributes.length; i++) {
    const a = elem.attributes[i];
    if (a.localName === "id" && (a.prefix === "r" || a.namespaceURI?.includes("relationships"))) {
      return a.value;
    }
  }
  return elem.getAttribute("r:id") || elem.getAttribute("id");
}

function getDxaAttr(elem: Element, name: string): number {
  for (let i = 0; i < elem.attributes.length; i++) {
    const a = elem.attributes[i];
    if (a.localName === name) {
      const n = Number(a.value);
      return Number.isFinite(n) && n > 0 ? n / 20 : 0; // 20 dxa/twips = 1 pt
    }
  }
  return 0;
}

function createInlineDrawingElement(
  doc: Document,
  rId: string,
  widthPt: number,
  heightPt: number,
  seqId: number
): Element {
  const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  const WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
  const A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main";
  const PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture";
  const R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

  const cx = String(Math.max(12700, Math.round(widthPt * 12700)));
  const cy = String(Math.max(12700, Math.round(heightPt * 12700)));

  const drawing = doc.createElementNS(W_NS, "w:drawing");
  const inline = doc.createElementNS(WP_NS, "wp:inline");
  inline.setAttribute("distT", "0");
  inline.setAttribute("distB", "0");
  inline.setAttribute("distL", "0");
  inline.setAttribute("distR", "0");

  const extent = doc.createElementNS(WP_NS, "wp:extent");
  extent.setAttribute("cx", cx);
  extent.setAttribute("cy", cy);
  inline.appendChild(extent);

  const docPr = doc.createElementNS(WP_NS, "wp:docPr");
  docPr.setAttribute("id", String(90000 + seqId));
  docPr.setAttribute("name", `ov-eq-${seqId}`);
  inline.appendChild(docPr);

  const graphic = doc.createElementNS(A_NS, "a:graphic");
  const graphicData = doc.createElementNS(A_NS, "a:graphicData");
  graphicData.setAttribute("uri", PIC_NS);

  const pic = doc.createElementNS(PIC_NS, "pic:pic");
  const nvPicPr = doc.createElementNS(PIC_NS, "pic:nvPicPr");
  const cNvPr = doc.createElementNS(PIC_NS, "pic:cNvPr");
  cNvPr.setAttribute("id", String(90000 + seqId));
  cNvPr.setAttribute("name", `ov-eq-${seqId}`);
  const cNvPicPr = doc.createElementNS(PIC_NS, "pic:cNvPicPr");
  nvPicPr.appendChild(cNvPr);
  nvPicPr.appendChild(cNvPicPr);
  pic.appendChild(nvPicPr);

  const blipFill = doc.createElementNS(PIC_NS, "pic:blipFill");
  const blip = doc.createElementNS(A_NS, "a:blip");
  blip.setAttributeNS(R_NS, "r:embed", rId);
  blipFill.appendChild(blip);
  pic.appendChild(blipFill);

  const spPr = doc.createElementNS(PIC_NS, "pic:spPr");
  const xfrm = doc.createElementNS(A_NS, "a:xfrm");
  const ext = doc.createElementNS(A_NS, "a:ext");
  ext.setAttribute("cx", cx);
  ext.setAttribute("cy", cy);
  xfrm.appendChild(ext);
  spPr.appendChild(xfrm);
  pic.appendChild(spPr);

  graphicData.appendChild(pic);
  graphic.appendChild(graphicData);
  inline.appendChild(graphic);
  drawing.appendChild(inline);
  return drawing;
}

async function preprocessDocxMetafilesAndObjects(bytes: Uint8Array): Promise<{
  buffer: ArrayBuffer;
  convertedCount: number;
  failedCount: number;
  upgradedObjects: number;
  signatures: Set<string>;
}> {
  const zip = await JSZip.loadAsync(bytes);
  const paths = Object.keys(zip.files);
  const hasDocumentXml = paths.some((p) => p.toLowerCase() === "word/document.xml");
  if (!hasDocumentXml) {
    throw new Error("该文件不是标准的 OpenXML .docx 文档（缺少 word/document.xml）。");
  }

  const metafilePaths = paths.filter((p) => /^word\/media\/.+\.(wmf|emf)$/i.test(p));
  const xmlPartPaths = paths.filter((p) =>
    /^word\/(document|footnotes|endnotes|header\d*|footer\d*)\.xml$/i.test(p)
  );

  // Quick check: do any XML parts contain <w:object?
  const partTexts = new Map<string, string>();
  let anyObjectTag = false;
  for (const p of xmlPartPaths) {
    const f = zip.file(p);
    if (!f) continue;
    const txt = await f.async("string");
    if (txt.includes(":object") || txt.includes("<object")) {
      anyObjectTag = true;
      partTexts.set(p, txt);
    }
  }

  if (metafilePaths.length === 0 && !anyObjectTag) {
    return {
      buffer: bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength),
      convertedCount: 0,
      failedCount: 0,
      upgradedObjects: 0,
      signatures: new Set<string>(),
    };
  }

  const parser = new DOMParser();
  const serializer = new XMLSerializer();

  // Build rels map for each XML part: partPath -> Map<rId, normalizedMediaPath>
  const partRelsMap = new Map<string, Map<string, string>>();
  const relsPaths = paths.filter((p) => /^word\/_rels\/.+\.rels$/i.test(p));
  for (const rp of relsPaths) {
    const f = zip.file(rp);
    if (!f) continue;
    const rtxt = await f.async("string");
    const rdoc = parser.parseFromString(rtxt, "application/xml");
    const m = new Map<string, string>();
    const relEls = rdoc.getElementsByTagName("Relationship");
    for (let i = 0; i < relEls.length; i++) {
      const rId = relEls[i].getAttribute("Id");
      const target = relEls[i].getAttribute("Target");
      if (rId && target) {
        m.set(rId, normalizeWordTarget(target).toLowerCase());
      }
    }
    const xmlOwner = rp.replace(/^word\/_rels\//i, "word/").replace(/\.rels$/i, "");
    partRelsMap.set(xmlOwner.toLowerCase(), m);
  }

  // Harvest display dimension hints (in pt) for metafiles from <w:object><v:shape style="...">
  const dimHints = new Map<string, { w: number; h: number }>();
  for (const [partPath, txt] of partTexts.entries()) {
    const rels = partRelsMap.get(partPath.toLowerCase());
    if (!rels) continue;
    const doc = parser.parseFromString(txt, "application/xml");
    const objs = doc.getElementsByTagNameNS("*", "object");
    for (let i = 0; i < objs.length; i++) {
      const obj = objs[i];
      const imgData = findFirstDescendantByLocalName(obj, "imagedata");
      if (!imgData) continue;
      const rId = getRelIdAttr(imgData);
      if (!rId) continue;
      const mediaPath = rels.get(rId);
      if (!mediaPath) continue;
      const shape = findFirstDescendantByLocalName(obj, "shape");
      const styleDims = parseVmlStyleDimsPt(shape?.getAttribute("style") || null);
      const w = styleDims.w || getDxaAttr(obj, "dxaOrig");
      const h = styleDims.h || getDxaAttr(obj, "dyaOrig");
      if (w > 0 && h > 0 && !dimHints.has(mediaPath)) {
        dimHints.set(mediaPath, { w, h });
      }
    }
  }

  // Batch convert WMF/EMF metafiles to high-DPI transparent PNGs via local GDI+ tool
  const convertedMeta = new Map<string, { newRelName: string; widthPt: number; heightPt: number }>();
  const signatures = new Set<string>();
  let convertedCount = 0;
  let failedCount = 0;

  if (metafilePaths.length > 0) {
    showLoading(
      `正在渲染 MathType / WMF 公式（共 ${metafilePaths.length} 个）…`,
      currentFileName,
      10
    );

    const pendingItems: Array<{
      path: string;
      ext: string;
      base64: string;
      widthPt?: number;
      heightPt?: number;
    }> = [];
    for (const mp of metafilePaths) {
      const f = zip.file(mp);
      if (!f) continue;
      const b64 = await f.async("base64");
      const ext = mp.toLowerCase().endsWith(".emf") ? ".emf" : ".wmf";
      const hint = dimHints.get(mp.toLowerCase());
      pendingItems.push({
        path: mp,
        ext,
        base64: b64,
        widthPt: hint?.w,
        heightPt: hint?.h,
      });
    }

    // Batch by max 20 items & max 280 KB base64 payload per IPC call
    const batches: (typeof pendingItems)[] = [];
    let curBatch: typeof pendingItems = [];
    let curBytes = 0;
    for (const it of pendingItems) {
      if (curBatch.length >= 20 || (curBatch.length > 0 && curBytes + it.base64.length > 280_000)) {
        batches.push(curBatch);
        curBatch = [];
        curBytes = 0;
      }
      curBatch.push(it);
      curBytes += it.base64.length;
    }
    if (curBatch.length > 0) batches.push(curBatch);

    let doneItems = 0;
    for (const batch of batches) {
      try {
        const res = await callToolJson<{
          results: Array<{
            id: string;
            ok: boolean;
            pngBase64?: string;
            widthPt?: number;
            heightPt?: number;
          }>;
        }>("ov_convert_metafiles", {
          items: batch.map((it) => ({
            id: it.path,
            ext: it.ext,
            base64: it.base64,
            widthPt: it.widthPt,
            heightPt: it.heightPt,
          })),
        });

        for (const r of res.results || []) {
          if (r.ok && r.pngBase64) {
            const newPath = r.id.replace(/\.(wmf|emf)$/i, ".png");
            zip.remove(r.id);
            zip.file(newPath, decodeBase64ToUint8Array(r.pngBase64));
            convertedMeta.set(r.id.toLowerCase(), {
              newRelName: newPath.replace(/^word\//i, ""),
              widthPt: r.widthPt || 60,
              heightPt: r.heightPt || 20,
            });
            signatures.add(r.pngBase64.slice(0, 64));
            convertedCount++;
          } else {
            failedCount++;
          }
        }
      } catch {
        failedCount += batch.length;
      }

      doneItems += batch.length;
      const pct = Math.min(95, Math.round(10 + (doneItems / pendingItems.length) * 85));
      showLoading(
        `正在渲染 MathType / WMF 公式（${doneItems} / ${pendingItems.length}）…`,
        currentFileName,
        pct
      );
    }
  }

  // Update .rels targets from .wmf/.emf to .png
  if (convertedMeta.size > 0) {
    for (const rp of relsPaths) {
      const f = zip.file(rp);
      if (!f) continue;
      const rtxt = await f.async("string");
      const rdoc = parser.parseFromString(rtxt, "application/xml");
      const relEls = rdoc.getElementsByTagName("Relationship");
      let changed = false;
      for (let i = 0; i < relEls.length; i++) {
        const target = relEls[i].getAttribute("Target");
        if (!target) continue;
        const norm = normalizeWordTarget(target).toLowerCase();
        const conv = convertedMeta.get(norm);
        if (conv) {
          const nextTarget = target.startsWith("/") ? `/word/${conv.newRelName}` : conv.newRelName;
          relEls[i].setAttribute("Target", nextTarget);
          changed = true;
        }
      }
      if (changed) {
        zip.file(rp, serializer.serializeToString(rdoc));
      }
    }

    // Ensure [Content_Types].xml declares png extension
    const ctFile = zip.file("[Content_Types].xml");
    if (ctFile) {
      const ctTxt = await ctFile.async("string");
      if (!/Extension\s*=\s*["']png["']/i.test(ctTxt)) {
        const ctDoc = parser.parseFromString(ctTxt, "application/xml");
        const typesRoot = ctDoc.documentElement;
        if (typesRoot) {
          const def = ctDoc.createElementNS(typesRoot.namespaceURI, "Default");
          def.setAttribute("Extension", "png");
          def.setAttribute("ContentType", "image/png");
          typesRoot.insertBefore(def, typesRoot.firstChild);
          zip.file("[Content_Types].xml", serializer.serializeToString(ctDoc));
        }
      }
    }
  }

  // Upgrade <w:object> (MathType / OLE equations) to <w:drawing><wp:inline> so docx-preview renders them natively
  let upgradedObjects = 0;
  let seqId = 1;
  for (const [partPath, txt] of partTexts.entries()) {
    const rels = partRelsMap.get(partPath.toLowerCase());
    const doc = parser.parseFromString(txt, "application/xml");
    const objs = Array.from(doc.getElementsByTagNameNS("*", "object"));
    let partChanged = false;

    for (const obj of objs) {
      if (obj.localName !== "object") continue;
      const imgData = findFirstDescendantByLocalName(obj, "imagedata");
      if (!imgData) continue;
      const rId = getRelIdAttr(imgData);
      if (!rId) continue;

      const mediaPath = rels?.get(rId);
      const conv = mediaPath ? convertedMeta.get(mediaPath) : undefined;
      // Skip if this object pointed to a WMF/EMF that failed conversion (avoid broken-image icon)
      if (mediaPath && /\.(wmf|emf)$/i.test(mediaPath) && !conv) continue;

      const shape = findFirstDescendantByLocalName(obj, "shape");
      const styleDims = parseVmlStyleDimsPt(shape?.getAttribute("style") || null);
      const wPt = styleDims.w || getDxaAttr(obj, "dxaOrig") || conv?.widthPt || 60;
      const hPt = styleDims.h || getDxaAttr(obj, "dyaOrig") || conv?.heightPt || 20;

      const drawingEl = createInlineDrawingElement(doc, rId, wPt, hPt, seqId++);
      obj.parentNode?.replaceChild(drawingEl, obj);
      partChanged = true;
      upgradedObjects++;
    }

    if (partChanged) {
      zip.file(partPath, serializer.serializeToString(doc));
    }
  }

  // Fast uncompressed in-memory ZIP repack (~15 ms) for docx-preview
  const outBuf = await zip.generateAsync({
    type: "arraybuffer",
    compression: "STORE",
  });

  return {
    buffer: outBuf,
    convertedCount,
    failedCount,
    upgradedObjects,
    signatures,
  };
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

async function openPdfInAntigravity(pdfUri: string): Promise<boolean> {
  try {
    const result = await app.request(
      {
        method: "com.google.antigravity/toggle-aux-pane",
        params: { tabType: "fileView", uri: pdfUri },
      },
      ToggleAuxPaneResultSchema
    );
    return !result?.isError;
  } catch {
    return false;
  }
}

async function triggerWordPdfPreview(
  explicitPath?: string,
  saveBesideOriginal = false
) {
  if (pdfBusy) return;
  pdfBusy = true;
  updatePdfButtonState();

  const overlayWasVisible = !el.stateOverlay.classList.contains("hidden");
  try {
    let targetPath = explicitPath || currentLocalPath || "";
    let stagedToken = "";

    // If no disk path yet, try exact-size match first; else stage in-memory bytes to local cache
    if (!targetPath && currentBytes) {
      if (currentFileName) {
        try {
          const located = await callToolJson<{ matches: LocatedFile[] }>("ov_locate_file", {
            filename: currentFileName,
          });
          const exact = located.matches.find(
            (m) => m.sizeBytes === currentBytes!.byteLength
          );
          if (exact) {
            targetPath = exact.path;
            currentLocalPath = exact.path;
          }
        } catch {
          // fall back to staging
        }
      }

      if (!targetPath) {
        stagedToken = randomHex(24);
        const step = 480 * 1024;
        const total = currentBytes.byteLength;
        for (let off = 0; off < total; off += step) {
          const end = Math.min(off + step, total);
          const pct = Math.round((end / total) * 100);
          if (overlayWasVisible) {
            showLoading("正在准备 Word 转换数据…", `${formatBytes(end)} / ${formatBytes(total)}`, pct);
          } else {
            el.statusRight.textContent = `准备转换 ${pct}%…`;
          }
          await callToolJson("ov_stage_temp_chunk", {
            token: stagedToken,
            base64: encodeUint8ArrayToBase64(currentBytes.subarray(off, end)),
            reset: off === 0,
          });
        }
      }
    }

    if (!targetPath && !stagedToken) {
      throw new Error("未找到可转换的文档来源。");
    }

    if (overlayWasVisible) {
      showLoading(
        "正在调用本机 Microsoft Word 生成高保真 PDF…",
        "首次转换大文档约需 3–15 秒，后续将命中本地缓存秒开"
      );
    } else {
      el.statusRight.textContent = "Word 转换 PDF 中…";
    }

    const conv = await callToolJson<{
      pdfPath: string;
      pdfUri: string;
      sizeBytes: number;
      cached: boolean;
      engine: string;
    }>("ov_convert_docx_to_pdf", {
      filePath: targetPath || undefined,
      stagedToken: stagedToken || undefined,
      fileName: currentFileName || "document.docx",
      saveBesideOriginal,
    });

    const openedInPane = await openPdfInAntigravity(conv.pdfUri);
    if (overlayWasVisible && !currentBytes) {
      // Keep large-file chooser available below, or show success card
      showPdfReadyCard(conv, openedInPane, targetPath);
    } else if (openedInPane) {
      showNotice(
        `已在右侧栏打开高保真 PDF（${formatBytes(conv.sizeBytes)}${conv.cached ? " · 命中缓存" : ` · ${conv.engine}`}）。`,
        [
          {
            label: "用系统阅读器打开",
            onClick: () => void callToolJson("ov_open_external", { filePath: conv.pdfPath }),
          },
        ],
        "success"
      );
    } else {
      const actions: { label: string; primary?: boolean; onClick: () => void }[] = [];
      if (targetPath && !saveBesideOriginal) {
        actions.push({
          label: "在原目录生成同名 PDF 并在侧栏打开",
          primary: true,
          onClick: () => void triggerWordPdfPreview(targetPath, true),
        });
      }
      actions.push({
        label: "用系统 PDF 阅读器打开",
        onClick: () => void callToolJson("ov_open_external", { filePath: conv.pdfPath }),
      });
      showNotice(
        `PDF 已生成（${formatBytes(conv.sizeBytes)}，路径：${conv.pdfPath}），但 Antigravity 限制侧栏直接打开工作区外缓存路径。`,
        actions,
        "info"
      );
    }
    el.statusRight.textContent = "离线只读预览 · Office Viewer v1.3";
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    if (overlayWasVisible && !currentBytes) {
      showLargeFilePanel(msg);
    } else {
      showNotice(`Word 转 PDF 失败：${msg}`, [], "warn");
      el.statusRight.textContent = "离线只读预览 · Office Viewer v1.3";
    }
  } finally {
    pdfBusy = false;
    updatePdfButtonState();
  }
}

function showPdfReadyCard(
  conv: { pdfPath: string; pdfUri: string; sizeBytes: number; cached: boolean; engine: string },
  openedInPane: boolean,
  sourcePath: string
) {
  el.stateOverlay.classList.remove("hidden");
  el.stateOverlay.innerHTML = `
    <div class="state-card large-card">
      <div class="state-badge ok">${openedInPane ? "高保真 PDF 已在右侧栏打开" : "高保真 PDF 已生成"}</div>
      <div class="state-title">${escapeHtml(currentFileName)}</div>
      <div class="state-detail">
        大小：${escapeHtml(formatBytes(conv.sizeBytes))} · ${conv.cached ? "命中本地缓存" : `由 ${escapeHtml(conv.engine)} 生成`}<br/>
        缓存路径：<code>${escapeHtml(conv.pdfPath)}</code>
      </div>
      ${
        !openedInPane
          ? `<div class="state-sub" style="margin-top:8px;">当前缓存目录在工作区外，Antigravity 未允许直接弹出侧栏标签；你可以一键在原文件夹生成同名 PDF 并在侧栏打开，或直接调用系统阅读器查看。</div>`
          : ""
      }
      <div class="card-actions" style="margin-top:14px;">
        ${
          openedInPane
            ? `<button id="act-reopen-pdf" class="btn-primary">再次聚焦 PDF 标签</button>`
            : sourcePath
            ? `<button id="act-beside-pdf" class="btn-primary">在原目录生成同名 PDF 并侧栏打开</button>`
            : ""
        }
        <button id="act-open-pdf-ext" class="btn-secondary">用系统 PDF 阅读器打开</button>
        ${sourcePath ? `<button id="act-chunk-render" class="btn-secondary">仍在本页分片直读渲染</button>` : ""}
        <button id="act-back-panel" class="btn-ghost">返回大文件选项</button>
      </div>
    </div>
  `;

  document.getElementById("act-reopen-pdf")?.addEventListener("click", () => {
    void openPdfInAntigravity(conv.pdfUri);
  });
  document.getElementById("act-beside-pdf")?.addEventListener("click", () => {
    void triggerWordPdfPreview(sourcePath, true);
  });
  document.getElementById("act-open-pdf-ext")?.addEventListener("click", () => {
    void callToolJson("ov_open_external", { filePath: conv.pdfPath });
  });
  document.getElementById("act-chunk-render")?.addEventListener("click", () => {
    void loadLocalFileChunked(sourcePath);
  });
  document.getElementById("act-back-panel")?.addEventListener("click", () => {
    void showLargeFilePanel();
  });
}

async function loadLocalFileChunked(filePath: string) {
  currentLocalPath = filePath;
  updatePdfButtonState();
  hideNotice();
  showLoading("正在分片读取大文件…", filePath, 0);

  try {
    const first = await callToolJson<{
      filePath: string;
      fileName: string;
      totalSize: number;
      nextOffset: number;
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
        "正在分片读取大文件…",
        `${formatBytes(offset)} / ${formatBytes(totalSize)} (${pct}%)`,
        pct
      );
      const chunk = await callToolJson<{
        nextOffset: number;
        done: boolean;
        base64: string;
      }>("ov_read_file_chunk", { filePath, offset });
      const b = decodeBase64ToUint8Array(chunk.base64);
      assembled.set(b, offset);
      offset += b.byteLength;
      done = chunk.done || b.byteLength === 0;
    }

    await applyLoadedBytes(assembled, currentFileName);
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    void showLargeFilePanel(`分片读取失败：${msg}`);
  }
}

async function loadBrowserFile(file: File) {
  currentFileName = file.name;
  currentLocalPath = null;
  el.fileName.textContent = currentFileName;
  el.fileName.title = currentFileName;
  el.fileMeta.textContent = formatBytes(file.size);
  hideNotice();
  showLoading("正在解析本地拖入文档…", `${file.name} (${formatBytes(file.size)})`);

  try {
    const ab = await file.arrayBuffer();
    await applyLoadedBytes(new Uint8Array(ab), file.name);
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    void showLargeFilePanel(`解析本地文件失败：${msg}`);
  }
}

function isLegacyDocBytes(bytes: Uint8Array, name: string): boolean {
  const isOleHeader =
    bytes.byteLength >= 4 &&
    bytes[0] === 0xd0 &&
    bytes[1] === 0xcf &&
    bytes[2] === 0x11 &&
    bytes[3] === 0xe0;
  return isOleHeader || name.toLowerCase().endsWith(".doc");
}

async function applyLoadedBytes(bytes: Uint8Array, displayName: string) {
  currentBytes = bytes;
  preparedRenderBuffer = null;
  convertedEqCount = 0;
  convertedEqSignatures = new Set<string>();
  currentFileName = displayName;
  el.fileName.textContent = displayName;
  el.fileMeta.textContent = formatBytes(bytes.byteLength);
  el.statusRight.textContent = "离线只读预览 · Office Viewer v1.3";
  updatePdfButtonState();

  // Seamless legacy .doc support via local Microsoft Word COM -> cached .docx
  if (isLegacyDocBytes(bytes, displayName)) {
    showLoading("检测到旧版 .doc 格式，正在通过本机 Word 转换预览…", displayName);
    try {
      const targetPath = currentLocalPath || "";
      let stagedToken = "";
      if (!targetPath) {
        stagedToken = randomHex(24);
        const step = 480 * 1024;
        for (let off = 0; off < bytes.byteLength; off += step) {
          const end = Math.min(off + step, bytes.byteLength);
          await callToolJson("ov_stage_temp_chunk", {
            token: stagedToken,
            ext: ".doc",
            base64: encodeUint8ArrayToBase64(bytes.subarray(off, end)),
            reset: off === 0,
          });
        }
      }
      const conv = await callToolJson<{ docxPath: string; cached: boolean; engine: string }>(
        "ov_convert_doc_to_docx",
        {
          filePath: targetPath || undefined,
          stagedToken: stagedToken || undefined,
          fileName: displayName,
        }
      );
      const assembled = await readChunkedBytesOnly(conv.docxPath);
      currentBytes = assembled;
      const prep = await preprocessDocxMetafilesAndObjects(assembled);
      preparedRenderBuffer = prep.buffer;
      convertedEqCount = prep.convertedCount;
      convertedEqSignatures = prep.signatures;
      showNotice(
        `已通过 ${conv.cached ? "本地缓存" : conv.engine} 自动转换旧版 .doc 为可渲染视图${
          prep.convertedCount > 0 ? `，并自动渲染了 ${prep.convertedCount} 个公式对象` : ""
        }。`,
        [
          {
            label: "切换 Word 高保真 PDF",
            primary: true,
            onClick: () => void triggerWordPdfPreview(),
          },
        ],
        "info"
      );
      await renderCurrentDocx();
      return;
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      void showLargeFilePanel(`旧版 .doc 转换失败：${msg}`);
      return;
    }
  }

  const prep = await preprocessDocxMetafilesAndObjects(bytes);
  preparedRenderBuffer = prep.buffer;
  convertedEqCount = prep.convertedCount;
  convertedEqSignatures = prep.signatures;

  if (prep.failedCount > 0) {
    showNotice(
      `有 ${prep.failedCount} 个 OLE / WMF 对象未能在浏览器端直接转换（已成功渲染 ${prep.convertedCount} 个）。`,
      [
        {
          label: "一键切换 Word 高保真 PDF 预览",
          primary: true,
          onClick: () => void triggerWordPdfPreview(),
        },
      ],
      "warn"
    );
  } else {
    hideNotice();
  }

  await renderCurrentDocx();
}

async function readChunkedBytesOnly(filePath: string): Promise<Uint8Array> {
  const first = await callToolJson<{ totalSize: number; done: boolean; base64: string }>(
    "ov_read_file_chunk",
    { filePath, offset: 0 }
  );
  const assembled = new Uint8Array(first.totalSize);
  let offset = 0;
  const b0 = decodeBase64ToUint8Array(first.base64);
  assembled.set(b0, offset);
  offset += b0.byteLength;
  let done = first.done;
  while (!done && offset < first.totalSize) {
    const chunk = await callToolJson<{ done: boolean; base64: string }>("ov_read_file_chunk", {
      filePath,
      offset,
    });
    const b = decodeBase64ToUint8Array(chunk.base64);
    assembled.set(b, offset);
    offset += b.byteLength;
    done = chunk.done || b.byteLength === 0;
  }
  return assembled;
}

async function renderCurrentDocx() {
  if (!currentBytes) return;
  clearSearchHighlights();
  showLoading("正在渲染 Word 文档…", `${currentFileName} (${formatBytes(currentBytes.byteLength)})`);

  el.docStyleHost.innerHTML = "";
  el.docBodyHost.innerHTML = "";
  el.docBodyHost.classList.toggle("mode-flow", layoutMode === "flow");
  el.docBodyHost.classList.toggle("dark-paper", darkPaper);

  try {
    const ab = preparedRenderBuffer
      ? preparedRenderBuffer.slice(0)
      : currentBytes.buffer.slice(
          currentBytes.byteOffset,
          currentBytes.byteOffset + currentBytes.byteLength
        );
    // Keep data: URLs when equations were converted so we can tag them cleanly for dark-paper mode;
    // for giant (> 12 MiB) image-heavy docs without equations, use blob: URLs to save DOM memory
    const useBase64 = currentBytes.byteLength <= 12 * 1024 * 1024;
    await renderAsync(ab, el.docBodyHost, el.docStyleHost, {
      className: "docx",
      inWrapper: true,
      ignoreWidth: layoutMode === "flow",
      ignoreHeight: layoutMode === "flow",
      ignoreFonts: false,
      breakPages: layoutMode === "paginated",
      ignoreLastRenderedPageBreak: true,
      experimental: false,
      trimXmlDeclaration: true,
      useBase64URL: useBase64,
      renderHeaders: layoutMode === "paginated",
      renderFooters: layoutMode === "paginated",
      renderFootnotes: true,
      renderEndnotes: true,
      renderChanges: true,
      renderComments: false,
      debug: false,
    });

    // Tag converted MathType / WMF equation images so dark-paper mode inverts them cleanly to white ink
    if (convertedEqSignatures.size > 0) {
      const imgs = el.docBodyHost.querySelectorAll<HTMLImageElement>("img");
      for (const img of imgs) {
        const src = img.getAttribute("src") || "";
        const marker = "base64,";
        const pos = src.indexOf(marker);
        if (pos !== -1) {
          const sig = src.slice(pos + marker.length, pos + marker.length + 64);
          if (convertedEqSignatures.has(sig)) {
            img.classList.add("ov-metafile-eq");
          }
        }
      }
    }

    hideOverlay();
    buildOutline();

    const pages = el.docBodyHost.querySelectorAll("section.docx").length;
    const rawText = (el.docBodyHost.innerText || "").trim();
    const charCount = rawText.replace(/\s+/g, "").length;
    const wordCount = rawText ? rawText.split(/\s+/).filter(Boolean).length : 0;
    const eqBadge = convertedEqCount > 0 ? ` · 已渲染 ${convertedEqCount} 个公式` : "";

    el.statusLeft.textContent =
      layoutMode === "paginated"
        ? `共 ${Math.max(1, pages)} 页 · 约 ${charCount.toLocaleString()} 字符（${wordCount.toLocaleString()} 词）${eqBadge}`
        : `连续视图 · 约 ${charCount.toLocaleString()} 字符（${wordCount.toLocaleString()} 词）${eqBadge}`;

    requestAnimationFrame(() => {
      fitToWidth();
      if (el.searchInput.value.trim()) {
        runSearch(el.searchInput.value);
      }
    });
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    void showLargeFilePanel(`渲染 .docx 失败：${msg}`);
  }
}

async function showLargeFilePanel(reasonText?: string, customSearchPath?: string) {
  el.stateOverlay.classList.remove("hidden");
  el.stateOverlay.innerHTML = `
    <div class="state-card large-card">
      <div class="state-badge">大文件突破模式（突破 10 MiB 限制）</div>
      <div class="state-title">${escapeHtml(currentFileName || "Word 文档")}</div>
      <div class="state-detail">
        ${escapeHtml(
          reasonText ||
            "该文件超出 Antigravity 默认 10 MiB 预览通道上限。可直接从下方一键调用本机 Word 高保真预览，或分片直读渲染。"
        )}
      </div>

      <div class="lf-section">
        <div class="lf-label">1. 本机自动定位结果</div>
        <div id="lf-matches" class="lf-matches">
          <div class="lf-muted">正在工作区及常用目录搜索同名文件…</div>
        </div>
      </div>

      <div class="lf-section">
        <div class="lf-label">2. 手动粘贴文件路径或所在文件夹（支持其他盘符）</div>
        <div class="lf-path-row">
          <input id="lf-path-input" type="text" placeholder="例如 /path/to/Paper.docx 或 D:\\Docs\\Paper.docx（自动去除首尾双引号）" value="${escapeHtml(customSearchPath || "")}" />
          <button id="lf-path-go" class="btn-secondary">定位</button>
        </div>
      </div>

      <div class="lf-section">
        <div class="lf-label">3. 或直接拖入 / 选择本地 .docx / .doc（无 10 MiB 上限）</div>
        <label id="lf-dropzone" class="lf-dropzone">
          <input id="lf-file-input" type="file" accept=".docx,.doc" style="display:none" />
          <span>点击选择本地 .docx / .doc 文件，或直接拖拽到此处</span>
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
      const wordMatches = res.matches.filter((m) => /\.(docx|doc)$/i.test(m.name));
      if (!wordMatches.length) {
        host.innerHTML = `<div class="lf-muted">未在默认目录找到同名文档，请在下方粘贴完整路径或直接拖入文件。</div>`;
        return;
      }
      host.innerHTML = "";
      for (const m of wordMatches) {
        const row = document.createElement("div");
        row.className = "lf-match-item";
        row.innerHTML = `
          <div class="lf-match-info">
            <div class="lf-match-name">${escapeHtml(m.name)} <span class="lf-size">${escapeHtml(formatBytes(m.sizeBytes))}</span></div>
            <div class="lf-match-path" title="${escapeHtml(m.path)}">${escapeHtml(m.dir)} · ${escapeHtml(formatTime(m.mtimeIso))}</div>
          </div>
          <div class="lf-match-btns">
            <button class="btn-primary act-pdf" title="调用本机 Word 转缓存 PDF 并在 Antigravity 原生 PDF 预览器打开（100% 还原公式与分页）">Word 高保真 PDF</button>
            <button class="btn-secondary act-chunk" title="不启动 Word，直接分片读入当前标签页渲染">分片直读</button>
            <button class="btn-ghost act-ext" title="用本地 Microsoft Word 打开">外部打开</button>
          </div>
        `;
        row.querySelector(".act-pdf")?.addEventListener("click", () => {
          currentLocalPath = m.path;
          currentFileName = m.name;
          void triggerWordPdfPreview(m.path, false);
        });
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

  pathGo.addEventListener("click", () => {
    void triggerLocate(pathInput.value.trim());
  });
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
  dropzone.addEventListener("dragleave", () => {
    dropzone.classList.remove("drag-over");
  });
  dropzone.addEventListener("drop", (e) => {
    e.preventDefault();
    dropzone.classList.remove("drag-over");
    const f = e.dataTransfer?.files?.[0];
    if (f) void loadBrowserFile(f);
  });

  void triggerLocate(customSearchPath);
}

async function loadFile(file: FilePayload | null | undefined) {
  if (!file?.resourceUri) return;
  if (loadedUri === file.resourceUri && currentBytes) return;

  loadedUri = file.resourceUri;
  currentLocalPath = null;
  currentFileName = file.name || "document.docx";
  el.fileName.textContent = currentFileName;
  el.fileName.title = currentFileName;
  el.fileMeta.textContent = "读取中…";
  hideNotice();
  updatePdfButtonState();
  showLoading("正在读取文档内容…", currentFileName);

  try {
    const result = await app.readServerResource({ uri: file.resourceUri });
    const first = result?.contents?.[0];
    if (!first) {
      throw new Error("宿主未返回文件内容（contents 为空）。");
    }

    let bytes: Uint8Array;
    if ("blob" in first && typeof first.blob === "string") {
      bytes = decodeBase64ToUint8Array(first.blob);
    } else if ("text" in first && typeof first.text === "string") {
      bytes = new TextEncoder().encode(first.text);
    } else {
      throw new Error("宿主返回了不支持的资源内容格式。");
    }

    await applyLoadedBytes(bytes, currentFileName);
  } catch (err) {
    loadedUri = null;
    const msg = err instanceof Error ? err.message : String(err);
    const isTooLarge = /10\s*m|size|limit|large|exceed|too big/i.test(msg);
    el.fileMeta.textContent = isTooLarge ? "> 10 MiB" : "直读受限";
    void showLargeFilePanel(
      isTooLarge
        ? `该文件超过 Antigravity 默认 10 MiB 预览通道上限（${msg}）。可从下方一键使用本机 Word 高保真转 PDF 预览，或分片直读渲染：`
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

// Toolbar wiring
el.btnOutline.addEventListener("click", () => {
  outlineOpen = !outlineOpen;
  el.outlineSidebar.classList.toggle("hidden", !outlineOpen);
  el.btnOutline.classList.toggle("active", outlineOpen);
});

el.btnMode.addEventListener("click", () => {
  layoutMode = layoutMode === "paginated" ? "flow" : "paginated";
  el.btnMode.textContent = layoutMode === "paginated" ? "分页" : "连续";
  el.btnMode.title =
    layoutMode === "paginated"
      ? "当前为分页视图，点击切换连续流式视图"
      : "当前为连续流式视图，点击切换分页视图";
  void renderCurrentDocx();
});

el.btnZoomOut.addEventListener("click", () => applyZoom(zoomPct - 10));
el.btnZoomIn.addEventListener("click", () => applyZoom(zoomPct + 10));
el.btnZoomReset.addEventListener("click", () => applyZoom(100));
el.btnZoomFit.addEventListener("click", () => fitToWidth());

el.btnDarkPaper.addEventListener("click", () => {
  darkPaper = !darkPaper;
  el.btnDarkPaper.classList.toggle("active", darkPaper);
  el.docBodyHost.classList.toggle("dark-paper", darkPaper);
});

el.btnCopyText.addEventListener("click", async () => {
  const text = (el.docBodyHost.innerText || "").trim();
  if (!text) return;
  let ok = false;
  try {
    await navigator.clipboard.writeText(text);
    ok = true;
  } catch {
    try {
      const ta = document.createElement("textarea");
      ta.value = text;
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
  const prev = el.btnCopyText.textContent;
  el.btnCopyText.textContent = ok ? "已复制" : "复制失败";
  setTimeout(() => {
    el.btnCopyText.textContent = prev || "复制文本";
  }, 1500);
});

el.btnWordPdf.addEventListener("click", () => {
  void triggerWordPdfPreview();
});

el.noticeClose.addEventListener("click", hideNotice);

let searchTimer: number | undefined;
el.searchInput.addEventListener("input", () => {
  window.clearTimeout(searchTimer);
  searchTimer = window.setTimeout(() => runSearch(el.searchInput.value), 180);
});

el.searchInput.addEventListener("keydown", (e) => {
  if (e.key === "Enter") {
    e.preventDefault();
    if (searchMarks.length === 0) {
      runSearch(el.searchInput.value);
    } else {
      jumpSearch(searchIdx + (e.shiftKey ? -1 : 1));
    }
  } else if (e.key === "Escape") {
    el.searchInput.value = "";
    clearSearchHighlights();
    el.searchInput.blur();
  }
});

el.btnSearchPrev.addEventListener("click", () => jumpSearch(searchIdx - 1));
el.btnSearchNext.addEventListener("click", () => jumpSearch(searchIdx + 1));

window.addEventListener("keydown", (e) => {
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === "f") {
    e.preventDefault();
    el.searchInput.focus();
    el.searchInput.select();
  }
});

const app = new App(
  { name: "OfficeWordViewer", version: "1.3.0" },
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
  updatePdfButtonState();
  showLoading("正在连接 Antigravity…");
  try {
    await app.connect();
    connected = true;
    applyTheme(app.getHostContext());
    if (pendingFile) {
      await loadFile(pendingFile);
    } else {
      void showLargeFilePanel("点击文件树中的 .docx 自动预览，或直接在此选择/拖入任意大小的 .docx 文件。");
    }
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    void showLargeFilePanel(`宿主连接异常：${msg}`);
  }
}

void boot();
