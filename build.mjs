import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import * as esbuild from "esbuild";

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const serverOutDir = path.join(__dirname, "server");
const uiOutDir = path.join(__dirname, "ui");

fs.mkdirSync(serverOutDir, { recursive: true });
fs.mkdirSync(uiOutDir, { recursive: true });

// 1. Bundle MCP stdio server (self-contained single ESM file)
await esbuild.build({
  entryPoints: [path.join(__dirname, "src", "server.ts")],
  bundle: true,
  platform: "node",
  target: "node20",
  format: "esm",
  outfile: path.join(serverOutDir, "server.mjs"),
  banner: {
    js: 'import { createRequire as __createRequire } from "node:module"; const require = __createRequire(import.meta.url);',
  },
  minify: false,
  logLevel: "info",
});

// Helper: bundle browser TS and inline safely into HTML template
async function buildSingleHtml(entryTs, templateHtml, outHtml) {
  const result = await esbuild.build({
    entryPoints: [entryTs],
    bundle: true,
    platform: "browser",
    target: ["chrome120"],
    format: "iife",
    write: false,
    minify: true,
    define: {
      "process.env.NODE_ENV": '"production"',
      global: "globalThis",
    },
    logLevel: "info",
  });

  const jsCode = result.outputFiles[0].text.replace(/<\/script/gi, "<\\/script");
  const tpl = fs.readFileSync(templateHtml, "utf8");
  const placeholder = "<!-- INLINE_SCRIPT -->";
  if (!tpl.includes(placeholder)) {
    throw new Error(`Missing placeholder in ${templateHtml}`);
  }
  const finalHtml = tpl.replace(placeholder, () => `<script>\n${jsCode}\n</script>`);
  fs.writeFileSync(outHtml, finalHtml, "utf8");
  const kb = (Buffer.byteLength(finalHtml, "utf8") / 1024).toFixed(1);
  console.log(`Built ${path.basename(outHtml)} (${kb} KB)`);
}

await buildSingleHtml(
  path.join(__dirname, "src", "docx-viewer.ts"),
  path.join(__dirname, "src", "docx-viewer.html"),
  path.join(uiOutDir, "docx-viewer.html")
);

await buildSingleHtml(
  path.join(__dirname, "src", "xlsx-viewer.ts"),
  path.join(__dirname, "src", "xlsx-viewer.html"),
  path.join(uiOutDir, "xlsx-viewer.html")
);

await buildSingleHtml(
  path.join(__dirname, "src", "ppt-viewer.ts"),
  path.join(__dirname, "src", "ppt-viewer.html"),
  path.join(uiOutDir, "ppt-viewer.html")
);

const srvKb = (fs.statSync(path.join(serverOutDir, "server.mjs")).size / 1024).toFixed(1);
console.log(`Built server.mjs (${srvKb} KB)`);
