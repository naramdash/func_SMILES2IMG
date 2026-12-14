#!/usr/bin/env node
/**
 * Rasterizes the SVG source icons in office-addin/Smiles2Img.Core/assets/icons/styles/svg/
 * into exact multi-DPI 32bpp RGBA PNGs in office-addin/Smiles2Img.Core/assets/icons/styles/png/
 * using headless Microsoft Edge or Google Chrome (zero npm dependencies).
 *
 * Usage: node scripts/media/Rasterize-StyleIcons.mjs
 */
import fs from 'node:fs';
import path from 'node:path';
import os from 'node:os';
import http from 'node:http';
import { spawn } from 'node:child_process';
import { fileURLToPath } from 'node:url';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const repoRoot = path.resolve(__dirname, '..', '..');
const stylesRoot = path.join(repoRoot, 'office-addin', 'Smiles2Img.Core', 'assets', 'icons', 'styles');
const svgDir = path.join(stylesRoot, 'svg');
const pngDir = path.join(stylesRoot, 'png');

fs.mkdirSync(pngDir, { recursive: true });

const svgFiles = fs.readdirSync(svgDir).filter((f) => f.endsWith('.svg')).sort();
if (svgFiles.length === 0) {
  console.error('No SVG files found in', svgDir);
  process.exit(1);
}

const svgs = {};
const jobs = [];
for (const file of svgFiles) {
  const name = file.replace(/\.svg$/i, '');
  svgs[name] = fs.readFileSync(path.join(svgDir, file), 'utf8');
  if (name === 'customize-style') {
    for (const size of [32, 40, 48, 64]) jobs.push({ name, outName: `customize-style-${size}.png`, size });
  } else if (name === 'customize-style-16') {
    for (const size of [16, 20, 24]) jobs.push({ name, outName: `customize-style-${size}.png`, size });
  } else {
    for (const size of [16, 20, 24, 32]) jobs.push({ name, outName: `${name}-${size}.png`, size });
  }
}

const browserPath = [
  'C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe',
  'C:\\Program Files\\Microsoft\\Edge\\Application\\msedge.exe',
  'C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe',
].find((p) => fs.existsSync(p));

if (!browserPath) {
  console.error('Could not locate Microsoft Edge or Google Chrome for SVG rasterization.');
  process.exit(1);
}

const html = `<!doctype html>
<html><head><meta charset="utf-8"></head><body>
<script>
const SVGS = ${JSON.stringify(svgs)};
const JOBS = ${JSON.stringify(jobs)};
async function render(svgText, size) {
  const blob = new Blob([svgText], { type: 'image/svg+xml;charset=utf-8' });
  const url = URL.createObjectURL(blob);
  try {
    const img = await new Promise((resolve, reject) => {
      const i = new Image();
      i.onload = () => resolve(i);
      i.onerror = reject;
      i.width = size;
      i.height = size;
      i.src = url;
    });
    const c = document.createElement('canvas');
    c.width = size;
    c.height = size;
    const ctx = c.getContext('2d');
    ctx.clearRect(0, 0, size, size);
    ctx.imageSmoothingEnabled = true;
    ctx.imageSmoothingQuality = 'high';
    ctx.drawImage(img, 0, 0, size, size);
    return c.toDataURL('image/png').split(',')[1];
  } finally {
    URL.revokeObjectURL(url);
  }
}
(async () => {
  const out = {};
  for (const job of JOBS) {
    out[job.outName] = await render(SVGS[job.name], job.size);
  }
  await fetch('/done', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify(out),
  });
})().catch(async (err) => {
  await fetch('/error', { method: 'POST', body: String(err && err.stack || err) });
});
</script>
</body></html>`;

const tmpProfile = fs.mkdtempSync(path.join(os.tmpdir(), 's2i-raster-'));
let child = null;
let finished = false;
let timeoutId = null;

function cleanup() {
  if (timeoutId) { clearTimeout(timeoutId); timeoutId = null; }
  try { if (child) child.kill(); } catch {}
  try { fs.rmSync(tmpProfile, { recursive: true, force: true }); } catch {}
}

function fail(message) {
  if (finished) return;
  finished = true;
  console.error(message);
  try { server.close(); } catch {}
  cleanup();
  process.exit(1);
}

const server = http.createServer((req, res) => {
  if (req.method === 'GET' && req.url === '/') {
    res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8' });
    res.end(html);
    return;
  }
  if (req.method === 'POST' && req.url === '/done') {
    const chunks = [];
    req.on('data', (c) => chunks.push(c));
    req.on('end', () => {
      finished = true;
      const out = JSON.parse(Buffer.concat(chunks).toString('utf8'));
      for (const [fname, b64] of Object.entries(out)) {
        fs.writeFileSync(path.join(pngDir, fname), Buffer.from(b64, 'base64'));
      }
      res.writeHead(200);
      res.end('ok');
      server.close();
      cleanup();
      console.log(`Rasterized ${svgFiles.length} SVGs -> ${Object.keys(out).length} PNGs in ${path.relative(repoRoot, pngDir)}`);
    });
    return;
  }
  if (req.method === 'POST' && req.url === '/error') {
    const chunks = [];
    req.on('data', (c) => chunks.push(c));
    req.on('end', () => {
      res.writeHead(500);
      res.end('err');
      fail('Rasterization failed: ' + Buffer.concat(chunks).toString('utf8'));
    });
    return;
  }
  res.writeHead(404);
  res.end();
});

server.listen(0, '127.0.0.1', () => {
  const { port } = server.address();
  timeoutId = setTimeout(() => fail('Rasterization timed out after 30s waiting for headless browser.'), 30000);
  child = spawn(browserPath, [
    '--headless=new',
    '--disable-gpu',
    '--no-first-run',
    '--no-default-browser-check',
    `--user-data-dir=${tmpProfile}`,
    `http://127.0.0.1:${port}/`,
  ], { stdio: 'ignore' });
  child.on('error', (err) => fail(`Failed to spawn headless browser: ${err.message}`));
  child.on('exit', (code, signal) => {
    if (!finished) {
      fail(`Headless browser exited prematurely before rasterization completed (code=${code}, signal=${signal}).`);
    }
  });
});
