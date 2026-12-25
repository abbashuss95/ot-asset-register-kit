// Opens kit/ot-asset-register.html in a real headless Chromium, checks it, and saves the
// pictures in docs/images. Not part of CI (needs a Chromium download):
//   npm i puppeteer-core @sparticuz/chromium   (in any folder; set NODE_PATH to its node_modules)
//   node tests/web/shoot.mjs
import { fileURLToPath, pathToFileURL } from 'node:url';
import path from 'node:path';
import fs from 'node:fs';
import puppeteer from 'puppeteer-core';
import chromium from '@sparticuz/chromium';

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..', '..');
const page_url = pathToFileURL(path.join(root, 'kit', 'ot-asset-register.html')).href;
const out = path.join(root, 'docs', 'images');
const browser = await puppeteer.launch({ executablePath: await chromium.executablePath(), args: chromium.args, headless: true });
const problems = [];

async function open(width, height, hash = '') {
  const p = await browser.newPage();
  p.on('pageerror', (e) => problems.push('pageerror: ' + e.message));
  p.on('console', (m) => { if (m.type() === 'error') problems.push('console: ' + m.text()); });
  await p.setViewport({ width, height, deviceScaleFactor: 1.5 });
  await p.goto(page_url + hash, { waitUntil: 'load' });
  return p;
}
async function tab(p, name) { await p.click(`.tabs button[data-tab="${name}"]`); await new Promise((r) => setTimeout(r, 150)); }
async function shot(p, file, full = false, clip = null) {
  await p.evaluate(() => document.querySelector('#toast').classList.remove('show'));
  await new Promise((r) => setTimeout(r, 300));
  await p.screenshot({ path: path.join(out, file), fullPage: full, ...(clip ? { clip } : {}) });
  console.log('wrote', file);
}

// 1. empty page, then the real file picker with the example workbook
let p = await open(1280, 760);
await shot(p, 'web-start.png');
const input = await p.$('#file');
await input.uploadFile(path.join(root, 'examples', 'water-plant.xlsx'));
await p.waitForSelector('#app:not([hidden])');
const kpi = await p.$eval('.kpi .n', (e) => e.textContent);
if (kpi !== '34') problems.push('xlsx upload: expected 34 assets, got ' + kpi);
await shot(p, 'web-overview.png');
await tab(p, 'diagram');
const box = await (await p.$('#tab-diagram .card')).boundingBox();
await shot(p, 'web-diagram.png', false, { x: 0, y: box.y - 10, width: 1280, height: box.height + 20 });
await tab(p, 'fix');
await shot(p, 'web-fix-list.png');
await tab(p, 'otcc');
await shot(p, 'web-otcc.png');
await tab(p, 'assets');
await p.type('#q', 'hmi');
const rows = await p.$$eval('#tab-assets tbody tr', (r) => r.length);
if (rows !== 3) problems.push('search "hmi": expected 3 rows, got ' + rows);
const pdf = await p.pdf({ format: 'A4', printBackground: true, preferCSSPageSize: true });
if (pdf.length < 20000) problems.push('print to PDF looks empty');
fs.writeFileSync(path.join(root, 'examples', 'water-plant-report.pdf'), pdf);
console.log('wrote examples/water-plant-report.pdf');
await p.close();

// 2. pcap2inventory files (assets + zones + conduits together)
p = await open(1280, 760);
const p2 = path.join(root, 'tests', 'data');
await (await p.$('#file')).uploadFile(path.join(p2, 'pcap2inventory-demo-assets.csv'), path.join(p2, 'pcap2inventory-demo-zones.csv'),
  path.join(p2, 'pcap2inventory-demo-conduits.csv'));
await p.waitForSelector('#app:not([hidden])');
if (await p.$eval('#notice', (e) => e.hidden)) problems.push('pcap2inventory notice not shown');
await tab(p, 'diagram');
const zboxes = await p.$$eval('#tab-diagram svg g', (g) => g.length);
if (zboxes < 4) problems.push('pcap2inventory zones not drawn: ' + zboxes);
await shot(p, 'web-pcap2inventory.png');
await p.close();

// 3. Arabic, phone width
p = await open(390, 844);
await p.evaluate(() => window.__oarShow('factory', 'ar', 'overview'));
await p.waitForSelector('html[dir=rtl]');
await shot(p, 'web-mobile-ar.png');
await tab(p, 'fix');
await shot(p, 'web-mobile-ar-fix.png');
const overflow = await p.evaluate(() => document.documentElement.scrollWidth - window.innerWidth);
if (overflow > 2) problems.push('mobile: page is wider than the screen by ' + overflow + 'px');
await p.close();

// 4. Arabic desktop overview for the README
p = await open(1280, 760);
await p.evaluate(() => window.__oarShow('factory', 'ar', 'overview'));
await p.waitForSelector('html[dir=rtl]');
await shot(p, 'web-overview-ar.png');
const pdfAr = await p.pdf({ format: 'A4', printBackground: true, preferCSSPageSize: true });
fs.writeFileSync(path.join(root, 'examples', 'factory-report-ar.pdf'), pdfAr);
console.log('wrote examples/factory-report-ar.pdf');
await p.close();

await browser.close();
if (problems.length) { console.error('PROBLEMS:\n' + problems.join('\n')); process.exit(1); }
console.log('real-browser checks passed');
