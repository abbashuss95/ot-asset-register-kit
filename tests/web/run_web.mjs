// Runs kit/ot-asset-register.html in jsdom and prints what the page calculates, as JSON.
//   node tests/web/run_web.mjs kit/ot-asset-register.html examples/water-plant.xlsx examples/factory.xlsx [p2i.csv]
// Used by tests/test_web.py, which compares the output with tools/checks.py.
import { readFileSync } from 'node:fs';
import { JSDOM } from 'jsdom';

const [html, ...files] = process.argv.slice(2);
const errors = [];
const dom = new JSDOM(readFileSync(html, 'utf8'), {
  runScripts: 'dangerously', pretendToBeVisual: true, url: 'https://example.invalid/',
  beforeParse(w) {
    w.DecompressionStream = globalThis.DecompressionStream;
    w.ReadableStream = globalThis.ReadableStream;
    w.TextDecoder = globalThis.TextDecoder;
    w.addEventListener('error', (e) => errors.push(String(e.message || e)));
  },
});
const w = dom.window;
const out = { errors, examples: {}, imported: {}, p2i: [] };
for (const name of ['water-plant', 'factory']) {
  out.examples[name] = w.__oarEvaluate(w.KIT.examples[name]);
  w.__oarShow(name, 'ar', 'diagram');                 // render every tab in both languages
  out.examples[name].svg = w.document.querySelectorAll('#tab-diagram svg rect').length;
  w.__oarShow(name, 'en', 'overview');
  out.examples[name].kpi = w.document.querySelector('.kpi .n').textContent;
}
for (const f of files) {
  if (f.endsWith('.xlsx')) {
    const buf = readFileSync(f);
    const reg = await w.__oarImportXlsx(buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength));
    out.imported[f] = { reg, result: w.__oarEvaluate(reg) };
  } else if (f.endsWith('.csv')) {
    const text = readFileSync(f, 'utf8').replace(/^\ufeff/, '');
    const [head, ...rows] = text.trim().split(/\r?\n/);
    // simple CSV split is enough for the header; the page parser handles the rows
    out.p2iText = text;
  }
}
if (out.p2iText) {
  // use the page's own CSV parser through a fake file load
  const lines = out.p2iText;
  out.p2i = await new Promise((resolve) => {
    const f = new w.File([lines], 'assets.csv', { type: 'text/csv' });
    const input = w.document.querySelector('#file');
    Object.defineProperty(input, 'files', { value: [f], configurable: true });
    input.dispatchEvent(new w.Event('change'));
    setTimeout(() => resolve(w.__oarEvaluate({ assets: [], zones: [] }) && w.document.querySelectorAll('#tab-assets tbody tr').length), 300);
  });
  delete out.p2iText;
}
console.log(JSON.stringify(out));
