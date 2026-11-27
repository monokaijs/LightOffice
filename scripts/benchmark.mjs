import { chromium } from 'playwright';
import { resolve } from 'node:path';

const target = process.env.LIGHTOFFICE_URL || 'http://127.0.0.1:4173/';
const browser = await chromium.launch({ channel: process.env.LIGHTOFFICE_BROWSER || 'chrome' });
const editorSource = resolve('vendor/office-editors/public');
const workloads = [
  {
    name: 'Document relayout near the start of 200 pages',
    route: 'quire/js/layout.js',
    async measure(page) {
      return page.evaluate(() => {
        const { D, layout } = L;
        const blocks = D.doc.main.blocks = Array.from({ length: 4_000 }, (_, index) => {
          const text = D.text(`Paragraph ${index} · A short line of text in the pagination fixture.`);
          return D.para([text], index % 20 === 0 && index ? { pageBreakBefore: true } : {});
        });
        layout.render();
        const run = () => {
          const paragraph = blocks[75];
          D.touch(paragraph);
          layout.update({ paras: new Set([paragraph]) });
        };
        run();
        const times = [];
        for (let index = 0; index < 15; index++) {
          const start = performance.now();
          run();
          times.push(performance.now() - start);
        }
        return { times, result: layout.pages.length };
      });
    },
  },
  {
    name: 'Dependency invalidation for 100,000 spreadsheet formulas',
    route: 'ledger/js/calc.js',
    async measure(page) {
      return page.evaluate(() => {
        const sheet = { get: () => null };
        const nodes = Array.from({ length: 100_000 }, (_, index) => ({ cell: { dirty: false }, sh: sheet, r: index + 1, c: 0 }));
        const graph = {
          volatile: [],
          dependents(_sheet, row, _column, out) {
            if (row === 0) for (const node of nodes) out.push(node);
          },
        };
        const run = () => L.calc.Graph.prototype.invalidate.call(graph, [{ sh: sheet, r: 0, c: 0 }]).length;
        run();
        const times = [];
        let result;
        for (let index = 0; index < 15; index++) {
          const start = performance.now();
          result = run();
          times.push(performance.now() - start);
        }
        if (!nodes.every(node => node.cell.dirty)) throw new Error('Missing dirty dependency');
        return { times, result };
      });
    },
  },
  {
    name: 'Thumbnail panel rebuild for a 100-slide deck',
    route: 'lectern/js/panes.js',
    async measure(page) {
      return page.evaluate(async () => {
        const sample = L.app.buildSample();
        const slides = sample.slides;
        sample.slides = Array.from({ length: 100 }, (_, index) => ({ ...slides[index % slides.length], id: 'bench-' + index }));
        L.pres = sample;
        const times = [];
        const render = async () => {
          const start = performance.now();
          L.panes.left.render();
          // Force layout so the cost of constructing the thumbnails is included.
          L.panes.left.body.getBoundingClientRect();
          const elapsed = performance.now() - start;
          await new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)));
          return elapsed;
        };
        await render();
        for (let index = 0; index < 15; index++) times.push(await render());
        if (L.panes.left.body.querySelectorAll('.th-frame').length !== 100) throw new Error('Missing thumbnail controls');
        return { times, result: 100, painted: L.panes.left.body.querySelectorAll('.thumb-box').length };
      });
    },
  },
];

function p95(times) {
  return times.sort((a, b) => a - b)[Math.ceil(times.length * .95) - 1];
}

try {
  console.log(`Chromium ${browser.version()} · 15 timed repetitions per implementation`);
  for (const workload of workloads) {
    const compare = [];
    for (const original of [true, false]) {
      const page = await browser.newPage({ viewport: { width: 1440, height: 960 } });
      try {
        if (original) await page.route(`**/${workload.route}`, route => route.fulfill({
          path: resolve(editorSource, workload.route),
          contentType: 'text/javascript',
        }));
        await page.goto(new URL(workload.route.split('/')[0] + '/?new', target).href);
        await page.locator('.rb-tab').first().waitFor();
        compare.push(await workload.measure(page));
      } finally {
        await page.close();
      }
    }
    const [original, modified] = compare;
    if (original.result !== modified.result) throw new Error(workload.name + ' produced a different result');
    const before = p95(original.times);
    const after = p95(modified.times);
    console.log(`${workload.name}: ${before.toFixed(1)} → ${after.toFixed(1)} ms p95`);
    if (modified.painted != null) console.log(`  Rendered thumbnails: ${original.painted} → ${modified.painted}`);
  }
} finally {
  await browser.close();
}
