'use strict';
// Real-browser smoke test of the Probability Lab (#520).
// Serves the repository root on a local port, opens lab/ at desktop and phone
// sizes in Chromium, and fails on a script error, an external request, a
// horizontal page scroll, a missing module anchor, a distribution that does
// not render, an invalid input without a message, or a Parameter Effects
// family that does not produce results.
//
//   node lab/tests/browser.smoke.cjs
//
// Needs the playwright package and its Chromium browser.
const http = require('http');
const fs = require('fs');
const path = require('path');
const { chromium, devices } = require('playwright');

const root = path.resolve(__dirname, '..', '..');
const types = { '.html': 'text/html', '.js': 'text/javascript', '.css': 'text/css', '.svg': 'image/svg+xml', '.png': 'image/png', '.jpg': 'image/jpeg' };

function serve() {
  const server = http.createServer((req, res) => {
    let file = path.join(root, decodeURIComponent(new URL(req.url, 'http://x').pathname));
    if (!file.startsWith(root)) { res.writeHead(403); res.end(); return; }
    if (fs.existsSync(file) && fs.statSync(file).isDirectory()) file = path.join(file, 'index.html');
    if (!fs.existsSync(file)) { res.writeHead(404); res.end(); return; }
    res.writeHead(200, { 'Content-Type': types[path.extname(file)] || 'application/octet-stream' });
    fs.createReadStream(file).pipe(res);
  });
  return new Promise(resolve => server.listen(0, '127.0.0.1', () => resolve(server)));
}

async function check(browser, origin, name, options, failures) {
  const context = await browser.newContext(options);
  const page = await context.newPage();
  const fail = message => failures.push(`${name}: ${message}`);
  page.on('pageerror', e => fail(`page error: ${e.message}`));
  page.on('console', m => { if (m.type() === 'error') fail(`console error: ${m.text()}`); });
  page.on('request', r => { if (!r.url().startsWith(origin)) fail(`external request: ${r.url()}`); });
  page.on('response', r => { if (r.status() >= 400) fail(`HTTP ${r.status()}: ${r.url()}`); });
  await page.goto(`${origin}/lab/`, { waitUntil: 'networkidle' });

  for (const id of ['start', 'explorer', 'parameter-effects', 'tails', 'roadmap']) {
    if (!(await page.$(`#${id}`))) fail(`missing anchor #${id}`);
  }
  const ids = await page.$$eval('#distribution option', o => o.map(x => x.value));
  if (ids.length !== 17) fail(`expected 17 distributions, found ${ids.length}`);
  for (const id of ids) {
    await page.selectOption('#distribution', id);
    for (const mode of await page.$$eval('#inverse-mode option', o => o.map(x => x.value))) {
      await page.selectOption('#inverse-mode', mode);
      for (const log of [false, true]) {
        await page.setChecked('#log-scale', log);
        const r = await page.evaluate(() => ({
          status: document.getElementById('input-status').textContent,
          marks: document.querySelectorAll('#plot path, #plot polyline, #plot rect, #plot circle').length,
          formulas: document.getElementById('formulas').textContent.trim().length,
          tails: document.querySelectorAll('#tail-rows tr').length,
        }));
        if (!/Valid inputs/.test(r.status)) fail(`${id} (${mode}, log ${log}): ${r.status.trim()}`);
        if (r.marks < 2 || r.formulas === 0 || r.tails === 0) fail(`${id} (${mode}, log ${log}): plot, formulas or tail table not rendered`);
      }
    }
  }
  await page.fill('#probability', 'abc');
  if (/Valid inputs/.test(await page.textContent('#input-status'))) fail('invalid probability accepted');
  await page.fill('#probability', '0.95');

  const families = await page.$$eval('#pe-distribution option', o => o.map(x => x.value));
  if (families.length !== 16) fail(`expected 16 Parameter Effects families, found ${families.length}`);
  for (const id of families) {
    await page.selectOption('#pe-distribution', id);
    await page.click('#pe-run');
    const r = await page.evaluate(() => ({
      status: document.getElementById('pe-status').textContent,
      rows: document.querySelectorAll('#pe-results tr').length,
      sweep: document.querySelectorAll('#pe-sweep-results tr').length,
    }));
    if (!/Comparison complete/.test(r.status) || r.rows < 3 || r.sweep < 2) fail(`Parameter Effects ${id}: ${r.status.trim()}`);
  }
  const overflow = await page.evaluate(() => document.documentElement.scrollWidth - document.documentElement.clientWidth);
  if (overflow > 0) fail(`horizontal page scroll of ${overflow}px`);
  await context.close();
}

(async () => {
  const server = await serve();
  const origin = `http://127.0.0.1:${server.address().port}`;
  const browser = await chromium.launch();
  const failures = [];
  try {
    for (const [name, options] of [
      ['desktop', { viewport: { width: 1440, height: 900 } }],
      ['phone', devices['iPhone 13']],
      ['tablet', devices['iPad Mini']],
    ]) await check(browser, origin, name, options, failures);
  } finally {
    await browser.close();
    server.close();
  }
  if (failures.length) {
    console.error(failures.join('\n'));
    process.exit(1);
  }
  console.log('PASS: browser smoke test at desktop, phone and tablet sizes (17 distributions, 16 Parameter Effects families)');
})().catch(e => { console.error(e); process.exit(1); });
