'use strict';
// Real-browser smoke test of the Probability Lab (#520).
// Serves the repository root on a local port, opens lab/ at desktop and phone
// sizes in Chromium, and fails on a script error, an external request, a
// horizontal page scroll, a missing module anchor, a Start here index that
// misses a module, a Probabilities & Quantiles example that does not load, a
// distribution that does not render, an invalid input without a message, or
// a Parameter Effects family that does not produce results, or an
// accessibility failure (#557): an axe-core WCAG 2.2 A/AA violation, text or a
// chart mark below its WCAG contrast ratio in the light or dark theme, a
// control that Tab does not reach, a focus without a visible indicator, or a
// keyboard trap.
//
//   node lab/tests/browser.smoke.cjs
//
// Needs the playwright package and its Chromium browser.
const http = require('http');
const fs = require('fs');
const path = require('path');
const { chromium, devices } = require('playwright');
const { axeViolations, contrastFailures, keyboardFailures } = require('./a11y.cjs');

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

async function accessibility(page, fail, when, keyboard) {
  for (const v of await axeViolations(page)) fail(`axe ${when}: ${v}`);
  for (const c of await contrastFailures(page)) fail(`contrast ${when}: ${c}`);
  if (keyboard) for (const k of await keyboardFailures(page)) fail(`keyboard ${when}: ${k}`);
}

// The dark theme gets the accessibility audit only: the calculations do not
// depend on the colour scheme, and the light runs exercise them in full.
async function checkTheme(browser, origin, name, options, failures) {
  const context = await browser.newContext(options);
  const page = await context.newPage();
  const fail = message => failures.push(`${name}: ${message}`);
  page.on('pageerror', e => fail(`page error: ${e.message}`));
  page.on('request', r => { if (!r.url().startsWith(origin)) fail(`external request: ${r.url()}`); });
  await page.goto(`${origin}/lab/`, { waitUntil: 'networkidle' });
  for (const id of ['pe-run', 'et-run', 'et-inverse-run', 'dd-run', 'fr-run', 'dg-play-run']) await page.click(`#${id}`);
  await page.selectOption('#cmp-mode', 'difference');
  await accessibility(page, fail, 'after runs', true);
  await context.close();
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
  await accessibility(page, fail, 'on load', name === 'desktop');

  for (const id of ['start', 'start-modules', 'probabilities', 'explorer', 'parameter-effects', 'tails', 'extreme-tails', 'comparison', 'discrete', 'financial-risk', 'diagnostics', 'validation-dashboard', 'run-register', 'roadmap']) {
    if (!(await page.$(`#${id}`))) fail(`missing anchor #${id}`);
  }
  const links = await page.evaluate(() => ({
    nav: [...document.querySelectorAll('nav[aria-label="Lab modules"] a[href^="#"]')].map(a => a.getAttribute('href')),
    index: [...document.querySelectorAll('#start-modules a')].map(a => ({ href: a.getAttribute('href'), purpose: a.querySelector('span')?.textContent.trim() || '' })),
  }));
  for (const href of links.nav) if (!(await page.$(href))) fail(`nav link ${href} has no target`);
  const indexed = links.index.map(l => l.href);
  for (const href of links.nav.filter(h => h !== '#start')) if (!indexed.includes(href)) fail(`Start here does not link ${href}`);
  for (const l of links.index) if (!l.purpose) fail(`Start here link ${l.href} has no purpose line`);
  const presets = await page.$$eval('#probabilities [data-preset]', b => b.map(x => x.dataset.preset));
  if (presets.length < 2) fail(`expected Probabilities & Quantiles presets, found ${presets.length}`);
  for (const preset of presets) {
    const [id, x, mode, p] = preset.split('|');
    await page.click(`#probabilities [data-preset="${preset}"]`);
    const r = await page.evaluate(() => ({
      id: document.getElementById('distribution').value, x: document.getElementById('threshold').value,
      mode: document.getElementById('inverse-mode').value, p: document.getElementById('probability').value,
      status: document.getElementById('input-status').textContent,
    }));
    if (r.id !== id || r.x !== x || r.mode !== mode || r.p !== p) fail(`preset ${preset} not loaded into the Explorer`);
    if (!/Valid inputs/.test(r.status)) fail(`preset ${preset}: ${r.status.trim()}`);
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
  const tailFamilies = await page.$$eval('#et-distribution option', o => o.map(x => x.value));
  if (tailFamilies.length !== 17) fail(`expected 17 Extreme Tails families, found ${tailFamilies.length}`);
  for (const id of tailFamilies) {
    await page.selectOption('#et-distribution', id);
    await page.click('#et-run');
    const r = await page.evaluate(() => ({
      status: document.getElementById('et-status').textContent,
      rows: document.querySelectorAll('#et-rows tr').length,
      marks: document.querySelectorAll('#et-chart path, #et-chart circle').length,
    }));
    if (!/Scan complete/.test(r.status) || r.rows < 2 || r.marks < 1) fail(`Extreme Tails ${id}: ${r.status.trim()}`);
  }
  await page.selectOption('#et-distribution', 'normal-standard');
  await page.fill('#et-exponent', '-400');
  await page.click('#et-inverse-run');
  const deep = await page.evaluate(() => ({
    q: document.getElementById('et-q').textContent,
    complement: document.getElementById('et-complement').textContent,
    notes: document.getElementById('et-inverse-note').textContent,
    status: document.getElementById('et-inverse-status').textContent,
    rows: document.querySelectorAll('#et-inverse-rows tr').length,
  }));
  if (!/0 \(rounded\)/.test(deep.q) || !/1 \(rounded\)/.test(deep.complement) || !/Inverse experiment complete/.test(deep.status) || deep.rows !== 3) fail('log-input inverse did not preserve the deep target');
  await page.fill('#et-min', '50');
  await page.fill('#et-max', '10');
  await page.click('#et-run');
  if (/Scan complete/.test(await page.textContent('#et-status'))) fail('inverted tail scan accepted');
  await page.click('#et-reset');
  const comparison = await page.evaluate(() => ({
    count: document.getElementById('cmp-count').textContent,
    replayed: document.getElementById('cmp-replayed').textContent,
    rows: document.querySelectorAll('#cmp-rows tr').length,
    details: document.querySelectorAll('#cmp-detail-results tr').length,
    excel: document.getElementById('cmp-excel-formula').textContent,
  }));
  if (comparison.count !== '91' || comparison.replayed !== '73' || comparison.rows !== 91 || comparison.details !== 3 || !comparison.excel.includes('NORM.S.DIST(9')) fail('comparison default inventory or selected case did not render');
  await page.selectOption('#cmp-source', 'map');
  await page.selectOption('#cmp-kind', 'edge');
  if (await page.textContent('#cmp-count') !== '2') fail('comparison edge filter');
  await page.selectOption('#cmp-case', 'map-ed000');
  if (!(await page.textContent('#cmp-detail-results')).includes('recorded error')) fail('recorded error not displayed');
  await page.fill('#cmp-query', 'definitely absent');
  if (await page.textContent('#cmp-count') !== '0' || !(await page.isVisible('#cmp-empty'))) fail('empty comparison filter');
  await page.click('#cmp-reset');
  await page.selectOption('#cmp-mode', 'difference');
  if (await page.textContent('#cmp-count') !== '16') fail('comparison discrepancy filter');
  await page.click('#cmp-reset');
  const discreteFamilies = await page.$$eval('#dd-distribution option', o => o.map(x => x.value));
  if (discreteFamilies.length !== 6) fail('expected six Discrete Distributions families');
  for (const id of discreteFamilies) {
    await page.selectOption('#dd-distribution', id);
    await page.click('#dd-run');
    const r = await page.evaluate(() => ({
      status: document.getElementById('dd-status').textContent,
      events: document.querySelectorAll('#dd-event-rows tr').length,
      jump: document.querySelectorAll('#dd-jump-rows tr').length,
      interval: document.querySelectorAll('#dd-interval-rows tr').length,
      pmf: document.querySelectorAll('#dd-pmf-chart circle').length,
      step: document.querySelectorAll('#dd-tail-chart path').length,
    }));
    if (!/Experiment complete/.test(r.status) || r.events !== 6 || r.jump !== 2 || r.interval !== 4 || r.pmf < 1 || r.step < 1) fail('discrete experiment ' + id + ': ' + r.status);
    await page.selectOption('#dd-mode', 'upper');
    await page.fill('#dd-probability', '0.01');
    await page.click('#dd-run');
    if (!/Experiment complete/.test(await page.textContent('#dd-status'))) fail('discrete upper quantile ' + id);
  }
  await page.selectOption('#dd-distribution', 'discrete-uniform');
  await page.fill('#dd-threshold', '-1.5');
  await page.click('#dd-run');
  if (!(await page.textContent('#dd-event-note')).includes('floor(x) = -2; ceil(x) − 1 = -2')) fail('negative fractional threshold convention');
  await page.selectOption('#dd-distribution', 'geometric');
  await page.fill('#dd-param-0', '0.5');
  await page.fill('#dd-interval-min', '100');
  await page.fill('#dd-interval-max', '105');
  await page.click('#dd-run');
  const rare = await page.$$eval('#dd-interval-rows tr', rows => rows.map(r => r.cells[1].textContent));
  if (!(Number(rare[0]) > 0) || rare[1] !== '0' || !(Number(rare[2]) > 0)) fail('rare discrete interval did not distinguish subtraction cancellation');
  await page.fill('#dd-interval-min', '10');
  await page.fill('#dd-interval-max', '1');
  await page.click('#dd-run');
  if (!(await page.textContent('#dd-interval-note')).includes('Interval unavailable') || await page.locator('#dd-event-rows tr').count() !== 6) fail('invalid interval should retain valid event results');
  await page.fill('#dd-probability', '1');
  await page.click('#dd-run');
  if (/Experiment complete/.test(await page.textContent('#dd-status')) || await page.locator('#dd-event-rows tr').count() !== 0) fail('invalid discrete quantile accepted');
  await page.click('#dd-reset');
  const riskApps = await page.$$eval('#fr-application option', o => o.map(x => x.value));
  if (riskApps.length !== 4) fail('expected four financial risk applications');
  for (const id of riskApps) {
    await page.selectOption('#fr-application', id);
    await page.click('#fr-run');
    const r = await page.evaluate(() => ({
      status: document.getElementById('fr-status').textContent,
      rows: document.querySelectorAll('#fr-rows tr').length,
      chart: document.querySelectorAll('#fr-chart path, #fr-chart rect, #fr-chart circle').length,
      values: [0,1,2,3].map(i => document.getElementById('fr-value-'+i).textContent),
    }));
    if (!/Application complete/.test(r.status) || r.rows < 2 || r.chart < 1 || r.values.some(x => x === '—')) fail('risk application ' + id + ': ' + r.status);
  }
  await page.selectOption('#fr-application', 'market');
  await page.fill('#fr-param-3', '2');
  await page.click('#fr-run');
  if (/Application complete/.test(await page.textContent('#fr-status')) || await page.locator('#fr-rows tr').count() !== 0) fail('undefined Student t variance accepted');
  await page.selectOption('#fr-application', 'credit');
  await page.fill('#fr-param-3', '0');
  await page.click('#fr-run');
  const zero = await page.evaluate(() => [0,1,2,3].map(i => document.getElementById('fr-value-'+i).textContent));
  if (zero.some(x => x !== '0')) fail('zero LGD monetary loss not degenerate');
  await page.selectOption('#fr-application', 'operational');
  if (!(await page.textContent('#fr-rows')).includes('Omitted probability') || !(await page.textContent('#fr-diagnostics')).includes('truncation bounds')) fail('compound truncation disclosure absent');
  await page.click('#fr-reset');
  const diagnostic = await page.evaluate(() => ({
    count: document.getElementById('dg-count').textContent,
    apis: document.getElementById('dg-api-count').textContent,
    rows: document.querySelectorAll('#dg-rows tr').length,
    mapped: document.querySelectorAll('#dg-play-function option').length,
    message: document.getElementById('dg-play-status').textContent,
  }));
  if (diagnostic.count !== '2431' || diagnostic.apis !== '112' || diagnostic.rows !== 50 || diagnostic.mapped !== 95 || !diagnostic.message.includes('cancellation')) fail('diagnostic default inventory or cancellation example');
  await page.selectOption('#dg-play-example', '1');
  if (!(await page.textContent('#dg-play-status')).includes('underflow')) fail('diagnostic underflow example');
  await page.selectOption('#dg-play-example', '6');
  if (!(await page.textContent('#dg-play-status')).includes('unresolved-inverse')) fail('diagnostic unresolved inverse');
  await page.fill('#dg-play-input', 'NAN;100;0.25');
  await page.click('#dg-play-run');
  if (!(await page.textContent('#dg-play-status')).includes('nonfinite-input')) fail('diagnostic nonfinite input');
  await page.click('#dg-play-reset');
  await page.click('#dg-next');
  if (!(await page.textContent('#dg-page')).includes('51–100')) fail('diagnostic pagination');
  await page.selectOption('#dg-function', 'K_STATS_Beta_Cumulative');
  await page.selectOption('#dg-class', 'nan');
  if (await page.locator('#dg-rows tr').count() !== 3 || !(await page.textContent('#dg-recorded-rows')).includes('#NUM!')) fail('diagnostic survey filter or retained error');
  await page.click('#dg-load-case');
  if (!(await page.textContent('#dg-play-status')).includes('nonfinite-input')) fail('diagnostic load recorded case');
  await page.fill('#dg-query', 'definitely absent');
  if (!(await page.isVisible('#dg-empty')) || await page.locator('#dg-rows tr').count() !== 0) fail('diagnostic empty filter');
  await page.click('#dg-filter-reset');
  if (await page.locator('#dg-rows tr').count() !== 50) fail('diagnostic reset');
  const validation = await page.evaluate(() => ({
    data: ProbabilityLabValidationData,
    excel: document.getElementById('vd-excel').textContent,
    contracts: document.getElementById('vd-contracts').textContent,
    rows: document.querySelectorAll('#vd-rows tr').length,
    targetRows: document.querySelectorAll('#vd-target-rows tr').length,
    sourceRows: document.querySelectorAll('#vd-source-rows tr').length,
  }));
  const vd = validation.data;
  if (validation.excel !== vd.regression.passed.toLocaleString('en-US') + ' / ' + vd.regression.assertions.toLocaleString('en-US') || validation.rows !== Math.min(25, vd.contracts.length) || validation.sourceRows !== Object.keys(vd.sourceBlobs).length) fail('validation evidence inventory');
  const misses = vd.contracts.filter(r => r.main.targetMissed || r.holdout?.target === 'missed');
  if (validation.targetRows !== misses.length) fail('validation target tally');
  await page.selectOption('#vd-filter-state', 'target-missed');
  if (await page.locator('#vd-rows tr').count() !== Math.min(25, misses.length)) fail('validation measured-target filter');
  if (misses.length && !(await page.textContent('#vd-case')).includes(misses[0].id)) fail('validation detail selection');
  await page.fill('#vd-query', 'definitely absent');
  if (!(await page.isVisible('#vd-empty')) || await page.locator('#vd-rows tr').count() !== 0) fail('validation empty filter');
  await page.click('#vd-reset');
  if (await page.locator('#vd-rows tr').count() !== Math.min(25, vd.contracts.length)) fail('validation reset');
  if (vd.contracts.length > 25) {
    await page.click('#vd-next');
    if (!(await page.textContent('#vd-page')).includes('26–')) fail('validation pagination');
    await page.click('#vd-prev');
  }
  if (misses.length) {
    await page.locator('#vd-target-rows button').first().click();
    if (!(await page.textContent('#vd-case')).includes(misses[0].id)) fail('validation exception drill-down');
  }
  await page.selectOption('#distribution', 'normal-standard');
  await page.fill('#threshold', '9');
  await page.fill('#probability', '0.99');
  await page.selectOption('#rr-source', 'explorer');
  await page.click('#rr-save');
  if (!(await page.textContent('#rr-count')).startsWith('1 /') || !(await page.textContent('#rr-status')).includes('saved')) fail('register initial capture');
  await page.click('#rr-replay');
  if (!(await page.textContent('#rr-replay-note')).includes('reproduced exactly')) fail('register replay');
  await page.fill('#threshold', '8');
  await page.click('#rr-save');
  if (!(await page.textContent('#rr-count')).startsWith('2 /')) fail('register second capture');
  const compareOptions = await page.locator('#rr-compare-select option').evaluateAll(o => o.map(x => x.value).filter(Boolean));
  await page.selectOption('#rr-compare-select', compareOptions[0]);
  if (!(await page.textContent('#rr-compare-note')).includes('inputs different') || await page.locator('#rr-compare-rows tr').count() < 1) fail('register stored comparison');
  await page.fill('#threshold', '3');
  await page.click('#rr-restore');
  if (await page.inputValue('#threshold') !== '8') fail('register restore explorer input');
  const file = await Promise.all([page.waitForEvent('download'), page.click('#rr-export')]).then(x => x[0]);
  const exported = fs.readFileSync(await file.path(), 'utf8');
  const payload = JSON.parse(exported);
  if (payload.format !== 'probability-lab-runs/v1' || payload.runs.length !== 2) fail('register exported JSON');
  await page.reload({waitUntil:'networkidle'});
  if (!(await page.textContent('#rr-count')).startsWith('2 /')) fail('register local persistence after reload');
  await page.setInputFiles('#rr-import', {name:'invalid.json',mimeType:'application/json',buffer:Buffer.from('{"format":"wrong","runs":[]}')});
  await page.waitForFunction(() => document.getElementById('rr-status').textContent.includes('Import rejected'));
  if (!(await page.textContent('#rr-count')).startsWith('2 /')) fail('invalid import mutated register');
  await page.setInputFiles('#rr-import', {name:'duplicate.json',mimeType:'application/json',buffer:Buffer.from(exported)});
  await page.waitForFunction(() => document.getElementById('rr-status').textContent.includes('2 identical duplicate'));
  const forged = structuredClone(payload.runs[0]);forged.id='11111111-2222-4333-8444-555555555555';forged.output.metrics.survival=0;
  await page.setInputFiles('#rr-import',{name:'imported.json',mimeType:'application/json',buffer:Buffer.from(JSON.stringify({format:payload.format,runs:[forged]}))});
  await page.waitForFunction(() => document.getElementById('rr-status').textContent.includes('1 added'));
  if (!(await page.textContent('#rr-count')).startsWith('3 /') || !(await page.textContent('#rr-inventory-note')).includes('1 imported')) fail('import provenance');
  await page.locator('#rr-rows tr').filter({hasText:'imported'}).locator('button').click();
  await page.click('#rr-replay');
  if (!(await page.textContent('#rr-replay-note')).includes('differ') || !(await page.textContent('#rr-provenance')).includes('untrusted')) fail('imported claim not verified by replay');
  page.once('dialog',d=>d.accept());await page.click('#rr-delete');
  if (!(await page.textContent('#rr-count')).startsWith('2 /')) fail('register delete');
  page.once('dialog',d=>d.accept());await page.click('#rr-clear');
  if (!(await page.textContent('#rr-count')).startsWith('0 /')) fail('register clear');
  // Exercise actual controls for all nine capture/restore routes, in addition
  // to the persistence, export and untrusted-import round trip above.
  await page.selectOption('#distribution','normal-standard');
  await page.fill('#threshold','9');await page.fill('#probability','0.99');
  await page.click('#pe-reset');await page.click('#et-reset');
  await page.click('#dd-reset');await page.click('#fr-reset');
  await page.click('#dg-play-reset');await page.click('#cmp-reset');await page.click('#vd-reset');
  for (const [i,type] of ['explorer','parameters','tail-scan','tail-inverse','discrete','risk','diagnostics','comparison','validation'].entries()) {
    await page.selectOption('#rr-source',type);
    await page.click('#rr-save');
    if (!(await page.textContent('#rr-count')).startsWith(String(i+1)+' /')) fail('register capture '+type+': '+await page.textContent('#rr-status'));
    await page.click('#rr-replay');
    if (!(await page.textContent('#rr-replay-note')).includes('reproduced exactly')) fail('register replay '+type);
    await page.click('#rr-restore');
    if (!(await page.textContent('#rr-status')).includes('Inputs restored')) fail('register restore '+type+': '+await page.textContent('#rr-status'));
  }
  page.once('dialog',d=>d.accept());await page.click('#rr-clear');
  if (!(await page.textContent('#rr-count')).startsWith('0 /')) fail('register final clear');
  await accessibility(page, fail, 'after the run register', false);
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
    for (const [name, options] of [
      ['desktop dark', { viewport: { width: 1440, height: 900 }, colorScheme: 'dark' }],
      ['phone dark', { ...devices['iPhone 13'], colorScheme: 'dark' }],
    ]) await checkTheme(browser, origin, name, options, failures);
  } finally {
    await browser.close();
    server.close();
  }
  if (failures.length) {
    console.error(failures.join('\n'));
    process.exit(1);
  }
  console.log('PASS: browser smoke test at desktop, phone and tablet sizes (17 distributions, 16 Parameter Effects families, 17 Extreme Tails families, 91 comparison cases, six discrete families, four risk applications, 2431 diagnostic cases, validation dashboard, local run register; axe-core, contrast and keyboard checks in light and dark themes)');
})().catch(e => { console.error(e); process.exit(1); });
