'use strict';
// Accessibility checks for the Probability Lab browser smoke test (#557).
// axe-core comes from the version pinned in lab/tests/package-lock.json and is
// injected from the local file, so the audit makes no external request.
// Because axe leaves text over gradients, SVG charts and scrolled tables as
// "incomplete", contrastFailures() measures every visible text run itself
// against WCAG 2.2 SC 1.4.3 (4.5:1, or 3:1 for large text), and the chart
// series, chart axes and the focus indicator against SC 1.4.11 (3:1).
const path = require('path');

const AXE = path.join(path.dirname(require.resolve('axe-core/package.json')), 'axe.min.js');
const TAGS = ['wcag2a', 'wcag2aa', 'wcag21a', 'wcag21aa', 'wcag22aa'];

async function axeViolations(page) {
  if (!(await page.evaluate(() => typeof window.axe === 'object'))) await page.addScriptTag({ path: AXE });
  const result = await page.evaluate(async tags => {
    const r = await window.axe.run(document, { runOnly: { type: 'tag', values: tags }, resultTypes: ['violations'] });
    return r.violations.map(v => `${v.id} (${v.nodes.length}): ${v.nodes.slice(0, 3).map(n => n.target.join(' ')).join(', ')}`);
  }, TAGS);
  return result;
}

// Runs in the page. Returns one line per text run or graphic below its ratio.
// With focus = true it instead measures the focused element's outline: its
// width, and its worst ratio against the backgrounds behind it. The outline is
// drawn outside the control, so those are its parent's backgrounds.
function measureContrast(focus) {
  const parse = c => {
    const m = /rgba?\(([^)]+)\)/.exec(c || '');
    if (!m) return null;
    const p = m[1].split(/[ ,/]+/).filter(Boolean).map(Number);
    return [p[0], p[1], p[2], p.length > 3 ? p[3] : 1];
  };
  const lum = ([r, g, b]) => {
    const f = v => { v /= 255; return v <= 0.03928 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4; };
    return 0.2126 * f(r) + 0.7152 * f(g) + 0.0722 * f(b);
  };
  const ratio = (a, b) => { const x = lum(a), y = lum(b); return (Math.max(x, y) + 0.05) / (Math.min(x, y) + 0.05); };
  const over = (top, under) => { const a = top[3]; return [0, 1, 2].map(i => top[i] * a + under[i] * (1 - a)).concat(1); };
  const stops = img => (img.match(/rgba?\([^)]+\)/g) || []).map(parse);
  // Every candidate background behind el: solid colours blend, a gradient
  // contributes each of its stops so the worst stop decides.
  const backgrounds = el => {
    const layers = [];
    for (let n = el instanceof SVGElement ? el.ownerSVGElement?.parentElement || el.parentElement : el; n && n.nodeType === 1; n = n.parentElement) {
      const s = getComputedStyle(n), g = stops(s.backgroundImage), c = parse(s.backgroundColor);
      if (g.length) { layers.push(g); break; }
      if (c && c[3] > 0) { layers.push([c]); if (c[3] >= 1) break; }
    }
    let result = [[255, 255, 255, 1]];
    for (const layer of layers.reverse()) result = layer.flatMap(c => result.map(u => (c[3] >= 1 ? c : over(c, u))));
    return result;
  };
  const visible = el => {
    if (el.closest('[hidden],[aria-hidden="true"]')) return false;
    const s = getComputedStyle(el);
    if (s.visibility === 'hidden' || s.display === 'none' || Number(s.opacity) === 0) return false;
    // Measured wherever it sits on the page, not only inside the viewport.
    // A horizontal or vertical stroked line has a zero-height or zero-width
    // box, so a stroke with a positive width needs only a non-zero length.
    const r = el.getBoundingClientRect();
    const stroked = el instanceof SVGElement && s.stroke !== 'none' && parseFloat(s.strokeWidth) > 0;
    return stroked ? r.width > 0 || r.height > 0 : r.width > 0 && r.height > 0;
  };
  const name = el => el.id ? '#' + el.id : el.tagName.toLowerCase() + (el.className && typeof el.className === 'string' ? '.' + el.className.trim().split(/\s+/).join('.') : '') + (el.parentElement?.id ? ' in #' + el.parentElement.id : '');
  const failures = [];
  const seen = new Set();
  // The worst ratio of colour fg over every background behind el.
  const worst = (el, fg) => {
    const c = parse(fg);
    if (!c || c[3] === 0) return null;
    let low = null;
    for (const bg of backgrounds(el)) {
      const r = ratio(c[3] < 1 ? over(c, bg) : c, bg);
      if (!low || r < low.r) low = { r, bg };
    }
    return low;
  };
  const report = (el, fg, low, need, what) => {
    const key = `${what} ${name(el)} ${fg}`;
    if (!seen.has(key)) { seen.add(key); failures.push(`${key} on rgb(${low.bg.slice(0, 3).map(Math.round)}) = ${low.r.toFixed(2)} < ${need}`); }
  };
  const check = (el, fg, need, what) => {
    const low = worst(el, fg);
    if (low && low.r + 1e-9 < need) report(el, fg, low, need, what);
  };
  if (focus) {
    const el = document.activeElement, s = getComputedStyle(el);
    const width = s.outlineStyle === 'none' ? 0 : parseFloat(s.outlineWidth);
    const low = width > 0 ? worst(el.parentElement || el, s.outlineColor) : null;
    return { width, ratio: low ? low.r : 0, colour: s.outlineColor };
  }
  // Text: every element with its own non-blank text, plus form controls.
  for (const el of document.querySelectorAll('body *')) {
    if (!visible(el) || el.closest('script,style,title,desc') || el.disabled) continue;
    const own = [...el.childNodes].some(n => n.nodeType === 3 && n.textContent.trim());
    if (!own && !el.matches('input:not([type=checkbox]):not([type=radio]):not([type=file]),select')) continue;
    const s = getComputedStyle(el), size = parseFloat(s.fontSize), bold = Number(s.fontWeight) >= 700;
    const large = size >= 24 || (bold && size >= 18.66);
    const fg = el instanceof SVGElement ? s.fill : s.color;
    check(el, fg, large ? 3 : 4.5, 'text');
  }
  // Graphics: chart marks and axes carry the meaning of a plot.
  for (const el of document.querySelectorAll('svg[role="img"] :is(path,line,polyline,circle,rect)')) {
    if (!visible(el) || el.classList.contains('chart-grid')) continue;
    // A mark is perceivable when its fill or its stroke reaches 3:1; a thin
    // halo around a filled marker is decoration and need not.
    const s = getComputedStyle(el);
    const parts = [['fill', el.tagName === 'line' ? 'none' : s.fill], ['stroke', s.stroke]].filter(([, c]) => c && c !== 'none')
      .map(([kind, c]) => ({ kind, c, low: worst(el, c) })).filter(x => x.low);
    if (parts.length && parts.every(x => x.low.r + 1e-9 < 3)) report(el, parts[0].c, parts[0].low, 3, 'graphic ' + parts[0].kind);
  }
  return failures;
}

async function contrastFailures(page) {
  return page.evaluate(measureContrast);
}

// Tab through the whole page: every focusable control must be reached and
// show a focus outline of at least 2 px with 3:1 contrast against the
// backgrounds behind it, and focus must leave the page again (no keyboard trap).
async function keyboardFailures(page, limit = 2000) {
  const failures = [];
  const expected = await page.evaluate(() => {
    const sel = 'a[href],button:not([disabled]),input:not([disabled]):not([type=hidden]),select:not([disabled]),textarea:not([disabled]),summary,[tabindex]:not([tabindex="-1"])';
    const ok = el => !el.closest('[hidden]') && getComputedStyle(el).visibility !== 'hidden' && el.getClientRects().length > 0;
    let n = 0;
    for (const el of document.querySelectorAll(sel)) if (ok(el)) { el.dataset.a11yTab = String(n++); }
    return n;
  });
  // Tab out of the page first, so the walk below starts at the top of the
  // document whatever had focus before.
  const outside = () => page.evaluate(() => [document.body, document.documentElement, null].includes(document.activeElement));
  for (let i = 0; i < limit && !(await outside()); i++) await page.keyboard.press('Tab');
  const reached = new Set();
  let left = false;
  for (let i = 0; i < limit; i++) {
    await page.keyboard.press('Tab');
    const f = await page.evaluate(() => {
      const el = document.activeElement;
      if (!el || el === document.body || el === document.documentElement) return null;
      return { id: el.dataset.a11yTab, label: el.id || el.tagName.toLowerCase() + ':' + (el.textContent || '').trim().slice(0, 30) };
    });
    if (!f) { left = true; break; }
    if (f.id !== undefined) reached.add(f.id);
    const o = await page.evaluate(measureContrast, true);
    if (o.width < 2) failures.push(`no focus outline of at least 2 px on ${f.label}`);
    else if (o.ratio + 1e-9 < 3) failures.push(`focus outline ${o.colour} on ${f.label} has contrast ${o.ratio.toFixed(2)} < 3`);
  }
  if (!left) failures.push(`focus did not leave the page within ${limit} Tab presses (possible keyboard trap)`);
  if (reached.size !== expected) failures.push(`Tab reached ${reached.size} of ${expected} focusable controls`);
  await page.evaluate(() => document.querySelectorAll('[data-a11y-tab]').forEach(el => delete el.dataset.a11yTab));
  return [...new Set(failures)].slice(0, 20);
}

module.exports = { axeViolations, contrastFailures, keyboardFailures, measureContrast };
