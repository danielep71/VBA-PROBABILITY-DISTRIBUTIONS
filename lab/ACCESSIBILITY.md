# Probability Lab — accessibility record

Issue [#557](https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/issues/557), part of [#520](https://github.com/danielep71/VBA-PROBABILITY-DISTRIBUTIONS/issues/520). Target: WCAG 2.2 level AA. This record states what is checked, how, and what is not.

## What the page provides

- **Keyboard.** Every control is a native HTML control (link, button, input, select, checkbox, file input, disclosure). The Lab has no custom widget and no key handler that captures Tab. The first Tab reaches a *Skip to content* link. Every scrollable table is a focusable region with a name, so its content can be scrolled from the keyboard.
- **Visible focus.** Links, buttons, inputs, selects, disclosures and focusable regions show a 3 px outline offset from the control. In the light theme the outline is `#0077c8`, at least 4.3:1 against the page; in the dark theme it is `#6cb4ff`, at least 6.4:1 against the page. On the navy sidebar it is `#8cc8ff` in both themes.
- **Names, roles and live regions.**
  - Every input has a label.
  - Invalid inputs get `aria-invalid="true"`.
  - Each module's status line (`role="status"`) states the result or the error.
  - Result values are `<output>` elements.
  - Groups of result cards and legends are named groups.
- **Charts.**
  - Every chart is an `<svg role="img">` with a `<title>` and a `<desc>` that the module rewrites after each run.
  - Each chart is followed by a note and a table that hold the same values as text.
  - Series are told apart by dash pattern or marker shape as well as by colour.
- **Themes.** The Lab follows the operating system's light or dark preference (`prefers-color-scheme`). Both themes are designed for WCAG 2.2 AA contrast. Chart series keep their meaning in both: blue for scenario A, gold for B, teal for C.

## Automated check (every CI run)

`lab/tests/browser.smoke.cjs` calls `lab/tests/a11y.cjs` and fails on any of the following:

1. **axe-core violations.** It reports a violation of any rule tagged `wcag2a`, `wcag2aa`, `wcag21a`, `wcag21aa` or `wcag22aa`.
   - axe-core is pinned at 4.14.1 by `lab/tests/package-lock.json`, with its integrity hash.
   - It is injected from the installed file, so the audit makes no network request.
2. **Text contrast.** It measures every visible text run and every input or select in the page.
   - Normal text must reach 4.5:1. Large text must reach 3:1.
   - The background is every layer behind the text. Over a gradient, every colour stop counts, and the worst one decides.
   - axe reports text over gradients, inside SVG charts or inside scrolled tables as "incomplete". This measurement covers them.
3. **Chart-mark contrast.** Each chart line, axis, threshold marker, stem, marker and bar must reach 3:1 against the chart background, by fill or by stroke (SC 1.4.11). Horizontal and vertical lines are included. Grid lines are excluded: they are decoration.

Text and chart marks are measured wherever they sit on the page, not only inside the viewport.
4. **Keyboard walk.** From the top of the page, Tab must:
   - reach every focusable control;
   - show an outline of at least 2 px on each one, with at least 3:1 contrast against every background behind it;
   - leave the page again, which shows there is no keyboard trap.

The check runs at these points:

| Context | Theme | When it runs |
| --- | --- | --- |
| Desktop, phone, tablet | Light | On load (keyboard walk on desktop only) and after the full functional run |
| Desktop, phone | Dark | After every module has run (charts, tables and diagnostics populated), keyboard walk included |

## Recorded keyboard pass (2026-12-11, Chromium, desktop 1440 × 900, light theme)

This pass is scripted with real key presses in headless Chromium. Every step passed:

| Step | Result |
| --- | --- |
| First Tab lands on *Skip to content*, which is visible when focused | Pass |
| Enter on the skip link moves focus to the main content | Pass |
| Arrow keys on the Distribution select change the distribution; plot description and results update | Pass |
| Typing an invalid threshold sets `aria-invalid` and states the error in the status line | Pass |
| Enter on *Run comparison & sweep* runs Parameter Effects | Pass |
| Space on *Run tail scan* runs Extreme Tails | Pass |
| Space toggles the *Log y* checkbox | Pass |
| Enter opens and closes a disclosure (`<summary>`) | Pass |
| Enter on *Next* pages the diagnostics survey | Pass |
| The Run Register's file import is reachable by Tab | Pass |
| 46 live regions (`role="status"` or `<output>`) are present | Pass |
| All 9 charts have `role="img"`, a title and a non-empty description | Pass |

## Limitations

- **No screen reader has been tested yet.** The pass above is scripted in headless Chromium. NVDA with Firefox or Chrome on Windows has not been run, and neither has VoiceOver on macOS or iOS. A maintainer's screen-reader pass will be recorded here when it is done.
- Chromium is the only engine tested. Firefox and Safari focus order, and the colours of their native controls, are not tested.
- Automated contrast uses each element's computed colours. It cannot see colour from images, and it treats a semi-transparent layer as blended over the layers beneath it.
- Some of the theme comes from the browser:
  - **High contrast.** Windows high-contrast (forced colours) mode is left to the browser.
  - **Theme choice.** There is no in-page light/dark switch; the theme follows the operating system.
- The results announced through live regions are long numeric strings. Whether a screen reader reads them at a usable verbosity is part of the pending screen-reader pass.
