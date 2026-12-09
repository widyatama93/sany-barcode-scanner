# UI and release guardrails

These rules protect the working SANY Warehouse & Distribution site. Apply them to every future change in this directory.

## Baseline

- Treat the site tree from December 4, 2026 (`1a3c5de`) as the approved visual and functional baseline. The current rollback commit (`78770a8`) preserves that exact tree.
- Keep one small, reviewable change per commit. Do not combine a visual redesign with backend, data, scanning, or deployment changes.
- Preserve existing behavior unless the requested change explicitly names that behavior.

## Shared shell

- Do not change `.page` width, centering, top spacing, the shared navigation, hero slideshow, footer, language selector, or install control while working on a single menu.
- All menu content must remain inside the shared `.page` container and follow the same width and horizontal alignment as the slideshow.
- Preserve menu routing and the existing `body.page-*` page classes. Do not rename page classes, navigation `data-page` values, element IDs, or event-handler targets without updating every dependent script.
- Keep navigation usable by touch on phones and PDA browsers. Do not make a menu depend on hover.

## CSS boundaries

- Scope menu-specific CSS under that menu's existing body class (for example, `body.page-monitoring`) or its unique root element. A change for one menu must not select another menu.
- Shared CSS changes are allowed only when the request explicitly applies to every menu and the result is checked at desktop, phone, and PDA widths.
- Edit the existing rule for a component where possible. Do not append another `<style>` block or add a chain of `!important` overrides; the file already contains many style blocks, and further layers make regressions hard to predict.
- Avoid broad selectors such as `section`, `header`, `footer`, `label`, `input`, or `.panel` for a one-menu redesign. Prefer a unique root class plus component class.
- Preserve the existing centered layout and prevent horizontal overflow. Keep flexible grid columns shrinkable with `minmax(0, 1fr)` and allow long IDs, DO numbers, and translated labels to wrap.
- Keep existing responsive breakpoints unless the request requires a specific adjustment. Any breakpoint change must not hide navigation, forms, scanner controls, or action buttons.

## HTML and JavaScript boundaries

- Keep executable JavaScript inside its intended `<script>` element. Never paste or generate raw JavaScript into the visible HTML body.
- Preserve unique IDs. Before reusing an ID, confirm the page only renders one instance and all scripts query the correct element.
- Preserve scan, camera stop-on-scroll, PDA keyboard-wedge, language, print, and spreadsheet request handlers unless explicitly asked to change them.
- When constructing HTML from user or spreadsheet values, escape text or use `textContent`; do not interpolate untrusted values into markup.
- When writing a document containing a closing script tag from JavaScript, escape it as `<\\/script>` so it cannot terminate the surrounding script early.
- Do not alter Apps Script endpoint payload names or response shapes during a UI-only change.

## Assets and cache

- Keep the hero slideshow at the shared dimensions and preserve distinct product images. Do not enlarge or replace the shared mascot/footer assets while changing one menu.
- If an app-shell file or asset changes, increment `CACHE_NAME` in `sw.js` once in that same commit. Do not bump it for documentation-only changes.
- Keep image assets optimized and avoid adding another large inline base64 image to `index.html`.

## Change procedure

1. Identify the exact menu root and the existing CSS/markup that owns it before editing.
2. Make the smallest scoped change that meets the request; leave unrelated menus and backend code untouched.
3. Review the final diff for accidental edits to shared shell, scripts, unrelated page styles, and data endpoints.
4. For a shared shell change, compare the same viewport on dashboard, scanner/recap, delivery proof, cancel handover, monitoring, and card pages; include desktop, phone, and PDA widths.
5. Publish only the reviewed commit. Keep the approved December 4 baseline available for rollback; never force-push or rewrite branch history.