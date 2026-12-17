---
name: html
description: Create Persian-first interactive HTML presentations with RTL layout, a navigable contents page, keyboard controls, presentation mode, and optional tabs or diagrams. Use for browser-based slides, offline single-file decks, and bilingual HTML presentations rather than PowerPoint files or ordinary websites.
license: MIT
compatibility: A modern browser. Plain HTML, CSS, and JavaScript require no build step or Python dependencies; Python is optional for embedding local assets or serving a preview.
metadata:
  language: fa
  category: productivity
---

# Persian HTML presentations

Create a browser presentation that is readable, navigable, and easy to share.
Use semantic HTML, CSS, and small vanilla JavaScript functions; do not introduce
a framework, bundler, backend, or animation library for an ordinary deck.
Resolve bundled paths relative to this skill directory. Work directly without
mandatory tests, checker gates, or second-agent reviews.

Use `assets/starter.html` as an optional functional foundation. Copy it to the
requested output path, then replace its illustrative content and adapt its
visual design. Do not deliver an unchanged starter with placeholder claims.
The starter demonstrates mechanics, not a required storyline, palette, or
slide count. Do not open the entire source as instructions to reproduce a
particular presentation.

## 1. Establish the presentation contract

Use the user's outline, audience, goal, language, branding, and source material.
If details are not supplied, choose sensible defaults and proceed unless a
missing fact blocks the content. Decide:

- the central message and a short takeaway for each slide;
- whether navigation needs grouped sections or simply a flat contents list;
- whether delivery is a standalone offline HTML file or an HTML/assets folder;
- the intended viewing context: desktop presentation, mobile reading, or both;
- which details belong on a slide, in an optional panel, or in source notes.

Author a coherent storyline before drawing cards. Not every slide needs tabs,
a matrix, a hero image, or three columns. Keep visible text concise without
hiding the main argument in tooltips. Do not invent evidence or references.

## 2. Use a small presentation shell

The reusable architecture is:

```text
Document: lang="fa", dir="rtl", UTF-8, viewport metadata
  Toolbar: contents, presentation mode, optional print
  Stage: available viewport below the toolbar
    Canvas: one design coordinate system
      Cover / contents view
      Deck view
        Optional grouped navigation sidebar
        Slide frame
          One active semantic section at a time
          Persistent previous / next controls and page counter
  Optional dialog or tooltip layer outside the scaled canvas
```

Separate content, styling, and navigation state. Derive navigation and page
counts from the actual slide elements or a single content registry, rather
than maintaining several conflicting lists. Give each slide a stable,
non-sensitive ASCII ID so links can target it with a URL fragment. Read the
fragment on load and handle back/forward navigation; reject unknown IDs.

For an ordinary deck, native buttons and links are enough. Mark the active
navigation item with `aria-current`, hide inactive slides from focus and the
accessibility tree with `hidden`, and announce slide changes unobtrusively.
Keep previous/next controls predictable at the boundaries; do not loop unless
requested. The cover is a distinct view, not a numbered content slide.

## 3. Compose the visual system

Define CSS variables for background, surface, ink, muted text, accent, border,
and semantic statuses. Use the supplied brand or a restrained original palette;
do not inherit a reference's specific palette, company identity, personal names,
logos, facts, dates, or bespoke section titles. Reuse layout principles, not
source-specific content or assets.

A fixed 16:9 design canvas works well on desktop. Choose dimensions such as
1440 × 810 and scale the entire canvas uniformly:

```javascript
const scale = Math.min(stage.clientWidth / designWidth,
                       stage.clientHeight / designHeight);
canvas.style.transform = `scale(${scale})`;
```

Use centered flex/grid placement, a centered transform origin, and explicit
canvas dimensions. Recompute after resize and presentation-mode changes.
This preserves composition but is not enough for a phone: at narrow widths,
use an unscaled, vertically flowing active slide, single-column cards, and
accessible scrolling. Do not claim a tiny scaled desktop view is responsive.

Inside slides, prefer Grid/Flexbox over absolute coordinates. Reserve room for
the title, evidence area, footer, and sources. Use a small typography scale,
consistent gaps, `min-height: 0` for nested flex children, and comfortable
Persian line height (roughly 1.6–1.9). Split content rather than shrinking text
until it fits. Avoid accumulating contradictory CSS overrides.

## 4. Handle Persian and mixed text deliberately

- Set `<html lang="fa" dir="rtl">` and retain logical Unicode order.
  Never reverse text or pre-shape Arabic-script characters.
- Preserve ZWNJ and use Persian `ی` and `ک` for authored prose. Do not normalize
  identifiers, quotations, links, or imported values without permission.
- Use CSS logical properties (`padding-inline`, `margin-inline-start`,
  `inset-inline-end`) where possible. RTL text does not automatically orient
  SVG coordinates, diagrams, timelines, or arrow icons correctly.
- Put Latin fragments in `<bdi dir="ltr">` or a clearly scoped LTR element.
  Keep code, email, URLs, and identifiers LTR. Do not reverse digits.
- Use `Intl.NumberFormat('fa-IR')` for display counters where appropriate.
  Keep JavaScript values numeric and IDs/URLs stable.
- Use a Persian-capable font with suitable fallbacks. For reliable offline
  typography, embed a licensed font with `@font-face` and a correctly typed
  data URI. Include each used weight; do not claim that a named system font
  is bundled. Confirm embedding/redistribution rights before including assets.

## 5. Choose content patterns by meaning

Use only patterns that clarify the argument:

| Content | Suitable presentation |
| --- | --- |
| One main claim | Large takeaway with short evidence or an image |
| Comparison | Two aligned columns or a compact semantic table |
| Sequence | Explicit right-to-left steps or an SVG process diagram |
| Metrics | A few large values with units, time period, and source |
| Categories | A restrained card grid with meaningful labels |
| Relationships | A labeled matrix or diagram, with a visible legend |
| Supporting detail | Optional local tabs or a concise native dialog |
| Closing | Conclusion, decision, or concrete next actions |

For tables, use real `table`, `thead`, `tbody`, and scoped header cells. Keep
numeric columns and Latin identifiers readable. Charts must represent real
numeric data with units and sources, not decorative bars with arbitrary widths.
Prefer inline SVG for simple diagrams: it stays sharp at canvas scale and
avoids a library dependency. Add a title/description for meaningful SVGs.
Use HTML/CSS cards for editable text instead of rasterizing entire slides.

## 6. Add only useful interaction

Support visible controls as well as keyboard navigation:

- ArrowLeft / PageDown: next slide in an RTL deck.
- ArrowRight / PageUp: previous slide.
- Home / End: first / last slide; contents is available separately.
- Space: next only when it does not override a focused control or input.
- P: toggle a distraction-free presentation layout.
- Escape: close a dialog first, otherwise leave presentation mode, otherwise
  return to contents. Do not execute all three actions for a single key press.

Ignore deck shortcuts during text entry, composition, modifier-key shortcuts,
or interactions that already own the key. Prefer native control behavior to
intercepting every keydown event. Distraction-free mode hides the shell;
actual browser fullscreen is a separate, optional Fullscreen API operation
that can fail and must not be assumed available from a local file.

Tabs are local to their slide. Use `role="tablist"`, `role="tab"`,
`aria-selected`, `aria-controls`, and matching labeled tab panels. Implement
roving focus and arrow-key navigation without also advancing the deck. Remember
the selected tab when returning to a slide unless a reset was requested.

Use native `<dialog>` for optional explanations: a labeled heading, a visible
close button, initial focus, Escape handling, and focus restoration. A tooltip
must also work on focus/touch or have a visible alternative; never put essential
facts in hover-only text. Overlay layers should live outside a transformed
canvas to avoid unexpected fixed-position scaling and clipping.

Respect `prefers-reduced-motion`. A brief fade is sufficient; avoid autoplay,
forced motion, and decorative transitions that delay the presenter.

## 7. Package for the requested delivery

Default to one standalone `.html` when portable/offline delivery is requested.
Keep CSS and JavaScript inline, use inline SVG, and embed only necessary
licensed images/fonts. Base64 assets increase file size: resize and compress
images first. A local asset folder is fine when explicitly agreed, but is not
a single-file offline deliverable. Do not rely on CDNs, remote fonts, analytics,
or network calls for essential presentation behavior.

Use `textContent` or proper HTML escaping for imported strings. Never inject
untrusted source content directly into `innerHTML`, inline event handlers, CSS,
or script bodies. Do not use `eval`, external scripts, or hidden tracking.

Include print styles when PDF/printing is relevant. Print must remove the
scaled canvas transform, fixed positioning, overflow clipping, and navigation;
show every slide in document flow. Decide explicitly whether tabs print all
panels or only a selected view. The starter prints all tab panels with their
visible headings so supporting content is not silently omitted. Keep dialogs'
important content visible elsewhere if it must appear in the printed output.
Do not promise pixel-identical browser PDF and screen rendering. Wait for
`document.fonts.ready` and image decoding before automated capture. Check the
printed result for missing inactive panels, duplicate page breaks, and whether
a Persian phrase and a Latin identifier can be selected in the right order.

For an editable PowerPoint handoff, use the browser layout as a visual reference,
not a slide-sized screenshot. Map each heading, paragraph, table and chart to
native objects where feasible. Convert rendered rectangles relative to the
slide container, not the browser viewport: `(rect.left - slide.left) / slide.width`
is the horizontal fraction from the left, **even in RTL**. Do not mirror it again.
Keep paragraph direction separate from geometry. Replace interactions with
explicit states or a summary; preview the longest Persian heading in PowerPoint
before converting the remaining slides.

## Environment and Python mirror

No Python package is required for the starter. To preview through a local
server if needed, run `python3 -m http.server 8000 --bind 127.0.0.1` from the
output directory. A fully standalone deck should also open directly as a file.

If Python packages are needed for asset processing or data preparation, use
the Liara mirror at `https://package-mirror.liara.ir/repository/pypi/` for all
installations. Its pip index endpoint is the mirror's `simple/` path:

```bash
python3 -m venv .venv
.venv/bin/python -m pip install --index-url https://package-mirror.liara.ir/repository/pypi/simple/ Pillow
```

Install only needed dependencies. Do not silently switch indexes or disable
TLS verification if the mirror is unavailable.

## Delivery

Provide the final HTML and any explicitly agreed asset folder. State whether
it is standalone and whether a browser preview or print export was actually
performed. Do not add a mandatory test/checker pipeline. When a browser is
available, a quick direct look at navigation, text wrapping, and presentation
mode is useful, but do not claim visual review without doing it. Never include
reference-specific names or facts in reusable instructions or generated content
unless the user explicitly supplies them for the new presentation.
