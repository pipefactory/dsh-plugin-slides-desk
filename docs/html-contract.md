# ppt-like HTML contract v1

A deck is **a directory of single-page documents**: every page is a fixed-size
canvas, every shape is absolutely positioned, all text stays selectable text,
and all styling that matters lives in **inline `style` attributes**.

This document is the whole contract, and it is self-contained on purpose: a
converter on either side can rely on this file alone, with no knowledge of the
tool that produced the other side.

## 1 · Deck and page document

A deck is a directory:

```
deck/
  slides/
    slide-001/slide.html
    slide-002/slide.html
```

- `slides/` holds one directory per page: `slide-` plus the page number,
  zero-padded to three digits.
- Each page directory holds exactly one document, `slide.html`. **Only that
  file is read**; a backup or a preview beside it is ignored.
- A deck directory may also hold the deck it came from as `source.pptx`, beside
  `slides/`. Consumers read only `slides/`; the source rides along so the deck
  can be re-exported without the original upload.
- A deck may also hold `desk.json`: the record of the conversion that created
  it (source file name and SHA-256, the tools that made it, the timestamp, and
  the per-page grades reported at import). Consumers ignore it. The pages are
  the only source of truth, so a record that disagrees with the current pages
  is stale, not an error.
- Page order is the numeric order of the directory names, and each number must
  equal that page's `data-slide`.
- There is no single-file form of a deck.

Every `slide.html` is a complete document:

```html
<!doctype html>
<html lang="zh-CN" data-contract="1">
  <head><meta charset="utf-8"/><style>/* page chrome only */</style></head>
  <body><main class="deck">
    <section class="slide" data-slide="1" style="width:1320px;height:742.5px;background:#FFFFFF">
      <div class="shape" data-shape-id="4" data-shape-name="矩形 3" data-shape-type="shape"
           style="left:0px;top:58px;width:6.2px;height:39px">…</div>
    </section>
  </main></body>
</html>
```

- `data-contract` on `<html>`: contract major version as a decimal string. A
  consumer that does not implement the declared version **warns**; a missing
  attribute warns as well and means version 1.
- `<style>` is page **chrome** only — the dark stage behind the slide, the page
  padding, the notes panel and its label. It never styles `.shape` or `.text`
  (§5).
- No JavaScript, no external request, no external font.
- The chrome also carries the page's **view switch**: one visually hidden
  checkbox and its label, before `<main class="deck">`. It is chrome, not
  content: consumers ignore everything outside `<section class="slide">`
  except the optional notes block below, and the switch never changes what an
  export reads.
- Exactly one `<main class="deck">` and one `<section class="slide">` per page
  document. `<main>` may also hold the optional notes block.
- A page whose source deck had speaker notes may carry one **notes block**:
  `<aside class="slide-notes" data-notes style="width:…">` immediately after the
  section inside `<main class="deck">`. It holds one
  `<div class="slide-notes-label">` and one `<p>` per notes paragraph; `<br/>` is
  a line break inside one paragraph. It is plain text: a consumer that reads it
  flattens inline markup. It is not canvas content and is never graded. A
  consumer that does not implement it ignores it, so the notes are absent from
  its output; a page without the block has no notes. At most one block is
  meaningful; a consumer uses the first and ignores the rest. The producer's
  chrome hides the panel behind the view switch and in print; that choice is
  chrome, not markup, and consumers never read it.
- Every page carries the **same** chrome, `data-contract`, and canvas size,
  byte for byte (§7). The notes block is content, not chrome: it appears only
  on pages that have notes.

## 2 · Slide

| Attribute | Meaning |
|---|---|
| `class="slide"` | required |
| `data-slide` | 1-based page number; must equal the number in the page directory name. Slots are **absolute**: a hidden page that is still included keeps its number, so numbers stay contiguous only when nothing is skipped. Slides Desk builds a gapped desk in numeric order (a deleted page compresses); the original number is reported as `source_slide`. |
| `style` | required inline: `width`, `height` in px (the canvas size), and `background` as a solid color or a two-stop `linear-gradient` |
| `data-warnings` | space-separated warning kinds present on this page (§6); omitted when the page is clean |
| `data-hidden` | additive Slides Desk attribute: `"true"` marks a page that was hidden in its source deck. A consumer that does not know it ignores it; the exporter restores it as `p:sld@show="0"`. |

The white canvas does **not** clip children by default: off-canvas shapes stay
visible and keep their coordinates. The chrome's view switch may clip the canvas
while a page is being viewed; the markup never records that choice.

`data-hidden` is the only Slides Desk extension to a slide's attributes. It is
additive (§8), so the contract version stays `1`; a page without it is an
ordinary visible page. The chrome's view switch is the other additive
extension; it lives outside the slide and is never part of what an export reads.

## 3 · Shape

One direct `<div class="shape">` child per shape.

| Attribute | Meaning |
|---|---|
| `data-shape-id` | producer-local id. **Not stable across a round trip** — never use it as a join key. |
| `data-shape-name` | display name. Stable across a round trip; with `data-slide` it is the only supported identity key. |
| `data-shape-type` | advisory class: `text`, `shape`, `picture`, `table`, `graphicframe`, `group`. |
| `style` | inline `left`, `top`, `width`, `height` in px; optional `transform: rotate(…)`, `scaleX(-1)`, `scaleY(-1)`. |
| `data-unsupported` | marks a construct the producer could not express. |

Geometry is exactly one of:

- a direct `<svg>` with **one** primitive: `rect`, `ellipse`, `circle`, `line`, `path`, `polygon`, `polyline`, `image`;
- a direct `<img src="data:…">`;
- a direct `<table>`.

No groups, no nested wrappers, no second primitive inside one shape.

## 4 · Text

A direct `<div class="text">` holding `<p>` and `<span>`; `<br>` is a line
break; `span.bullet` is a bullet glyph. Position, padding, line-height, font
family, size, weight, italic, underline, color, super/subscript and
`white-space: nowrap` are read from the **inline** styles of `.text`, `<p>` and
`<span>`. Nothing else is inherited from a stylesheet.

## 5 · Importable subset

An editor (human or agent) may freely change: text content; inline font,
size, weight, color, alignment and spacing; fill, stroke and dash; box
geometry and rotation; add shapes from the primitive list; add images as
`data:` URIs.

An editor must not introduce: class- or selector-based styling for shapes and
text; CSS custom properties (`var(--x)`); flex/grid/float composition around
shapes; `@font-face` or webfonts; `box-shadow`/`filter`/`backdrop-filter`/
`blend-mode`/`letter-spacing`/`text-transform`; external image URLs; more than
one SVG primitive per shape; merged table cells; shapes nested inside shapes.

A validator enforces these rules before conversion. They are not cosmetic
preferences: an importer silently approximates or drops each one, which is why
the contract forbids them up front.

## 6 · Warning kinds and page grades

A producer that cannot render a construct writes a visible fallback, marks the
shape `data-unsupported`, and records the kind on the page.

| Kind | Means | Grade impact |
|---|---|---|
| `unsupported-graphic-frame` | chart, SmartArt, OLE object | `frozen` |
| `missing-image` | picture part has no embedded bytes | `frozen` |
| `unsupported-preset` | preset geometry outside the supported set | `degraded` |
| `group-rotation` | rotated group approximated by child transforms | `degraded` |
| `missing-transform` | shape has no position and was skipped | `degraded` |
| `vertical-text` | vertical text rendered horizontally | `degraded` |

Grades are computed from the data, identically on both sides of the loop:

- `frozen` — the page holds content the markup cannot express. Do not rebuild
  it; keep it from the source deck.
- `degraded` — geometry on the page is an approximation. Text may be patched;
  geometry may not be rewritten.
- `clean` — no marks; the page may be rebuilt from markup.

## 7 · Deck conformance

A deck is conformant when every rule below holds. A consumer rejects a deck
that violates a **hard** rule and reports a **soft** one as a warning; either
way the offending page is named.

| Rule | Holds when | Level |
|---|---|---|
| `deck-layout` | `slides/` exists and contains only `slide-NNN` directories | hard |
| `no-pages` | the deck has at least one page | hard |
| `page-name` | the number in `slide-NNN` equals the page's `data-slide` | hard |
| `multi-section` | a page document holds exactly one `<section class="slide">` | hard |
| `canvas-mismatch` | every page declares the same canvas width and height | hard |
| `contract-mismatch` | every page declares the same `data-contract` | hard |
| `chrome-mismatch` | every page carries the same `<style>` text, byte for byte | soft |

A file other than `slide.html` inside a page directory is **ignored**, never an
error: page directories may hold backups or previews.

## 8 · Versioning

The version is an integer that changes only for **breaking** markup or
attribute semantics. Additive attributes, new warning kinds, additive chrome
such as the view switch, and the optional notes block that older consumers can
ignore do not bump it. Producers stamp `data-contract`; consumers validate it
and warn on mismatch. Compatibility is expressed by this number, never by
naming another tool.
