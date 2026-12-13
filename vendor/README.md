# Vendored converters

Slides Desk ships the two Python converters in this directory and runs them from
there, so an installed plugin needs no separate skill checkout. The upstream
skills (`slides-to-html` and `html-to-slides`) have been retired: these copies,
with the patches below, are now the source of truth. Do not resync them from
`~/.dsh/skills`.

## Provenance

| Vendor path | Origin | Last upstream SHA-256 | Current SHA-256 |
|---|---|---|---|
| `slides_to_html/pptx_to_html.py` | retired `slides-to-html` skill | `0fdafea4be97003b5ff74381aa909af8a4f6c631d058278be6073b152d411d34` | `b81eeb5e64084a8adfbb906b65ee73108480e4c8103045a7f675c312ea539d69` |
| `html_to_slides/html_to_pptx.py` | retired `html-to-slides` skill | `85c07bc702576185223cde03d063fdb99894430f9e4dcbcb62fade9e3b23deeb` | `629efa6f057da43cf1f296d7baa90db47a20580fa40adb5f2de3b49051f4ac75` |

The upstream hashes identify the last unpatched copies; the current hashes cover
the files actually shipped in the package. The originals carry no third-party
code, and the repository's Apache-2.0 license covers these copies.

## Local patches

`pptx_to_html.py`:

1. `render_slide()` adds `data-hidden="true"` to `<section class="slide">` when
   the source slide is hidden. This is an additive contract attribute (contract
   §8); consumers that do not know it ignore it, and `html_to_pptx.py` restores
   the flag on rebuild.
2. `write_report()` adds `height_px`, the canvas height in CSS pixels, so the
   caller does not have to parse the first page's inline style.
3. The module docstring points at this package's `docs/html-contract.md` instead
   of the retired skill's `references/format-support.md`.
4. The CLI's default desk directory is `<stem>.desk` (the input name without
   `.pptx`, sanitized), matching the plugin's default. The `desk-YYYYMMDD-`
   form and its `DESK_PREFIX` constant are gone, so a direct script run and a
   tool call name the same deck the same way.
5. `HTML_CSS` and `build_page()` add the contract's page view switch: a visually
   hidden checkbox, a fixed label in the top stage band, and a `:checked` rule
   that sets `overflow:hidden` on the slide canvas. No script; the switch sits
   outside `<section class="slide">`, so export ignores it. Contract version
   stays `1` (additive chrome).
6. Speaker notes: `parse_notes()` reads the notes slide's `body` placeholder and
   `render_notes()` writes a plain-text `<aside class="slide-notes">` after the
   section inside `<main class="deck">`, with one `<p>` per notes paragraph and
   `<br/>` for a soft break. `HTML_CSS` styles the panel, hides it behind the
   view switch, and hides it in print; a page without notes carries no aside.
   `write_report()` and the page grades are unchanged.

`html_to_pptx.py`:

1. `--grades` prints `{ "slides": N, "pages": [{ "slide", "file", "grade",
   "kinds", "hidden" }] }` as JSON and exits without writing anything. Slides
   Desk uses it to refuse a rebuild that would replace a chart, SmartArt, or OLE
   frame with a fallback box.
2. The build branch rebuilds pages in numeric directory order instead of
   refusing a desk whose page numbers have gaps. A desk with a deleted page is
   compressed in order; the report keeps the original number as `source_slide`.
3. The build branch restores `data-hidden="true"` as `p:sld@show="0"`, and its
   report actions carry `grade`, `kinds`, `hidden`, and `source_slide`.
4. The module docstring and the "not a deck directory" errors point at this
   package's `docs/html-contract.md` instead of the retired skill's
   `references/html-contract.md`.
5. The build branch reads each page's `<aside class="slide-notes">` paragraphs
   and writes them into `slide.notes_slide.notes_text_frame`; `<br/>` becomes a
   `<a:br/>` soft break. Pages without a notes block get no notes part. The
   merge (`--base`) path is unchanged and does not read notes.

The merge (`--base`) path is otherwise untouched. The HTML contract version
stays `1`: the added attribute, the chrome-only view switch, and the optional
notes block are additive and older consumers ignore them; an older exporter
drops the notes, and a page without the block has none.

## Maintaining the copies

There is no upstream to copy from any more: edit the files here directly. After
changing a patch, update its current SHA-256 in the table above and run
`pnpm test`. The E2E fixture asserts hidden-page restoration and per-page grades;
`tests/vendor.test.js` asserts the converters stay self-contained, keep their
Slides Desk patches, and reference only documentation that the package ships.

```powershell
Get-FileHash vendor/slides_to_html/pptx_to_html.py,vendor/html_to_slides/html_to_pptx.py -Algorithm SHA256
```
