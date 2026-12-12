# Vendored converters

Slides Desk ships the two Python converters in this directory and runs them from
there, so an installed plugin needs no separate skill checkout. The upstream
skills (`slides-to-html` and `html-to-slides`) have been retired: these copies,
with the patches below, are now the source of truth. Do not resync them from
`~/.dsh/skills`.

## Provenance

| Vendor path | Origin | Last upstream SHA-256 | Current SHA-256 |
|---|---|---|---|
| `slides_to_html/pptx_to_html.py` | retired `slides-to-html` skill | `0fdafea4be97003b5ff74381aa909af8a4f6c631d058278be6073b152d411d34` | `9f21db93eb3062c4ecf5eb7452397b2ce028ba9538a245749bc7ec10348e99d8` |
| `html_to_slides/html_to_pptx.py` | retired `html-to-slides` skill | `85c07bc702576185223cde03d063fdb99894430f9e4dcbcb62fade9e3b23deeb` | `c3d01d90efaa6634396f7bd4b900591653c6a733902c3f0839d5aee06f4d02cf` |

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

The merge (`--base`) path is otherwise untouched. The HTML contract version
stays `1`: the added attribute is additive and older consumers ignore it.

## Maintaining the copies

There is no upstream to copy from any more: edit the files here directly. After
changing a patch, update its current SHA-256 in the table above and run
`pnpm test`. The E2E fixture asserts hidden-page restoration and per-page grades;
`tests/vendor.test.js` asserts the converters stay self-contained, keep their
Slides Desk patches, and reference only documentation that the package ships.

```powershell
Get-FileHash vendor/slides_to_html/pptx_to_html.py,vendor/html_to_slides/html_to_pptx.py -Algorithm SHA256
```
