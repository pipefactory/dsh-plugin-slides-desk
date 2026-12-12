# Vendored converters

Slides Desk ships copies of two Python converters instead of invoking the
user's `~/.dsh/skills` checkout, so an installed plugin is self-contained.

## Sources

| Vendor path | Upstream | Upstream SHA-256 |
|---|---|---|
| `slides_to_html/pptx_to_html.py` | `~/.dsh/skills/slides-to-html/scripts/pptx_to_html.py` | `0fdafea4be97003b5ff74381aa909af8a4f6c631d058278be6073b152d411d34` |
| `html_to_slides/html_to_pptx.py` | `~/.dsh/skills/html-to-slides/scripts/html_to_pptx.py` | `85c07bc702576185223cde03d063fdb99894430f9e4dcbcb62fade9e3b23deeb` |

Both upstreams are part of this maintainer's local skill bundle and carry no
third-party code. The repository's Apache-2.0 license covers the copies.

## Local patches

`pptx_to_html.py`:

1. `render_slide()` adds `data-hidden="true"` to `<section class="slide">` when
   the source slide is hidden. This is an additive contract attribute (contract
   §8); consumers that do not know it ignore it, and `html_to_pptx.py` restores
   the flag on rebuild.
2. `write_report()` adds `height_px`, the canvas height in CSS pixels, so the
   caller does not have to parse the first page's inline style.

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

The merge (`--base`) path is otherwise untouched. The HTML contract version
stays `1`: the added attribute is additive and older consumers ignore it.

## Resyncing from the skills

When the upstream skill scripts change, copy them over the vendor files, then
reapply the patches above and update this table:

```powershell
Copy-Item $HOME/.dsh/skills/slides-to-html/scripts/pptx_to_html.py vendor/slides_to_html/
Copy-Item $HOME/.dsh/skills/html-to-slides/scripts/html_to_pptx.py vendor/html_to_slides/
Get-FileHash vendor/slides_to_html/pptx_to_html.py,vendor/html_to_slides/html_to_pptx.py -Algorithm SHA256
```

Run `pnpm test` after resyncing; the E2E fixture asserts hidden-page restoration
and per-page grades.
