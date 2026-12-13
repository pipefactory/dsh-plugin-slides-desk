# Slides desk

`@pipefactory/dsh-plugin-slides-desk` turns a PowerPoint deck into a **desk** of
ppt-like HTML pages, lets you iterate on those pages, and rebuilds an editable
`.pptx` from them.

It adds two tools to a DeepSeek Harness profile:

| Tool | Direction |
|---|---|
| `slidesdesk_new_from` | `.pptx` → a desk of `slides/slide-NNN/slide.html` pages |
| `slidesdesk_export` | those pages → an editable `.pptx` |

The discussion around the pages is yours to drive: ask the agent for two or
three alternatives for a page, pick one, keep iterating, then export. The plugin
converts, reports per-page fidelity, and protects the deck from silent loss; it
does not manage variants or preview images. It replaces the former
`slides-to-html` and `html-to-slides` skills: both converters are vendored, so
no skill needs to be installed.

## Requirements

- DeepSeek Harness `>=0.2.0 <0.3.0` (the library runs on Node 24.9+).
- Python 3.10 or newer on `PATH`. Import uses only the standard library.
- `python-pptx` for export: `python -m pip install python-pptx`.

If the interpreter has another name, set the plugin config:

```yaml
- id: slides-desk
  name: '@pipefactory/dsh-plugin-slides-desk'
  config:
    python: 'C:\Python313\python.exe'
```

## Install

From the Plugins page, choose **Add plugin** and point it at this package
directory (or install the published package with `dsh plugin --profile <name>
add @pipefactory/dsh-plugin-slides-desk`). The bundle inserts one row, `slides-desk`.

## The desk

```
deck.desk/
  source.pptx                     # a copy of the input; provenance only, export never reads it
  desk.json                       # the record of the conversion that created the desk
  slides/
    slide-001/slide.html
    slide-002/slide.html
```

- `desk.json` is provenance, not state: source file name, byte count and
  SHA-256, the tools that made it, the timestamp, and the per-page report the
  converter gave at import. Export never reads it, and deleting or editing it
  changes nothing. Re-creating the desk with `force` replaces it.
- Each page is one self-contained HTML document: a fixed canvas, absolutely
  positioned shapes, selectable text, no scripts and no external requests.
- The page chrome carries a script-free `只看画布内容` switch. Unchecked (the
  default) shows the page as laid out, including shapes that spill outside the
  canvas; checked clips to the canvas and hides the notes panel. The choice is
  per page and is not stored.
- A page whose source deck had speaker notes carries a `备注` panel under the
  canvas: an `<aside class="slide-notes">` with one `<p>` per notes paragraph
  and `<br/>` for a soft line break. It is plain text, so bold/italic/links,
  bullets and indents are not kept; printing hides the panel too. A page without
  notes has no block.
- The format is the [ppt-like HTML contract](docs/html-contract.md). Edit text
  and inline styles, and keep the contract's subset; a page that introduces
  class-based styling, flex/grid composition, webfonts, or external images will
  not survive export.
- A page that was hidden in the source deck carries `data-hidden="true"`.
  Remove that attribute to make it a visible slide; keep it to keep it hidden.
- Only `slide.html` is read. A backup, preview, or alternative page beside it is
  ignored, which is a convenient place to keep a variant while you decide.

## Tools

### `slidesdesk_new_from`

| Parameter | Type | Default | Meaning |
|---|---|---|---|
| `pptx` | string, required | — | Input deck; relative to the session working directory or absolute |
| `desk` | string | `<working directory>/<pptx name>.desk` | Desk directory to create; the stem has whitespace folded to `-` |
| `force` | boolean | `false` | Replace an existing desk (rewrites `slides/`, `source.pptx`, and `desk.json`, losing page edits) |

Returns the desk path, canvas size, per-page `grade`, `hidden`, warning kinds,
and the converter's warnings, and writes the `desk.json` record. Speaker notes
are carried into each page as a plain-text notes block; a page whose source has
no notes gets no block. It refuses `.ppt`, a missing or non-file input, a
non-directory desk, and an existing desk without `force`.

### `slidesdesk_export`

| Parameter | Type | Default | Meaning |
|---|---|---|---|
| `desk` | string, required | — | Desk directory to rebuild |
| `output` | string | `<desk name>-rebuilt.pptx` | Output deck path |
| `force` | boolean | `false` | Replace an explicitly named output that already exists |
| `allowLossy` | boolean | `false` | Rebuild chart/SmartArt/OLE pages as labelled fallback boxes |

Returns the output path, page count, the desk page behind each output slide
(`sources`), the pages rebuilt as fallbacks (`lossy`), and the hidden pages
restored (`hidden`).

- The default output beside the desk (`deck.desk` → `deck-rebuilt.pptx`) is
  replaced on every export so iteration is a single call; an explicit `output`
  is only replaced with `force`.
- The tool never writes inside the desk, and never writes `desk/source.pptx`.
- Pages are rebuilt in their numeric page order. A desk with a deleted page
  (a gap) is compressed in order; `sources` reports the mapping.
- The notes block on each page is written back as that slide's notes slide; a
  page without a block gets no notes part. Editing the `<p>` text in the page is
  enough.
- A page whose HTML cannot express a chart, SmartArt, or an OLE object is
  `frozen`. Export refuses it unless `allowLossy` is true; with it, the page is
  rebuilt from its visible fallback box. This is the one irreversible choice, so
  it is never implicit.

## Limits

| Area | Behaviour |
|---|---|
| Charts, SmartArt, OLE objects | Fallback box in the page; export refuses without `allowLossy` |
| Missing image bytes in the source | Same `frozen` treatment |
| Unsupported preset geometry, rotated groups, vertical text, missing transforms | Visible approximation; imported page is `degraded` |
| Hidden pages | Included in the desk and restored on export via `data-hidden` |
| Speaker notes | Carried as a plain-text notes block on the page and written back on export; bold/italic/links, bullets, indents and non-text notes content are dropped |
| Animations, transitions, audio/video | Not part of the HTML or the rebuilt deck |
| Theme and master | Rebuild uses python-pptx's default theme and blank layout; visible styles come from the page's inline CSS |
| Fonts | Referenced by name; a viewer without the font substitutes it |
| Text metrics | Browser layout differs from PowerPoint by roughly 1–2 px |
| Legacy `.ppt` | Convert to `.pptx` first |
| Partial export | Not supported: every page is rebuilt |
| Deleting a page | Allowed: remove its directory; export compresses the order. The desk's page numbers are not rewritten |
| `desk.json` | Provenance only: export never reads it, and a stale record is not an error |

## Security and permissions

The converters run as a Host Python process through the Harness subprocess
service: `argv` is passed without a shell, the child environment is scrubbed of
Harness and credential variables, and cancellation terminates the process. That
process is not covered by the shell sandbox, so the plugin acts on exactly the
paths it is given. It writes the desk and the output you name, and refuses an
output inside the desk or at `desk/source.pptx`. Prefer the default paths unless
you mean to write elsewhere.

## Development

```powershell
pnpm install
pnpm build
pnpm test
```

`pnpm test` builds `lib/` and runs the unit tests plus an end-to-end round trip.
The E2E test needs Python 3.10+ with `python-pptx`; it skips when the host lacks
them. It uses `tests/fixtures/roundtrip.pptx` (generated by
`tests/fixtures/make_fixture.py`) and asserts:

- import produces four pages with the expected grades and a hidden page;
- every page carries the CSS-only `只看画布内容` view switch, unchecked by
  default, and export ignores it (the exported pages are unchanged);
- notes are imported as a plain-text block on the pages that have them, the
  hidden and chart/lossy pages carry theirs through export, an edited notes
  paragraph is written back, and a page without notes gets no notes part;
- the desk holds `source.pptx`, `desk.json`, and one page per slide; the default
  desk is `<stem>.desk` and the default export is `<stem>-rebuilt.pptx`;
- an edited page and the hidden flag survive export;
- export leaves `desk.json` untouched, and a stale record does not block export;
- frozen pages are refused without `allowLossy`;
- a deleted page compresses the output order;
- overwrite guards and the `.ppt` rejection hold.

The Python converters live under `vendor/` with their provenance, file hashes,
and local patches documented in [vendor/README.md](vendor/README.md). The HTML
contract is copied to [docs/html-contract.md](docs/html-contract.md) so an
installed plugin is self-contained.

## License

Apache-2.0. See [LICENSE](LICENSE).
