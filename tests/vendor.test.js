import assert from 'node:assert/strict'
import { existsSync, readFileSync } from 'node:fs'
import path from 'node:path'
import { test } from 'node:test'
import { fileURLToPath } from 'node:url'

const packageRoot = fileURLToPath(new URL('..', import.meta.url))
const importer = path.join(packageRoot, 'vendor', 'slides_to_html', 'pptx_to_html.py')
const exporter = path.join(packageRoot, 'vendor', 'html_to_slides', 'html_to_pptx.py')

test('the vendored converters ship with the package', () => {
  for (const script of [importer, exporter]) {
    assert.ok(existsSync(script), `missing ${script}`)
    assert.ok(readFileSync(script, 'utf8').length > 0, `empty ${script}`)
  }
})

test('the vendored converters are self-contained after the skill retirement', () => {
  for (const script of [importer, exporter]) {
    const source = readFileSync(script, 'utf8')
    assert.doesNotMatch(source, /\.dsh[\\/]skills/, `${script} points at a skill checkout`)
    assert.doesNotMatch(
      source,
      /references\/(html-contract|format-support)\.md/,
      `${script} points at a retired skill reference`,
    )
    for (const doc of source.match(/docs\/[A-Za-z0-9._/-]+\.md/g) ?? []) {
      assert.ok(existsSync(path.join(packageRoot, doc)), `${script} references missing ${doc}`)
    }
  }
})

test('the Slides Desk patches stay in the vendored converters', () => {
  const importSource = readFileSync(importer, 'utf8')
  assert.match(importSource, /data-hidden="true"/)
  assert.match(importSource, /"height_px"/)
  assert.match(importSource, /def desk_dir_name\(source: Path\) -> str:/)
  assert.doesNotMatch(importSource, /desk-YYYYMMDD/)
  assert.doesNotMatch(importSource, /DESK_PREFIX/)
  assert.match(importSource, /id="canvas-only"/)
  assert.match(importSource, /只看画布内容/)
  assert.match(importSource, /#canvas-only:checked ~ main\.deck section\.slide\{overflow:hidden\}/)
  assert.match(importSource, /notesSlide/)
  assert.match(importSource, /slide-notes-label/)
  assert.match(importSource, /data-notes/)
  assert.match(
    importSource,
    /#canvas-only:checked ~ main\.deck aside\.slide-notes\{display:none\}/,
  )

  const exportSource = readFileSync(exporter, 'utf8')
  assert.match(exportSource, /--grades/)
  assert.match(exportSource, /def section_hidden\(/)
  assert.match(exportSource, /source_slide/)
  assert.match(exportSource, /def page_notes\(/)
  assert.match(exportSource, /notes_text_frame/)
  assert.match(exportSource, /slide-notes/)
})
