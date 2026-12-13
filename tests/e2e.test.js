import assert from 'node:assert/strict'
import { createHash } from 'node:crypto'
import { copyFile, cp, mkdtemp, rm, writeFile } from 'node:fs/promises'
import { existsSync, readFileSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import path from 'node:path'
import { test } from 'node:test'
import { fileURLToPath } from 'node:url'

import { exportDesk, importDesk } from '../lib/convert.js'
import { KeyedLock } from '../lib/locks.js'
import { PythonRuntime } from '../lib/python.js'

import { makeFakeSubprocess } from './support/fake-subprocess.js'
import { inspectDeck, pythonReady } from './support/python.js'

const fixturePptx = fileURLToPath(new URL('./fixtures/roundtrip.pptx', import.meta.url))
const inspectScript = fileURLToPath(new URL('./fixtures/inspect_pptx.py', import.meta.url))

test(
  'import, edit, export, hidden pages, frozen pages, and gaps',
  {
    skip: pythonReady() ? false : 'Python 3.10+ with python-pptx is not available',
    timeout: 180_000,
  },
  async (t) => {
    const work = await mkdtemp(path.join(tmpdir(), 'slidesdesk-e2e-'))
    t.after(async () => {
      await rm(work, { recursive: true, force: true })
    })
    await copyFile(fixturePptx, path.join(work, 'roundtrip.pptx'))

    const runtime = {
      python: new PythonRuntime(makeFakeSubprocess(), undefined),
      locks: new KeyedLock(),
    }
    const signal = AbortSignal.timeout(150_000)

    const imported = await importDesk(runtime, { cwd: work, pptx: 'roundtrip.pptx', signal })
    assert.equal(imported.slides, 4)
    assert.deepEqual(
      imported.pages.map((page) => page.grade),
      ['clean', 'clean', 'clean', 'frozen'],
    )
    assert.equal(imported.pages[1].hidden, true)
    assert.equal(imported.width, 1280)
    assert.ok(imported.height > 0)
    assert.equal(imported.warnings[0].kind, 'unsupported-graphic-frame')

    const desk = path.join(work, 'roundtrip.desk')
    assert.ok(existsSync(path.join(desk, 'source.pptx')))
    for (const index of [1, 2, 3, 4]) {
      assert.ok(
        existsSync(path.join(desk, 'slides', `slide-${String(index).padStart(3, '0')}`, 'slide.html')),
        `missing slide-${index}`,
      )
    }
    assert.match(
      readFileSync(path.join(desk, 'slides', 'slide-002', 'slide.html'), 'utf8'),
      /data-hidden="true"/,
    )

    const pageHtmlOf = (index) =>
      readFileSync(
        path.join(desk, 'slides', `slide-${String(index).padStart(3, '0')}`, 'slide.html'),
        'utf8',
      )
    assert.match(pageHtmlOf(1), /<aside class="slide-notes" data-notes style="width:1280px">/)
    assert.match(pageHtmlOf(1), /<div class="slide-notes-label">备注<\/div>/)
    assert.match(
      pageHtmlOf(1),
      /<p>第一条备注：这一页的文案可以改。<\/p>\s*<p><\/p>\s*<p>第二条备注：软换行前<br\/>软换行后<\/p>/,
    )
    assert.match(pageHtmlOf(2), /隐藏页的备注也要保留。/)
    assert.doesNotMatch(pageHtmlOf(3), /<aside class="slide-notes"/)
    assert.match(pageHtmlOf(4), /图表页的备注在 allowLossy 重建后仍然写回。/)

    const recordPath = path.join(desk, 'desk.json')
    const recordText = readFileSync(recordPath, 'utf8')
    const record = JSON.parse(recordText)
    assert.equal(record.desk_format, 1)
    assert.equal(record.tool, 'slidesdesk_new_from')
    assert.equal(record.source.file, 'roundtrip.pptx')
    assert.equal(
      record.source.sha256,
      createHash('sha256').update(readFileSync(fixturePptx)).digest('hex'),
    )
    assert.equal(record.report.contract, '1')
    assert.equal(record.report.canvas.width, imported.width)
    assert.equal(record.report.canvas.height, imported.height)
    assert.equal(record.report.slides, 4)
    assert.deepEqual(
      record.report.pages.map((page) => page.grade),
      ['clean', 'clean', 'clean', 'frozen'],
    )
    assert.equal(record.report.pages[1].hidden, true)
    assert.equal(record.report.pages[3].warnings[0].kind, 'unsupported-graphic-frame')

    const page1 = path.join(desk, 'slides', 'slide-001', 'slide.html')
    const page1Html = readFileSync(page1, 'utf8')
    assert.match(page1Html, /Original title/)
    assert.match(page1Html, /<input type="checkbox" id="canvas-only"\/>/)
    assert.match(page1Html, /<label for="canvas-only"[^>]*>[\s\S]*只看画布内容<\/label>/)
    assert.doesNotMatch(page1Html, /id="canvas-only"[^>]*\bchecked\b/)
    assert.doesNotMatch(page1Html, /<script/i)
    assert.match(page1Html, /#canvas-only:checked ~ main\.deck section\.slide\{overflow:hidden\}/)
    assert.match(
      page1Html,
      /#canvas-only:checked ~ main\.deck aside\.slide-notes\{display:none\}/,
    )

    const pageHtml = [1, 2, 3, 4].map((index) =>
      readFileSync(
        path.join(desk, 'slides', `slide-${String(index).padStart(3, '0')}`, 'slide.html'),
        'utf8',
      ),
    )
    const chromeOf = (html) => html.match(/<style>([\s\S]*?)<\/style>/)[1]
    assert.equal(new Set(pageHtml.map(chromeOf)).size, 1, 'every page carries the same chrome')
    const switchOf = (html) =>
      html.match(/<input type="checkbox" id="canvas-only"\/>[\s\S]*?<\/label>/)[0]
    assert.equal(new Set(pageHtml.map(switchOf)).size, 1, 'every page carries the same view switch')
    writeFileSync(
      page1,
      page1Html
        .replace('Original title', 'Edited title')
        .replace('这一页的文案可以改。', '这一页的文案已经改过。')
        .replace('软换行前', '软换行前（编辑后）'),
    )

    await assert.rejects(
      exportDesk(runtime, {
        cwd: work,
        desk: 'roundtrip.desk',
        output: 'refused.pptx',
        signal,
      }),
      (error) => {
        assert.equal(error.code, 'SLIDESDESK_FROZEN_PAGES')
        assert.match(error.message, /4/)
        return true
      },
    )
    assert.equal(existsSync(path.join(work, 'refused.pptx')), false)

    const exported = await exportDesk(runtime, {
      cwd: work,
      desk: 'roundtrip.desk',
      allowLossy: true,
      signal,
    })
    assert.equal(exported.output, path.join(work, 'roundtrip-rebuilt.pptx'))
    assert.equal(exported.slides, 4)
    assert.deepEqual(exported.sources, [1, 2, 3, 4])
    assert.deepEqual(exported.lossy, [4])
    assert.deepEqual(exported.hidden, [2])
    assert.ok(
      exported.warnings.every((warning) => warning.kind !== 'chrome-mismatch'),
      'export reports no chrome mismatch',
    )
    assert.equal(readFileSync(recordPath, 'utf8'), recordText)

    const inspected = inspectDeck(inspectScript, exported.output)
    assert.equal(inspected.length, 4)
    assert.ok(inspected[0].texts.includes('Edited title'))
    assert.equal(inspected[1].show, '0')
    assert.deepEqual(inspected[0].notes, [
      '第一条备注：这一页的文案已经改过。',
      '',
      '第二条备注：软换行前（编辑后）\n软换行后',
    ])
    assert.deepEqual(inspected[1].notes, ['隐藏页的备注也要保留。'])
    assert.equal(inspected[2].notes, null)
    assert.deepEqual(inspected[3].notes, ['图表页的备注在 allowLossy 重建后仍然写回。'])

    const defaultOverwrite = await exportDesk(runtime, {
      cwd: work,
      desk: 'roundtrip.desk',
      allowLossy: true,
      signal,
    })
    assert.equal(defaultOverwrite.slides, 4)

    const gapDesk = path.join(work, 'gap.desk')
    await cp(desk, gapDesk, { recursive: true })
    await rm(path.join(gapDesk, 'slides', 'slide-002'), { recursive: true })
    const gap = await exportDesk(runtime, {
      cwd: work,
      desk: 'gap.desk',
      output: 'gap.pptx',
      allowLossy: true,
      signal,
    })
    assert.equal(gap.slides, 3)
    assert.deepEqual(gap.sources, [1, 3, 4])
    const gapInspected = inspectDeck(inspectScript, gap.output)
    assert.equal(gapInspected.length, 3)
    assert.equal(gapInspected[1].notes, null)
    // The copied record still says four pages: a stale record never blocks export.
    assert.equal(readFileSync(path.join(gapDesk, 'desk.json'), 'utf8'), recordText)

    await assert.rejects(
      importDesk(runtime, { cwd: work, pptx: 'roundtrip.pptx', signal }),
      (error) => error.code === 'SLIDESDESK_DESK_EXISTS',
    )
    await assert.rejects(
      exportDesk(runtime, {
        cwd: work,
        desk: 'roundtrip.desk',
        output: 'roundtrip-rebuilt.pptx',
        allowLossy: true,
        signal,
      }),
      (error) => error.code === 'SLIDESDESK_OUTPUT_EXISTS',
    )
    await assert.rejects(
      exportDesk(runtime, {
        cwd: work,
        desk: 'roundtrip.desk',
        output: 'roundtrip.desk/slides/out.pptx',
        allowLossy: true,
        signal,
      }),
      (error) => error.code === 'SLIDESDESK_OUTPUT_INVALID',
    )

    const forced = await exportDesk(runtime, {
      cwd: work,
      desk: 'roundtrip.desk',
      output: 'roundtrip-rebuilt.pptx',
      force: true,
      allowLossy: true,
      signal,
    })
    assert.equal(forced.slides, 4)

    const reimported = await importDesk(runtime, {
      cwd: work,
      pptx: 'roundtrip.pptx',
      force: true,
      signal,
    })
    assert.equal(reimported.slides, 4)
    assert.equal(JSON.parse(readFileSync(recordPath, 'utf8')).report.slides, 4)

    await writeFile(path.join(work, 'legacy.ppt'), 'not a deck')
    await assert.rejects(
      importDesk(runtime, { cwd: work, pptx: 'legacy.ppt', signal }),
      (error) => error.code === 'SLIDESDESK_UNSUPPORTED_FORMAT',
    )
    await assert.rejects(
      importDesk(runtime, { cwd: work, pptx: 'missing.pptx', signal }),
      (error) => error.code === 'SLIDESDESK_INPUT_NOT_FOUND',
    )
  },
)
