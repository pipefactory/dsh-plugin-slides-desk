import assert from 'node:assert/strict'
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

    const page1 = path.join(desk, 'slides', 'slide-001', 'slide.html')
    const page1Html = readFileSync(page1, 'utf8')
    assert.match(page1Html, /Original title/)
    writeFileSync(page1, page1Html.replace('Original title', 'Edited title'))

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
    assert.equal(exported.output, path.join(work, 'roundtrip.desk.pptx'))
    assert.equal(exported.slides, 4)
    assert.deepEqual(exported.sources, [1, 2, 3, 4])
    assert.deepEqual(exported.lossy, [4])
    assert.deepEqual(exported.hidden, [2])

    const inspected = inspectDeck(inspectScript, exported.output)
    assert.equal(inspected.length, 4)
    assert.ok(inspected[0].texts.includes('Edited title'))
    assert.equal(inspected[1].show, '0')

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
    assert.equal(inspectDeck(inspectScript, gap.output).length, 3)

    await assert.rejects(
      importDesk(runtime, { cwd: work, pptx: 'roundtrip.pptx', signal }),
      (error) => error.code === 'SLIDESDESK_DESK_EXISTS',
    )
    await assert.rejects(
      exportDesk(runtime, {
        cwd: work,
        desk: 'roundtrip.desk',
        output: 'roundtrip.desk.pptx',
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
      output: 'roundtrip.desk.pptx',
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
