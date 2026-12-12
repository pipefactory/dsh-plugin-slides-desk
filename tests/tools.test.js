import assert from 'node:assert/strict'
import { test } from 'node:test'

import { KeyedLock } from '../lib/locks.js'
import { exportTool, importTool } from '../lib/tools.js'

const runtime = { workingDirectory: {}, python: {}, locks: new KeyedLock() }
const exec = { signal: AbortSignal.timeout(5_000), agent: undefined }

test('slidesdesk_import exposes the documented contract', async () => {
  const definition = importTool(runtime)
  assert.equal(definition.name, 'slidesdesk_import')
  assert.match(definition.description, /slides desk/)
  assert.deepEqual(Object.keys(definition.parameters.properties).sort(), ['desk', 'force', 'pptx'])
  assert.deepEqual(definition.parameters.required, ['pptx'])

  const value = {
    desk: 'D:/work/deck.desk',
    source: 'D:/work/deck.pptx',
    slides: 2,
    width: 1280,
    height: 720,
    pages: [
      { slide: 1, file: 'slides/slide-001/slide.html', grade: 'clean', hidden: false, warnings: [] },
      {
        slide: 2,
        file: 'slides/slide-002/slide.html',
        grade: 'frozen',
        hidden: true,
        warnings: ['unsupported-graphic-frame'],
      },
    ],
    warnings: [{ kind: 'unsupported-graphic-frame', message: 'chart', shape: 'Chart 1' }],
  }
  const text = definition.output
    .render({}, value)
    .map((block) => block.text)
    .join('\n')
  assert.match(text, /Imported 2 slides into D:\/work\/deck\.desk/)
  assert.match(text, /slide 2 frozen hidden \(unsupported-graphic-frame\)/)
  assert.match(text, /1 warning/)
  assert.match(text, /slidesdesk_export/)

  await assert.rejects(
    definition.execute({ pptx: '' }, exec),
    (error) => error.code === 'INVALID_ARGS',
  )
})

test('slidesdesk_export exposes the documented contract', async () => {
  const definition = exportTool(runtime)
  assert.equal(definition.name, 'slidesdesk_export')
  assert.match(definition.description, /Rebuild an editable \.pptx/)
  assert.deepEqual(
    Object.keys(definition.parameters.properties).sort(),
    ['allowLossy', 'desk', 'force', 'output'],
  )
  assert.deepEqual(definition.parameters.required, ['desk'])

  const value = {
    desk: 'D:/work/deck.desk',
    output: 'D:/work/deck.desk.pptx',
    slides: 2,
    sources: [1, 3],
    lossy: [3],
    hidden: [1],
    warnings: [],
  }
  const text = definition.output
    .render({}, value)
    .map((block) => block.text)
    .join('\n')
  assert.match(text, /Exported 2 slides to D:\/work\/deck\.desk\.pptx/)
  assert.match(text, /Page order: 1, 3/)
  assert.match(text, /Hidden pages restored: 1/)
  assert.match(text, /Rebuilt as labelled fallbacks \(content lost\): 3/)

  await assert.rejects(
    definition.execute({ desk: '   ' }, exec),
    (error) => error.code === 'INVALID_ARGS',
  )
})
