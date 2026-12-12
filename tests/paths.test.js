import assert from 'node:assert/strict'
import path from 'node:path'
import { test } from 'node:test'

import {
  assertOutputOutsideDesk,
  defaultDeskPath,
  defaultOutputPath,
  isInside,
  sanitizeStem,
  samePath,
} from '../lib/paths.js'

test('default desk and export paths are stable and collision-free', () => {
  const cwd = path.resolve(process.cwd(), 'work')
  const pptx = path.join(cwd, 'deck.pptx')
  const desk = defaultDeskPath(cwd, pptx)
  assert.equal(desk, path.join(cwd, 'deck.desk'))
  assert.equal(defaultOutputPath(desk), path.join(cwd, 'deck-rebuilt.pptx'))
})

test('a nameless or unsanitized stem still yields a desk name', () => {
  const cwd = path.resolve(process.cwd(), 'work')
  assert.equal(defaultDeskPath(cwd, path.join(cwd, '.pptx')), path.join(cwd, 'pptx.desk'))
  assert.equal(defaultDeskPath(cwd, path.join(cwd, 'deck.pptx')), path.join(cwd, 'deck.desk'))
  assert.equal(defaultDeskPath(cwd, path.join(cwd, 'Q4 规划.pptx')), path.join(cwd, 'Q4-规划.desk'))
  assert.equal(defaultDeskPath(cwd, path.join(cwd, ' - .pptx')), path.join(cwd, 'deck.desk'))
})

test('the stem sanitizer mirrors the vendored converter', () => {
  assert.equal(sanitizeStem('Q4 规划'), 'Q4-规划')
  assert.equal(sanitizeStem('  deck  '), 'deck')
  assert.equal(sanitizeStem('...'), 'deck')
  assert.equal(sanitizeStem('a:b*c?'), 'a-b-c')
  assert.equal(sanitizeStem('a-b-'), 'a-b')
})

test('a desk without the suffix still gets a distinct export name', () => {
  const work = path.resolve(process.cwd(), 'work')
  assert.equal(defaultOutputPath(path.join(work, 'proj')), path.join(work, 'proj-rebuilt.pptx'))
  assert.equal(defaultOutputPath(path.join(work, '.desk')), path.join(work, 'deck-rebuilt.pptx'))
})

test('isInside distinguishes children from siblings', () => {
  const root = path.resolve(process.cwd(), 'root')
  const desk = path.join(root, 'deck.desk')
  assert.equal(isInside(desk, path.join(desk, 'slides', 'slide-001', 'slide.html')), true)
  assert.equal(isInside(desk, path.join(root, 'deck-rebuilt.pptx')), false)
  assert.equal(isInside(desk, desk), false)
  assert.equal(samePath(desk, path.join(root, '.', 'deck.desk')), true)
})

test('the output guard refuses anything inside the desk', () => {
  const desk = path.resolve(process.cwd(), 'root', 'deck.desk')
  assert.throws(
    () => assertOutputOutsideDesk(desk, path.join(desk, 'slides', 'slide-001', 'slide.html')),
    (error) => error.code === 'SLIDESDESK_OUTPUT_INVALID',
  )
  assert.throws(
    () => assertOutputOutsideDesk(desk, path.join(desk, 'source.pptx')),
    (error) => error.code === 'SLIDESDESK_OUTPUT_INVALID',
  )
  assert.doesNotThrow(() =>
    assertOutputOutsideDesk(desk, path.resolve(process.cwd(), 'root', 'deck-rebuilt.pptx')),
  )
})
