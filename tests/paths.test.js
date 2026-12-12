import assert from 'node:assert/strict'
import path from 'node:path'
import { test } from 'node:test'

import {
  assertOutputOutsideDesk,
  defaultDeskPath,
  defaultOutputPath,
  isInside,
  samePath,
} from '../lib/paths.js'

test('default desk and export paths are stable and collision-free', () => {
  const cwd = path.resolve(process.cwd(), 'work')
  const pptx = path.join(cwd, 'deck.pptx')
  const desk = defaultDeskPath(cwd, pptx)
  assert.equal(desk, path.join(cwd, 'deck.desk'))
  assert.equal(defaultOutputPath(desk), path.join(cwd, 'deck.desk.pptx'))
})

test('a nameless stem still yields a desk name', () => {
  const cwd = path.resolve(process.cwd(), 'work')
  assert.equal(defaultDeskPath(cwd, path.join(cwd, '.pptx')), path.join(cwd, '.pptx.desk'))
  assert.equal(defaultDeskPath(cwd, path.join(cwd, 'deck.pptx')), path.join(cwd, 'deck.desk'))
})

test('isInside distinguishes children from siblings', () => {
  const root = path.resolve(process.cwd(), 'root')
  const desk = path.join(root, 'deck.desk')
  assert.equal(isInside(desk, path.join(desk, 'slides', 'slide-001', 'slide.html')), true)
  assert.equal(isInside(desk, path.join(root, 'deck.desk.pptx')), false)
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
    assertOutputOutsideDesk(desk, path.resolve(process.cwd(), 'root', 'deck.desk.pptx')),
  )
})
