import assert from 'node:assert/strict'
import { existsSync } from 'node:fs'
import { mkdir, mkdtemp, readFile, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import path from 'node:path'
import { test } from 'node:test'

import { DESK_RECORD_NAME, writeDeskRecord } from '../lib/desk-record.js'

const record = {
  desk_format: 1,
  tool: 'slidesdesk_new_from',
  imported_at: '2026-12-12T15:40:00.000Z',
  source: { file: 'deck.pptx', bytes: 4, sha256: 'abc' },
  report: {
    converter: 'slides-to-html 1.1',
    contract: '1',
    canvas: { width: 1280, height: 720 },
    slides: 0,
    pages: [],
  },
}

test('desk.json is written as UTF-8 JSON and replaced atomically', async (t) => {
  const work = await mkdtemp(path.join(tmpdir(), 'slidesdesk-record-'))
  t.after(async () => {
    await rm(work, { recursive: true, force: true })
  })
  await writeDeskRecord(work, record)
  const target = path.join(work, DESK_RECORD_NAME)
  const text = await readFile(target, 'utf8')
  assert.ok(text.endsWith('\n'))
  assert.deepEqual(JSON.parse(text), record)
  assert.equal(existsSync(`${target}.tmp`), false)

  await writeDeskRecord(work, { ...record, imported_at: '2026-12-13T00:00:00.000Z' })
  assert.equal(JSON.parse(await readFile(target, 'utf8')).imported_at, '2026-12-13T00:00:00.000Z')
})

test('a record that cannot be written fails with its own code and leaves no temp file', async (t) => {
  const work = await mkdtemp(path.join(tmpdir(), 'slidesdesk-record-'))
  t.after(async () => {
    await rm(work, { recursive: true, force: true })
  })
  const target = path.join(work, DESK_RECORD_NAME)
  await mkdir(target)
  await assert.rejects(
    writeDeskRecord(work, record),
    (error) => error.code === 'SLIDESDESK_DESK_RECORD_FAILED',
  )
  assert.equal(existsSync(`${target}.tmp`), false)
})
