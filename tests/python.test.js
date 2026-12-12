import assert from 'node:assert/strict'
import { test } from 'node:test'

import { KeyedLock } from '../lib/locks.js'
import { PythonRuntime } from '../lib/python.js'

import { makeFakeSubprocess, settledHandle } from './support/fake-subprocess.js'

const signal = () => AbortSignal.timeout(5_000)

test('discovers the first working interpreter and caches it', async () => {
  const calls = []
  const subprocess = makeFakeSubprocess({
    spawnOverride: (spec) => {
      calls.push(spec.argv)
      return settledHandle({ exitCode: 0 })
    },
  })
  const python = new PythonRuntime(subprocess, undefined)
  const command = await python.ensure(signal(), false)
  assert.equal(command.exe, 'python')
  const again = await python.ensure(signal(), false)
  assert.equal(again.exe, 'python')
  assert.equal(calls.length, 1)
})

test('reports a missing interpreter with a config hint', async () => {
  const subprocess = makeFakeSubprocess({ failResolve: ['python', 'python3', 'py'] })
  const python = new PythonRuntime(subprocess, undefined)
  await assert.rejects(python.ensure(signal(), false), (error) => {
    assert.equal(error.code, 'SLIDESDESK_PYTHON_NOT_FOUND')
    assert.match(error.message, /python/)
    return true
  })
})

test('a configured interpreter that cannot be resolved is an error, not a fallback', async () => {
  const subprocess = makeFakeSubprocess({ failResolve: ['C:/nowhere/python.exe'] })
  const python = new PythonRuntime(subprocess, 'C:/nowhere/python.exe')
  await assert.rejects(python.ensure(signal(), false), (error) => error.code === 'SLIDESDESK_PYTHON_NOT_FOUND')
})

test('an interpreter older than 3.10 is named', async () => {
  const subprocess = makeFakeSubprocess({ spawnOverride: () => settledHandle({ exitCode: 9 }) })
  const python = new PythonRuntime(subprocess, undefined)
  await assert.rejects(python.ensure(signal(), false), (error) => error.code === 'SLIDESDESK_PYTHON_TOO_OLD')
})

test('export refuses to start without python-pptx', async () => {
  let calls = 0
  const subprocess = makeFakeSubprocess({
    spawnOverride: () => settledHandle({ exitCode: calls++ === 0 ? 0 : 1 }),
  })
  const python = new PythonRuntime(subprocess, undefined)
  await assert.rejects(python.ensure(signal(), true), (error) => {
    assert.equal(error.code, 'SLIDESDESK_PYTHON_PPTX_MISSING')
    assert.match(error.message, /pip install python-pptx/)
    return true
  })
})

test('export accepts an interpreter with python-pptx', async () => {
  const subprocess = makeFakeSubprocess({ spawnOverride: () => settledHandle({ exitCode: 0 }) })
  const python = new PythonRuntime(subprocess, undefined)
  const command = await python.ensure(signal(), true)
  assert.equal(command.exe, 'python')
})

test('a cancelled probe propagates AbortError', async () => {
  const subprocess = makeFakeSubprocess({ spawnOverride: () => settledHandle({ exitCode: 0 }) })
  const python = new PythonRuntime(subprocess, undefined)
  await assert.rejects(python.ensure(AbortSignal.abort(), false), (error) => error.name === 'AbortError')
})

test('the keyed lock serializes work per key', async () => {
  const lock = new KeyedLock()
  const order = []
  let release
  const gate = new Promise((resolve) => {
    release = resolve
  })
  const first = lock.run('key', async () => {
    order.push('first:start')
    await gate
    order.push('first:end')
  })
  const second = lock.run('key', async () => {
    order.push('second:start')
  })
  await new Promise((resolve) => setTimeout(resolve, 10))
  assert.deepEqual(order, ['first:start'])
  release()
  await Promise.all([first, second])
  assert.deepEqual(order, ['first:start', 'first:end', 'second:start'])
})
