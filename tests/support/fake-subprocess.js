import { spawn } from 'node:child_process'

/**
 * A minimal stand-in for `ctx.subprocess` that spawns real processes.
 *
 * Tests inject it so the orchestration can run without a Cordis composition.
 * The production code only relies on `resolveExecutable` and `spawn`.
 */
export function makeFakeSubprocess({ failResolve = [], spawnOverride } = {}) {
  return {
    async resolveExecutable(command) {
      if (failResolve.includes(command)) throw new Error(`not found: ${command}`)
      return command
    },
    spawn(spec) {
      if (spawnOverride !== undefined) {
        const overridden = spawnOverride(spec)
        if (overridden !== undefined) return overridden
      }
      return realSpawn(spec)
    },
    async terminalEnvironment() {
      return { platform: process.platform === 'win32' ? 'windows' : 'posix' }
    },
    async spawnTerminal() {
      throw new Error('spawnTerminal is not used in tests')
    },
  }
}

/** A handle whose process has already exited; used for probe unit tests. */
export function settledHandle({ exitCode = 0, signal = null, stdout = '', stderr = '' } = {}) {
  const reader = (text) => ({
    readFrom: (from) => ({ text: text.slice(from), nextOffset: text.length, lossy: false }),
  })
  return {
    stdin: undefined,
    stdout: undefined,
    stderr: undefined,
    control: undefined,
    collected: { stdout: reader(stdout), stderr: reader(stderr) },
    done: Promise.resolve({ exitCode, signal }),
    terminate() {},
    waitForExit: () => Promise.resolve(true),
  }
}

function realSpawn(spec) {
  const [exe, ...args] = spec.argv
  let stdoutText = ''
  let stderrText = ''
  let settled = false
  let resolveDone
  let rejectDone
  const done = new Promise((resolve, reject) => {
    resolveDone = resolve
    rejectDone = reject
  })

  const child = spawn(exe, args, {
    cwd: spec.cwd,
    env: { ...process.env, ...(spec.env ?? {}) },
    stdio: ['ignore', 'pipe', 'pipe'],
    windowsHide: true,
  })
  child.stdout.setEncoding('utf8')
  child.stderr.setEncoding('utf8')
  child.stdout.on('data', (chunk) => {
    stdoutText += chunk
  })
  child.stderr.on('data', (chunk) => {
    stderrText += chunk
  })
  child.on('error', (error) => {
    if (settled) return
    settled = true
    rejectDone(error)
  })
  child.on('close', (code, signal) => {
    if (settled) return
    settled = true
    resolveDone({ exitCode: code, signal })
  })
  spec.signal?.addEventListener('abort', () => child.kill(), { once: true })

  const reader = (read) => ({
    readFrom: (from) => {
      const text = read()
      return { text: text.slice(from), nextOffset: text.length, lossy: false }
    },
  })

  return {
    stdin: undefined,
    stdout: undefined,
    stderr: undefined,
    control: undefined,
    collected: {
      stdout: reader(() => stdoutText),
      stderr: reader(() => stderrText),
    },
    done,
    terminate() {
      child.kill()
    },
    waitForExit() {
      return done.then(
        () => true,
        () => true,
      )
    },
  }
}
