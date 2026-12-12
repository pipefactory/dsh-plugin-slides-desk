import type {
  SubprocessHandle,
  SubprocessOutcome,
  SubprocessSpawnSpec,
} from '@deepseek-ai/dsh-subprocess'

import { SlidesDeskError, abortError, throwIfAborted } from './errors.js'

/**
 * The narrow slice of the Host subprocess service Slides Desk uses. The real
 * `ctx.subprocess` satisfies it; tests inject a small local implementation.
 */
export interface PythonSubprocess {
  resolveExecutable(
    command: string,
    env?: Readonly<Record<string, string>>,
    signal?: AbortSignal,
  ): Promise<string>
  spawn(spec: SubprocessSpawnSpec): SubprocessHandle
}

/** One usable Python interpreter and any fixed argument prefix (`py -3`). */
export interface PythonCommand {
  readonly exe: string
  readonly prefix: readonly string[]
}

export interface PythonRunOptions {
  readonly cwd: string
  readonly signal: AbortSignal
}

export interface PythonRunResult {
  readonly code: number | null
  readonly signal: NodeJS.Signals | null
  readonly stdout: string
  readonly stderr: string
}

type ProbeResult = 'ok' | 'too-old' | 'failed'

const VERSION_PROBE = 'import sys; raise SystemExit(0 if sys.version_info >= (3, 10) else 9)'
const PPTX_PROBE = 'import pptx'
const PROBE_TIMEOUT_MS = 10_000
const STDOUT_CAP = 1 << 20
const STDERR_CAP = 256 << 10
const GRACE_MS = 5_000

/**
 * Discovers one Python 3.10+ interpreter and runs the vendored converters.
 *
 * The Host subprocess seam supplies executable lookup, cancellation, and
 * credential scrubbing; `argv` is never shell-interpreted, so a path with
 * spaces or CJK characters needs no quoting.
 */
export class PythonRuntime {
  private discovered: PythonCommand | undefined
  private pptxChecked = false

  constructor(
    private readonly subprocess: PythonSubprocess,
    private readonly configured: string | undefined,
  ) {}

  async ensure(signal: AbortSignal, needPptx: boolean): Promise<PythonCommand> {
    const command = await this.discover(signal)
    if (needPptx && !this.pptxChecked) {
      const probe = await this.probe(command, PPTX_PROBE, signal)
      if (probe === 'failed' || probe === 'too-old') {
        throw new SlidesDeskError(
          'Slides desk export needs the Python package "python-pptx". '
            + `Install it for the interpreter Slides Desk uses: "${command.exe}" -m pip install python-pptx`,
          'SLIDESDESK_PYTHON_PPTX_MISSING',
        )
      }
      this.pptxChecked = true
    }
    return command
  }

  async run(
    command: PythonCommand,
    script: string,
    args: readonly string[],
    options: PythonRunOptions,
  ): Promise<PythonRunResult> {
    return this.spawn([command.exe, ...command.prefix, script, ...args], options)
  }

  private candidates(): Array<{ name: string; prefix: readonly string[] }> {
    if (this.configured !== undefined) return [{ name: this.configured, prefix: [] }]
    return [
      { name: 'python', prefix: [] },
      { name: 'python3', prefix: [] },
      { name: 'py', prefix: ['-3'] },
    ]
  }

  private async discover(signal: AbortSignal): Promise<PythonCommand> {
    if (this.discovered !== undefined) return this.discovered
    let tooOld = false
    let resolved = false
    for (const candidate of this.candidates()) {
      throwIfAborted(signal)
      let exe: string
      try {
        exe = await this.subprocess.resolveExecutable(candidate.name, undefined, signal)
      } catch {
        if (signal.aborted) throw abortError(signal)
        continue
      }
      resolved = true
      const command: PythonCommand = { exe, prefix: candidate.prefix }
      const probe = await this.probe(command, VERSION_PROBE, signal)
      if (probe === 'ok') {
        this.discovered = command
        return command
      }
      if (probe === 'too-old') tooOld = true
    }
    throwIfAborted(signal)
    if (tooOld) {
      throw new SlidesDeskError(
        'Slides Desk needs Python 3.10 or newer. Install a current Python, or set the plugin config '
          + '`python` to the interpreter path.',
        'SLIDESDESK_PYTHON_TOO_OLD',
      )
    }
    const hint = resolved
      ? 'an interpreter was found but could not run Python 3.10+'
      : 'no `python`, `python3`, or `py -3` was found on PATH'
    throw new SlidesDeskError(
      `Slides Desk needs Python 3.10 or newer: ${hint}. Install Python, or set the plugin config `
        + '`python` to the interpreter path.',
      'SLIDESDESK_PYTHON_NOT_FOUND',
    )
  }

  private async probe(command: PythonCommand, code: string, userSignal: AbortSignal): Promise<ProbeResult> {
    const deadline = AbortSignal.timeout(PROBE_TIMEOUT_MS)
    const signal = AbortSignal.any([userSignal, deadline])
    try {
      const result = await this.spawn([command.exe, ...command.prefix, '-c', code], {
        cwd: process.cwd(),
        signal,
      })
      if (userSignal.aborted) throw abortError(userSignal)
      if (result.code === 0) return 'ok'
      if (result.code === 9) return 'too-old'
      return 'failed'
    } catch {
      if (userSignal.aborted) throw abortError(userSignal)
      return 'failed'
    }
  }

  private async spawn(argv: readonly string[], options: PythonRunOptions): Promise<PythonRunResult> {
    throwIfAborted(options.signal)
    let handle: SubprocessHandle
    try {
      handle = this.subprocess.spawn({
        argv,
        cwd: options.cwd,
        stdio: {
          stdin: 'ignore',
          stdout: { maxBytes: STDOUT_CAP },
          stderr: { maxBytes: STDERR_CAP },
        },
        graceMs: GRACE_MS,
        signal: options.signal,
        env: {
          PYTHONIOENCODING: 'utf-8',
          PYTHONUTF8: '1',
          PYTHONDONTWRITEBYTECODE: '1',
        },
      })
    } catch (error) {
      if (options.signal.aborted) throw abortError(options.signal)
      throw new SlidesDeskError(
        `Slides Desk could not start Python (${argv[0]}): ${describe(error)}`,
        'SLIDESDESK_CONVERSION_FAILED',
        { cause: error },
      )
    }

    let outcome: SubprocessOutcome
    try {
      outcome = await handle.done
    } catch (error) {
      if (options.signal.aborted) throw abortError(options.signal)
      throw new SlidesDeskError(
        `Slides Desk could not run Python: ${describe(error)}`,
        'SLIDESDESK_CONVERSION_FAILED',
        { cause: error },
      )
    }

    const stdout = handle.collected.stdout?.readFrom(0).text ?? ''
    const stderr = handle.collected.stderr?.readFrom(0).text ?? ''
    if (options.signal.aborted) throw abortError(options.signal)
    return { code: outcome.exitCode, signal: outcome.signal, stdout, stderr }
  }
}

/** Format a subprocess failure for a bounded tool error. */
function describe(error: unknown): string {
  return error instanceof Error ? error.message : String(error)
}
