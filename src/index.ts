import type { Context } from '@deepseek-ai/cordis'
import Schema from '@deepseek-ai/schemastery'

import { KeyedLock } from './locks.js'
import { PythonRuntime } from './python.js'
import { exportTool, newFromTool, type SlidesDeskRuntime } from './tools.js'

/** Plugin identity shown in the composed Cordis tree. */
export const name = 'slides-desk'

/** The host services the tools need before they may register. */
export const inject = ['tools', 'subprocess', 'workingDirectory']

export interface Config {
  /** Python 3.10+ interpreter path; omitted values probe `python`, `python3`, and `py -3`. */
  python?: string
}

export const Config: Schema<Config> = Schema.object({
  python: Schema.string(),
})

export function apply(ctx: Context, config: Config) {
  const runtime: SlidesDeskRuntime = {
    workingDirectory: ctx.workingDirectory,
    python: new PythonRuntime(ctx.subprocess, config.python?.trim() || undefined),
    locks: new KeyedLock(),
  }
  ctx.tools.register(newFromTool(runtime))
  ctx.tools.register(exportTool(runtime))
}
