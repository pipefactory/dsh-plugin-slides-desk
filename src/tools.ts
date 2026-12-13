import type { Context } from '@deepseek-ai/cordis'
import type { WorkingDirectoryService } from '@deepseek-ai/dsh-working-directory'
import type { ToolRunContext } from '@deepseek-ai/dsh-tools'
import { ToolArgsError, defineTool } from '@deepseek-ai/dsh-tools'

import { exportDesk, importDesk } from './convert.js'
import { SlidesDeskError, abortError } from './errors.js'
import type { KeyedLock } from './locks.js'
import type { PythonRuntime } from './python.js'

/** The host services and per-plugin state the two tools share. */
export interface SlidesDeskRuntime {
  workingDirectory: WorkingDirectoryService
  python: PythonRuntime
  locks: KeyedLock
}

const NEW_FROM_DESCRIPTION = [
  'Create a new slides desk from a .pptx deck: one self-contained HTML page per slide at',
  'slides/slide-NNN/slide.html, a source.pptx copy of the input, and a desk.json record of',
  'the conversion. Speaker notes are carried into each page as a plain-text notes block.',
  'Returns per-page grades and conversion warnings. Edit those pages, then',
  'call slidesdesk_export to rebuild an editable deck. The desk is refused when it already',
  'exists unless force is true. Requires Python 3.10+.',
].join(' ')

const EXPORT_DESCRIPTION = [
  'Rebuild an editable .pptx from a slides desk\'s HTML pages, in page order.',
  'The pages\' notes blocks are written back as notes slides.',
  'Pages holding content the markup cannot express (charts, SmartArt, OLE objects) are',
  'refused unless allowLossy is true, which writes a labelled fallback box instead.',
  'Hidden pages stay hidden. The desk\'s source.pptx is not read.',
  'An explicit output that already exists is refused unless force is true; the default',
  'output (<desk name>-rebuilt.pptx beside the desk) is replaced. Requires Python 3.10+',
  'with python-pptx.',
].join(' ')

export function newFromTool(runtime: SlidesDeskRuntime) {
  return defineTool({
    name: 'slidesdesk_new_from',
    description: NEW_FROM_DESCRIPTION,
    parameters: {
      pptx: {
        type: 'string',
        required: true,
        description: 'Path to the .pptx deck, relative to the session working directory or absolute.',
      },
      desk: {
        type: 'string',
        description: 'Desk directory to create; defaults to <working directory>/<pptx name>.desk.',
      },
      force: {
        type: 'boolean',
        description: 'Replace an existing desk (rewrites slides/ and source.pptx; page edits are lost).',
      },
    },
    output: {
      schema: {
        type: 'object',
        additionalProperties: false,
        properties: {
          desk: { type: 'string', required: true },
          source: { type: 'string', required: true },
          slides: { type: 'integer', required: true },
          width: { type: 'number', required: true },
          height: { type: 'number', required: true },
          pages: {
            type: 'array',
            required: true,
            items: {
              type: 'object',
              additionalProperties: false,
              properties: {
                slide: { type: 'integer', required: true },
                file: { type: 'string', required: true },
                grade: { type: 'string', enum: ['clean', 'degraded', 'frozen'], required: true },
                hidden: { type: 'boolean', required: true },
                warnings: { type: 'array', required: true, items: { type: 'string' } },
              },
            },
          },
          warnings: {
            type: 'array',
            required: true,
            items: {
              type: 'object',
              additionalProperties: false,
              properties: {
                kind: { type: 'string', required: true },
                message: { type: 'string', required: true },
                shape: { type: 'string' },
              },
            },
          },
        },
      },
      render: (_args, value) => [{ type: 'text', text: renderImport(value) }],
    },
    async execute(args, exec) {
      const cwd = await resolveCwd(runtime, exec)
      const pptx = args.pptx.trim()
      if (pptx === '') throw new ToolArgsError(['pptx: must be a non-empty path'])
      const desk = args.desk?.trim()
      if (args.desk !== undefined && desk === '') {
        throw new ToolArgsError(['desk: must be a non-empty directory path'])
      }
      return importDesk(runtime, {
        cwd,
        pptx,
        ...(desk !== undefined ? { desk } : {}),
        force: args.force,
        signal: exec.signal,
      })
    },
  })
}

export function exportTool(runtime: SlidesDeskRuntime) {
  return defineTool({
    name: 'slidesdesk_export',
    description: EXPORT_DESCRIPTION,
    parameters: {
      desk: {
        type: 'string',
        required: true,
        description: 'Desk directory to rebuild, relative to the session working directory or absolute.',
      },
      output: {
        type: 'string',
        description: 'Output .pptx path; defaults to <desk name>-rebuilt.pptx beside the desk.',
      },
      force: {
        type: 'boolean',
        description: 'Replace an explicitly named output file that already exists.',
      },
      allowLossy: {
        type: 'boolean',
        description: 'Rebuild pages with charts, SmartArt, or OLE objects as labelled fallback boxes.',
      },
    },
    output: {
      schema: {
        type: 'object',
        additionalProperties: false,
        properties: {
          desk: { type: 'string', required: true },
          output: { type: 'string', required: true },
          slides: { type: 'integer', required: true },
          sources: { type: 'array', required: true, items: { type: 'integer' } },
          lossy: { type: 'array', required: true, items: { type: 'integer' } },
          hidden: { type: 'array', required: true, items: { type: 'integer' } },
          warnings: {
            type: 'array',
            required: true,
            items: {
              type: 'object',
              additionalProperties: false,
              properties: {
                kind: { type: 'string', required: true },
                message: { type: 'string', required: true },
                shape: { type: 'string' },
              },
            },
          },
        },
      },
      render: (_args, value) => [{ type: 'text', text: renderExport(value) }],
    },
    async execute(args, exec) {
      const cwd = await resolveCwd(runtime, exec)
      const desk = args.desk.trim()
      if (desk === '') throw new ToolArgsError(['desk: must be a non-empty directory path'])
      const output = args.output?.trim()
      if (args.output !== undefined && output === '') {
        throw new ToolArgsError(['output: must be a non-empty .pptx path'])
      }
      return exportDesk(runtime, {
        cwd,
        desk,
        ...(output !== undefined ? { output } : {}),
        force: args.force,
        allowLossy: args.allowLossy,
        signal: exec.signal,
      })
    },
  })
}

async function resolveCwd(
  runtime: SlidesDeskRuntime,
  exec: ToolRunContext,
): Promise<string> {
  if (exec.agent === undefined) return process.cwd()
  try {
    return await runtime.workingDirectory.ensure(exec.agent, exec.signal)
  } catch (error) {
    if (exec.signal.aborted) throw abortError(exec.signal)
    throw new SlidesDeskError(
      'Slides Desk could not resolve the session working directory; pass absolute paths.',
      'SLIDESDESK_CWD_UNAVAILABLE',
      { cause: error },
    )
  }
}

interface ImportRenderValue {
  desk: string
  slides: number
  width: number
  height: number
  pages: Array<{ slide: number; grade: string; hidden: boolean; warnings: string[] }>
  warnings: unknown[]
}

function renderImport(value: ImportRenderValue): string {
  const noun = value.slides === 1 ? 'slide' : 'slides'
  const lines = [
    `Created a desk of ${value.slides} ${noun} at ${value.desk}`,
    `Canvas: ${value.width}x${value.height}px`,
  ]
  const notable = value.pages.filter((page) => page.grade !== 'clean' || page.hidden)
  if (notable.length === 0) {
    lines.push('Every page is clean and visible.')
  } else {
    const described = notable.map((page) => {
      const parts = [`slide ${page.slide}`, page.grade]
      if (page.hidden) parts.push('hidden')
      if (page.warnings.length > 0) parts.push(`(${page.warnings.join(', ')})`)
      return parts.join(' ')
    })
    lines.push(`Pages to know about: ${described.join('; ')}`)
  }
  if (value.warnings.length > 0) {
    lines.push(`${value.warnings.length} warning(s). The affected pages keep a visible fallback.`)
  }
  lines.push('Edit slides/slide-NNN/slide.html, then call slidesdesk_export.')
  return lines.join('\n')
}

interface ExportRenderValue {
  output: string
  slides: number
  sources: number[]
  lossy: number[]
  hidden: number[]
  warnings: unknown[]
}

function renderExport(value: ExportRenderValue): string {
  const noun = value.slides === 1 ? 'slide' : 'slides'
  const lines = [`Exported ${value.slides} ${noun} to ${value.output}`]
  if (value.sources.some((source, index) => source !== index + 1)) {
    lines.push(`Page order: ${value.sources.join(', ')} (desk page -> output slide).`)
  }
  if (value.hidden.length > 0) lines.push(`Hidden pages restored: ${value.hidden.join(', ')}.`)
  if (value.lossy.length > 0) {
    lines.push(`Rebuilt as labelled fallbacks (content lost): ${value.lossy.join(', ')}.`)
  }
  if (value.warnings.length > 0) lines.push(`Warnings: ${value.warnings.length}.`)
  return lines.join('\n')
}
