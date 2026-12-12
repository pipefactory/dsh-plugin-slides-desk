import { createHash } from 'node:crypto'
import type { Stats } from 'node:fs'
import { createReadStream } from 'node:fs'
import { mkdtemp, readFile, rm, stat } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import path from 'node:path'

import {
  DESK_FORMAT,
  writeDeskRecord,
  type DeskRecord,
  type DeskRecordWarning,
} from './desk-record.js'
import { SlidesDeskError, tail, throwIfAborted } from './errors.js'
import type { KeyedLock } from './locks.js'
import {
  assertOutputOutsideDesk,
  defaultDeskPath,
  defaultOutputPath,
  lockKey,
  resolveAgainst,
} from './paths.js'
import type { PythonRunResult, PythonRuntime } from './python.js'
import { htmlToPptxScript, pptxToHtmlScript } from './vendor.js'

/** The per-page grade the HTML contract computes from markup alone. */
export type PageGrade = 'clean' | 'degraded' | 'frozen'

export interface PageFact {
  slide: number
  file: string
  grade: PageGrade
  hidden: boolean
  warnings: string[]
}

export interface DeskWarning {
  kind: string
  message: string
  shape?: string
}

export interface ImportResult {
  desk: string
  source: string
  slides: number
  width: number
  height: number
  pages: PageFact[]
  warnings: DeskWarning[]
}

export interface ExportResult {
  desk: string
  output: string
  slides: number
  sources: number[]
  lossy: number[]
  hidden: number[]
  warnings: DeskWarning[]
}

export interface ConvertRuntime {
  python: PythonRuntime
  locks: KeyedLock
}

export interface ImportInput {
  cwd: string
  pptx: string
  desk?: string
  force?: boolean
  signal: AbortSignal
}

export interface ExportInput {
  cwd: string
  desk: string
  output?: string
  force?: boolean
  allowLossy?: boolean
  signal: AbortSignal
}

interface RawImportWarning {
  kind: string
  detail: string
  shape: string | null
}

interface RawImportSlide {
  index: number
  file: string
  hidden: boolean
  grade: PageGrade
  warnings: RawImportWarning[]
}

interface RawImportReport {
  contract: string
  generator: string
  slide_count: number
  width_px: number
  height_px: number
  slides: RawImportSlide[]
}

interface RawGradePage {
  slide: number
  file: string
  grade: PageGrade
  hidden: boolean
}

interface RawExportReport {
  warnings: DeskWarning[]
}

/** Convert one `.pptx` into a desk of self-contained HTML pages. */
export async function importDesk(runtime: ConvertRuntime, input: ImportInput): Promise<ImportResult> {
  const { signal } = input
  throwIfAborted(signal)

  const pptxPath = resolveAgainst(input.cwd, input.pptx)
  const pptxStat = await statOrNull(pptxPath)
  if (pptxStat === null) {
    throw new SlidesDeskError(`Input deck not found: ${pptxPath}`, 'SLIDESDESK_INPUT_NOT_FOUND')
  }
  if (!pptxStat.isFile()) {
    throw new SlidesDeskError(`Input deck is not a file: ${pptxPath}`, 'SLIDESDESK_INPUT_NOT_FILE')
  }
  const lower = pptxPath.toLowerCase()
  if (lower.endsWith('.ppt')) {
    throw new SlidesDeskError(
      '.ppt is not supported. Convert it to .pptx first (PowerPoint Save As, or the office skill), then import it again.',
      'SLIDESDESK_UNSUPPORTED_FORMAT',
    )
  }
  if (!lower.endsWith('.pptx')) {
    throw new SlidesDeskError(`Input must be a .pptx file, got: ${pptxPath}`, 'SLIDESDESK_UNSUPPORTED_FORMAT')
  }

  const deskPath = input.desk !== undefined
    ? resolveAgainst(input.cwd, input.desk)
    : defaultDeskPath(input.cwd, pptxPath)

  return runtime.locks.run(lockKey(deskPath), async () => {
    const deskStat = await statOrNull(deskPath)
    if (deskStat !== null && !deskStat.isDirectory()) {
      throw new SlidesDeskError(`Desk path exists but is not a directory: ${deskPath}`, 'SLIDESDESK_DESK_INVALID')
    }
    if (deskStat !== null && input.force !== true) {
      throw new SlidesDeskError(
        `Desk already exists: ${deskPath}. Pass force=true to replace slides/ and source.pptx; edits to the existing pages will be lost.`,
        'SLIDESDESK_DESK_EXISTS',
      )
    }

    const python = await runtime.python.ensure(signal, false)
    const scratch = await makeScratch()
    try {
      const reportPath = path.join(scratch, 'import.json')
      const args = [pptxPath, '-o', deskPath, '--report', reportPath, '--quiet']
      if (input.force === true) args.push('--force')
      const result = await runtime.python.run(python, pptxToHtmlScript, args, { cwd: input.cwd, signal })
      if (result.code !== 0) throw conversionFailure('import', result)

      const report = parseImportReport(await readReport(reportPath))
      throwIfAborted(signal)
      const record = await buildDeskRecord(pptxPath, deskPath, report)
      await writeDeskRecord(deskPath, record)
      const pages = report.slides.map((slide): PageFact => ({
        slide: slide.index,
        file: slide.file,
        grade: slide.grade,
        hidden: slide.hidden,
        warnings: slide.warnings.map((warning) => warning.kind),
      }))
      const warnings = report.slides.flatMap((slide) => slide.warnings.map(toWarning))
      return {
        desk: deskPath,
        source: pptxPath,
        slides: report.slide_count,
        width: report.width_px,
        height: report.height_px,
        pages,
        warnings,
      }
    } finally {
      await discardScratch(scratch)
    }
  })
}

/** Rebuild an editable `.pptx` from a desk's HTML pages, in page order. */
export async function exportDesk(runtime: ConvertRuntime, input: ExportInput): Promise<ExportResult> {
  const { signal } = input
  throwIfAborted(signal)

  const deskPath = resolveAgainst(input.cwd, input.desk)
  const explicitOutput = input.output !== undefined
  const outputPath = explicitOutput
    ? resolveAgainst(input.cwd, input.output!)
    : defaultOutputPath(deskPath)
  assertOutputOutsideDesk(deskPath, outputPath)

  return runtime.locks.run(lockKey(deskPath), async () => {
    const deskStat = await statOrNull(deskPath)
    if (deskStat === null) {
      throw new SlidesDeskError(`Desk not found: ${deskPath}`, 'SLIDESDESK_DESK_NOT_FOUND')
    }
    if (!deskStat.isDirectory()) {
      throw new SlidesDeskError(`Desk is not a directory: ${deskPath}`, 'SLIDESDESK_DESK_INVALID')
    }
    const slidesStat = await statOrNull(path.join(deskPath, 'slides'))
    if (slidesStat === null || !slidesStat.isDirectory()) {
      throw new SlidesDeskError(
        `Desk has no slides/ directory: ${deskPath}. A desk is <dir>/slides/slide-NNN/slide.html.`,
        'SLIDESDESK_DESK_INVALID',
      )
    }

    const outputStat = await statOrNull(outputPath)
    if (outputStat !== null && !outputStat.isFile()) {
      throw new SlidesDeskError(`Output exists but is not a file: ${outputPath}`, 'SLIDESDESK_OUTPUT_INVALID')
    }
    if (explicitOutput && outputStat !== null && input.force !== true) {
      throw new SlidesDeskError(
        `Output already exists: ${outputPath}. Pass force=true to replace it, or choose another output path.`,
        'SLIDESDESK_OUTPUT_EXISTS',
      )
    }
    const overwriteDefault = !explicitOutput && outputStat !== null

    const python = await runtime.python.ensure(signal, true)
    const scratch = await makeScratch()
    try {
      const gradeRun = await runtime.python.run(python, htmlToPptxScript, [deskPath, '--grades'], {
        cwd: input.cwd,
        signal,
      })
      if (gradeRun.code !== 0) throw conversionFailure('page scan', gradeRun)
      const grades = parseGrades(gradeRun.stdout)
      const frozen = grades.pages.filter((page) => page.grade === 'frozen')
      if (frozen.length > 0 && input.allowLossy !== true) throw frozenError(frozen.map((page) => page.slide))

      const reportPath = path.join(scratch, 'export.json')
      const args = [deskPath, '-o', outputPath, '--report', reportPath, '--quiet']
      if (input.force === true || overwriteDefault) args.push('--force')
      const build = await runtime.python.run(python, htmlToPptxScript, args, { cwd: input.cwd, signal })
      if (build.code !== 0) throw conversionFailure('export', build)
      await assertOutputFile(outputPath)

      const report = parseExportReport(await readReport(reportPath))
      return {
        desk: deskPath,
        output: outputPath,
        slides: grades.pages.length,
        sources: grades.pages.map((page) => page.slide),
        lossy: input.allowLossy === true ? frozen.map((page) => page.slide) : [],
        hidden: grades.pages.filter((page) => page.hidden).map((page) => page.slide),
        warnings: report.warnings,
      }
    } finally {
      await discardScratch(scratch)
    }
  })
}

async function statOrNull(target: string): Promise<Stats | null> {
  try {
    return await stat(target)
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code === 'ENOENT') return null
    throw error
  }
}

async function makeScratch(): Promise<string> {
  return mkdtemp(path.join(tmpdir(), 'slidesdesk-'))
}

async function discardScratch(scratch: string): Promise<void> {
  await rm(scratch, { recursive: true, force: true }).catch(() => undefined)
}

async function readReport(reportPath: string): Promise<unknown> {
  let text: string
  try {
    text = await readFile(reportPath, 'utf8')
  } catch (error) {
    throw new SlidesDeskError(
      `The converter did not write its report (${reportPath}); no result can be read.`,
      'SLIDESDESK_REPORT_INVALID',
      { cause: error },
    )
  }
  try {
    return JSON.parse(text)
  } catch (error) {
    throw new SlidesDeskError(
      `The conversion report is not valid JSON (${reportPath}).`,
      'SLIDESDESK_REPORT_INVALID',
      { cause: error },
    )
  }
}

function conversionFailure(action: string, result: PythonRunResult): SlidesDeskError {
  const status = result.code === null ? `signal ${result.signal ?? 'unknown'}` : `exit ${result.code}`
  const detail = tail(result.stderr)
  return new SlidesDeskError(
    `Slides Desk ${action} failed (${status}).${detail === '' ? '' : `\n${detail}`}`,
    'SLIDESDESK_CONVERSION_FAILED',
  )
}

function frozenError(slides: number[]): SlidesDeskError {
  const list = slides.join(', ')
  const single = slides.length === 1
  return new SlidesDeskError(
    `Slides Desk refused to export because ${single ? `page ${list} holds` : `pages ${list} hold`} content `
      + 'the HTML cannot express (a chart, SmartArt, or an OLE object). Rebuilding would replace '
      + `${single ? 'it' : 'them'} with a labelled fallback box. `
      + 'Pass allowLossy=true to accept that loss, or keep those pages in their source deck.',
    'SLIDESDESK_FROZEN_PAGES',
  )
}

async function assertOutputFile(outputPath: string): Promise<void> {
  const outputStat = await statOrNull(outputPath)
  if (outputStat === null || !outputStat.isFile()) {
    throw new SlidesDeskError(
      `The converter did not write the output file: ${outputPath}`,
      'SLIDESDESK_CONVERSION_FAILED',
    )
  }
}

function toWarning(warning: RawImportWarning): DeskWarning {
  return warning.shape === null
    ? { kind: warning.kind, message: warning.detail }
    : { kind: warning.kind, message: warning.detail, shape: warning.shape }
}

function toRecordWarning(warning: RawImportWarning): DeskRecordWarning {
  return warning.shape === null
    ? { kind: warning.kind, detail: warning.detail }
    : { kind: warning.kind, detail: warning.detail, shape: warning.shape }
}

function parseImportReport(value: unknown): RawImportReport {
  const root = asRecord(value, 'report')
  const slides = asArray(root.slides, 'slides').map((entry, index): RawImportSlide => {
    const record = asRecord(entry, `slides[${index}]`)
    const warnings = asArray(record.warnings, `slides[${index}].warnings`).map(
      (warning, warningIndex): RawImportWarning => {
        const item = asRecord(warning, `slides[${index}].warnings[${warningIndex}]`)
        return {
          kind: asString(item.kind, 'kind'),
          detail: asString(item.detail, 'detail'),
          shape: item.shape === null || item.shape === undefined ? null : asString(item.shape, 'shape'),
        }
      },
    )
    return {
      index: asInteger(record.index, `slides[${index}].index`),
      file: asString(record.file, `slides[${index}].file`),
      hidden: asBoolean(record.hidden, `slides[${index}].hidden`),
      grade: asGrade(record.grade, `slides[${index}].grade`),
      warnings,
    }
  })
  return {
    contract: asString(root.contract, 'contract'),
    generator: asString(root.generator, 'generator'),
    slide_count: asInteger(root.slide_count, 'slide_count'),
    width_px: asNumber(root.width_px, 'width_px'),
    height_px: asNumber(root.height_px, 'height_px'),
    slides,
  }
}

/** The frozen conversion record written beside `source.pptx`. */
async function buildDeskRecord(
  pptxPath: string,
  deskPath: string,
  report: RawImportReport,
): Promise<DeskRecord> {
  const source = path.join(deskPath, 'source.pptx')
  const sourceStat = await statOrNull(source)
  if (sourceStat === null || !sourceStat.isFile()) {
    throw new SlidesDeskError(
      `The converter did not copy the source deck into the desk: ${source}`,
      'SLIDESDESK_CONVERSION_FAILED',
    )
  }
  return {
    desk_format: DESK_FORMAT,
    tool: 'slidesdesk_new_from',
    imported_at: new Date().toISOString(),
    source: {
      file: path.basename(pptxPath),
      bytes: sourceStat.size,
      sha256: await sha256File(source),
    },
    report: {
      converter: report.generator,
      contract: report.contract,
      canvas: { width: report.width_px, height: report.height_px },
      slides: report.slide_count,
      pages: report.slides.map((slide): DeskRecord['report']['pages'][number] => ({
        slide: slide.index,
        file: slide.file,
        grade: slide.grade,
        hidden: slide.hidden,
        warnings: slide.warnings.map(toRecordWarning),
      })),
    },
  }
}

async function sha256File(target: string): Promise<string> {
  const hash = createHash('sha256')
  for await (const chunk of createReadStream(target)) hash.update(chunk)
  return hash.digest('hex')
}

function parseGrades(stdout: string): { slides: number; pages: RawGradePage[] } {
  let value: unknown
  try {
    value = JSON.parse(stdout.trim())
  } catch (error) {
    throw new SlidesDeskError(
      'The page scan did not return JSON; the desk could not be inspected before export.',
      'SLIDESDESK_REPORT_INVALID',
      { cause: error },
    )
  }
  const root = asRecord(value, 'page scan')
  const pages = asArray(root.pages, 'pages').map((entry, index): RawGradePage => {
    const record = asRecord(entry, `pages[${index}]`)
    return {
      slide: asInteger(record.slide, `pages[${index}].slide`),
      file: asString(record.file, `pages[${index}].file`),
      grade: asGrade(record.grade, `pages[${index}].grade`),
      hidden: asBoolean(record.hidden, `pages[${index}].hidden`),
    }
  })
  return { slides: asInteger(root.slides, 'slides'), pages }
}

function parseExportReport(value: unknown): RawExportReport {
  const root = asRecord(value, 'report')
  if (root.warnings === undefined) return { warnings: [] }
  const warnings = asArray(root.warnings, 'warnings').map((entry, index): DeskWarning => {
    const record = asRecord(entry, `warnings[${index}]`)
    const shape = record.shape
    return shape === null || shape === undefined
      ? { kind: asString(record.kind, 'kind'), message: asString(record.message, 'message') }
      : {
          kind: asString(record.kind, 'kind'),
          message: asString(record.message, 'message'),
          shape: asString(shape, 'shape'),
        }
  })
  return { warnings }
}

function asRecord(value: unknown, what: string): Record<string, unknown> {
  if (typeof value !== 'object' || value === null || Array.isArray(value)) {
    throw reportInvalid(`${what} is not an object`)
  }
  return value as Record<string, unknown>
}

function asArray(value: unknown, what: string): unknown[] {
  if (!Array.isArray(value)) throw reportInvalid(`${what} is not an array`)
  return value
}

function asString(value: unknown, what: string): string {
  if (typeof value !== 'string') throw reportInvalid(`${what} is not a string`)
  return value
}

function asBoolean(value: unknown, what: string): boolean {
  if (typeof value !== 'boolean') throw reportInvalid(`${what} is not a boolean`)
  return value
}

function asNumber(value: unknown, what: string): number {
  if (typeof value !== 'number' || !Number.isFinite(value)) throw reportInvalid(`${what} is not a number`)
  return value
}

function asInteger(value: unknown, what: string): number {
  const number = asNumber(value, what)
  if (!Number.isInteger(number)) throw reportInvalid(`${what} is not an integer`)
  return number
}

function asGrade(value: unknown, what: string): PageGrade {
  if (value === 'clean' || value === 'degraded' || value === 'frozen') return value
  throw reportInvalid(`${what} is not a known grade`)
}

function reportInvalid(detail: string): SlidesDeskError {
  return new SlidesDeskError(`The converter returned an unexpected report: ${detail}.`, 'SLIDESDESK_REPORT_INVALID')
}
