import { rename, rm, writeFile } from 'node:fs/promises'
import path from 'node:path'

import type { PageGrade } from './convert.js'
import { SlidesDeskError } from './errors.js'

/** The record file the importer leaves beside `source.pptx`. */
export const DESK_RECORD_NAME = 'desk.json'

/** Layout version of the desk directory itself (not the page HTML contract). */
export const DESK_FORMAT = 1

/** One warning as the converter reported it at import time. */
export interface DeskRecordWarning {
  kind: string
  detail: string
  shape?: string
}

/** One page as the converter reported it at import time. */
export interface DeskRecordPage {
  slide: number
  file: string
  grade: PageGrade
  hidden: boolean
  warnings: DeskRecordWarning[]
}

/**
 * The frozen record of the conversion that created a desk.
 *
 * This is provenance, not a second source of truth: the pages are the only
 * thing export reads, so a record that disagrees with them is stale, not an
 * error. Nothing consumes it to rebuild a deck.
 */
export interface DeskRecord {
  desk_format: 1
  tool: 'slidesdesk_new_from'
  imported_at: string
  source: { file: string; bytes: number; sha256: string }
  report: {
    converter: string
    contract: string
    canvas: { width: number; height: number }
    slides: number
    pages: DeskRecordPage[]
  }
}

/** Write `<desk>/desk.json` atomically; a failure leaves no partial record. */
export async function writeDeskRecord(deskPath: string, record: DeskRecord): Promise<void> {
  const target = path.join(deskPath, DESK_RECORD_NAME)
  const scratch = `${target}.tmp`
  try {
    await writeFile(scratch, `${JSON.stringify(record, null, 2)}\n`, 'utf8')
    await rename(scratch, target)
  } catch (error) {
    await rm(scratch, { force: true }).catch(() => undefined)
    throw new SlidesDeskError(
      `The desk pages were created, but its record could not be written: ${target}. `
        + 'The pages are usable; re-run with force=true to write the record.',
      'SLIDESDESK_DESK_RECORD_FAILED',
      { cause: error },
    )
  }
}
