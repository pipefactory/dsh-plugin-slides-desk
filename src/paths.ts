import path from 'node:path'

import { SlidesDeskError } from './errors.js'

/** The desk directory a default import creates: `<cwd>/<pptx stem>.desk`. */
export function defaultDeskPath(cwd: string, pptxPath: string): string {
  const stem = path.parse(pptxPath).name.trim() || 'deck'
  return path.join(cwd, `${stem}.desk`)
}

/** The deck a default export writes: `<desk>.pptx`. */
export function defaultOutputPath(deskPath: string): string {
  return `${deskPath}.pptx`
}

/** Resolve a user-supplied path against the session working directory. */
export function resolveAgainst(cwd: string, value: string): string {
  return path.resolve(cwd, value)
}

function comparable(value: string): string {
  const resolved = path.resolve(value)
  return process.platform === 'win32' ? resolved.toLowerCase() : resolved
}

/** Whether two paths name the same location. */
export function samePath(left: string, right: string): boolean {
  return comparable(left) === comparable(right)
}

/** Whether `child` lies strictly inside `parent`. */
export function isInside(parent: string, child: string): boolean {
  const relative = path.relative(comparable(parent), comparable(child))
  return relative !== '' && !relative.startsWith('..') && !path.isAbsolute(relative)
}

/**
 * Reject an output that would break the desk contract or overwrite its source.
 *
 * The desk holds only `source.pptx` and `slides/`; an export written inside it
 * would corrupt the very input a later call reads.
 */
export function assertOutputOutsideDesk(deskPath: string, outputPath: string): void {
  if (samePath(deskPath, outputPath) || isInside(deskPath, outputPath)) {
    throw new SlidesDeskError(
      `Refusing to write the export inside the desk: ${outputPath}. Point output beside the desk, not into it.`,
      'SLIDESDESK_OUTPUT_INVALID',
    )
  }
  if (samePath(outputPath, path.join(deskPath, 'source.pptx'))) {
    throw new SlidesDeskError(
      'Refusing to overwrite the desk source (source.pptx); it is the import provenance, not an export target.',
      'SLIDESDESK_OUTPUT_INVALID',
    )
  }
}

/** A case-normalized key for serializing work on one desk. */
export function lockKey(deskPath: string): string {
  return comparable(deskPath)
}
