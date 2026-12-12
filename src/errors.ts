import { HarnessError } from '@deepseek-ai/dsh-error'

/** Stable codes for every expected Slides Desk failure. */
export type SlidesDeskErrorCode =
  | 'SLIDESDESK_INPUT_NOT_FOUND'
  | 'SLIDESDESK_INPUT_NOT_FILE'
  | 'SLIDESDESK_UNSUPPORTED_FORMAT'
  | 'SLIDESDESK_CWD_UNAVAILABLE'
  | 'SLIDESDESK_DESK_EXISTS'
  | 'SLIDESDESK_DESK_NOT_FOUND'
  | 'SLIDESDESK_DESK_INVALID'
  | 'SLIDESDESK_OUTPUT_EXISTS'
  | 'SLIDESDESK_OUTPUT_INVALID'
  | 'SLIDESDESK_FROZEN_PAGES'
  | 'SLIDESDESK_PYTHON_NOT_FOUND'
  | 'SLIDESDESK_PYTHON_TOO_OLD'
  | 'SLIDESDESK_PYTHON_PPTX_MISSING'
  | 'SLIDESDESK_CONVERSION_FAILED'
  | 'SLIDESDESK_REPORT_INVALID'
  | 'SLIDESDESK_DESK_RECORD_FAILED'

/** One expected Slides Desk failure; the code is what callers route on. */
export class SlidesDeskError extends HarnessError {
  override name = 'SlidesDeskError'

  constructor(message: string, code: SlidesDeskErrorCode, options?: ErrorOptions) {
    super(message, code, options)
  }
}

/** Return the last `max` characters of a diagnostic stream. */
export function tail(text: string, max = 4096): string {
  const trimmed = text.trim()
  return trimmed.length <= max ? trimmed : `...${trimmed.slice(-max)}`
}

/** Build the AbortError the tool registry records for a cancelled call. */
export function abortError(signal: AbortSignal): Error {
  const reason = signal.reason
  if (reason instanceof Error && reason.name === 'AbortError') return reason
  const error = new Error(reason instanceof Error ? reason.message : 'The operation was aborted')
  error.name = 'AbortError'
  return error
}

/** Re-throw a caller cancellation as AbortError, otherwise return. */
export function throwIfAborted(signal: AbortSignal): void {
  if (signal.aborted) throw abortError(signal)
}
