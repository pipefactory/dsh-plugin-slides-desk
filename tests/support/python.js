import { spawnSync } from 'node:child_process'

/** Whether the host Python can run the vendored exporters. */
export function pythonReady() {
  const result = spawnSync('python', ['-c', 'import sys, pptx; raise SystemExit(0 if sys.version_info >= (3, 10) else 1)'], {
    encoding: 'utf8',
    windowsHide: true,
  })
  return result.status === 0
}

/** Reopen a produced deck and return its slide texts and hidden flags. */
export function inspectDeck(scriptPath, deckPath) {
  const result = spawnSync('python', [scriptPath, deckPath], { encoding: 'utf8', windowsHide: true })
  if (result.status !== 0) {
    throw new Error(`inspect_pptx.py failed: ${result.stderr || result.stdout}`)
  }
  return JSON.parse(result.stdout)
}
