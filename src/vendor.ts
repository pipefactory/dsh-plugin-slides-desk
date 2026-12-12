import path from 'node:path'
import { fileURLToPath } from 'node:url'

const here = path.dirname(fileURLToPath(import.meta.url))

/** The vendored Python converters ship beside `lib/`. */
export const vendorRoot = path.resolve(here, '..', 'vendor')

export const pptxToHtmlScript = path.join(vendorRoot, 'slides_to_html', 'pptx_to_html.py')
export const htmlToPptxScript = path.join(vendorRoot, 'html_to_slides', 'html_to_pptx.py')
