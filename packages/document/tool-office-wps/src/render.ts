/** Model-facing rendering and complete-result bounds for WPS Office reader values. @module @deepseek-ai/dsh-tool-office-wps/src/render */

import { OfficeWpsError } from './error.ts'
import type { OfficeWpsFamily } from './formats.ts'

const FORMAT_LABELS: Readonly<Record<OfficeWpsFamily, string>> = {
  word: 'Word',
  spreadsheet: 'Excel',
  presentation: 'PowerPoint',
}

const EMPTY_NOTICE = '(No text content.)'
const TRUNCATION_NOTICE = '[Content truncated at a configured extraction limit.]'

/** Canonical result value of one `office_read` call. */
export interface OfficeWpsValue {
  /** Canonical absolute input path in the filesystem execution world. */
  readonly path: string
  /** Document family selected by the input extension. */
  readonly format: OfficeWpsFamily
  /** Extracted document text, or an empty string when the document has no text or the budget is exhausted. */
  readonly content: string
  /** Whether extraction or the output budget stopped before the complete document was returned. */
  readonly truncated: boolean
}

function renderText(value: OfficeWpsValue): string {
  const sections = [`Read ${FORMAT_LABELS[value.format]} document: ${value.path}`]
  if (value.content.length > 0) sections.push(value.content)
  else if (!value.truncated) sections.push(EMPTY_NOTICE)
  if (value.truncated) sections.push(TRUNCATION_NOTICE)
  return sections.join('\n\n')
}

/**
 * Render the complete model-facing text for one canonical result.
 * @param value - validated canonical result value.
 * @returns the result header, extracted content, and any truncation notice.
 */
export function renderOfficeWpsText(value: OfficeWpsValue): string {
  return renderText(value)
}

/**
 * Truncate one string to at most `maxBytes` UTF-8 bytes without splitting a character.
 * @param text - string to truncate.
 * @param maxBytes - byte budget; non-positive values return an empty string.
 * @returns the longest prefix whose UTF-8 encoding fits the budget.
 */
function truncateUtf8(text: string, maxBytes: number): string {
  let bytes = 0
  let end = 0
  for (const char of text) {
    const size = Buffer.byteLength(char, 'utf8')
    if (bytes + size > maxBytes) break
    bytes += size
    end += char.length
  }
  return text.slice(0, end)
}

/**
 * Trim canonical content until the complete rendered result fits `maxOutputBytes`.
 * @param value - canonical result before output-budget fitting.
 * @param maxOutputBytes - inclusive UTF-8 byte budget for the complete rendered result.
 * @returns the canonical result whose rendered text fits the budget.
 * @throws {OfficeWpsError} `OFFICE_WPS_OUTPUT_TOO_LARGE` when the header and truncation notice alone exceed the budget.
 */
export function fitOfficeWpsValue(value: OfficeWpsValue, maxOutputBytes: number): OfficeWpsValue {
  if (Buffer.byteLength(renderText(value), 'utf8') <= maxOutputBytes) return value
  const emptyTruncated = { ...value, content: '', truncated: true }
  const overheadBytes = Buffer.byteLength(renderText(emptyTruncated), 'utf8')
  if (overheadBytes > maxOutputBytes) {
    throw new OfficeWpsError(
      `the configured maxOutputBytes (${maxOutputBytes}) is too small for the result header; raise maxOutputBytes or shorten the path`,
      'OFFICE_WPS_OUTPUT_TOO_LARGE',
    )
  }
  const contentBudget = maxOutputBytes - overheadBytes - 2
  const content = contentBudget > 0 ? truncateUtf8(value.content, contentBudget) : ''
  return { ...value, content, truncated: true }
}
