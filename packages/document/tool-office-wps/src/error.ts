/** Typed failures of the WPS Office reader tool. @module @deepseek-ai/dsh-tool-office-wps/src/error */

import { HarnessError } from '@deepseek-ai/dsh-error'

/**
 * Every failure this package classifies itself:
 *
 * - `OFFICE_WPS_UNAVAILABLE`: the subprocess service, Python process, pywpsrpc, or WPS Office RPC is unavailable.
 * - `OFFICE_WPS_INPUT_TOO_LARGE`: the source exceeds the configured input byte limit.
 * - `OFFICE_WPS_OUTPUT_TOO_LARGE`: the configured output limit cannot hold the result header.
 * - `OFFICE_WPS_INVALID_DOCUMENT`: WPS Office could not open the document.
 * - `OFFICE_WPS_INVALID_OUTPUT`: the helper process returned no readable result.
 * - `OFFICE_WPS_TIMEOUT`: extraction exceeded the configured deadline.
 * - `OFFICE_WPS_FAILED`: the helper process failed without a more specific class.
 */
export const OFFICE_WPS_ERROR_CODES = [
  'OFFICE_WPS_UNAVAILABLE',
  'OFFICE_WPS_INPUT_TOO_LARGE',
  'OFFICE_WPS_OUTPUT_TOO_LARGE',
  'OFFICE_WPS_INVALID_DOCUMENT',
  'OFFICE_WPS_INVALID_OUTPUT',
  'OFFICE_WPS_TIMEOUT',
  'OFFICE_WPS_FAILED',
] as const

/** Stable failure code of one WPS Office reader tool failure. */
export type OfficeWpsErrorCode = typeof OFFICE_WPS_ERROR_CODES[number]

/** Typed WPS Office reader failure; `code` is one of {@link OFFICE_WPS_ERROR_CODES}. */
export class OfficeWpsError extends HarnessError {
  override readonly code: OfficeWpsErrorCode

  /**
   * @param message - model-facing failure naming the operation, the path when known, and the safe next step.
   * @param code - stable failure code.
   * @param options - standard `cause` chaining.
   */
  constructor(message: string, code: OfficeWpsErrorCode, options?: ErrorOptions) {
    super(message, code, options)
    this.name = 'OfficeWpsError'
    this.code = code
  }
}
