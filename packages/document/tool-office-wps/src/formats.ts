/** Document families and extensions accepted by the WPS Office reader. @module @deepseek-ai/dsh-tool-office-wps/src/formats */

/** Document families extractable through WPS Office RPC. */
export const OFFICE_WPS_FAMILIES = ['word', 'spreadsheet', 'presentation'] as const

/** One WPS Office document family. */
export type OfficeWpsFamily = typeof OFFICE_WPS_FAMILIES[number]

const OFFICE_WPS_EXTENSIONS: Readonly<Record<string, OfficeWpsFamily>> = {
  '.doc': 'word',
  '.docx': 'word',
  '.wps': 'word',
  '.xls': 'spreadsheet',
  '.xlsx': 'spreadsheet',
  '.et': 'spreadsheet',
  '.ppt': 'presentation',
  '.pptx': 'presentation',
  '.dps': 'presentation',
}

/** Parsed document family and lowercase extension of an accepted input path. */
export interface OfficeWpsFormat {
  /** Family selecting the WPS component and extractor. */
  readonly family: OfficeWpsFamily
  /** Lowercase extension with its leading dot, preserving the input type for the temporary copy. */
  readonly extension: string
}

/**
 * Identify the WPS Office family from one input path's extension.
 * @param path - model-supplied path or displayed path.
 * @returns the family and extension when the basename has a supported suffix, otherwise undefined.
 */
export function officeWpsFormatOf(path: string): OfficeWpsFormat | undefined {
  const base = path.slice(Math.max(path.lastIndexOf('/'), path.lastIndexOf('\\')) + 1)
  const dot = base.lastIndexOf('.')
  if (dot <= 0) return undefined
  const extension = base.slice(dot).toLowerCase()
  const family = OFFICE_WPS_EXTENSIONS[extension]
  return family === undefined ? undefined : { family, extension }
}
