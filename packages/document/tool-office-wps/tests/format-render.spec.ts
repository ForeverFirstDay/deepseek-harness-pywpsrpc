/** Format recognition, model-facing rendering, and complete-result output bounds. */
import { describe, expect, it } from 'vitest'
import { OfficeWpsError } from '../src/error.ts'
import { officeWpsFormatOf } from '../src/formats.ts'
import { fitOfficeWpsValue, renderOfficeWpsText, type OfficeWpsValue } from '../src/render.ts'

const header = 'Read Word document: /docs/report.docx'
const notice = '[Content truncated at a configured extraction limit.]'

function value(overrides: Partial<OfficeWpsValue> = {}): OfficeWpsValue {
  return { path: '/docs/report.docx', format: 'word', content: 'Body', truncated: false, ...overrides }
}

describe('officeWpsFormatOf', () => {
  it.each([
    ['/docs/report.DOCX', 'word', '.docx'],
    ['report.doc', 'word', '.doc'],
    ['C:\\docs\\letter.WPS', 'word', '.wps'],
    ['/docs/book.xlsx', 'spreadsheet', '.xlsx'],
    ['book.XLS', 'spreadsheet', '.xls'],
    ['book.et', 'spreadsheet', '.et'],
    ['/docs/deck.pptx', 'presentation', '.pptx'],
    ['deck.ppt', 'presentation', '.ppt'],
    ['deck.dps', 'presentation', '.dps'],
  ])('recognizes %s as %s %s', (path, family, extension) => {
    expect(officeWpsFormatOf(path)).toEqual({ family, extension })
  })

  it.each(['README', '.docx', '/docs/file', '/docs.with.dot/file', '/docs/file.pdf'])('rejects %s', (path) => {
    expect(officeWpsFormatOf(path)).toBeUndefined()
  })
})

describe('renderOfficeWpsText', () => {
  it('renders a header and extracted content', () => {
    expect(renderOfficeWpsText(value())).toBe(`${header}\n\nBody`)
    expect(renderOfficeWpsText(value({ format: 'spreadsheet', path: '/docs/book.xlsx', content: 'cell' })))
      .toBe('Read Excel document: /docs/book.xlsx\n\ncell')
    expect(renderOfficeWpsText(value({ format: 'presentation', path: '/docs/deck.pptx', content: 'slide' })))
      .toBe('Read PowerPoint document: /docs/deck.pptx\n\nslide')
  })

  it('renders the empty notice only when extraction was complete', () => {
    expect(renderOfficeWpsText(value({ content: '' }))).toBe(`${header}\n\n(No text content.)`)
    expect(renderOfficeWpsText(value({ content: '', truncated: true }))).toBe(`${header}\n\n${notice}`)
    expect(renderOfficeWpsText(value({ content: 'Body', truncated: true }))).toBe(`${header}\n\nBody\n\n${notice}`)
  })
})

describe('fitOfficeWpsValue', () => {
  it('returns the value unchanged when it already fits', () => {
    const input = value()
    expect(fitOfficeWpsValue(input, Buffer.byteLength(renderOfficeWpsText(input), 'utf8'))).toBe(input)
  })

  it('truncates content at a UTF-8 character boundary to fit the complete rendered result', () => {
    const overhead = Buffer.byteLength(`${header}\n\n${notice}`, 'utf8')
    const fitted = fitOfficeWpsValue(value({ content: `a汉汉${'x'.repeat(100)}` }), overhead + 6)
    expect(fitted).toEqual({ ...value(), content: 'a汉', truncated: true })
    expect(Buffer.byteLength(renderOfficeWpsText(fitted), 'utf8')).toBeLessThanOrEqual(overhead + 6)
  })

  it('drops the content when only the header and truncation notice fit', () => {
    const overhead = Buffer.byteLength(`${header}\n\n${notice}`, 'utf8')
    const fitted = fitOfficeWpsValue(value({ content: 'x'.repeat(100) }), overhead + 2)
    expect(fitted).toEqual({ ...value(), content: '', truncated: true })
    expect(renderOfficeWpsText(fitted)).toBe(`${header}\n\n${notice}`)
  })

  it('trims an already-truncated value whose content exceeds the remaining budget', () => {
    const overhead = Buffer.byteLength(`${header}\n\n${notice}`, 'utf8')
    const fitted = fitOfficeWpsValue(value({ content: 'abcdef', truncated: true }), overhead + 5)
    expect(fitted).toEqual({ ...value(), content: 'abc', truncated: true })
  })

  it('rejects a budget too small for the header and truncation notice', () => {
    const overhead = Buffer.byteLength(`${header}\n\n${notice}`, 'utf8')
    expect(() => fitOfficeWpsValue(value({ content: 'x'.repeat(100) }), overhead - 1)).toThrow(OfficeWpsError)
    try {
      fitOfficeWpsValue(value({ content: 'x'.repeat(100) }), overhead - 1)
    } catch (error) {
      expect(error).toMatchObject({ name: 'OfficeWpsError', code: 'OFFICE_WPS_OUTPUT_TOO_LARGE' })
    }
  })
})
