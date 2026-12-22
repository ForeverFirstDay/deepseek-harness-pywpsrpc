/** `office_read` registration, argument and filesystem refusals, process wiring, and model-visible results. */
import { Context } from '@deepseek-ai/cordis'
import { brandString } from '@deepseek-ai/dsh-brand'
import { createUnpublishedSession, MemorySessionDataService, provideWorkingDirectoryFixture } from '@deepseek-ai/dsh-agent-loop-testkit'
import { FsError } from '@deepseek-ai/dsh-fs'
import LocalFileSystem from '@deepseek-ai/dsh-fs-local'
import type { ToolCallId } from '@deepseek-ai/dsh-llm'
import { SESSION_FORMAT_VERSION, type SessionHeader, type SessionId } from '@deepseek-ai/dsh-session'
import SessionProjectionRegistry from '@deepseek-ai/dsh-session-projection'
import SystemPrompt from '@deepseek-ai/dsh-system-prompt'
import * as NativeToolRegistry from '@deepseek-ai/dsh-tool-registry-native'
import { executeToolFixture } from '@deepseek-ai/dsh-tool-testkit'
import ToolRuntime from '@deepseek-ai/dsh-tools'
import { afterEach, beforeEach, describe, expect, it, onTestFinished, vi } from 'vitest'
import { mkdir, mkdtemp, realpath, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import * as ToolOfficeWps from '../src/index.ts'
import { FakeSubprocess } from './fake-subprocess.ts'

const bytes = Uint8Array.from([0x50, 0x4b, 0x03, 0x04])
const successOutput = (content: string, truncated = false): string =>
  `DSH_WPS_RESULT:${JSON.stringify({ ok: true, content, truncated })}\n`

let dir: string
let calls = 0
let sessions = 0

beforeEach(async () => {
  dir = await realpath(await mkdtemp(join(tmpdir(), 'dsh-tool-office-wps-')))
  await writeFile(join(dir, 'report.docx'), bytes)
  await writeFile(join(dir, 'book.xlsx'), bytes)
  await mkdir(join(dir, 'folder.docx'))
})

afterEach(async () => {
  await rm(dir, { recursive: true, force: true })
})

interface SetupOptions {
  config?: Partial<ToolOfficeWps.Config>
  subprocess?: boolean
}

async function setup(options: SetupOptions = {}) {
  const ctx = new Context()
  onTestFinished(async () => { await ctx.fiber.dispose() })
  provideWorkingDirectoryFixture(ctx, dir)
  await ctx.plugin(MemorySessionDataService)
  await ctx.plugin(SessionProjectionRegistry)
  await ctx.plugin(SystemPrompt)
  await ctx.plugin(ToolRuntime)
  await ctx.plugin(NativeToolRegistry)
  await ctx.plugin(LocalFileSystem, { cwd: dir })
  if (options.subprocess !== false) await ctx.plugin(FakeSubprocess)
  const fake = ctx.get('subprocess') as FakeSubprocess | undefined
  if (fake !== undefined) fake.respond = (process) => { process.reply({ stdout: successOutput('Hello') }) }
  const fiber = await ctx.plugin(ToolOfficeWps, options.config ?? {})
  return { ctx, fake, fiber }
}

async function agentOn(ctx: Context): Promise<object> {
  const id = brandString<SessionId>(`wps-session-${++sessions}`)
  const header: SessionHeader = { version: SESSION_FORMAT_VERSION, id, createdAt: 0, cwd: dir, isSeeded: false }
  const session = await createUnpublishedSession(ctx, { id, seed: [], header })
  return { options: {}, session }
}

async function officeRead(
  ctx: Context, args: Record<string, unknown>, options: { agent?: object | null; signal?: AbortSignal } = {},
): Promise<Awaited<ReturnType<typeof executeToolFixture>>> {
  const agent = options.agent === undefined ? await agentOn(ctx) : options.agent
  return executeToolFixture(ctx, {
    signal: options.signal ?? new AbortController().signal,
    callId: brandString<ToolCallId>(`wps-call-${++calls}`),
    name: 'office_read',
    arguments: args,
    ...agent === null ? {} : { agent: agent as never },
  })
}

function text(result: { content: readonly { type: string; text?: string }[] }): string {
  return result.content.filter(block => block.type === 'text').map(block => block.text).join('\n')
}

function errorInfo(result: Awaited<ReturnType<typeof officeRead>>): { name: string; code: string } | undefined {
  if (!result.isError || result.error.info === undefined) return undefined
  const { name, code } = result.error.info
  return { name, code }
}

describe('office_read tool', () => {
  it('declares its model-facing schema, presentation, exclusivity, and disposal', async () => {
    const { ctx, fiber } = await setup()
    const definition = ctx.tools.get('office_read')!
    expect(ctx.tools.getAll().map(tool => tool.name)).toEqual(['office_read'])
    expect(definition.description).toBe(
      'Read the text content of a Word, Excel, or PowerPoint document through WPS Office without modifying it.',
    )
    expect(definition.parameters).toMatchObject({
      type: 'object',
      required: ['path'],
      properties: { path: { type: 'string', description: expect.stringContaining('.docx') as string } },
    })
    expect(definition.output.schema).toMatchObject({
      type: 'object',
      additionalProperties: false,
      properties: {
        path: { type: 'string' },
        format: { type: 'string', enum: ['word', 'spreadsheet', 'presentation'] },
        content: { type: 'string' },
        truncated: { type: 'boolean' },
      },
      required: ['path', 'format', 'content', 'truncated'],
    })
    expect(definition.presentCall?.({ path: 'report.docx' })).toEqual({
      card: 'generic', title: 'Read report.docx', kind: 'read', locations: [{ path: 'report.docx' }],
    })
    expect(definition.isConcurrencySafe?.({ path: 'report.docx' })).toBe(false)
    await fiber.dispose()
    expect(ctx.tools.getAll()).toEqual([])
  })

  it('rejects an empty path and unsupported extensions before reading files or spawning a process', async () => {
    const { ctx, fake } = await setup()
    const empty = await officeRead(ctx, { path: '   ' })
    expect(errorInfo(empty)).toEqual({ name: 'ToolArgsError', code: 'INVALID_ARGS' })
    expect(empty.error?.message).toContain('invalid arguments: path must be a non-empty string')
    const unsupported = await officeRead(ctx, { path: 'notes.pdf' })
    expect(errorInfo(unsupported)).toEqual({ name: 'ToolArgsError', code: 'INVALID_ARGS' })
    expect(unsupported.error?.message).toContain('supported Office document extension')
    expect(fake?.processes).toEqual([])
  })

  it('requires a calling Agent and a subprocess service', async () => {
    const { ctx } = await setup()
    const agentless = await officeRead(ctx, { path: 'report.docx' }, { agent: null })
    expect(errorInfo(agentless)).toEqual({ name: 'ToolContextUnavailableError', code: 'TOOL_CONTEXT_UNAVAILABLE' })
    expect(agentless.error?.message).toContain('office_read runs only in an Agent step')

    const withoutService = await setup({ subprocess: false })
    const unavailable = await officeRead(withoutService.ctx, { path: 'report.docx' })
    expect(errorInfo(unavailable)).toEqual({ name: 'OfficeWpsError', code: 'OFFICE_WPS_UNAVAILABLE' })
    expect(unavailable.error?.message).toContain('cannot read "report.docx": WPS Office reading requires the subprocess service.')
  })

  it('reports filesystem refusals and maps the input byte limit', async () => {
    const { ctx, fake } = await setup()
    const missing = await officeRead(ctx, { path: 'missing.docx' })
    expect(errorInfo(missing)).toEqual({ name: 'FsError', code: 'FS_NOT_FOUND' })
    expect(missing.error?.message).toBe(`cannot read "${join(dir, 'missing.docx')}": not found`)

    const directory = await officeRead(ctx, { path: 'folder.docx' })
    expect(errorInfo(directory)).toEqual({ name: 'FsError', code: 'FS_NOT_REGULAR_FILE' })
    expect(directory.error?.message).toBe(`cannot read "${join(dir, 'folder.docx')}": not a regular file`)

    const limited = await setup({ config: { maxInputBytes: 1 } })
    const tooLarge = await officeRead(limited.ctx, { path: 'report.docx' })
    expect(errorInfo(tooLarge)).toEqual({ name: 'OfficeWpsError', code: 'OFFICE_WPS_INPUT_TOO_LARGE' })
    expect(tooLarge.error?.message).toContain('exceeds the 1-byte input limit')

    const ioFailure = new FsError('disk unavailable', 'FS_IO_ERROR')
    vi.spyOn(ctx.fs, 'readBytes').mockRejectedValueOnce(ioFailure)
    const propagated = await officeRead(ctx, { path: 'report.docx' })
    expect(errorInfo(propagated)).toEqual({ name: 'FsError', code: 'FS_IO_ERROR' })
    expect(propagated.error?.message).toBe('disk unavailable')

    const rawFailure = new RangeError('read exploded')
    vi.spyOn(ctx.fs, 'readBytes').mockRejectedValueOnce(rawFailure)
    const raw = await officeRead(ctx, { path: 'report.docx' })
    expect(errorInfo(raw)).toBeUndefined()
    expect(raw.error?.message).toBe('read exploded')
    expect(fake?.processes).toEqual([])
  })

  it('resolves a relative path, runs the helper, returns the canonical value, and renders the result', async () => {
    const { ctx, fake } = await setup()
    fake!.respond = (process, input) => {
      expect(input).toEqual(Buffer.from(bytes))
      process.reply({ stdout: successOutput('Hello, 世界') })
    }
    const result = await officeRead(ctx, { path: 'report.docx' })
    expect(result.isError).toBe(false)
    expect(result.value).toEqual({
      path: join(dir, 'report.docx'),
      format: 'word',
      content: 'Hello, 世界',
      truncated: false,
    })
    expect(result.meta).toEqual({ path: join(dir, 'report.docx'), format: 'word' })
    expect(text(result)).toBe(`Read Word document: ${join(dir, 'report.docx')}\n\nHello, 世界`)
    const process = fake!.processes[0]!
    expect(process.spec.argv).toEqual([
      '/fake/bin/python3', expect.stringMatching(/tool-office-wps[\\/]src[\\/]pywpsrpc_reader\.py$/),
      '--family', 'word', '--extension', '.docx',
      '--max-bytes', '102400', '--max-rows', '1000', '--max-columns', '100',
    ])
  })

  it('passes spreadsheet family and extension from the path to the helper', async () => {
    const { ctx, fake } = await setup()
    fake!.respond = (process) => { process.reply({ stdout: successOutput('=== Sheet: S1 ===\nA\tB') }) }
    const result = await officeRead(ctx, { path: 'book.xlsx' })
    expect(result.value).toMatchObject({ format: 'spreadsheet', content: '=== Sheet: S1 ===\nA\tB' })
    expect(fake!.processes[0]?.spec.argv).toContain('spreadsheet')
    expect(fake!.processes[0]?.spec.argv).toContain('.xlsx')
  })

  it('trims content to the configured output budget and reports truncation', async () => {
    const maxOutputBytes = 180
    const { ctx, fake } = await setup({ config: { maxOutputBytes } })
    fake!.respond = (process) => { process.reply({ stdout: successOutput('x'.repeat(200)) }) }
    const result = await officeRead(ctx, { path: 'report.docx' })
    expect(result.isError).toBe(false)
    expect(result.value).toMatchObject({ format: 'word', truncated: true })
    expect((result.value as { content: string }).content.length).toBeLessThan(200)
    expect(text(result).endsWith('[Content truncated at a configured extraction limit.]')).toBe(true)
    expect(Buffer.byteLength(text(result), 'utf8')).toBeLessThanOrEqual(maxOutputBytes)
  })

  it('wraps helper failures with the path and preserves cancellation', async () => {
    const { ctx, fake } = await setup()
    fake!.respond = (process) => {
      process.reply({
        stdout: `DSH_WPS_RESULT:${JSON.stringify({ ok: false, error: { code: 'invalid-document', message: 'bad file' } })}\n`,
        outcome: { exitCode: 1, signal: null },
      })
    }
    const result = await officeRead(ctx, { path: 'report.docx' })
    expect(errorInfo(result)).toEqual({ name: 'OfficeWpsError', code: 'OFFICE_WPS_INVALID_DOCUMENT' })
    expect(result.error?.message).toBe(
      `cannot read "${join(dir, 'report.docx')}": WPS Office could not read the document (bad file). The file may be corrupt or password-protected.`,
    )
    expect(result.isError).toBe(true)
    expect(result.error?.info?.reason).toBeUndefined()

    const tooSmall = await setup({ config: { maxOutputBytes: 1 } })
    tooSmall.fake!.respond = (process) => { process.reply({ stdout: successOutput('content') }) }
    const outputLimited = await officeRead(tooSmall.ctx, { path: 'report.docx' })
    expect(errorInfo(outputLimited)).toEqual({ name: 'OfficeWpsError', code: 'OFFICE_WPS_OUTPUT_TOO_LARGE' })
    expect(outputLimited.error?.message).toContain('cannot read')
    expect(outputLimited.error?.message).toContain('too small for the result header')

    const unexpected = new RangeError('lookup failed')
    fake!.lookup = () => Promise.reject(unexpected)
    const propagated = await officeRead(ctx, { path: 'report.docx' })
    expect(errorInfo(propagated)).toBeUndefined()
    expect(propagated.error?.message).toBe('lookup failed')
  })
})
