/** Helper process lifecycle, protocol parsing, failure classification, deadlines, and cancellation. */
import { dirname } from 'node:path'
import { Context } from '@deepseek-ai/cordis'
import { SubprocessExecutableNotFoundError } from '@deepseek-ai/dsh-subprocess'
import { describe, expect, it, onTestFinished, vi } from 'vitest'
import { OfficeWpsError } from '../src/error.ts'
import { readWithWps, type WpsReadRequest } from '../src/runner.ts'
import { FakeSubprocess } from './fake-subprocess.ts'

const bytes = Uint8Array.from([0x50, 0x4b, 0x03, 0x04])
const success = (content: string, truncated = false): string =>
  `DSH_WPS_RESULT:${JSON.stringify({ ok: true, content, truncated })}\n`

async function setup(): Promise<{ fake: FakeSubprocess; ctx: Context }> {
  const ctx = new Context()
  onTestFinished(() => ctx.fiber.dispose())
  await ctx.plugin(FakeSubprocess)
  return { fake: ctx.subprocess as FakeSubprocess, ctx }
}

function request(overrides: Partial<WpsReadRequest> = {}): WpsReadRequest {
  return {
    pythonPath: 'python3',
    family: 'word',
    extension: '.docx',
    bytes,
    maxOutputBytes: 1024,
    maxSheetRows: 100,
    maxSheetColumns: 20,
    useXvfb: true,
    timeoutMs: 5_000,
    signal: new AbortController().signal,
    ...overrides,
  }
}

describe('readWithWps', () => {
  it('runs the bundled helper with argv only, sends document bytes on stdin, and parses diagnostics before the result', async () => {
    const { fake } = await setup()
    fake.respond = (process, input) => {
      expect(input).toEqual(Buffer.from(bytes))
      process.reply({ stdout: `WPS noise\n${success('Hello, 世界')}`, stderr: 'debug\n' })
    }

    await expect(readWithWps(fake, request({ pythonPath: '/opt/py/bin/python3', family: 'spreadsheet', extension: '.xlsx' })))
      .resolves.toEqual({ content: 'Hello, 世界', truncated: false })

    expect(fake.lookups).toEqual([{ command: '/opt/py/bin/python3' }])
    const process = fake.processes[0]!
    expect(process.spec.argv).toEqual([
      '/fake/bin/python3', expect.stringMatching(/tool-office-wps[\\/]src[\\/]pywpsrpc_reader\.py$/),
      '--family', 'spreadsheet', '--extension', '.xlsx',
      '--max-bytes', '1024', '--max-rows', '100', '--max-columns', '20',
    ])
    expect(process.spec.cwd).toBe(dirname('/fake/bin/python3'))
    expect(process.spec.graceMs).toBe(2_000)
    expect(process.spec.stdio).toMatchObject({
      stdin: 'pipe',
      stdout: { maxBytes: 1024 * 6 + 65_536 },
      stderr: { maxBytes: 8_192 },
    })
    expect(process.spec.signal).toBeInstanceOf(AbortSignal)
    expect(process.terminated).toBe(true)
  })

  it('returns helper truncation flags', async () => {
    const { fake } = await setup()
    fake.respond = (process) => { process.reply({ stdout: success('', true) }) }
    await expect(readWithWps(fake, request())).resolves.toEqual({ content: '', truncated: true })
  })

  it('passes --no-xvfb only when the caller disables the virtual display', async () => {
    const { fake } = await setup()
    await readWithWps(fake, request({ useXvfb: false }))
    expect(fake.processes[0]?.spec.argv).toContain('--no-xvfb')
    await readWithWps(fake, request())
    expect(fake.processes[1]?.spec.argv).not.toContain('--no-xvfb')
  })

  it.each([
    ['dependency-missing', 'OFFICE_WPS_UNAVAILABLE', 'cannot import pywpsrpc'],
    ['wps-unavailable', 'OFFICE_WPS_UNAVAILABLE', 'WPS Office RPC is unavailable'],
    ['invalid-document', 'OFFICE_WPS_INVALID_DOCUMENT', 'could not read the document'],
    ['failed', 'OFFICE_WPS_FAILED', 'WPS Office reader failed'],
  ] as const)('maps helper failure %s to %s', async (helperCode, errorCode, message) => {
    const { fake } = await setup()
    fake.respond = (process) => {
      process.reply({
        stdout: `DSH_WPS_RESULT:${JSON.stringify({ ok: false, error: { code: helperCode, message: 'detail text' } })}\n`,
        outcome: { exitCode: 1, signal: null },
      })
    }
    const failure = await readWithWps(fake, request({ pythonPath: 'custom-python' })).catch((error: unknown) => error)
    expect(failure).toBeInstanceOf(OfficeWpsError)
    expect(failure).toMatchObject({ name: 'OfficeWpsError', code: errorCode, message: expect.stringContaining(message) as string })
    if (helperCode === 'dependency-missing') expect((failure as OfficeWpsError).message).toContain('custom-python')
  })

  it.each([
    ['without stderr', { exitCode: 0, signal: null }, '', 'exited with 0 before returning a result'],
    ['with stderr', { exitCode: 1, signal: null }, 'boom\n', 'exited with 1 before returning a result: boom'],
    ['by signal', { exitCode: null, signal: 'SIGKILL' as const }, '', 'exited with SIGKILL before returning a result'],
    ['with unknown status', { exitCode: null, signal: null }, '', 'exited with unknown status before returning a result'],
  ] as const)('reports a process without a result line %s', async (_name, outcome, stderr, expected) => {
    const { fake } = await setup()
    fake.respond = (process) => { process.reply({ stdout: 'WPS output only\n', stderr, outcome }) }
    const failure = await readWithWps(fake, request()).catch((error: unknown) => error)
    expect(failure).toBeInstanceOf(OfficeWpsError)
    expect(failure).toMatchObject({
      name: 'OfficeWpsError',
      code: outcome.exitCode === 0 ? 'OFFICE_WPS_INVALID_OUTPUT' : 'OFFICE_WPS_FAILED',
      message: expect.stringContaining(expected) as string,
    })
  })

  it('rejects malformed JSON after the result marker', async () => {
    const { fake } = await setup()
    fake.respond = (process) => { process.reply({ stdout: 'DSH_WPS_RESULT:{not-json' }) }
    const failure = await readWithWps(fake, request()).catch((error: unknown) => error)
    expect(failure).toBeInstanceOf(OfficeWpsError)
    expect(failure).toMatchObject({
      name: 'OfficeWpsError',
      code: 'OFFICE_WPS_INVALID_OUTPUT',
      message: 'the WPS Office reader returned invalid JSON',
    })
    expect((failure as OfficeWpsError).cause).toBeInstanceOf(SyntaxError)
  })

  it('rejects a result line outside the helper protocol', async () => {
    const { fake } = await setup()
    fake.respond = (process) => { process.reply({ stdout: 'DSH_WPS_RESULT:{"ok":true,"content":1,"truncated":false}\n' }) }
    await expect(readWithWps(fake, request())).rejects.toMatchObject({
      name: 'OfficeWpsError',
      code: 'OFFICE_WPS_INVALID_OUTPUT',
      message: 'the WPS Office reader returned an unexpected result',
    })
  })

  it('classifies a rejected process outcome as a failed process start', async () => {
    const { fake } = await setup()
    const failure = new RangeError('provider refused')
    fake.respond = (process) => { process.reject(failure) }
    await expect(readWithWps(fake, request())).rejects.toMatchObject({
      name: 'OfficeWpsError',
      code: 'OFFICE_WPS_FAILED',
      message: 'the WPS Office reader process could not start',
      cause: failure,
    })
  })

  it('fails as unavailable when the configured Python executable is missing', async () => {
    const { fake } = await setup()
    const missing = new SubprocessExecutableNotFoundError('missing')
    fake.lookup = () => Promise.reject(missing)
    await expect(readWithWps(fake, request({ pythonPath: 'missing-python' }))).rejects.toMatchObject({
      name: 'OfficeWpsError',
      code: 'OFFICE_WPS_UNAVAILABLE',
      message: expect.stringContaining('missing-python') as string,
      cause: missing,
    })
  })

  it('propagates an unexpected executable lookup failure', async () => {
    const { fake } = await setup()
    const failure = new RangeError('lookup unavailable')
    fake.lookup = () => Promise.reject(failure)
    await expect(readWithWps(fake, request())).rejects.toBe(failure)
  })

  it('propagates caller cancellation before lookup, during lookup, and during execution', async () => {
    const { fake } = await setup()
    const preAborted = new AbortController()
    const preReason = new RangeError('already cancelled')
    preAborted.abort(preReason)
    await expect(readWithWps(fake, request({ signal: preAborted.signal }))).rejects.toBe(preReason)
    expect(fake.lookups).toEqual([])

    const lookupController = new AbortController()
    const lookupReason = new RangeError('lookup cancelled')
    fake.lookup = (_command, _env, signal) => new Promise((_resolve, reject) => {
      signal?.addEventListener('abort', () => { reject(lookupReason) }, { once: true })
    })
    const lookupRun = readWithWps(fake, request({ signal: lookupController.signal }))
    lookupController.abort(lookupReason)
    await expect(lookupRun).rejects.toBe(lookupReason)

    fake.lookup = () => Promise.resolve('/fake/bin/python3')
    fake.respond = () => {}
    const runController = new AbortController()
    const runReason = new RangeError('run cancelled')
    const run = readWithWps(fake, request({ signal: runController.signal }))
    await vi.waitFor(() => { expect(fake.processes).toHaveLength(1) })
    runController.abort(runReason)
    await expect(run).rejects.toBe(runReason)
    expect(fake.processes[0]?.terminated).toBe(true)
  })

  it('terminates the helper and reports a timeout at the configured deadline', async () => {
    const { fake } = await setup()
    fake.respond = () => {}
    await expect(readWithWps(fake, request({ timeoutMs: 20 }))).rejects.toMatchObject({
      name: 'OfficeWpsError',
      code: 'OFFICE_WPS_TIMEOUT',
      message: 'WPS Office reader exceeded 20 ms.',
    })
    expect(fake.processes[0]?.terminated).toBe(true)
  })

  it('propagates a synchronous spawn failure', async () => {
    const { fake } = await setup()
    const failure = new RangeError('spawn refused')
    fake.spawnError = failure
    await expect(readWithWps(fake, request())).rejects.toBe(failure)
  })
})
