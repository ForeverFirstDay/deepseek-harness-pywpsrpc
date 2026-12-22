/**
 * Run the bundled Python/WPS Office helper for one document read. The helper receives the document bytes on stdin,
 * opens a private temporary copy read-only through WPS Office RPC (pywpsrpc), and prints one `DSH_WPS_RESULT:` JSON
 * line on stdout. The tool sends argv only, never a shell command or model-supplied path, and terminates and awaits
 * the process before the call settles.
 * @module @deepseek-ai/dsh-tool-office-wps/src/runner
 */

import { dirname } from 'node:path'
import { fileURLToPath } from 'node:url'
import type { Writable } from 'node:stream'
import { z as zod } from 'zod'
import {
  SubprocessExecutableNotFoundError,
  type SubprocessHandle,
  type SubprocessOutcome,
  type SubprocessOutputReader,
  type SubprocessRuntime,
} from '@deepseek-ai/dsh-subprocess'
import { OfficeWpsError, type OfficeWpsErrorCode } from './error.ts'
import type { OfficeWpsFamily } from './formats.ts'

/** Bundled helper path; `src` and the emitted `lib` entry resolve the same package-relative file. */
const HELPER_SCRIPT = fileURLToPath(new URL('../src/pywpsrpc_reader.py', import.meta.url))
const RESULT_MARKER = 'DSH_WPS_RESULT:'
const STDERR_BYTES = 8192
const TERMINATION_GRACE_MS = 2_000
const JSON_ESCAPE_MULTIPLIER = 6
const STDOUT_MARGIN_BYTES = 65_536

const HELPER_FAILURE_CODES = ['dependency-missing', 'wps-unavailable', 'invalid-document', 'failed'] as const
type HelperFailureCode = typeof HELPER_FAILURE_CODES[number]

const helperSuccessSchema = zod.object({
  ok: zod.literal(true),
  content: zod.string(),
  truncated: zod.boolean(),
})

const helperFailureSchema = zod.object({
  ok: zod.literal(false),
  error: zod.object({
    code: zod.enum(HELPER_FAILURE_CODES),
    message: zod.string(),
  }),
})

const helperEnvelopeSchema = zod.union([helperSuccessSchema, helperFailureSchema])
type HelperEnvelope = zod.infer<typeof helperEnvelopeSchema>

const HELPER_FAILURE_ERROR_CODES: Readonly<Record<HelperFailureCode, OfficeWpsErrorCode>> = {
  'dependency-missing': 'OFFICE_WPS_UNAVAILABLE',
  'wps-unavailable': 'OFFICE_WPS_UNAVAILABLE',
  'invalid-document': 'OFFICE_WPS_INVALID_DOCUMENT',
  'failed': 'OFFICE_WPS_FAILED',
}

const HELPER_FAILURE_TEXT: Readonly<Record<HelperFailureCode, (detail: string, pythonPath: string) => string>> = {
  'dependency-missing': (detail, pythonPath) =>
    `Python "${pythonPath}" cannot import pywpsrpc (${detail}). Install WPS Office for Linux and pywpsrpc (pip install pywpsrpc), or configure pythonPath.`,
  'wps-unavailable': detail =>
    `WPS Office RPC is unavailable (${detail}). Check that WPS Office is installed and runs in the current desktop session.`,
  'invalid-document': detail =>
    `WPS Office could not read the document (${detail}). The file may be corrupt or password-protected.`,
  'failed': detail => `WPS Office reader failed: ${detail}.`,
}

/** One document read delegated to the Python helper. */
export interface WpsReadRequest {
  /** Configured Python executable name or absolute path. */
  readonly pythonPath: string
  /** Document family selecting the WPS component and extractor. */
  readonly family: OfficeWpsFamily
  /** Lowercase source extension including the leading dot. */
  readonly extension: string
  /** Complete source document bytes written to the helper's stdin. */
  readonly bytes: Uint8Array
  /** Maximum UTF-8 bytes of extracted content passed to the helper. */
  readonly maxOutputBytes: number
  /** Maximum worksheet rows extracted from each worksheet. */
  readonly maxSheetRows: number
  /** Maximum worksheet columns extracted from each worksheet. */
  readonly maxSheetColumns: number
  /** Whether the helper relaunches under xvfb-run instead of using the current display. */
  readonly useXvfb: boolean
  /** Deadline for Python startup, WPS Office automation, and extraction. */
  readonly timeoutMs: number
  /** Caller cancellation. */
  readonly signal: AbortSignal
}

/** Extracted document text and whether extraction stopped at a limit. */
export interface WpsReadResult {
  /** Extracted document text. */
  readonly content: string
  /** Whether extraction stopped at a configured output or worksheet limit. */
  readonly truncated: boolean
}

/**
 * Locate the configured Python executable, failing as `unavailable` when no executable has that name.
 * @param subprocess - configured subprocess provider.
 * @param request - read request naming the executable and cancellation signal.
 * @returns the canonical executable path.
 * @throws {OfficeWpsError} `OFFICE_WPS_UNAVAILABLE` when the executable is absent; other lookup failures propagate.
 */
async function resolvePython(subprocess: SubprocessRuntime, request: WpsReadRequest): Promise<string> {
  try {
    return await subprocess.resolveExecutable(request.pythonPath, undefined, request.signal)
  } catch (cause) {
    request.signal.throwIfAborted()
    if (cause instanceof SubprocessExecutableNotFoundError) {
      throw new OfficeWpsError(
        `Python executable "${request.pythonPath}" was not found. Install WPS Office for Linux and pywpsrpc, or configure pythonPath.`,
        'OFFICE_WPS_UNAVAILABLE', { cause },
      )
    }
    throw cause
  }
}

/**
 * Write the document bytes to stdin and close it. A stream error, such as EPIPE after the helper exits early, ends
 * the write; the helper's result or exit status reports the outcome.
 * @param stdin - writable pipe to the helper process.
 * @param bytes - complete document bytes.
 * @returns settlement of the write attempt.
 */
function feed(stdin: Writable, bytes: Uint8Array): Promise<void> {
  return new Promise((resolve) => {
    const done = (): void => { resolve() }
    stdin.once('error', done)
    stdin.once('close', done)
    stdin.end(bytes, done)
  })
}

/**
 * Parse the helper's result line when stdout carries one.
 * @param stdout - collected helper stdout, possibly preceded by WPS diagnostic output.
 * @returns the validated envelope, or undefined when no result marker appears.
 * @throws {OfficeWpsError} `OFFICE_WPS_INVALID_OUTPUT` for malformed JSON or fields outside the helper protocol.
 */
function parseEnvelope(stdout: string): HelperEnvelope | undefined {
  const marker = stdout.lastIndexOf(RESULT_MARKER)
  if (marker < 0) return undefined
  const json = stdout.slice(marker + RESULT_MARKER.length).split('\n', 1).join('').trim()
  let value: unknown
  try {
    value = JSON.parse(json)
  } catch (cause) {
    throw new OfficeWpsError('the WPS Office reader returned invalid JSON', 'OFFICE_WPS_INVALID_OUTPUT', { cause })
  }
  const parsed = helperEnvelopeSchema.safeParse(value)
  if (!parsed.success) {
    throw new OfficeWpsError('the WPS Office reader returned an unexpected result', 'OFFICE_WPS_INVALID_OUTPUT', { cause: parsed.error })
  }
  return parsed.data
}

/**
 * Convert one closed helper process into a result or a classified failure.
 * @param outcome - direct process exit facts.
 * @param handle - closed process handle carrying the collected output.
 * @param pythonPath - configured Python executable for dependency diagnostics.
 * @returns extracted content and the truncation flag.
 * @throws {OfficeWpsError} a classified helper, process, or output failure.
 */
function interpret(outcome: SubprocessOutcome, handle: SubprocessHandle, pythonPath: string): WpsReadResult {
  const stdout = (handle.collected.stdout as SubprocessOutputReader).readFrom(0).text
  const stderr = (handle.collected.stderr as SubprocessOutputReader).readFrom(0).text.trim()
  const envelope = parseEnvelope(stdout)
  if (envelope === undefined) {
    const status = outcome.exitCode ?? outcome.signal ?? 'unknown status'
    const detail = stderr === '' ? '' : `: ${stderr}`
    throw new OfficeWpsError(
      `the WPS Office reader exited with ${status} before returning a result${detail}`,
      outcome.exitCode === 0 ? 'OFFICE_WPS_INVALID_OUTPUT' : 'OFFICE_WPS_FAILED',
    )
  }
  if (envelope.ok) return { content: envelope.content, truncated: envelope.truncated }
  throw new OfficeWpsError(
    HELPER_FAILURE_TEXT[envelope.error.code](envelope.error.message, pythonPath),
    HELPER_FAILURE_ERROR_CODES[envelope.error.code],
  )
}

/**
 * Run the WPS Office helper under one deadline and caller cancellation.
 * @param subprocess - configured subprocess provider.
 * @param request - document bytes, extraction limits, deadline, and cancellation signal.
 * @returns extracted content and whether extraction stopped at a configured limit.
 * @throws {OfficeWpsError} `OFFICE_WPS_UNAVAILABLE`, `OFFICE_WPS_INVALID_DOCUMENT`, `OFFICE_WPS_INVALID_OUTPUT`,
 *   `OFFICE_WPS_TIMEOUT`, or `OFFICE_WPS_FAILED` with the process or helper returned as `cause` when available;
 *   caller cancellation throws the signal reason.
 */
export async function readWithWps(subprocess: SubprocessRuntime, request: WpsReadRequest): Promise<WpsReadResult> {
  request.signal.throwIfAborted()
  const executable = await resolvePython(subprocess, request)
  const deadline = new AbortController()
  const timeoutError = new OfficeWpsError(`WPS Office reader exceeded ${request.timeoutMs} ms.`, 'OFFICE_WPS_TIMEOUT')
  const timer = setTimeout(() => { deadline.abort(timeoutError) }, request.timeoutMs)
  let handle: SubprocessHandle | undefined
  let feeding: Promise<void> | undefined
  try {
    const argv = [
      executable, HELPER_SCRIPT,
      '--family', request.family,
      '--extension', request.extension,
      '--max-bytes', String(request.maxOutputBytes),
      '--max-rows', String(request.maxSheetRows),
      '--max-columns', String(request.maxSheetColumns),
    ]
    if (!request.useXvfb) argv.push('--no-xvfb')
    handle = subprocess.spawn({
      argv,
      cwd: dirname(executable),
      stdio: {
        stdin: 'pipe',
        stdout: { maxBytes: request.maxOutputBytes * JSON_ESCAPE_MULTIPLIER + STDOUT_MARGIN_BYTES },
        stderr: { maxBytes: STDERR_BYTES },
      },
      graceMs: TERMINATION_GRACE_MS,
      signal: AbortSignal.any([request.signal, deadline.signal]),
    })
    feeding = feed(handle.stdin as Writable, request.bytes)
    const settled = await handle.done.then(
      (outcome): { outcome: SubprocessOutcome } => ({ outcome }),
      (error: unknown): { error: unknown } => ({ error }),
    )
    request.signal.throwIfAborted()
    if (deadline.signal.aborted) throw timeoutError
    if ('error' in settled) {
      throw new OfficeWpsError('the WPS Office reader process could not start', 'OFFICE_WPS_FAILED', { cause: settled.error })
    }
    return interpret(settled.outcome, handle, request.pythonPath)
  } finally {
    clearTimeout(timer)
    if (handle !== undefined) {
      handle.terminate()
      await handle.waitForExit()
      ;(handle.stdin as Writable).destroy()
      await feeding
    }
  }
}
