/**
 * Model-facing `office_read` tool that extracts Word, Excel, and PowerPoint text through WPS Office RPC (pywpsrpc).
 * The tool reads source bytes through `ctx.fs`, sends them to the bundled Python helper over stdin, and returns a
 * bounded result. The optional plugin is not mounted by shipped bundles.
 * @module @deepseek-ai/dsh-tool-office-wps
 */

import type { Context } from '@deepseek-ai/cordis'
import z from '@deepseek-ai/schemastery'
import { FsError } from '@deepseek-ai/dsh-fs'
import type { SubprocessRuntime } from '@deepseek-ai/dsh-subprocess'
import { defineTool, ToolArgsError, ToolContextUnavailableError } from '@deepseek-ai/dsh-tools'
import type {} from '@deepseek-ai/dsh-working-directory'
import { OfficeWpsError } from './error.ts'
import { OFFICE_WPS_FAMILIES, officeWpsFormatOf } from './formats.ts'
import { fitOfficeWpsValue, renderOfficeWpsText } from './render.ts'
import { readWithWps } from './runner.ts'

/** Cordis plugin name used by Loader diagnostics. */
export const name = 'tool-office-wps'

/** Required services; the subprocess provider is read at each call and its absence fails the call as unavailable. */
export const inject = ['tools', 'fs', 'workingDirectory']

/** WPS Office helper, input, and output bounds. */
export interface Config {
  /** Python executable name or absolute path that can import pywpsrpc. */
  pythonPath: string
  /** Deadline in milliseconds for one extraction, including Python startup and WPS Office automation. */
  timeoutMs: number
  /** Maximum source document size in bytes read through the filesystem service. */
  maxInputBytes: number
  /** Maximum UTF-8 bytes in the complete rendered tool result. */
  maxOutputBytes: number
  /** Maximum worksheet rows extracted from each worksheet. */
  maxSheetRows: number
  /** Maximum worksheet columns extracted from each worksheet. */
  maxSheetColumns: number
  /** Whether the helper relaunches under xvfb-run instead of using the current display. */
  useXvfb: boolean
}

/** Validated helper, input, and output bounds. */
export const Config: z<Partial<Config>, Config> = z.object({
  pythonPath: z.string().min(1).default('python3'),
  timeoutMs: z.natural().min(1).max(2_147_483_647).default(120_000),
  maxInputBytes: z.natural().min(1).max(Number.MAX_SAFE_INTEGER).default(50 * 1024 * 1024),
  maxOutputBytes: z.natural().min(1).max(Number.MAX_SAFE_INTEGER).default(100 * 1024),
  maxSheetRows: z.natural().min(1).max(1_048_576).default(1000),
  maxSheetColumns: z.natural().min(1).max(16_384).default(100),
  useXvfb: z.boolean().default(true),
})

/**
 * Register `office_read` and its file presentation on `ctx.tools`.
 * @param ctx - registration scope; disposing it removes the tool.
 * @param config - validated helper, input, and output bounds.
 */
export function apply(ctx: Context, config: Config): void {
  ctx.tools.register(defineTool({
    name: 'office_read',
    description: 'Read the text content of a Word, Excel, or PowerPoint document through WPS Office without modifying it.',
    parameters: {
      path: {
        type: 'string', required: true,
        description: 'Path to a .doc, .docx, .wps, .xls, .xlsx, .et, .ppt, .pptx, or .dps document, resolved by the filesystem backend.',
      },
    },
    output: {
      schema: {
        type: 'object',
        additionalProperties: false,
        properties: {
          path: { type: 'string', required: true, description: 'Canonical absolute input path in the filesystem execution world.' },
          format: { type: 'string', enum: OFFICE_WPS_FAMILIES, required: true, description: 'Document family selected by the input extension.' },
          content: { type: 'string', required: true, description: 'Extracted document text.' },
          truncated: { type: 'boolean', required: true, description: 'Whether extraction stopped at a configured output or worksheet limit.' },
        },
      },
      render: (_args, value) => [{ type: 'text', text: renderOfficeWpsText(value) }],
      presentationMeta: (_args, value) => ({ path: value.path, format: value.format }),
    },
    isConcurrencySafe: () => false,
    presentCall: args => ({ card: 'generic', title: `Read ${args.path}`, kind: 'read', locations: [{ path: args.path }] }),
    async execute(args, exec) {
      if (args.path.trim().length === 0) throw new ToolArgsError(['path must be a non-empty string'])
      const format = officeWpsFormatOf(args.path)
      if (format === undefined) {
        throw new ToolArgsError([
          'path must have a supported Office document extension (.doc, .docx, .wps, .xls, .xlsx, .et, .ppt, .pptx, or .dps)',
        ])
      }
      const { agent, signal } = exec
      if (agent === undefined) throw new ToolContextUnavailableError(`cannot read "${args.path}": office_read runs only in an Agent step`)
      const subprocess: SubprocessRuntime | undefined = ctx.get('subprocess')
      if (subprocess === undefined) {
        throw new OfficeWpsError(
          `cannot read "${args.path}": WPS Office reading requires the subprocess service.`,
          'OFFICE_WPS_UNAVAILABLE',
        )
      }
      const cwd = await ctx.workingDirectory.ensure(agent, signal)
      const target = await ctx.fs.resolve(args.path, { cwd, signal })
      const info = await ctx.fs.stat(target, signal)
      if (info === undefined) throw new FsError(`cannot read "${target.displayPath}": not found`, 'FS_NOT_FOUND')
      if (info.type !== 'file') throw new FsError(`cannot read "${target.displayPath}": not a regular file`, 'FS_NOT_REGULAR_FILE')
      let bytes: Uint8Array
      try {
        bytes = await ctx.fs.readBytes(target, signal, config.maxInputBytes)
      } catch (cause) {
        if (cause instanceof FsError && cause.code === 'FS_TOO_LARGE') {
          throw new OfficeWpsError(
            `cannot read "${target.displayPath}": the document exceeds the ${config.maxInputBytes}-byte input limit; raise maxInputBytes or use a smaller file.`,
            'OFFICE_WPS_INPUT_TOO_LARGE', { cause },
          )
        }
        throw cause
      }
      try {
        const extracted = await readWithWps(subprocess, {
          pythonPath: config.pythonPath,
          family: format.family,
          extension: format.extension,
          bytes,
          maxOutputBytes: config.maxOutputBytes,
          maxSheetRows: config.maxSheetRows,
          maxSheetColumns: config.maxSheetColumns,
          useXvfb: config.useXvfb,
          timeoutMs: config.timeoutMs,
          signal,
        })
        return fitOfficeWpsValue({
          path: ctx.fs.processPath(target),
          format: format.family,
          content: extracted.content,
          truncated: extracted.truncated,
        }, config.maxOutputBytes)
      } catch (cause) {
        if (cause instanceof OfficeWpsError) {
          throw new OfficeWpsError(`cannot read "${target.displayPath}": ${cause.message}`, cause.code, { cause })
        }
        throw cause
      }
    },
  }))
}
