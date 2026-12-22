/** Real Loader composition: the plugin row reads its configured helper bounds and Python executable. */
import { mkdtemp, realpath, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { pathToFileURL } from 'node:url'
import { Context, Service } from '@deepseek-ai/cordis'
import Include from '@deepseek-ai/cordis-plugin-include'
import Loader from '@deepseek-ai/cordis-plugin-loader'
import { brandString } from '@deepseek-ai/dsh-brand'
import LocalFileSystem from '@deepseek-ai/dsh-fs-local'
import PersistedSessionDataService from '@deepseek-ai/dsh-session-data-persisted'
import SessionProjectionRegistry from '@deepseek-ai/dsh-session-projection'
import SystemPrompt from '@deepseek-ai/dsh-system-prompt'
import * as NativeToolRegistry from '@deepseek-ai/dsh-tool-registry-native'
import ToolRuntime from '@deepseek-ai/dsh-tools'
import { afterEach, expect, it } from 'vitest'
import * as ToolOfficeWps from '../src/index.ts'
import { FakeSubprocess } from './fake-subprocess.ts'

let context: Context | undefined
let root: string | undefined

afterEach(async () => {
  await context?.fiber.dispose()
  context = undefined
  if (root !== undefined) await rm(root, { recursive: true, force: true })
  root = undefined
})

function workingDirectoryFixture(directory: string) {
  return class WorkingDirectoryFixture extends Service {
    constructor(ctx: Context) {
      super(ctx, 'workingDirectory')
    }

    get(session: { header: { cwd?: string } }): string {
      return session.header.cwd ?? directory
    }

    ensure(agent: { session: { header: { cwd?: string } } }): Promise<string> {
      return Promise.resolve(this.get(agent.session))
    }

    host(): undefined {
      return undefined
    }
  }
}

async function boot(): Promise<{ ctx: Context; fake: FakeSubprocess }> {
  root = await realpath(await mkdtemp(join(tmpdir(), 'dsh-tool-office-wps-loader-')))
  await writeFile(join(root, 'report.docx'), 'bytes')
  const modules = {
    'session-data': PersistedSessionDataService,
    'session-projection': SessionProjectionRegistry,
    'system-prompt': SystemPrompt,
    tools: ToolRuntime,
    'tool-registry-native': NativeToolRegistry,
    fs: LocalFileSystem,
    'fake-subprocess': FakeSubprocess,
    'working-directory-fixture': workingDirectoryFixture(root),
    'tool-office-wps': ToolOfficeWps,
  }
  const file = join(root, 'cordis.yml')
  await writeFile(file, [
    '- name: cordis:session-data',
    '- name: cordis:session-projection',
    '- name: cordis:system-prompt', '  config:', "    personaPrefix: ''",
    '- name: cordis:tools',
    '- name: cordis:tool-registry-native',
    '- name: cordis:fs', '  config:', `    cwd: ${JSON.stringify(root)}`,
    '- name: cordis:fake-subprocess',
    '- name: cordis:working-directory-fixture',
    '- name: cordis:tool-office-wps', '  config:',
    '    pythonPath: yaml-python',
    '    maxOutputBytes: 2048',
    '    maxSheetRows: 5',
    '    maxSheetColumns: 3',
    '    maxInputBytes: 4096',
    '    timeoutMs: 3000',
    '    useXvfb: false',
    '',
  ].join('\n'))
  const ctx = new Context()
  context = ctx
  ctx.baseUrl = pathToFileURL(root).href + '/'
  await ctx.plugin(Loader)
  ctx.loader.builtins.include = Include
  Object.assign(ctx.loader.builtins, modules)
  await ctx.loader.create({ name: 'cordis:include', config: { path: pathToFileURL(file).href } })
  await ctx.loader.await()
  for (const entry of ctx.loader.entries()) await entry.fiber?.await()
  return { ctx, fake: ctx.subprocess as FakeSubprocess }
}

it('boots the plugin row through the Loader with YAML-configured helper bounds', async () => {
  const { ctx, fake } = await boot()
  fake.respond = (process) => {
    process.reply({ stdout: `DSH_WPS_RESULT:${JSON.stringify({ ok: true, content: 'YAML', truncated: false })}\n` })
  }
  const definition = ctx.tools.get('office_read')
  expect(definition).toBeDefined()
  const agent = { options: {}, session: { header: { cwd: root } } }
  const value = await definition!.execute(
    { path: 'report.docx' },
    {
      callId: brandString('loader-call'),
      name: 'office_read',
      arguments: { path: 'report.docx' },
      agent: agent as never,
      signal: new AbortController().signal,
      deferContext: () => {},
      concludeTurn: () => {},
    } as never,
  )
  expect(value).toEqual({ path: join(root!, 'report.docx'), format: 'word', content: 'YAML', truncated: false })
  expect(fake.lookups.map(lookup => lookup.command)).toEqual(['yaml-python'])
  expect(fake.processes[0]?.spec.argv).toEqual([
    '/fake/bin/python3', expect.stringMatching(/tool-office-wps[\\/]src[\\/]pywpsrpc_reader\.py$/),
    '--family', 'word', '--extension', '.docx',
    '--max-bytes', '2048', '--max-rows', '5', '--max-columns', '3', '--no-xvfb',
  ])
})
