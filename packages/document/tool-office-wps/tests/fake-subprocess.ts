/** Scripted subprocess provider for WPS Office reader tests. */
import { PassThrough } from 'node:stream'
import { SubprocessRuntime } from '@deepseek-ai/dsh-subprocess'
import type {
  SubprocessCollectedOutputs,
  SubprocessHandle,
  SubprocessOutcome,
  SubprocessOutputRead,
  SubprocessOutputReader,
  SubprocessSpawnSpec,
  SubprocessTerminalEnvironment,
} from '@deepseek-ai/dsh-subprocess'

/** One scripted helper reply. */
export interface FakeReply {
  stdout?: string
  stderr?: string
  outcome?: SubprocessOutcome
}

/** Input-dependent response for one spawned helper process. */
export type FakeHandler = (process: FakeProcess, input: Uint8Array) => void | Promise<void>

class FakeReader implements SubprocessOutputReader {
  text = ''

  readFrom(fromByte: number): SubprocessOutputRead {
    const bytes = Buffer.from(this.text, 'utf8')
    return { text: bytes.subarray(fromByte).toString('utf8'), nextOffset: bytes.byteLength, lossy: false }
  }
}

/** One managed helper process that replays its stdin to a scripted handler. */
export class FakeProcess implements SubprocessHandle {
  readonly stdin = new PassThrough()
  readonly stdout = undefined
  readonly stderr = undefined
  readonly control = undefined
  readonly collected: SubprocessCollectedOutputs
  readonly done: Promise<SubprocessOutcome>
  terminated = false
  input = Buffer.alloc(0)
  private readonly stdoutReader = new FakeReader()
  private readonly stderrReader = new FakeReader()
  private readonly outcome = Promise.withResolvers<SubprocessOutcome>()
  private readonly exit = Promise.withResolvers<boolean>()

  constructor(readonly spec: SubprocessSpawnSpec, handler: FakeHandler) {
    this.done = this.outcome.promise
    this.collected = { stdout: this.stdoutReader, stderr: this.stderrReader }
    const chunks: Buffer[] = []
    this.stdin.on('data', (chunk: Buffer) => { chunks.push(chunk) })
    this.stdin.once('end', () => {
      this.input = Buffer.concat(chunks)
      void Promise.resolve(handler(this, this.input)).catch((error: unknown) => { this.reject(error) })
    })
    spec.signal?.addEventListener('abort', () => { this.terminate() }, { once: true })
  }

  reply(reply: FakeReply): void {
    this.stdoutReader.text = reply.stdout ?? ''
    this.stderrReader.text = reply.stderr ?? ''
    this.outcome.resolve(reply.outcome ?? { exitCode: 0, signal: null })
  }

  reject(error: unknown): void {
    this.outcome.reject(error)
  }

  terminate(): void {
    this.terminated = true
    this.outcome.resolve({ exitCode: null, signal: 'SIGTERM' })
    this.exit.resolve(true)
  }

  waitForExit(): Promise<boolean> {
    return this.exit.promise
  }
}

/** Host subprocess provider whose executable lookup and helper replies are scripted per test. */
export class FakeSubprocess extends SubprocessRuntime {
  readonly lookups: Array<{ command: string; env?: Readonly<Record<string, string>> }> = []
  readonly processes: FakeProcess[] = []
  lookup: (command: string, env?: Readonly<Record<string, string>>, signal?: AbortSignal) => Promise<string> =
    () => Promise.resolve('/fake/bin/python3')
  spawnError: unknown
  respond: FakeHandler = (process) => { process.reply({ stdout: 'DSH_WPS_RESULT:{"ok":true,"content":"","truncated":false}\n' }) }

  override resolveExecutable(
    command: string, env?: Readonly<Record<string, string>>, signal?: AbortSignal,
  ): Promise<string> {
    this.lookups.push(env === undefined ? { command } : { command, env })
    return this.lookup(command, env, signal)
  }

  override terminalEnvironment(): Promise<SubprocessTerminalEnvironment> {
    return Promise.resolve({ platform: 'posix' })
  }

  override spawn(spec: SubprocessSpawnSpec): FakeProcess {
    if (this.spawnError !== undefined) throw this.spawnError
    spec.signal?.throwIfAborted()
    const process = new FakeProcess(spec, (inner, input) => this.respond(inner, input))
    this.processes.push(process)
    return process
  }

  override spawnTerminal(): Promise<never> {
    return Promise.reject(new RangeError('WPS Office reader tests do not allocate terminals'))
  }
}
