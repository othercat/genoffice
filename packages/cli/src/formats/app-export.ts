import { spawn as nodeSpawn, type ChildProcess } from 'node:child_process'
import { existsSync, mkdtempSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { appLaunch } from '../resources'
import { CliError, EXIT } from '../result'

/**
 * Conversions that need an app renderer (Word, Excel and PowerPoint layout,
 * HTML and Markdown print, Word ↔ HTML) run in the GenOffice binary itself through its
 * `--headless-export` entry: Dock hidden, no window, one export, exit. genoffice
 * just spawns it and reads the JSON envelope it prints. The app skips the
 * single-instance lock in that mode, so a running GUI does not interfere.
 */
export type AppExportTarget = 'pdf' | 'docx' | 'html'

export interface AppExportOptions {
  env?: NodeJS.ProcessEnv
  log?: (message: string) => void
  timeoutMs?: number
  /** how long a timed-out export gets to quit on SIGTERM before SIGKILL */
  killGraceMs?: number
  /** test seam */
  spawn?: typeof nodeSpawn
}

export interface AppExportResult {
  outputPath: string
  summary: string
}

const DEFAULT_TIMEOUT_MS = 180_000
const STDIO_DRAIN_MS = 500
const QUIT_GRACE_MS = 2000

/** Previews do not share Chromium's disk cache with the GUI or another call.
 * Only a dead renderer or a crashed child warrants a single software retry.
 * Invalid inputs, permission errors, normal cancellation and timeouts do not. */
export async function exportPreviewPdf(
  input: string,
  tmpPdf: string,
  opts: AppExportOptions,
): Promise<void> {
  const attempt = async (software: boolean) => {
    const dir = mkdtempSync(join(tmpdir(), 'genoffice-preview-'))
    try {
      await exportViaApp(input, 'pdf', tmpPdf, {
        ...opts,
        env: {
          ...(opts.env ?? process.env),
          GENOFFICE_PREVIEW_SESSION: dir,
          GENOFFICE_PREVIEW_SOFTWARE: software ? '1' : '0',
        },
      })
    } finally {
      try {
        rmSync(dir, { recursive: true, force: true, maxRetries: 2 })
      } catch {
        opts.log?.('Could not remove the temporary preview cache')
      }
    }
  }
  try {
    await attempt(false)
  } catch (first) {
    if (!(first instanceof CliError)) throw first
    const signal = first.detail?.signal
    const crashed =
      (first.reason === 'app_crashed' && /^SIG(ABRT|BUS|ILL|TRAP|SEGV)$/.test(String(signal))) ||
      /renderer stopped \((?:crashed|oom|abnormal-exit|launch-failed)\)/i.test(first.message)
    if (!crashed) throw first
    opts.log?.('Preview renderer stopped. Retrying once with software rendering.')
    rmSync(tmpPdf, { force: true })
    try {
      await attempt(true)
    } catch (second) {
      if (!(second instanceof CliError)) throw second
      throw new CliError(
        second.code,
        second.message,
        {
          ...second.detail,
          preview_attempts: 2,
          software_retry: true,
          first_failure: signal ?? first.reason,
        },
        {
          reason: second.reason,
          suggestion: 'Check the reported export error before retrying this document',
        },
      )
    }
  }
}

export async function exportViaApp(
  input: string,
  target: AppExportTarget,
  outputPath: string,
  opts: AppExportOptions = {},
): Promise<AppExportResult> {
  const env = opts.env ?? process.env
  const launch = appLaunch(env)
  if (!launch) {
    throw new CliError(EXIT.app, 'GenOffice app not found (needed for this conversion)', {
      hint: 'install GenOffice, or set GENOFFICE_APP_BIN to its executable',
    })
  }
  const args = [
    ...launch.args,
    '--headless-export',
    input,
    '--to',
    target,
    '--out',
    outputPath,
    '--json',
  ]
  const childEnv = { ...env }
  delete childEnv.ELECTRON_RUN_AS_NODE
  opts.log?.(`starting GenOffice for ${target} export`)
  const spawn = opts.spawn ?? nodeSpawn
  const child = spawn(launch.command, args, { env: childEnv, stdio: ['ignore', 'pipe', 'pipe'] })
  const { code, signal, stdout, stderr, timedOut } = await waitFor(
    child,
    outputPath,
    opts.timeoutMs ?? DEFAULT_TIMEOUT_MS,
    opts.killGraceMs ?? 2000,
  )
  const envelope = parseEnvelope(stdout)
  // The envelope is printed after the file is written and every teardown the
  // export owns is done; a crash or kill during Electron's own quit must not
  // turn a finished export into a failure.
  if (envelope?.status === 'ok' && existsSync(outputPath)) {
    if (timedOut) opts.log?.('export finished but GenOffice had to be terminated on quit')
    else if (code !== 0)
      opts.log?.(`export finished but GenOffice ${describeExit(code, signal)} while quitting`)
    return { outputPath, summary: envelope.summary ?? `exported to ${outputPath}` }
  }
  if (timedOut) {
    throw new CliError(
      EXIT.conversion,
      `GenOffice did not finish the export within ${Math.round((opts.timeoutMs ?? DEFAULT_TIMEOUT_MS) / 1000)}s`,
      {
        app: launch.command,
      },
    )
  }
  const tail = stderr.trim().split('\n').filter(Boolean).slice(-3).join(' ')
  if (!envelope && (signal || code === null)) {
    throw new CliError(
      EXIT.app,
      `GenOffice ${describeExit(code, signal)} while exporting ${input}${tail ? `: ${tail}` : ''}`,
      { app: launch.command, exit_code: code, signal },
      {
        reason: 'app_crashed',
        suggestion:
          'retry once; if it crashes again, report it with the document and the crash log (macOS: ~/Library/Logs/DiagnosticReports)',
      },
    )
  }
  const message =
    envelope?.error ??
    envelope?.summary ??
    (tail ||
      (code === 0
        ? 'GenOffice exited without writing the file; this GenOffice version may not support --headless-export'
        : `GenOffice exited with code ${code}`))
  throw new CliError(exitCodeFor(code), message, {
    app: launch.command,
    exit_code: code,
  })
}

function describeExit(code: number | null, signal: NodeJS.Signals | null): string {
  return signal ? `crashed (${signal})` : `exited with code ${code}`
}

/** The app's HEADLESS_EXIT codes: 1 bad args, 2 input error, 3 conversion failure. */
function exitCodeFor(
  code: number | null,
): typeof EXIT.file | typeof EXIT.conversion | typeof EXIT.app {
  if (code === 2) return EXIT.file
  if (code === 3 || code === 1) return EXIT.conversion
  return EXIT.app
}

export interface HeadlessEnvelope {
  status: 'ok' | 'error'
  summary?: string
  output_path?: string
  error?: string
}

/** Last JSON line on stdout; the app may log other lines before it. */
export function parseEnvelope(stdout: string): HeadlessEnvelope | null {
  const lines = stdout
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter(Boolean)
  for (let i = lines.length - 1; i >= 0; i--) {
    const line = lines[i]!
    if (!line.startsWith('{')) continue
    try {
      const parsed = JSON.parse(line) as HeadlessEnvelope
      if (parsed && (parsed.status === 'ok' || parsed.status === 'error')) return parsed
    } catch {}
  }
  return null
}

function waitFor(
  child: ChildProcess,
  outputPath: string,
  timeoutMs: number,
  killGraceMs: number,
): Promise<{
  code: number | null
  signal: NodeJS.Signals | null
  stdout: string
  stderr: string
  timedOut: boolean
}> {
  return new Promise((resolve) => {
    let stdout = ''
    let stderr = ''
    let settled = false
    let timedOut = false
    let quitTimer: ReturnType<typeof setTimeout> | undefined
    child.stderr?.on('data', (d) => (stderr += String(d)))
    const finish = (code: number | null, signal: NodeJS.Signals | null = null) => {
      if (settled) return
      settled = true
      clearTimeout(timer)
      clearTimeout(quitTimer)
      child.stdout?.destroy()
      child.stderr?.destroy()
      resolve({ code, signal, stdout, stderr, timedOut })
    }
    // On timeout: ask Electron to quit (it tears its children down), give it
    // a grace period, then kill; only report once the process is gone, so the
    // CLI never exits with a hung export still running.
    const terminate = () => {
      if (timedOut || settled) return
      timedOut = true
      child.kill('SIGTERM')
      setTimeout(() => {
        if (settled) return
        child.kill('SIGKILL')
        setTimeout(() => finish(null), 1000)
      }, killGraceMs)
    }
    const timer = setTimeout(terminate, timeoutMs)
    // Electron can hang in app.exit() after flushing a completed export. Keep
    // the full conversion deadline until the exact output has been confirmed.
    child.stdout?.setEncoding('utf8').on('data', (chunk: string) => {
      stdout += chunk
      if (quitTimer || !chunk.includes('\n')) return
      const result = parseEnvelope(stdout.slice(0, stdout.lastIndexOf('\n')))
      if (result?.status === 'ok' && result.output_path === outputPath && existsSync(outputPath))
        quitTimer = setTimeout(terminate, QUIT_GRACE_MS)
    })
    child.once('error', (err) => {
      stderr += `\n${err.message}`
      finish(null)
    })
    child.once('close', (code, signal) => finish(code, signal))
    // `close` waits for every stdio handle to reach EOF, and Electron's renderer
    // and GPU helpers can hold the inherited pipes open after the main process
    // has printed the envelope and exited; settle shortly after `exit` instead.
    child.once('exit', (code, signal) => {
      clearTimeout(timer)
      clearTimeout(quitTimer)
      setTimeout(() => finish(code, signal), STDIO_DRAIN_MS)
    })
  })
}
