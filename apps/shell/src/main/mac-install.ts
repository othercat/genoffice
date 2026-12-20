import { spawn } from 'node:child_process'
import { randomUUID } from 'node:crypto'
import { accessSync, constants, realpathSync, writeFileSync } from 'node:fs'
import { mkdir, rename, rm } from 'node:fs/promises'
import { homedir } from 'node:os'
import { join } from 'node:path'
import { app, dialog } from 'electron'
import type { UpdateInfo } from 'electron-updater'
import { getUiLang } from '@genoffice/i18n'
import { releaseAsset } from './github-release'
import { validReleaseSignature } from './release-signature.mjs'

const applications = join(homedir(), 'Applications')
const installed = join(applications, 'GenOffice.app')
const helper = join(installed, 'Contents/Helpers/GenOfficeUpdater')
const workspace = (id: string) => join(applications, '.genoffice-update-' + id)

export function canReplaceMacApp(): boolean {
  if (process.execPath !== join(installed, 'Contents/MacOS/GenOffice')) return false
  try {
    if (realpathSync(process.execPath) !== process.execPath || realpathSync(helper) !== helper)
      return false
    accessSync(helper, constants.X_OK)
    accessSync(applications, constants.W_OK)
    return true
  } catch {
    return false
  }
}

export function signedUpgrade(info: UpdateInfo, current: string): string {
  const { size, sha512 } = releaseAsset(info)
  const signature = (info as UpdateInfo & { genofficeSignature?: unknown }).genofficeSignature
  if (
    !/^\d+\.\d+\.\d+$/.test(current) ||
    info.version.localeCompare(current, 'en', { numeric: true }) <= 0 ||
    !validReleaseSignature(info.version, size, sha512, signature)
  )
    throw new Error('Untrusted or outdated GenOffice release')
  return signature
}

interface PreparedInstall {
  abort(): void
  quit(cancelled: () => void): void
}

let cancelQuit: (() => void) | undefined

// Shared by the main and detached window close guards. Cancelling a save
// prompt must disarm the helper even if the user quits normally much later.
export function cancelMacInstall(): void {
  cancelQuit?.()
}

function prepare(id: string, version: string, signature: string): Promise<PreparedInstall> {
  return new Promise((resolve, reject) => {
    const work = workspace(id)
    const child = spawn(helper, [id, version, signature], {
      detached: true,
      stdio: ['pipe', 'pipe', 'ignore'],
    })
    child.unref()
    let ready = false
    const abort = () => child.stdin.end()
    const timeout = setTimeout(() => {
      abort()
      reject(new Error('Timed out preparing the update'))
    }, 180_000)
    const failed = () => {
      clearTimeout(timeout)
      if (!ready) reject(new Error('Could not prepare the signed update'))
      else if (cancelQuit === cancel) cancel()
    }
    const commit = () => {
      cancelQuit = undefined
      // Synchronize with the helper using a file. A normal process exit
      // closes its stdin, but EOF without this marker never installs.
      try {
        writeFileSync(join(work, 'commit'), '', { flag: 'wx', mode: 0o600 })
      } catch {
        // No commit marker, so the helper discards staging and leaves the app alone.
        abort()
      }
    }
    let onCancel: (() => void) | undefined
    const cancel = () => {
      cancelQuit = undefined
      app.off('quit', commit)
      abort()
      onCancel?.()
    }
    child.once('error', failed)
    child.once('exit', failed)
    child.stdin.on('error', () => {})
    child.stdout.once('data', (data: Buffer) => {
      clearTimeout(timeout)
      if (data.toString() !== 'ready\n') {
        abort()
        failed()
        return
      }
      ready = true
      resolve({
        abort,
        quit(cancelled) {
          onCancel = cancelled
          cancelQuit = cancel
          app.once('quit', commit)
          app.quit()
        },
      })
    })
  })
}

export async function prepareMacUpdate(
  info: UpdateInfo,
  signature: string,
  download: (dir: string) => Promise<string>,
): Promise<PreparedInstall> {
  const id = randomUUID()
  const work = workspace(id)
  await mkdir(work, { mode: 0o700 })
  try {
    const zip = await download(work)
    await rename(zip, join(work, 'Update.zip'))
    // On readiness the helper owns this directory, including any rollback copy.
    return await prepare(id, info.version, signature)
  } catch (error) {
    await rm(work, { recursive: true, force: true })
    throw error
  }
}

export function acknowledgeMacUpdate(): void {
  if (process.platform !== 'darwin' || !app.isPackaged) return
  const id = process.argv.find((arg) => arg.startsWith('--genoffice-update-ready='))?.split('=')[1]
  if (id && /^[0-9a-f]{8}-(?:[0-9a-f]{4}-){3}[0-9a-f]{12}$/.test(id) && canReplaceMacApp()) {
    try {
      const dir = workspace(id)
      if (realpathSync(dir) === dir)
        writeFileSync(join(dir, 'ready'), String(process.pid), { flag: 'wx', mode: 0o600 })
    } catch {
      // A delayed or duplicate launch may outlive the original transaction.
    }
  }
  if (process.argv.includes('--genoffice-update-failed'))
    void dialog.showMessageBox({
      type: 'warning',
      message:
        getUiLang() === 'zh'
          ? '未能启动更新，已重新打开之前的版本。'
          : 'The update could not start. The previous version has reopened.',
    })
}
