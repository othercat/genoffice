import { execFile } from 'node:child_process'
import { mkdir, mkdtemp, rename, rm, stat } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { promisify } from 'node:util'
import type { UpdateInfo } from 'electron-updater'
import { sha512Of, type DownloadExecutor } from './update-resume'
import { restoreDelta } from './release-delta.mjs'

export const RELEASE_PAGE = 'https://github.com/othercat/genoffice/releases/latest'
export const RELEASE_FEED = RELEASE_PAGE + '/download/'
const versionPattern = /^\d{1,8}\.\d{1,8}\.\d{1,8}$/
const digestPattern = /^[A-Za-z0-9+/]{86}==$/

// Pin the download to the checked tag, even if a new release becomes latest
// between a check and the click. Never follow a URL supplied in the manifest.
export function releaseAsset(info: UpdateInfo) {
  if (!versionPattern.test(info.version)) throw new Error('Invalid stable release version')
  const name = `GenOffice-${info.version}-arm64.zip`
  const file = info.files.find((f) => f.url === name)
  if (
    !file ||
    !digestPattern.test(file.sha512) ||
    !Number.isSafeInteger(file.size) ||
    !file.size ||
    file.size < 1
  )
    throw new Error('Missing release zip, size or SHA-512')
  const url = new URL(`../download/v${info.version}/${name}`, RELEASE_PAGE + '/')
  return { name, url, sha512: file.sha512, size: file.size }
}

interface DeltaInfo {
  from: string
  sha512: string
  size: number
}

export function deltaAsset(info: UpdateInfo, installed: string) {
  const delta = (info as UpdateInfo & { genofficeDelta?: DeltaInfo }).genofficeDelta
  if (
    !delta ||
    delta.from !== installed ||
    !versionPattern.test(installed) ||
    installed === info.version ||
    typeof delta.sha512 !== 'string' ||
    !digestPattern.test(delta.sha512) ||
    !Number.isSafeInteger(delta.size) ||
    delta.size <= 0
  )
    return null
  const full = releaseAsset(info)
  if (delta.size >= full.size * 0.8 || full.size > 0xffffffff) return null
  const name = full.name.replace(/\.zip$/, '.from-' + installed + '.delta')
  return {
    name,
    url: new URL(name, full.url),
    sha512: delta.sha512,
    size: delta.size,
    fullSize: full.size,
  }
}

// Recreate compressed members from the running bundle. Neither the user's
// original download nor the packaging machine's ZIP timestamps are required.
export async function packInstalledApp(output: string) {
  await promisify(execFile)(
    '/usr/bin/nice',
    [
      '-n',
      '10',
      '/usr/bin/ditto',
      '-c',
      '-k',
      '--norsrc',
      '--keepParent',
      join(process.resourcesPath, '../..'),
      output,
    ],
    { timeout: 240_000 },
  )
}

interface DeltaBase {
  version: string
  pack: (dest: string) => Promise<void>
  fallback?: () => void
}

// Use electron-updater's checksum-checking executor (with our resumable
// wrapper). An ad-hoc macOS build cannot use Squirrel's signed-install path.
export async function downloadReleaseZip(
  info: UpdateInfo,
  downloads: string,
  executor: DownloadExecutor,
  cancellationToken: { readonly cancelled: boolean },
  progress: (percent: number) => void,
  base?: DeltaBase,
) {
  const asset = releaseAsset(info)
  const root = join(downloads, 'GenOffice')
  await mkdir(root, { recursive: true })
  const dir = await mkdtemp(join(root, info.version + '-'))
  const file = join(dir, asset.name)
  const staged = join(dir, '.' + asset.name + '.pending')
  const check = () => {
    if (cancellationToken.cancelled) throw new Error('Release download cancelled')
  }
  async function verify(path: string, expected: { size: number; sha512: string }) {
    check()
    if ((await stat(path)).size !== expected.size) throw new Error('Incomplete release download')
    if ((await sha512Of(path, 'base64')) !== expected.sha512)
      throw new Error('Release checksum mismatch')
    check()
  }
  try {
    check()
    const delta = base && deltaAsset(info, base.version)
    if (base && delta) {
      const patch = join(dir, '.' + delta.name)
      let work: string | undefined
      try {
        await executor.download(delta.url, patch, {
          sha512: delta.sha512,
          cancellationToken,
          onProgress: (p) => progress(Math.min(85, p.percent * 0.85)),
        })
        await verify(patch, delta)
        progress(85)
        work = await mkdtemp(join(tmpdir(), 'genoffice-update-'))
        const archive = join(work, 'base.zip')
        await base.pack(archive)
        check()
        progress(92)
        await restoreDelta(archive, patch, staged, asset.size, check)
        progress(98)
        await verify(staged, asset)
        await rename(staged, file)
        return file
      } catch {
        check()
        await rm(staged, { force: true })
        base.fallback?.()
        progress(0)
      } finally {
        await rm(patch, { force: true })
        if (work) await rm(work, { recursive: true, force: true })
      }
    }
    check()
    await executor.download(asset.url, staged, {
      sha512: asset.sha512,
      cancellationToken,
      onProgress: (p) => progress(p.percent),
    })
    await verify(staged, asset)
    await rename(staged, file)
    return file
  } catch (error) {
    await rm(dir, { recursive: true, force: true })
    throw error
  }
}
