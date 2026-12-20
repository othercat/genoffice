import { mkdir, mkdtemp, rm, stat } from 'node:fs/promises'
import { join } from 'node:path'
import type { UpdateInfo } from 'electron-updater'
import { sha512Of, type DownloadExecutor } from './update-resume'

export const RELEASE_PAGE = 'https://github.com/othercat/genoffice/releases/latest'
export const RELEASE_FEED = RELEASE_PAGE + '/download/'

// Pin the download to the checked tag, even if a new release becomes latest
// between a check and the click. Never follow a URL supplied in the manifest.
export function releaseAsset(info: UpdateInfo) {
  if (!/^\d+\.\d+\.\d+$/.test(info.version)) throw new Error('Invalid stable release version')
  const name = `GenOffice-${info.version}-arm64.zip`
  const file = info.files.find((f) => f.url === name)
  if (
    !file ||
    !/^[A-Za-z0-9+/]{86}==$/.test(file.sha512) ||
    !Number.isSafeInteger(file.size) ||
    !file.size ||
    file.size < 1
  )
    throw new Error('Missing release zip, size or SHA-512')
  const url = new URL(`../download/v${info.version}/${name}`, RELEASE_PAGE + '/')
  return { name, url, sha512: file.sha512, size: file.size }
}

// Use electron-updater's checksum-checking executor (with our resumable
// wrapper). An ad-hoc macOS build cannot use Squirrel's signed-install path.
export async function downloadReleaseZip(
  info: UpdateInfo,
  downloads: string,
  executor: DownloadExecutor,
  cancellationToken: { readonly cancelled: boolean },
  progress: (percent: number) => void,
) {
  const asset = releaseAsset(info)
  const root = join(downloads, 'GenOffice')
  await mkdir(root, { recursive: true })
  const dir = await mkdtemp(join(root, info.version + '-'))
  const file = join(dir, asset.name)
  try {
    await executor.download(asset.url, file, {
      sha512: asset.sha512,
      cancellationToken,
      onProgress: (p) => progress(p.percent),
    })
    if (cancellationToken.cancelled || (await stat(file)).size !== asset.size)
      throw new Error('Incomplete release download')
    if ((await sha512Of(file, 'base64')) !== asset.sha512)
      throw new Error('Release checksum mismatch')
    return file
  } catch (error) {
    await rm(dir, { recursive: true, force: true })
    throw error
  }
}
