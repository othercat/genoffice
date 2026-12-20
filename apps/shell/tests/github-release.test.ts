import { createHash } from 'node:crypto'
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import type { UpdateInfo } from 'electron-updater'
import { describe, expect, it } from 'vitest'
import { downloadReleaseZip, releaseAsset } from '../src/main/github-release'

const zip = 'zip'
const sha512 = createHash('sha512').update(zip).digest('base64')
const file = { url: 'GenOffice-0.14.1-arm64.zip', size: 3, sha512 }
const info = { version: '0.14.1', files: [file] } as UpdateInfo

describe('macOS release ZIP', () => {
  it('pins the checked version to the fork and rejects malformed metadata', () => {
    expect(releaseAsset(info).url.href).toBe(
      'https://github.com/othercat/genoffice/releases/download/v0.14.1/GenOffice-0.14.1-arm64.zip',
    )
    expect(() => releaseAsset({ ...info, version: '../other' })).toThrow()
    for (const patch of [
      { url: 'https://example.org/test.zip' },
      { url: 'GenOffice-0.14.1-x64.zip' },
      { sha512: '' },
      { size: 0 },
    ]) {
      expect(() => releaseAsset({ ...info, files: [{ ...file, ...patch }] })).toThrow()
    }
  })
  it('exposes only complete verified bytes and cleans up rejected downloads', async () => {
    const folder = await mkdtemp(join(tmpdir(), 'release-'))
    let target = ''
    const run = (bytes: string, cancelled = false) =>
      downloadReleaseZip(
        info,
        folder,
        {
          async download(url, dest, options) {
            expect(url.hostname).toBe('github.com')
            expect(options.sha512).toBe(sha512)
            target = dest
            await writeFile(dest, bytes)
            return dest
          },
        },
        { cancelled },
        () => {},
      )
    try {
      for (const bytes of ['bad', 'no']) {
        await expect(run(bytes)).rejects.toThrow()
        await expect(readFile(target)).rejects.toThrow()
      }
      await expect(run(zip, true)).rejects.toThrow()
      const saved = await run(zip)
      expect(await readFile(saved, 'utf8')).toBe(zip)
    } finally {
      await rm(folder, { recursive: true, force: true })
    }
  })
})
