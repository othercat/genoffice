import { createHash } from 'node:crypto'
import { mkdtemp, readFile, readdir, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { dirname, join } from 'node:path'
import type { UpdateInfo } from 'electron-updater'
import { describe, expect, it } from 'vitest'
import JSZip from 'jszip'
import { makeDelta } from '../src/main/release-delta.mjs'
import { deltaAsset, downloadReleaseZip, releaseAsset } from '../src/main/github-release'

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

describe('incremental macOS downloads', () => {
  async function fixture() {
    const folder = await mkdtemp(join(tmpdir(), 'delta-'))
    const source = join(folder, 'source.zip')
    const target = join(folder, 'target.zip')
    const patch = join(folder, 'patch')
    const make = (note: string, date: Date) =>
      new JSZip()
        .file('GenOffice.app/Contents/large', Buffer.alloc(65536, 13), { date })
        .file('GenOffice.app/Contents/version', note, { date })
        .generateAsync({ type: 'nodebuffer', compression: 'STORE' })
    const older = await make('v1', new Date(2025, 0, 1))
    const full = await make('v2', new Date(2026, 0, 1))
    await writeFile(source, older)
    await writeFile(target, full)
    await makeDelta(source, target, patch)
    const delta = await readFile(patch)
    const meta = (data: Buffer) => ({
      size: data.length,
      sha512: createHash('sha512').update(data).digest('base64'),
    })
    const release = {
      ...info,
      files: [{ url: file.url, ...meta(full) }],
      genofficeDelta: { from: '0.14.0', ...meta(delta) },
    }
    return { folder, release, full, delta, older, meta }
  }

  it.each(['success', 'unavailable', 'corrupt', 'wrong result', 'bad base', 'skip', 'cancel'])(
    '%s',
    async (scenario) => {
      const { folder, release, full, delta, older, meta } = await fixture()
      try {
        const paths: string[] = []
        const token = { cancelled: false }
        let fallback = false,
          packCalls = 0
        const version = scenario === 'skip' ? '0.13.0' : '0.14.0'
        expect(delta.length).toBeLessThan(full.length / 10)
        expect(deltaAsset(release, '0.13.0')).toBeNull()
        expect(
          deltaAsset(
            { ...release, genofficeDelta: { ...release.genofficeDelta, size: full.length } },
            version,
          ),
        ).toBeNull()
        if (scenario === 'wrong result' || scenario === 'corrupt') delta[delta.length - 1] ^= 1
        if (scenario === 'wrong result') Object.assign(release.genofficeDelta, meta(delta))
        const download = downloadReleaseZip(
          release,
          folder,
          {
            async download(url, file) {
              paths.push(url.pathname)
              const isDelta = url.pathname.endsWith('.delta')
              if (isDelta && scenario === 'unavailable') throw Error('missing')
              await writeFile(file, isDelta ? delta : full)
              if (scenario === 'cancel') token.cancelled = true
              return file
            },
          },
          token,
          () => {},
          {
            version,
            async pack(dest) {
              packCalls++
              await writeFile(dest, scenario === 'bad base' ? Buffer.alloc(33) : older)
            },
            fallback: () => {
              fallback = true
            },
          },
        )
        const prefix = '/othercat/genoffice/releases/download/v0.14.1/GenOffice-0.14.1-arm64'
        const patchPath = prefix + '.from-0.14.0.delta'
        const fullPath = prefix + '.zip'
        if (scenario === 'cancel') {
          await expect(download).rejects.toThrow(/cancelled/)
          expect(paths).toEqual([patchPath])
          expect(fallback).toBe(false)
          expect(await readdir(join(folder, 'GenOffice'))).toEqual([])
          return
        }
        const result = await download
        expect((await readFile(result)).equals(full)).toBe(true)
        expect(await readdir(dirname(result))).toEqual([file.url])
        if (scenario === 'success') expect(paths).toEqual([patchPath])
        else if (scenario === 'skip') expect(paths).toEqual([fullPath])
        else {
          expect(paths).toEqual([patchPath, fullPath])
          expect(fallback).toBe(true)
        }
        expect(packCalls).toBe(['success', 'bad base', 'wrong result'].includes(scenario) ? 1 : 0)
      } finally {
        await rm(folder, { recursive: true, force: true })
      }
    },
  )
})
