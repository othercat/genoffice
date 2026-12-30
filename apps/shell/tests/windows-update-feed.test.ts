import { createHash } from 'node:crypto'
import { mkdtemp, readFile, rm, writeFile } from 'node:fs/promises'
import { createRequire } from 'node:module'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { expect, it } from 'vitest'

const require = createRequire(import.meta.url)
const { windowsFeed } = require('../../../scripts/windows-update-feed.cjs')
const { buildBlockMap } = require('app-builder-lib/out/targets/blockmap/blockmap')
const { GenericProvider } = require('electron-updater/out/providers/GenericProvider')

it('resolves the NSIS manifest and both blockmaps against the checked GitHub tags', async () => {
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-nsis-'))
  try {
    const exe = join(dir, 'fixture.exe')
    const data = Buffer.alloc(100000, 42)
    await writeFile(exe, data)
    await buildBlockMap(exe, 'gzip', exe + '.blockmap')
    const map = await readFile(exe + '.blockmap')
    expect(() => windowsFeed('1.2.3', data.subarray(1), map)).toThrow()
    const feed = windowsFeed('1.2.3', data, map)
    const base = 'https://github.com/othercat/genoffice/releases'
    const provider = new GenericProvider(
      { provider: 'generic', url: base + '/latest/download/' },
      { channel: 'latest' },
      {
        platform: 'win32',
        executor: {
          request: async ({ path }: { path: string }) => {
            expect(path).toBe('/othercat/genoffice/releases/latest/download/latest.yml')
            return feed
          },
        },
      },
    )
    const info = await provider.getLatestVersion()
    const [file] = provider.resolveFiles(info)
    expect(file.info.sha512).toBe(createHash('sha512').update(data).digest('base64'))
    const asset = (v: string) => base + '/download/v' + v + '/GenOffice-' + v + '-win-x64.exe'
    expect(file.url.href).toBe(asset('1.2.3'))
    expect(provider.getBlockMapFiles(file.url, '1.2.2', info.version).map(String)).toEqual([
      asset('1.2.2') + '.blockmap',
      asset('1.2.3') + '.blockmap',
    ])
  } finally {
    await rm(dir, { recursive: true, force: true })
  }
})
