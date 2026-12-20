import { createHash, generateKeyPairSync, sign } from 'node:crypto'
import { EventEmitter } from 'node:events'
import { PassThrough } from 'node:stream'
import { mkdir, mkdtemp, rm, writeFile, access } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, dirname } from 'node:path'
import type { UpdateInfo } from 'electron-updater'
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'

const fakeApp = Object.assign(new EventEmitter(), { quit: vi.fn() })
const keys = generateKeyPairSync('ed25519')
const sha512 = createHash('sha512').update('test ZIP').digest('base64')
const version = '0.14.10'
const size = 8
const signature = sign(
  null,
  Buffer.from(['GenOffice macOS arm64 v1', version, size, sha512, ''].join('\n')),
  keys.privateKey,
).toString('base64')
const release = {
  version,
  files: [{ url: 'GenOffice-' + version + '-arm64.zip', size, sha512 }],
  genofficeSignature: signature,
} as UpdateInfo & { genofficeSignature: string }
const child = () =>
  Object.assign(new EventEmitter(), {
    unref: vi.fn(),
    stdin: new PassThrough(),
    stdout: new PassThrough(),
  })
let proc: ReturnType<typeof child>
let home: string
let work: string
let installer: typeof import('../src/main/mac-install')
let failHelper: boolean
beforeEach(async () => {
  vi.resetModules()
  fakeApp.removeAllListeners()
  fakeApp.quit.mockClear()
  home = await mkdtemp(join(tmpdir(), 'genoffice-installer-'))
  await mkdir(join(home, 'Applications'))
  proc = child()
  failHelper = false
  vi.doMock('electron', () => ({ app: fakeApp }))
  vi.doMock('node:os', () => ({ homedir: () => home }))
  vi.doMock('node:child_process', async (importOriginal) => ({
    ...(await importOriginal<typeof import('node:child_process')>()),
    spawn: () => {
      queueMicrotask(() => (failHelper ? proc.emit('exit', 1) : proc.stdout.write('ready\n')))
      return proc
    },
  }))
  vi.doMock('../src/main/release-key.json', () => ({
    default: {
      ed25519: Buffer.from(keys.publicKey.export({ format: 'jwk' }).x!, 'base64url').toString(
        'base64',
      ),
    },
  }))
  installer = await import('../src/main/mac-install')
})
afterEach(async () => {
  await rm(home, { recursive: true, force: true })
})

async function fetchZip(dir: string) {
  work = dir
  const file = join(dir, 'test.zip')
  await writeFile(file, 'test ZIP')
  return file
}
describe('signed macOS install', () => {
  it('authenticates version, size and hash, rejecting missing signatures and downgrades', () => {
    expect(installer.signedUpgrade(release, '0.14.9')).toBe(signature)
    for (const from of [version, '0.14.11', '1.0.0'])
      expect(() => installer.signedUpgrade(release, from)).toThrow()
    for (const changes of [
      { genofficeSignature: undefined },
      { genofficeSignature: 'A'.repeat(86) + '==' },
      { version: '0.14.12', files: [{ ...release.files[0], url: 'GenOffice-0.14.12-arm64.zip' }] },
      { files: [{ ...release.files[0], size: 9 }] },
      { files: [{ ...release.files[0], sha512: 'A'.repeat(86) + '==' }] },
    ]) {
      expect(() => installer.signedUpgrade({ ...release, ...changes }, '0.14.2')).toThrow()
    }
  })
  it('arms only on a normal quit after staging the verified ZIP', async () => {
    const action = await installer.prepareMacUpdate(release, signature, fetchZip)
    expect(dirname(work)).toBe(join(home, 'Applications'))
    expect(fakeApp.quit).not.toHaveBeenCalled()
    action.quit(vi.fn())
    expect(fakeApp.quit).toHaveBeenCalledOnce()
    fakeApp.emit('before-quit')
    await expect(access(join(work, 'commit'))).rejects.toThrow()
    fakeApp.emit('quit')
    await access(join(work, 'commit'))
  })
  it('disarms on a cancelled save prompt even if a later quit succeeds', async () => {
    const action = await installer.prepareMacUpdate(release, signature, fetchZip)
    const cancelled = vi.fn()
    action.quit(cancelled)
    installer.cancelMacInstall()
    expect(cancelled).toHaveBeenCalledOnce()
    expect(proc.stdin.writableEnded).toBe(true)
    fakeApp.emit('quit')
    await expect(access(join(work, 'commit'))).rejects.toThrow()
  })
  it('keeps the running app and removes the work directory when preflight fails', async () => {
    failHelper = true
    await expect(installer.prepareMacUpdate(release, signature, fetchZip)).rejects.toThrow()
    expect(fakeApp.quit).not.toHaveBeenCalled()
    await expect(access(work)).rejects.toThrow()
  })
})
