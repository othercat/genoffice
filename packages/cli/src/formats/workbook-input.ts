import { mkdtemp, open, rm, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import {
  decryptOoxml,
  isCfbFile,
  isEncryptedOoxml,
  OoxmlDecryptError,
} from '@genoffice/electron-utils/ooxml-encryption'
import { extension } from '../fs'
import { assertPackageWithinLimits } from '../limits'
import { CliError, EXIT } from '../result'

// Plain workbooks stay on the streaming path. Only encrypted OOXML needs the
// same in-memory Office reader used by the desktop app.
async function encryptedInput(path: string): Promise<Buffer | undefined> {
  const file = await open(path, 'r')
  try {
    const head = Buffer.alloc(8)
    await file.read(head, 0, head.length, 0)
    if (!isCfbFile(head)) return
    if ((await file.stat()).size > 256 * 1024 * 1024)
      throw new CliError(EXIT.file, 'Encrypted workbook exceeds the 256 MiB limit', undefined, {
        reason: 'resource_limit',
      })
    const bytes = await file.readFile()
    return isEncryptedOoxml(bytes) ? bytes : undefined
  } finally {
    await file.close()
  }
}

/** Only for read-only operations, after resolveInput has checked the original path. */
export async function withWorkbookInput<T>(
  path: string,
  password: string | undefined,
  read: (input: string, encrypted: boolean) => Promise<T>,
): Promise<T> {
  const ext = extension(path)
  if (ext !== 'xlsx' && ext !== 'xlsm') return read(path, false)
  const bytes = await encryptedInput(path)
  if (!bytes) return read(path, false)
  if (password === undefined)
    throw new CliError(EXIT.usage, 'This workbook requires an opening password.', undefined, {
      reason: 'missing_argument',
      suggestion: 'Supply the password parameter or --password <pw>.',
    })

  let plain: Buffer
  try {
    plain = await decryptOoxml(bytes, password)
  } catch (err) {
    if (err instanceof OoxmlDecryptError && err.reason === 'wrong-password')
      throw new CliError(EXIT.usage, 'Incorrect workbook password.', undefined, {
        reason: 'invalid_argument',
      })
    throw new CliError(EXIT.file, 'Unsupported or damaged encrypted workbook.', undefined, {
      reason: 'unsupported',
    })
  }

  // The native reader requires a path. Each call owns its private snapshot,
  // including during concurrent reads and when the reader rejects the input.
  const dir = await mkdtemp(join(tmpdir(), 'genoffice-workbook-'))
  try {
    const input = join(dir, `input.${ext}`)
    await writeFile(input, plain, { flag: 'wx', mode: 0o600 })
    assertPackageWithinLimits(input, ext)
    return await read(input, true)
  } finally {
    await rm(dir, { recursive: true, force: true, maxRetries: 3 })
  }
}
