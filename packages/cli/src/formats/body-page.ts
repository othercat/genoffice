import { type BodyCache, fingerprint } from './body-cache'
import { openSync, closeSync, readSync, readFileSync, statSync } from 'node:fs'
import {
  hasOle2Signature,
  openCompoundFile,
  parseFib,
  openLegacyDoc,
  readLegacyDoc,
  isLegacyDocError,
  createWordControlMapper,
} from '@genoffice/doc2docx'
import { CliError, EXIT } from '../result'
import { docxBody } from './docx-body'
import { rtfBody } from './rtf-body'

function legacyBody(bytes: Buffer) {
  const compound = openCompoundFile(bytes)
  if (compound.streams().some((s) => /(^|\/)(encryptedpackage|encryptioninfo)$/i.test(s)))
    throw new Error()
  const stream = compound.stream('WordDocument')!
  const fib = parseFib(stream)
  if (fib.obfuscated || fib.ccpText > 2_000_000 || fib.lcbClx > 2_000_000) throw new Error()
  const doc = openLegacyDoc(bytes)
  const view = new DataView(stream.buffer, stream.byteOffset, stream.byteLength)
  const min = view.getUint32(24, true),
    max = view.getUint32(28, true)
  // The FIB contains three count-prefixed arrays (words, dwords and fc/lcb pairs).
  let fibEnd = 32
  for (const width of [2, 4, 8]) fibEnd += 2 + view.getUint16(fibEnd, true) * width
  if (max > stream.length || (max && min > max)) throw new Error()
  for (const p of doc.pieces.pieces) {
    const end = p.fc + (p.cpEnd - p.cpStart) * (p.compressed ? 1 : 2)
    if (p.fc < Math.max(fibEnd, min) || (max && end > max)) throw new Error()
  }
  if (doc.rawText.length !== fib.ccpText || /[\ufffd\ud800-\udfff]/u.test(doc.rawText))
    throw new Error()
  let depth = 0
  for (const c of doc.rawText) {
    if (c === '\x13' && ++depth > 128) throw new Error()
    if (c === '\x15' && --depth < 0) throw new Error()
    if (c === '\x14' && !depth) throw new Error()
  }
  if (depth) throw new Error()
  let diagnostic = 'body_only'
  try {
    readLegacyDoc(bytes)
  } catch (error) {
    if (
      !isLegacyDocError(error) ||
      !['bad_fkp', 'bad_stsh', 'bad_picture', 'bad_atn'].includes(error.code)
    )
      throw error
    diagnostic = error.code
  }
  const text = createWordControlMapper().map(doc.rawText.replaceAll('\r', '\n'))
  return { text, diagnostic }
}

export async function readBodyPage(
  path: string,
  from?: string | true,
  count?: string | true,
  cache?: BodyCache,
) {
  const offset = Number(from ?? 0),
    limit = Number(count ?? 8192)
  if (
    [from, count].some((x) => x !== undefined && (typeof x !== 'string' || !/^\d+$/.test(x))) ||
    !Number.isSafeInteger(offset) ||
    limit < 1 ||
    limit > 32768
  )
    throw new CliError(EXIT.usage, 'Invalid text offset or limit (1-32768)')
  if (/\.partial$/i.test(path)) throw new CliError(EXIT.file, 'Incomplete file name')
  let total = 0,
    text = ''
  let hasBodyText = false
  let points: Uint32Array | undefined
  let digest: string | undefined
  async function prepareLargeBody() {
    digest = await fingerprint(path)
    if (digest) points = new Uint32Array(4 * 1024 * 1024)
  }
  function append(s: string) {
    if (!hasBodyText && /\S/u.test(s)) hasBodyText = true
    for (const char of s) {
      if (total >= offset && total < offset + limit) text += char
      if (points && total >= points.length) points = undefined
      if (points) points[total] = char.codePointAt(0)!
      total++
    }
  }
  let format = 'docx',
    diagnostic = 'body_only',
    objects: unknown
  try {
    const head = Buffer.alloc(8)
    const fd = openSync(path, 'r')
    try {
      readSync(fd, head, 0, 8, 0)
    } finally {
      closeSync(fd)
    }
    if (head.readUInt32LE(0) === 0x04034b50) {
      const hit = await cache?.resume(path, offset, limit)
      if (hit) {
        ;({ text, total, hasBodyText, objects } = hit)
      } else {
        objects = await docxBody(path, append, cache ? prepareLargeBody : undefined)
        if (
          cache &&
          points &&
          digest &&
          offset + limit < total &&
          digest === (await fingerprint(path))
        ) {
          cache.save({ path, digest, points, total, hasBodyText, objects })
        }
      }
    } else if (hasOle2Signature(head)) {
      format = 'doc'
      if (statSync(path).size > 32 * 1024 * 1024) throw new Error()
      const result = legacyBody(readFileSync(path))
      diagnostic = result.diagnostic
      append(result.text)
    } else {
      format = 'rtf'
      if (statSync(path).size > 8 * 1024 * 1024) throw new Error()
      const result = rtfBody(readFileSync(path))
      objects = { pictures: result.pictures }
      append(result.text)
    }
  } catch (error) {
    if (error instanceof CliError && error.detail?.diagnostic === 'docx_body_limit') throw error
    throw new CliError(
      EXIT.file,
      'Cannot verify body text. Use info diagnose to check the container.',
      { diagnostic: isLegacyDocError(error) ? error.code : 'invalid_or_unsupported_body' },
    )
  }
  if (offset > total) throw new CliError(EXIT.usage, 'Text offset exceeds body length')
  const nextOffset = offset + limit < total ? offset + limit : null
  return {
    summary: 'Read-only body text, formatting omitted',
    detail: {
      format,
      diagnostic,
      text,
      offset,
      total,
      nextOffset,
      unit: 'Unicode code points',
      hasBodyText,
      objects,
      omissions:
        'Body only. No layout, styles, media contents, comments, headers, footers, notes or OCR. Hidden or revised text may remain. Table structure is flattened.',
    },
  }
}
