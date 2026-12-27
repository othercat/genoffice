import { createReadStream, openSync, readSync, closeSync } from 'node:fs'
import { pipeline } from 'node:stream/promises'
import { crc32, createInflateRaw } from 'node:zlib'
import { SaxesParser } from 'saxes'
import { CliError, EXIT } from '../result'
import { type ZipDirectoryEntry, assertPackageWithinLimits, readZipDirectory } from '../limits'

const main = 'word/document.xml'
const word = new Set([
  'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
  'http://purl.oclc.org/ooxml/wordprocessingml/main',
])
const drawing = new Set([
  'http://schemas.openxmlformats.org/drawingml/2006/main',
  'http://purl.oclc.org/ooxml/drawingml/main',
])
function check(ok: unknown): asserts ok {
  if (!ok) throw new Error('invalid DOCX body')
}

// Read only the main part. Finish validation, including the CRC, before releasing any page.
export async function docxBody(
  path: string,
  append: (text: string) => void,
  onLarge?: () => Promise<void>,
) {
  assertPackageWithinLimits(path, 'docx')
  const dir = readZipDirectory(path, 10000, true)
  check(
    dir &&
      dir.entries.length &&
      new Set(dir.entries.map((e) => e.name)).size === dir.entries.length,
  )
  const entry = dir.entries.find((e) => e.name === main)
  check(entry?.source && entry.compressed)
  const limit = (onLarge ? 192 : 128) * 1024 * 1024
  if (entry.uncompressed > limit)
    throw new CliError(
      EXIT.file,
      'DOCX body exceeds the XML size limit',
      { diagnostic: 'docx_body_limit', bytes: entry.uncompressed, limit },
      { reason: 'resource_limit' },
    )
  const { start, method, crc } = verifiedPart(path, entry)
  if (entry.uncompressed > 128 * 1024 * 1024) await onLarge?.()
  const parser = new SaxesParser({ xmlns: true })
  const stack: string[] = []
  let hiddenRun = 0
  let body = false,
    found = false,
    skip = 0,
    paragraphs = 0,
    drawings = 0,
    images = 0,
    lastEvent = 0
  const positions: { kind: string; paragraph: number | null }[] = []
  function mark(kind: string) {
    if (positions.length < 100)
      positions.push({ kind, paragraph: stack.includes('p') ? paragraphs - 1 : null })
  }
  parser.on('doctype', () => check(false))
  parser.on('xmldecl', (d) => check(!d.encoding || /^utf-8$/i.test(d.encoding)))
  parser.on('opentag', (tag) => {
    lastEvent = parser.position
    check(stack.length < 256)
    const key = word.has(tag.uri) ? tag.local : ''
    if (!stack.length) check(key === 'document')
    if (key === 'body') {
      check(stack.length === 1 && !found)
      found = body = true
    }
    stack.push(key)
    if (!body || skip) return
    if (
      ['del', 'moveFrom', 'object', 'txbxContent'].includes(key) ||
      (tag.local === 'Fallback' &&
        tag.uri === 'http://schemas.openxmlformats.org/markup-compatibility/2006')
    ) {
      skip = stack.length
      return
    }
    if (key === 'vanish' && stack.at(-2) === 'rPr' && stack.at(-3) === 'r') {
      const value = Object.values(tag.attributes).find(
        (a) => word.has(a.uri) && a.local === 'val',
      )?.value
      if (!['0', 'off', 'false'].includes(value ?? '')) hiddenRun = stack.length - 2
    }
    if (key === 'p') paragraphs++
    if (key === 't') check(stack.at(-2) === 'r')
    if (key === 'drawing' || key === 'pict') {
      drawings++
      mark(key)
    }
    if (
      (drawing.has(tag.uri) && tag.local === 'blip') ||
      (tag.uri === 'urn:schemas-microsoft-com:vml' && tag.local === 'imagedata')
    ) {
      images++
      mark('image')
    }
    if (key === 'tab') append('\t')
    if (key === 'br' || key === 'cr') append('\n')
    if (key === 'altChunk') check(false)
  })
  function text(s: string) {
    lastEvent = parser.position
    if (body && !skip && !hiddenRun && stack.at(-1) === 't') append(s)
  }
  parser.on('text', text)
  parser.on('cdata', text)
  parser.on('closetag', () => {
    lastEvent = parser.position
    const key = stack.pop()
    if (stack.length < hiddenRun) hiddenRun = 0
    if (skip) {
      if (stack.length < skip) skip = 0
      return
    }
    if (!body) return
    if (key === 'body') body = false
    if (key === 'p' || key === 'tr') append('\n')
    if (key === 'tc') append('\t')
  })
  let size = 0,
    sum = 0
  const decoder = new TextDecoder('utf-8', { fatal: true })
  async function consume(chunks: AsyncIterable<Buffer>) {
    for await (const chunk of chunks) {
      size += chunk.length
      check(size <= entry!.uncompressed)
      sum = crc32(chunk, sum)
      parser.write(decoder.decode(chunk, { stream: true }))
      check(parser.position - lastEvent <= 1024 * 1024)
    }
    parser.write(decoder.decode()).close()
    check(found && size === entry!.uncompressed && sum === crc)
  }
  const stream = createReadStream(path, { start, end: start + entry.compressed - 1 })
  if (method === 8) {
    const inflate = createInflateRaw()
    await pipeline(stream, inflate, consume)
    check(inflate.bytesWritten === entry.compressed)
  } else await pipeline(stream, consume)
  return {
    paragraphs,
    drawings,
    images,
    positions,
    positionsTruncated: images + drawings > positions.length,
  }
}

export function verifiedPart(path: string, entry: ZipDirectoryEntry) {
  check(entry.source)
  const main = entry.name
  const { offset, method, flags, crc, end } = entry.source
  const header = Buffer.alloc(30 + Buffer.byteLength(main))
  const fd = openSync(path, 'r')
  try {
    check(readSync(fd, header, 0, header.length, offset) === header.length)
  } finally {
    closeSync(fd)
  }
  check(
    header.readUInt32LE(0) === 0x04034b50 &&
      header.readUInt16LE(6) === flags &&
      header.readUInt16LE(8) === method &&
      [0, 8].includes(method) &&
      header.readUInt16LE(26) === Buffer.byteLength(main) &&
      header.toString('utf8', 30) === main,
  )
  if (!(flags & 8))
    check(
      header.readUInt32LE(14) === crc &&
        header.readUInt32LE(18) === entry.compressed &&
        header.readUInt32LE(22) === entry.uncompressed,
    )
  const start = offset + header.length + header.readUInt16LE(28)
  check(start + entry.compressed <= end)
  return { start, method, crc }
}
