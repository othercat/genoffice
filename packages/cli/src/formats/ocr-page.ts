import { execFile } from 'node:child_process'
import { readFileSync, statSync } from 'node:fs'
import { extname } from 'node:path'
import { crc32, inflateRawSync } from 'node:zlib'
import { openOle2Container } from '@genoffice/doc2docx'
import { readZipDirectory } from '../limits'
import { ocrHelperPath } from '../resources'
import { CliError, EXIT } from '../result'
import { verifiedPart } from './docx-body'
import { imageSize } from './image-size'

const maxImage = 16 * 1024 * 1024
function check(ok: unknown): asserts ok {
  if (!ok) throw new Error('Unsupported image container')
}

// Only descend the OfficeArt drawing group and blip store. Never scan other
// streams (including macros, OLE objects and document metadata) for signatures.
export function officeArtImages(data: Buffer) {
  const images: Buffer[] = []
  function walk(start: number, end: number, depth: number) {
    check(depth <= 4)
    for (let i = start; i < end;) {
      check(i + 8 <= end)
      const kind = data.readUInt16LE(i + 2),
        instance = data.readUInt16LE(i) >>> 4
      const at = i + 8
      i = at + data.readUInt32LE(i + 4)
      check(i <= end)
      if (kind === 0xf000 || kind === 0xf001) walk(at, i, depth + 1)
      else if (kind === 0xf007) {
        check(at + 36 <= i)
        const child = at + 36 + data[at + 33]!
        check(child <= i)
        if (child < i) walk(child, i, depth + 1)
      } else if ([0xf01d, 0xf01e, 0xf02a].includes(kind)) {
        const offset = at + ([0x46b, 0x6e3, 0x6e1].includes(instance) ? 33 : 17)
        check(offset < i && images.length < 1000)
        images.push(data.subarray(offset, i))
      }
    }
  }
  walk(0, data.length, 0)
  return images
}

export function workbookDrawings(book: Buffer) {
  const parts: Buffer[] = []
  let drawing = false
  for (let i = 0; i < book.length;) {
    check(i + 4 <= book.length)
    const kind = book.readUInt16LE(i),
      size = book.readUInt16LE(i + 2)
    i += 4
    check(kind !== 0x2f && i + size <= book.length) // FILEPASS
    drawing = kind === 0xeb || (drawing && kind === 0x3c)
    if (drawing) {
      check(parts.length < 16384)
      parts.push(book.subarray(i, i + size))
    }
    if (kind === 0x0a) break // end of workbook globals
    i += size
  }
  return officeArtImages(Buffer.concat(parts))
}

function pageImage(path: string, page: number) {
  const format = extname(path).slice(1).toLowerCase()
  check(statSync(path).size <= 32 * 1024 * 1024)
  const bytes = readFileSync(path)
  if (['png', 'jpg', 'jpeg'].includes(format)) {
    check(page === 1)
    return { format, pages: 1, image: bytes }
  }
  if (format === 'xls' || format === 'ppt') {
    const opened = openOle2Container(bytes)
    check(opened.ok)
    const c = opened.container
    check(!c.streams().some((s) => /(^|\/)(encryptedpackage|encryptioninfo)$/i.test(s)))
    let images: Buffer[]
    if (format === 'xls') {
      const book = c.stream('Workbook') ?? c.stream('Book')
      check(book)
      images = workbookDrawings(Buffer.from(book))
    } else {
      const user = c.stream('Current User'),
        pictures = c.stream('Pictures')
      check(
        c.stream('PowerPoint Document') &&
          user &&
          pictures &&
          Buffer.from(user).readUInt32LE(12) === 0xe391c05f,
      )
      images = officeArtImages(Buffer.from(pictures))
    }
    return { format, pages: images.length, image: images[page - 1] }
  }
  const prefix =
    format === 'docx' ? 'word' : format === 'xlsx' ? 'xl' : format === 'pptx' ? 'ppt' : null
  check(prefix)
  const dir = readZipDirectory(path, 10000, true)
  check(dir && new Set(dir.entries.map((e) => e.name)).size === dir.entries.length)
  const folder = prefix + '/media/'
  const media = dir.entries
    .filter((e) => e.name.startsWith(folder) && /^[^/\\]+$/.test(e.name.slice(folder.length)))
    .sort((a, b) => a.name.localeCompare(b.name, 'en', { numeric: true }))
  const entry = media[page - 1]
  check(entry && entry.uncompressed > 0 && entry.uncompressed <= maxImage)
  const { start, method, crc } = verifiedPart(path, entry)
  const raw = bytes.subarray(start, start + entry.compressed)
  const image = method === 8 ? inflateRawSync(raw, { maxOutputLength: entry.uncompressed }) : raw
  check(image.length === entry.uncompressed && crc32(image) === crc)
  return { format, pages: media.length, image }
}

async function recognize(helper: string, image: Buffer) {
  const output = await new Promise<string>((resolve, reject) => {
    const child = execFile(
      helper,
      ['zh-Hans,en-US', '--page'],
      { timeout: 30000, maxBuffer: 1024 * 1024 },
      (err, out) => (err ? reject(err) : resolve(out)),
    )
    child.stdin!.on('error', reject)
    child.stdin!.end(image)
  })
  const data = JSON.parse(output) as { rotation: number; lines: { t: string; c: number }[] }
  return {
    rotation: data.rotation,
    lines: data.lines.map(({ t, c }) => ({ text: t, confidence: c })),
  }
}

export async function readOcrPage(path: string, value: string | true) {
  const helper = ocrHelperPath()
  if (process.platform !== 'darwin' || !helper)
    throw new CliError(EXIT.app, 'macOS Vision unavailable')
  const page = Number(value)
  if (typeof value !== 'string' || !/^[1-9]\d*$/.test(value) || !Number.isSafeInteger(page))
    throw new CliError(EXIT.usage, 'Expected a positive OCR page')
  try {
    const { format, pages, image } = pageImage(path, page)
    check(image && image.length <= maxImage)
    const dimensions = imageSize(image)
    check(
      dimensions &&
        dimensions.mime !== 'image/gif' &&
        dimensions.width * dimensions.height <= 40000000,
    )
    const { rotation, lines } = await recognize(helper, image)
    return {
      summary: 'Local Vision OCR (image order, not document layout)',
      detail: {
        format,
        page,
        pages,
        rotation,
        nextPage: page < pages ? page + 1 : null,
        lines,
        text: lines.map((l) => l.text).join('\n'),
      },
    }
  } catch {
    throw new CliError(
      EXIT.file,
      'Cannot verify or recognize this image page',
      { diagnostic: 'ocr_unavailable' },
      { reason: 'unsupported' },
    )
  }
}
