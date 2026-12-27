import { numbersTable } from './iwork'
import { localParts } from './recovery-zip'
import { metafileInventory, dibPng } from './metafile-inventory'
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

type InspectMetafile = (kind: number, instance: number, body: Buffer) => void
const maxImage = 16 * 1024 * 1024
function check(ok: unknown): asserts ok {
  if (!ok) throw new Error('Unsupported image container')
}

// Only descend the OfficeArt drawing group and blip store. Never scan other
// streams (including macros, OLE objects and document metadata) for signatures.
export function officeArtImages(
  data: Buffer,
  inventory?: Record<string, number>,
  inspect?: InspectMetafile,
) {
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
      if (inventory && kind >= 0xf01a && kind <= 0xf02a) {
        if (kind === 0xf01a || kind === 0xf01b) inspect?.(kind, instance, data.subarray(at, i))
        const label = new Map([
          [0xf01a, 'emf'],
          [0xf01b, 'wmf'],
          [0xf01c, 'pict'],
          [0xf01d, 'jpeg'],
          [0xf01e, 'png'],
          [0xf01f, 'dib'],
          [0xf029, 'tiff'],
          [0xf02a, 'jpeg'],
        ]).get(kind)
        if (label) inventory[label] = (inventory[label] ?? 0) + 1
      }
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

export function workbookDrawings(
  book: Buffer,
  inventory?: Record<string, number>,
  inspect?: InspectMetafile,
) {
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
  return officeArtImages(Buffer.concat(parts), inventory, inspect)
}

function pageImage(path: string, page: number, includeMetafiles: boolean, preview: boolean) {
  const format = extname(path).slice(1).toLowerCase()
  check(statSync(path).size <= 32 * 1024 * 1024)
  const bytes = readFileSync(path)
  if (preview && format === 'xlsx') {
    const { parts } = localParts(path, bytes, false)
    check(page === 1 && !parts.has('xl/workbook.xml') && !parts.has('[Content_Types].xml'))
    numbersTable(parts)
    const choices = ['preview.jpg', 'preview-web.jpg', 'preview-micro.jpg'].flatMap((k) => {
      const image = parts.get(k)
      if (!image || image.length > maxImage) return []
      const d = imageSize(image)
      return d?.mime === 'image/jpeg' && d.width * d.height <= 40000000
        ? [{ image, area: d.width * d.height }]
        : []
    })
    return { format, pages: 1, image: choices.sort((a, b) => b.area - a.area)[0]?.image }
  }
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
      if (includeMetafiles) {
        const meta = metafileInventory()
        images = workbookDrawings(Buffer.from(book), {}, meta.inspect)
        const dib = meta.bitmaps[page - images.length - 1]
        return {
          format,
          pages: images.length + meta.bitmaps.length,
          image: dib ? dibPng(dib) : images[page - 1],
        }
      }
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

type Observation = {
  text: string
  confidence: number
  bounds?: number[]
  tile?: number
  rotation?: number
}

export function reviewLines(lines: Observation[]) {
  const merged: (Observation & {
    hits: number
    observations: { tile: number; rotation: number; confidence: number }[]
  })[] = []
  const byText = new Map<string, typeof merged>()
  for (const line of [...lines].sort((a, b) => b.confidence - a.confidence)) {
    const box = line.bounds!
    check(box[2]! > box[0]! && box[3]! > box[1]!)
    const key = line.text.normalize('NFC').replace(/\s+/gu, '')
    if (!key) continue
    const group = byText.get(key) ?? []
    const match = group.find((other) => {
      const b = other.bounds!
      const area = (v: number[]) => (v[2]! - v[0]!) * (v[3]! - v[1]!)
      const overlap = (i: number) =>
        Math.max(0, Math.min(b[i + 2]!, box[i + 2]!) - Math.max(b[i]!, box[i]!))
      const common = overlap(0) * overlap(1)
      return common >= 0.4 * (area(box) + area(b) - common)
    })
    const hit = { tile: line.tile!, rotation: line.rotation!, confidence: line.confidence }
    if (match) {
      match.hits++
      match.observations.push(hit)
    } else {
      const result = { ...line, hits: 1, observations: [hit] }
      group.push(result)
      byText.set(key, group)
      merged.push(result)
    }
  }
  return merged
}

async function recognize(
  helper: string,
  image: Buffer,
  tiles: boolean,
  preview: boolean,
  review: boolean,
  region?: string,
) {
  const output = await new Promise<string>((resolve, reject) => {
    const child = execFile(
      helper,
      [
        'zh-Hans,en-US',
        preview ? '--preview' : review ? '--review' : tiles ? '--tiles' : '--page',
        ...(region ? [region] : []),
      ],
      { timeout: tiles ? 90000 : 30000, maxBuffer: 1024 * 1024 },
      (err, out) => (err ? reject(err) : resolve(out)),
    )
    child.stdin!.on('error', reject)
    child.stdin!.end(image)
  })
  const data = JSON.parse(output) as {
    revision: number
    width: number
    height: number
    region: boolean
    jpeg: string
    regions: number
    regionLines: { text: string; confidence: number; rotation: number; bounds: number[] }[]
    multiCharacterRegions: number
    rotation: number
    lines: { t: string; c: number; b: number[]; tile: number; rotation: number }[]
  }
  if (tiles)
    check(
      data.lines.every(
        (l) =>
          Array.isArray(l.b) &&
          l.b.length === 4 &&
          l.b.every((x) => x >= 0 && x <= 1) &&
          l.c >= 0 &&
          l.c <= 1 &&
          l.tile >= 1 &&
          l.tile <= (review ? 5 : 4) &&
          [0, 90, 180, 270].includes(l.rotation),
      ),
    )
  return {
    rotation: data.rotation,
    ...(review
      ? {
          visionRevision: data.revision,
          width: data.width,
          height: data.height,
          region: region ?? null,
          languages: ['zh-Hans', 'en-US'],
          passes: region ? 4 : 20,
        }
      : {}),
    ...(preview
      ? {
          jpeg: data.jpeg,
          regions: data.regions,
          regionLines: data.regionLines,
          multiCharacterRegions: data.multiCharacterRegions,
        }
      : {}),
    lines: data.lines.map(({ t, c, b, tile, rotation }) => ({
      text: t,
      confidence: c,
      ...(tiles ? { bounds: b, tile, rotation } : {}),
    })),
  }
}

export async function readOcrPage(
  path: string,
  value: string | true,
  tiles = false,
  includeMetafiles = tiles,
  preview = false,
  review = false,
  region?: string,
) {
  if (region !== undefined) {
    const v = region.split(',').map(Number)
    if (
      !review ||
      !/^([01](?:\.\d{1,12})?,){3}[01](?:\.\d{1,12})?$/.test(region) ||
      v.some((x) => x > 1) ||
      v[2]! <= v[0]! ||
      v[3]! <= v[1]!
    )
      throw new CliError(EXIT.usage, 'Invalid OCR region')
  }
  const helper = ocrHelperPath()
  if (process.platform !== 'darwin' || !helper)
    throw new CliError(EXIT.app, 'macOS Vision unavailable')
  const page = Number(value)
  if (typeof value !== 'string' || !/^[1-9]\d*$/.test(value) || !Number.isSafeInteger(page))
    throw new CliError(EXIT.usage, 'Expected a positive OCR page')
  try {
    const { format, pages, image } = pageImage(path, page, includeMetafiles, preview)
    check(image && image.length <= maxImage)
    const dimensions = imageSize(image)
    check(
      dimensions &&
        dimensions.mime !== 'image/gif' &&
        dimensions.width * dimensions.height <= 40000000,
    )
    const { rotation, lines, ...extra } = await recognize(
      helper,
      image,
      tiles,
      preview,
      review,
      region,
    )
    if (review) check(extra.visionRevision && extra.width && extra.height)
    if (preview) check(extra.jpeg?.startsWith('/9j/') && Number.isInteger(extra.regions))
    return {
      summary: 'Local Vision OCR (image order, not document layout)',
      detail: {
        format,
        page,
        pages,
        ...(tiles
          ? { diagnostic: 'review_only', coordinates: 'normalized top-left xyxy' }
          : { rotation }),
        ...(preview
          ? {
              ...extra,
              diagnostic: format === 'xlsx' ? 'numbers_preview' : 'image_preview',
              width: dimensions.width,
              height: dimensions.height,
              previewText: lines.map((l) => l.text).join('\n'),
            }
          : {}),
        nextPage: page < pages ? page + 1 : null,
        ...(review ? { ...extra, rawCount: lines.length, lines: reviewLines(lines) } : { lines }),
        text: tiles || preview ? '' : lines.map((l) => l.text).join('\n'),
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
