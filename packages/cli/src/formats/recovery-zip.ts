import { crc32, inflateRawSync } from 'node:zlib'
import { readZipDirectory, MAX_COMPRESSION_RATIO } from '../limits'

export function check(ok: unknown): asserts ok {
  if (!ok) throw new Error('Unverified Office part')
}

// No signature search or extraction to disk. A truncated final payload cannot
// contribute bytes. Never step past an ambiguous or invalid local record.
export function localParts(path: string, b: Buffer, salvage: boolean) {
  const dir = readZipDirectory(path, 10000, true)
  check(salvage || dir)
  const entries = new Map(dir?.entries.map((e) => [e.source!.offset, e]))
  check(!dir || (dir.count <= 10000 && entries.size === dir.entries.length))
  const names = new Set<string>(),
    parts = new Map<string, Buffer>()
  let total = 0,
    i = 0,
    truncated = false
  const decode = new TextDecoder('utf-8', { fatal: true, ignoreBOM: true })
  while (i < b.length) {
    if (i + 4 <= b.length && b.readUInt32LE(i) === 0x02014b50) break
    check(i + 30 <= b.length && b.readUInt32LE(i) === 0x04034b50)
    const flags = b.readUInt16LE(i + 6),
      method = b.readUInt16LE(i + 8),
      crc = b.readUInt32LE(i + 14)
    const size = b.readUInt32LE(i + 18),
      length = b.readUInt32LE(i + 22)
    const nl = b.readUInt16LE(i + 26),
      end = i + 30 + nl,
      start = end + b.readUInt16LE(i + 28)
    check(
      (flags & ~0x806) === 0 && (method === 8 || (method === 0 && size === length && !(flags & 6))),
    )
    check(nl > 0 && nl <= 1024 && start <= b.length && names.size < 10000)
    const name = decode.decode(b.subarray(i + 30, end))
    check(
      !/[\p{Cc}\\:%?#]/u.test(name) &&
        !name
          .replace(/\/$/, '')
          .split('/')
          .some((s) => !s || s === '.' || s === '..'),
    )
    const key = name.normalize('NFC').toLowerCase()
    check(!names.has(key))
    names.add(key)
    for (let p = end; p < start;) {
      check(p + 4 <= start && ![0x9901, 0x7075].includes(b.readUInt16LE(p)))
      if (b.readUInt16LE(p) === 1)
        check(
          dir &&
            p + 20 <= start &&
            b.readUInt16LE(p + 2) === 16 &&
            b.readBigUInt64LE(p + 4) === BigInt(length) &&
            b.readBigUInt64LE(p + 12) === BigInt(size),
        )
      p += 4 + b.readUInt16LE(p + 2)
      check(p <= start)
    }
    total += length
    check(
      length <= 32 * 1024 * 1024 &&
        total <= 64 * 1024 * 1024 &&
        length <= Math.max(1, size) * MAX_COMPRESSION_RATIO,
    )
    if (start + size > b.length) {
      check(salvage && !dir)
      truncated = true
      break
    }
    if (name.endsWith('/')) check(!length && !size && !crc)
    else if (dir) {
      const e = entries.get(i)
      check(
        e &&
          e.name === name &&
          e.compressed === size &&
          e.uncompressed === length &&
          e.source?.flags === flags &&
          e.source.method === method &&
          e.source.crc === crc &&
          start + size <= e.source.end,
      )
      entries.delete(i)
    }
    let data: Buffer = b.subarray(start, start + size)
    if (method === 8) {
      const result = inflateRawSync(data, {
        maxOutputLength: Math.max(1, length),
        info: true,
      }) as unknown as { buffer: Buffer; engine: { bytesWritten: number } }
      check(result.engine.bytesWritten === size)
      data = result.buffer
    }
    check(data.length === length && crc32(data) === crc)
    if (!name.endsWith('/')) parts.set(name, data)
    i = start + size
  }
  check(
    parts.size &&
      !entries.size &&
      (!dir || (names.size === dir.count && i === dir.entries[0]?.source?.end)),
  )
  return { parts, truncated, central: !!dir }
}
