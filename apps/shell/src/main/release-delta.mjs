// Version 1 stores the literal bytes of the new ZIP plus a table of
// (destination offset, SHA-256) for compressed members found in both ZIPs.
// ZIP headers, timestamps and the directory are always taken from the target.
// No paths or executable commands are read from a delta.
import { createHash } from 'node:crypto'
import { open } from 'node:fs/promises'

const maxEntries = 16_384
const entryBytes = 36
const minPayload = 8192

async function read(file, offset, length) {
  const buf = Buffer.alloc(length)
  let n = 0
  while (n < length) {
    const { bytesRead } = await file.read(buf, n, length - n, offset + n)
    if (!bytesRead) throw new Error('Truncated release data')
    n += bytesRead
  }
  return buf
}

async function transfer(source, offset, length, send, check) {
  while (length > 0) {
    check()
    const n = Math.min(length, 512 * 1024)
    await send(await read(source, offset, n))
    offset += n
    length -= n
  }
}

// Only index classic, single-disk ZIPs produced locally by ditto. The
// central directory supplies lengths even for streamed data descriptors.
async function payloads(file, check) {
  const { size } = await file.stat()
  if (size < 22 || size > 0xffffffff) throw new Error('Unsupported ZIP size')
  const end = await read(file, size - 22, 22)
  const bytes = end.readUInt32LE(12)
  const start = end.readUInt32LE(16)
  if (end.readUInt32LE(0) !== 0x06054b50 || bytes > 32 * 1024 * 1024 || start + bytes !== size - 22)
    throw new Error('Unsupported ZIP directory')
  const directory = await read(file, start, bytes)
  const entries = []
  for (let p = 0; p < bytes;) {
    if (directory.readUInt32LE(p) !== 0x02014b50) throw new Error('Invalid ZIP entry')
    const length = directory.readUInt32LE(p + 20)
    const local = directory.readUInt32LE(p + 42)
    p +=
      46 +
      directory.readUInt16LE(p + 28) +
      directory.readUInt16LE(p + 30) +
      directory.readUInt16LE(p + 32)
    if (length < minPayload) continue
    const header = await read(file, local, 30)
    const offset = local + 30 + header.readUInt16LE(26) + header.readUInt16LE(28)
    if (header.readUInt32LE(0) !== 0x04034b50 || offset + length > start)
      throw new Error('Invalid ZIP payload')
    entries.push({ offset, length })
  }
  entries.sort((a, b) => a.offset - b.offset)
  let last = 0
  for (const entry of entries) {
    if (entry.offset < last) throw new Error('Overlapping ZIP entries')
    last = entry.offset + entry.length
    const hash = createHash('sha256')
    await transfer(file, entry.offset, entry.length, (data) => hash.update(data), check)
    entry.digest = hash.digest('hex')
  }
  return entries
}

async function withFiles(base, input, output, run) {
  const files = []
  try {
    files.push(await open(base, 'r'))
    files.push(await open(input, 'r'))
    files.push(await open(output, 'wx', 0o600))
    await run(...files)
  } finally {
    await Promise.all(files.map((f) => f.close()))
  }
}

export function makeDelta(baseZip, newZip, delta) {
  const check = () => {}
  return withFiles(baseZip, newZip, delta, async (base, target, out) => {
    const known = new Set((await payloads(base, check)).map((x) => x.digest))
    const matches = (await payloads(target, check)).filter((x) => known.has(x.digest))
    if (matches.length > maxEntries) throw new Error('Too many delta records')
    const header = Buffer.alloc(8 + entryBytes * matches.length)
    header.write('GOZ1')
    header.writeUInt32LE(matches.length, 4)
    matches.forEach(({ offset, digest }, i) => {
      header.writeUInt32LE(offset, 8 + i * entryBytes)
      header.write(digest, 12 + i * entryBytes, 32, 'hex')
    })
    await out.writeFile(header)
    let cursor = 0
    for (const { offset, length } of matches) {
      await transfer(target, cursor, offset - cursor, (b) => out.writeFile(b), check)
      cursor = offset + length
    }
    await transfer(
      target,
      cursor,
      (await target.stat()).size - cursor,
      (b) => out.writeFile(b),
      check,
    )
  })
}

export function restoreDelta(baseZip, delta, newZip, expectedSize, check = () => {}) {
  return withFiles(baseZip, delta, newZip, async (base, patch, out) => {
    const prefix = await read(patch, 0, 8)
    const count = prefix.readUInt32LE(4)
    if (
      prefix.toString('ascii', 0, 4) !== 'GOZ1' ||
      !count ||
      count > maxEntries ||
      !Number.isSafeInteger(expectedSize) ||
      expectedSize < 1 ||
      expectedSize > 0xffffffff
    )
      throw new Error('Invalid delta header')
    const table = await read(patch, 8, count * entryBytes)
    const local = new Map((await payloads(base, check)).map((x) => [x.digest, x]))
    const patchSize = (await patch.stat()).size
    let pos = 8 + table.length,
      cursor = 0
    const literal = async (end) => {
      const length = end - cursor
      if (length < 0 || end > expectedSize || pos + length > patchSize)
        throw new Error('Invalid delta range')
      await transfer(patch, pos, length, (b) => out.writeFile(b), check)
      pos += length
      cursor = end
    }
    for (let i = 0; i < table.length; i += entryBytes) {
      const block = local.get(table.toString('hex', i + 4, i + entryBytes))
      if (!block) throw new Error('Installed files differ from the delta base')
      await literal(table.readUInt32LE(i))
      if (cursor + block.length > expectedSize) throw new Error('Delta exceeds release size')
      await transfer(base, block.offset, block.length, (b) => out.writeFile(b), check)
      cursor += block.length
    }
    await literal(expectedSize)
    if (pos !== patchSize) throw new Error('Trailing delta data')
  })
}
