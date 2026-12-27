import { check } from './recovery-zip'

class Cursor {
  i = 0
  constructor(readonly b: Buffer) {}
  take(n: number) {
    const i = this.i
    check(n >= 0 && i + n <= this.b.length)
    this.i += n
    return this.b.subarray(i, this.i)
  }
  uint() {
    let v = 0
    for (let k = 0; k < 10; k++) {
      const x = this.b.readUInt8(this.i++)
      v += (x & 127) * 2 ** (7 * k)
      if (x < 128) return v
    }
    throw Error('varint')
  }
}

// IWA uses length-prefixed Snappy blocks without the framed-stream checksum.
function unpack(b: Buffer, budget: { bytes: number }) {
  const src = new Cursor(b),
    chunks: Buffer[] = []
  while (src.i < b.length) {
    check(src.take(1)[0] === 0 && chunks.length < 1024)
    const block = new Cursor(src.take(src.take(3).readUIntLE(0, 3)))
    const len = block.uint()
    check(len > 0 && len <= budget.bytes && len <= block.b.length * 100)
    budget.bytes -= len
    const out = Buffer.alloc(len)
    let pos = 0
    while (block.i < block.b.length) {
      const tag = block.take(1)[0]!,
        kind = tag & 3,
        x = tag >>> 2
      if (!kind) {
        const n = 1 + (x < 60 ? x : block.take(x - 59).readUIntLE(0, x - 59))
        check(pos + n <= len)
        block.take(n).copy(out, pos)
        pos += n
      } else {
        const n = kind === 1 ? 4 + (x & 7) : 1 + x,
          off =
            kind === 1
              ? ((tag & 224) << 3) + block.take(1)[0]!
              : block.take(kind).readUIntLE(0, kind)
        check(off > 0 && off <= pos && pos + n <= len)
        for (let k = 0; k < n; k++, pos++) out[pos] = out[pos - off]!
      }
    }
    check(pos === len)
    chunks.push(out)
  }
  return Buffer.concat(chunks)
}
function proto(b: Buffer) {
  const r = new Cursor(b),
    fields = new Map<number, (number | Buffer)[]>()
  let count = 0
  while (r.i < b.length) {
    const tag = r.uint(),
      id = Math.floor(tag / 8),
      w = tag & 7
    check(++count <= 100000 && id > 0 && id < 2 ** 29 && [0, 1, 2, 5].includes(w))
    const value = w === 0 ? r.uint() : r.take(w === 2 ? r.uint() : w === 1 ? 8 : 4)
    const a = fields.get(id) ?? []
    a.push(value)
    fields.set(id, a)
  }
  return fields
}
function num(v: unknown) {
  check(typeof v === 'number' && Number.isSafeInteger(v))
  return v
}
function buf(v: unknown) {
  check(Buffer.isBuffer(v))
  return v
}
type Fields = ReturnType<typeof proto>
function one(p: Fields, k: number) {
  const a = p.get(k)
  check(a?.length === 1)
  return a[0]
}
function nested(p: Fields, k: number) {
  return proto(buf(one(p, k)))
}
function scalar(p: Fields, k: number) {
  return num(one(p, k))
}
export function numbersTable(parts: Map<string, Buffer>) {
  check(
    ![...parts.keys()].some((k) => /^(?:xl\/|_rels\/|\[Content_Types\]\.xml$|.*\.iwph$)/i.test(k)),
  )
  check(
    [
      'Index/Document.iwa',
      'Index/Metadata.iwa',
      'Metadata/Properties.plist',
      'Metadata/DocumentIdentifier',
    ].every((k) => parts.get(k)?.length),
  )
  const messages = new Map<number, { type: number; data: Buffer }>(),
    budget = { bytes: 32 * 1024 * 1024 }
  let root: number | undefined
  for (const [name, b] of parts) {
    if (!/^Index\/.*\.iwa$/.test(name)) continue
    const r = new Cursor(unpack(b, budget))
    while (r.i < r.b.length) {
      const header = proto(r.take(r.uint())),
        id = scalar(header, 1)
      check(id > 0 && !messages.has(id) && messages.size < 50000 && !header.get(3)?.some(Boolean))
      const info = nested(header, 2),
        type = scalar(info, 1)
      messages.set(id, { type, data: r.take(scalar(info, 3)) })
      if (type === 1) {
        check(root === undefined && name === 'Index/Document.iwa')
        root = id
      }
    }
  }
  function get(id: number, type: number) {
    const m = messages.get(id)
    check(m?.type === type)
    return proto(m.data)
  }
  function linked(p: Fields, k: number, t: number) {
    return get(scalar(nested(p, k), 1), t)
  }
  check(root)
  const sheet = linked(get(root, 1), 1, 2),
    table = linked(sheet, 2, 6000),
    model = linked(table, 2, 6001)
  const rows = scalar(model, 6),
    columns = scalar(model, 7),
    store = nested(model, 4)
  const tile = linked(nested(nested(store, 3), 1), 2, 6002),
    list = linked(store, 4, 6005)
  check(scalar(list, 1) === 1 && rows > 0 && rows <= 256 && columns > 0 && columns <= 255)
  return { tile, list, rows, columns }
}

// Legacy single-tile string records only. Never return unreferenced table entries.
export function readStrings({ tile, list, rows, columns }: ReturnType<typeof numbersTable>) {
  const strings = new Map<number, Buffer>(),
    decoder = new TextDecoder('utf8', { fatal: true })
  for (const item of list.get(3) ?? []) {
    const entry = proto(buf(item)),
      id = scalar(entry, 1)
    check(!strings.has(id))
    strings.set(id, buf(one(entry, 3)))
  }
  const lines: string[] = []
  let cells = 0,
    bytes = rows * columns
  const records = tile.get(5)
  check(records?.length === rows)
  for (const [index, record] of records.entries()) {
    const row = proto(buf(record)),
      data = buf(one(row, 3)),
      offsets = buf(one(row, 4))
    check(scalar(row, 1) === index && offsets.length === 510 && !row.has(6) && !row.has(7))
    const values = Array<string>(columns).fill('')
    let pos = 0
    for (let col = 0; col < 255; col++) {
      const start = offsets.readUInt16LE(col * 2)
      if (start === 65535) continue
      check(col < columns && start === pos && pos + 28 <= data.length)
      const c = data.subarray(pos, pos + 28)
      pos += 28
      check(c[0] === 3)
      const flags = c.readUInt32LE(4)
      if (c[2] === 0 && flags === 0x86) continue
      check(c[2] === 3 && flags === 0x96)
      const value = strings.get(c.readUInt32LE(24))
      check(value)
      bytes += value.length
      check(bytes <= 4000000)
      values[col] = decoder.decode(value)
      cells++
    }
    check(pos === data.length && pos / 28 === scalar(row, 2))
    lines.push(values.join('\t'))
  }
  return { lines, cells }
}
