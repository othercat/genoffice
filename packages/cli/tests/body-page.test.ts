import { randomBytes } from 'node:crypto'
import { Readable } from 'node:stream'
import { writeFileSync, readFileSync, rmSync } from 'node:fs'
import { join } from 'node:path'
import { Client } from '@modelcontextprotocol/sdk/client/index.js'
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js'
import { afterAll, beforeAll, expect, it } from 'vitest'
import JSZip from 'jszip'
import { convertLegacyDocToDocx } from '@genoffice/doc2docx'
import {
  buildSyntheticDoc,
  encodeChpxFkp,
  encodePictureChpx,
  SYNTHETIC_TEXT_OFFSET as fc,
} from '../../doc2docx/tests/helpers/synthetic-doc'
import { createMcpServer } from '../src/mcp/server'
import { defaultRegistry } from '../src/cli'
import { createContext, disposeContext } from '../src/mcp/run'
import { tempDir } from './helpers'

const dir = tempDir()
const ctx = createContext({
  cwd: dir,
  env: { ...process.env, GENOFFICE_ALLOWED_ROOTS: dir, GENOFFICE_AUDIT_LOG: 'off' },
  log: () => {},
})
const client = new Client({ name: 'synthetic', version: '1' })
beforeAll(async () => {
  const server = await createMcpServer(ctx, { registry: defaultRegistry() })
  const [a, b] = InMemoryTransport.createLinkedPair()
  await server.connect(a)
  await client.connect(b)
})
afterAll(async () => {
  await client.close()
  disposeContext(ctx)
  rmSync(dir, { recursive: true, force: true })
})
async function call(
  bytes: Uint8Array | string,
  options: Record<string, unknown> = {},
  fail = false,
) {
  const file = join(dir, 'sample.doc')
  writeFileSync(file, bytes)
  const r = await client.callTool({
    name: 'docs_read',
    arguments: { file, text_only: true, ...options },
  })
  const reply = (r.content as { text: string }[])[0]!.text
  expect(!!r.isError, reply.slice(0, 300)).toBe(fail)
  expect(readFileSync(file).equals(Buffer.from(bytes))).toBe(true)
  if (fail) return
  return JSON.parse(reply).detail
}
const chpx = (end: number, grpprl: Uint8Array) => [
  encodeChpxFkp([{ fcStart: fc, fcEnd: fc + end, grpprl }]),
]
it('keeps strict conversion failures separate from verified body text', async () => {
  for (const [diagnostic, options] of [
    ['bad_fkp', { chpxFkpPages: chpx(3, Uint8Array.of(0x35, 8, 1)) }],
    ['bad_stsh', { stsh: Uint8Array.of(1, 0) }],
    [
      'bad_picture',
      { chpxFkpPages: chpx(2, encodePictureChpx(5000)), dataStream: new Uint8Array(128) },
    ],
    [
      'bad_atn',
      {
        comments: [{ text: 'note', author: 'A', initials: 'A', referenceCp: 3 }],
        lcbPlcfandRef: 7,
      },
    ],
  ] satisfies [string, Parameters<typeof buildSyntheticDoc>[0]][]) {
    const bytes = buildSyntheticDoc({ pieces: [{ text: '\x01中文\x05\r' }], ...options })
    await expect(convertLegacyDocToDocx(bytes)).rejects.toMatchObject({ code: diagnostic })
    expect(await call(bytes)).toMatchObject({ diagnostic, text: '中文\n', nextOffset: null })
  }
})
it('rejects invalid pieces and encoding, and incompatible options', async () => {
  for (const opts of [
    { ccpText: 100 },
    { clx: Uint8Array.of(2) },
    { pieces: [{ text: '\ud800' }] },
  ])
    await call(buildSyntheticDoc({ pieces: [{ text: 'abc' }], ...opts }), {}, true)
  await call('{\\rtf1 test}', { full: true }, true)
  await call('{\\rtf1 test}', { text_limit: 0 }, true)
})
it('reads disguised RTF, excluding metadata, hidden, field instructions and binary data', async () => {
  const rtf = String.raw`{\rtf1\ansi\ansicpg936{\fonttbl secret}{\*\unknown private}{\v hidden}{\field{\*\fldinst secret}{\fldrslt OK}}\par \'d6\'d0\u25991?{\pict\bin3 {}}}}`
  expect(await call(rtf)).toMatchObject({
    format: 'rtf',
    text: 'OK\n中文',
    objects: { pictures: 1 },
  })
  await call(rtf.slice(0, -1), {}, true)
  await call("{\\rtf1 \\'zz}", {}, true)
})
const xml = (s: string) =>
  '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>' +
  s +
  '</w:body></w:document>'
const zip = (s: string, compression: 'DEFLATE' | 'STORE' = 'DEFLATE') =>
  new JSZip().file('word/document.xml', s).generateAsync({ type: 'nodebuffer', compression })
it('reassembles exact Unicode pages including table cells and reports drawings', async () => {
  const bytes = await zip(
    xml(
      '<w:p><w:r><w:t>😀A&amp;B</w:t><w:drawing><a:blip xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"/></w:drawing></w:r></w:p><w:tbl><w:tr><w:tc><w:p><w:r><w:t>末格</w:t></w:r></w:p></w:tc></w:tr></w:tbl>',
    ),
  )
  let offset = 0,
    out = ''
  for (let i = 0; i < 5; i++) {
    const r = await call(bytes, { text_limit: 2, text_offset: offset })
    expect(r.objects).toMatchObject({
      drawings: 1,
      images: 1,
      positions: [
        { kind: 'drawing', paragraph: 0 },
        { kind: 'image', paragraph: 0 },
      ],
    })
    out += r.text
    offset = r.nextOffset
  }
  expect(offset).toBeNull()
  expect(out).toBe('😀A&B\n末格\n\t\n')
})
it('validates through EOF even for page one, rejecting missing parts, bad CRC and DTDs', async () => {
  const bytes = await zip(xml('<w:p><w:r><w:t>abc</w:t></w:r></w:p>'), 'STORE')
  bytes[bytes.indexOf('abc')] = 100
  for (const bad of [
    bytes,
    bytes.subarray(0, -5),
    await zip(xml('').slice(0, -2)),
    await zip('<!DOCTYPE x>' + xml('')),
    await new JSZip().file('other', 'x').generateAsync({ type: 'nodebuffer' }),
  ])
    await call(bad, { text_limit: 1 }, true)
})
it('reads the last page of a six MB main part without building an editor', async () => {
  const bytes = await zip(
    xml(
      '<w:p><w:r><w:t>' + ('a'.repeat(60000) + '</w:t><w:t>').repeat(101) + 'END</w:t></w:r></w:p>',
    ),
    'STORE',
  )
  expect(await call(bytes, { text_offset: 6060000 })).toMatchObject({
    text: 'END\n',
    total: 6060004,
    nextOffset: null,
  })
})
it('distinguishes an image-only body and bounds the location list', async () => {
  const drawing =
    '<w:p><w:r><w:drawing><a:blip xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"/></w:drawing></w:r></w:p>'
  const result = await call(
    await zip(
      xml(drawing.repeat(51) + '<w:p><w:r><w:rPr><w:vanish/></w:rPr><w:t>hidden</w:t></w:r></w:p>'),
    ),
  )
  expect(result.hasBodyText).toBe(false)
  expect(result.objects).toMatchObject({ drawings: 51, images: 51, positionsTruncated: true })
  expect(result.objects.positions).toHaveLength(100)
  expect(result.objects.positions.at(-1).paragraph).toBe(49)
})
it('rejects inconsistent directory counts and out-of-range offsets', async () => {
  const bytes = await zip(xml('<w:p/>'))
  await call(bytes, { text_offset: 2 }, true)
  const end = bytes.length - 22
  for (const field of [8, 10]) bytes.writeUInt16LE(bytes.readUInt16LE(end + field) + 1, end + field)
  await call(bytes, {}, true)
})
it('accepts a redundant paragraph marker and trailing NUL padding only', async () => {
  expect(await call('{\\rtf1\\u\\uc0\\pard \\u20013\\u25991}\r\n\0')).toMatchObject({
    text: '中文',
  })
  await call('{\\rtf1\\u\\pard x}', {}, true)
  await call('{\\rtf1 body}\0hidden', {}, true)
})
it('reports the main XML ceiling before inflating a declared oversized part', async () => {
  const bytes = await zip(xml('<w:p/>'))
  const central = bytes.indexOf(
    Buffer.from('word/document.xml'),
    bytes.indexOf(Buffer.from('PK\x01\x02')),
  )
  bytes.writeUInt32LE(1024 * 1024, central - 46 + 20)
  bytes.writeUInt32LE(192 * 1024 * 1024 + 1, central - 46 + 24)
  const file = join(dir, 'oversized.docx')
  writeFileSync(file, bytes)
  const r = await client.callTool({ name: 'docs_read', arguments: { file, text_only: true } })
  expect(r.isError).toBe(true)
  expect(JSON.stringify(r.content)).toContain('docx_body_limit')
})
it.runIf(process.platform === 'darwin')(
  'rejects mixed OCR flags, broken media and invalid pages',
  async () => {
    const file = join(dir, 'scan.xlsx')
    const bytes = await new JSZip()
      .file('xl/media/image1.png', 'invalid')
      .generateAsync({ type: 'nodebuffer' })
    writeFileSync(file, bytes)
    for (const args of [
      { ocr_page: 1, text_only: true },
      { ocr_page: 0 },
      { ocr_page: 1 },
      { ocr_page: 2 },
    ]) {
      const r = await client.callTool({ name: 'docs_read', arguments: { file, ...args } })
      expect(r.isError).toBe(true)
    }
    expect(readFileSync(file)).toEqual(bytes)
  },
)
it('verifies a streamed body above 128 MiB and invalidates pages on mutation', async () => {
  // Keep the deflate ratio within the normal ZIP gate without buffering the full XML.
  const filler = Buffer.from(
    '<!--' + randomBytes(4096).toString('base64') + ' '.repeat(256 * 1024) + '--><w:r/>',
  )
  function* body() {
    const [start, end] = xml('<w:p>MARK<w:r><w:t>A😀B</w:t></w:r></w:p>').split('MARK')
    yield Buffer.from(start!)
    for (let i = 0; i < 512; i++) yield filler
    yield Buffer.from(end!)
  }
  const bytes = await new JSZip()
    .file('word/document.xml', Readable.from(body()))
    .generateAsync({ type: 'nodebuffer', compression: 'DEFLATE', compressionOptions: { level: 1 } })
  const file = join(dir, 'stream.docx')
  writeFileSync(file, bytes)
  const page = (offset: number) =>
    client.callTool({
      name: 'docs_read',
      arguments: { file, text_only: true, text_limit: 1, text_offset: offset },
    })
  const first = await page(0)
  expect(first.isError).toBeFalsy()
  expect(JSON.parse((first.content as { text: string }[])[0]!.text).detail).toMatchObject({
    text: 'A',
    total: 4,
    nextOffset: 1,
  })
  const second = await page(1)
  expect(JSON.parse((second.content as { text: string }[])[0]!.text).detail.text).toBe('😀')
  const crcOffset = bytes.lastIndexOf(Buffer.from('word/document.xml')) - 46 + 16
  bytes[crcOffset] = bytes[crcOffset]! ^ 1
  writeFileSync(file, bytes)
  expect((await page(2)).isError).toBe(true)
}, 30000)
