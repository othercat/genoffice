import { binarySources, type SourceSheet } from './biff-sources'
import { numbersTable, readStrings } from './iwork'
import { metafileInventory } from './metafile-inventory'
import { readFileSync, statSync } from 'node:fs'
import { posix } from 'node:path'
import { openOle2Container } from '@genoffice/doc2docx'
import { SaxesParser } from 'saxes'
import { CliError, EXIT } from '../result'
import { workbookDrawings } from './ocr-page'
import { check, localParts } from './recovery-zip'

const base = 'http://schemas.openxmlformats.org/'
const sheet = base + 'spreadsheetml/2006/main',
  pres = base + 'presentationml/2006/main',
  art = base + 'drawingml/2006/main'
const office = base + 'officeDocument/2006/relationships',
  rel = base + 'package/2006/relationships'
const types = base + 'package/2006/content-types'
type Part = {
  name: string
  uri: string
  attrs: Record<string, string>
  children: Part[]
  text: string
}
function xml(bytes: Buffer | undefined) {
  check(bytes && bytes.length <= 16 * 1024 * 1024)
  const parser = new SaxesParser({ xmlns: true })
  const stack: Part[] = []
  let root: Part | undefined,
    n = 0
  parser.on('xmldecl', (d) => check(!d.encoding || d.encoding.toLowerCase() === 'utf-8'))
  parser.on('doctype', () => check(false))
  parser.on('opentag', (tag) => {
    check(++n <= 300000 && stack.length < 96)
    const attrs: Record<string, string> = Object.create(null)
    for (const a of Object.values(tag.attributes)) {
      if (!a.uri) attrs[a.local] = a.value
      if (a.uri === office && a.local === 'id') attrs['r:id'] = a.value
    }
    const node: Part = { name: tag.local, uri: tag.uri, attrs, children: [], text: '' }
    if (stack.length) stack.at(-1)!.children.push(node)
    else root = node
    stack.push(node)
  })
  const append = (s: string) => {
    if (stack.length) stack.at(-1)!.text += s
  }
  parser.on('text', append)
  parser.on('cdata', append)
  parser.on('closetag', () => {
    stack.pop()
  })
  parser.write(new TextDecoder('utf-8', { fatal: true }).decode(bytes)).close()
  check(root && !stack.length)
  return root
}
function children(node: Part, uri: string, name: string) {
  return node.children.filter((c) => c.uri === uri && c.name === name)
}
function one(node: Part, uri: string, name: string) {
  const list = children(node, uri, name)
  check(list.length === 1)
  return list[0]!
}
function visit(node: Part, fn: (p: Part) => void) {
  fn(node)
  for (const c of node.children) visit(c, fn)
}
function rich(p: Part) {
  return p.children
    .map((c) =>
      c.uri !== sheet
        ? ''
        : c.name === 't'
          ? c.text
          : c.name === 'r'
            ? one(c, sheet, 't').text
            : '',
    )
    .join('')
}
type Parts = Map<string, Buffer>
function validRef(ref: string | undefined) {
  check(ref && /^[A-Z]{1,3}[1-9]\d{0,6}$/.test(ref))
  const col = ref.match(/^[A-Z]+/)![0]
  check((col.length < 3 || col <= 'XFD') && Number(ref.slice(col.length)) <= 1048576)
  return ref
}
function stringTable(bytes: Buffer | undefined) {
  check(bytes)
  try {
    return { root: xml(bytes), repaired: 0 }
  } catch {
    // Only infer missing </si> between complete text runs. Reparse the entire
    // table and require an independent uniqueCount before accepting any index.
    const raw = new TextDecoder('utf8', { fatal: true }).decode(bytes)
    check(!raw.includes('<!') && !raw.includes('<?', 1))
    let open = false,
      repaired = 0
    const fixed = raw.replace(/<si>|<\/si>|<\/sst>/g, (token, i: number) => {
      if (token === '</si>') {
        check(open)
        open = false
        return token
      }
      let prefix = ''
      if (open) {
        check(
          /(?:<\/t>|<\/r>|<phoneticPr [^<>]*\/>|<t\s*\/>)\s*$/.test(
            raw.slice(Math.max(0, i - 512), i),
          ) && ++repaired <= 64,
        )
        prefix = '</si>'
      }
      open = token === '<si>'
      return prefix + token
    })
    const root = xml(Buffer.from(fixed))
    check(repaired && Number(root.attrs.uniqueCount) === children(root, sheet, 'si').length)
    return { root, repaired }
  }
}
function xmlSources(parts: Parts, cells: boolean) {
  const main = 'xl/workbook.xml',
    { rels, verify } = graph(parts, main, 'spreadsheetml.sheet.main')
  const root = xml(parts.get(main))
  check(root.name === 'workbook' && root.uri === sheet)
  const ss = [...rels.values()].filter((r) => r.kind === office + '/sharedStrings')
  let strings: string[] = [],
    repaired = 0
  if (cells && ss.length) {
    check(ss.length === 1)
    const target = ss[0]!.target
    verify(target, 'spreadsheetml.sharedStrings')
    const s = stringTable(parts.get(target))
    check(s.root.name === 'sst' && s.root.uri === sheet)
    strings = children(s.root, sheet, 'si').map(rich)
    repaired = s.repaired
  }
  const sheets: SourceSheet[] = [],
    targets = new Set<string>(),
    names = new Set<string>(),
    owned = new Set<string>()
  const items = children(one(root, sheet, 'sheets'), sheet, 'sheet')
  check(items.length && items.length <= 1024)
  for (const item of items) {
    const sheetName = item.attrs.name,
      r = rels.get(item.attrs['r:id']!)
    check(
      sheetName &&
        sheetName.length <= 64 &&
        !names.has(sheetName.toLowerCase()) &&
        r &&
        !targets.has(r.target),
    )
    names.add(sheetName.toLowerCase())
    targets.add(r.target)
    const w: SourceSheet = {
      sheet: sheetName,
      sheetIndex: sheets.length + 1,
      status: 'relationship',
      entries: [],
      formulas: 0,
      skipped: 0,
    }
    sheets.push(w)
    try {
      check(r.kind === office + '/worksheet')
      verify(r.target, 'spreadsheetml.worksheet')
      w.status = 'worksheet'
      const ws = xml(parts.get(r.target))
      check(ws.uri === sheet && ws.name === 'worksheet')
      if (cells) {
        w.status = 'cell'
        const seen = new Set<string>()
        for (const row of children(one(ws, sheet, 'sheetData'), sheet, 'row')) {
          for (const c of children(row, sheet, 'c')) {
            const ref = validRef(c.attrs.r)
            check(!seen.has(ref) && (!row.attrs.r || ref.replace(/^\D+/, '') === row.attrs.r))
            seen.add(ref)
            if (children(c, sheet, 'f').length) {
              w.formulas++
              continue
            }
            const type = c.attrs.t ?? 'n',
              vs = children(c, sheet, 'v')
            check(vs.length <= 1)
            let value = type === 'inlineStr' ? rich(one(c, sheet, 'is')) : vs[0]?.text
            if (!value) continue
            if (type === 's') {
              check(/^\d+$/.test(value))
              value = strings[Number(value)]
              check(value !== undefined)
            } else if (!['inlineStr', 'n', 'str', 'b', 'd'].includes(type)) {
              w.skipped++
              continue
            }
            if (value.trim()) w.entries.push({ kind: 'cell', type, ref, value })
          }
        }
      } else {
        w.status = 'object'
        const file = posix.join(
          posix.dirname(r.target),
          '_rels',
          posix.basename(r.target) + '.rels',
        )
        if (parts.has(file))
          for (const [id, { kind, target }] of links(parts, r.target)) {
            if (kind !== office + '/comments' && kind !== office + '/drawing') continue
            if (owned.has(target)) throw new RangeError()
            owned.add(target)
            const part = xml(parts.get(target))
            if (kind === office + '/comments') {
              check(part.uri === sheet && part.name === 'comments')
              for (const c of children(one(part, sheet, 'commentList'), sheet, 'comment')) {
                const value = rich(one(c, sheet, 'text')),
                  ref = validRef(c.attrs.ref)
                if (value.trim()) w.entries.push({ kind: 'comment', ref, value })
              }
            } else {
              check(one(ws, sheet, 'drawing').attrs['r:id'] === id)
              const xdr = base + 'drawingml/2006/spreadsheetDrawing',
                ids = new Set<number>()
              check(part.uri === xdr && part.name === 'wsDr')
              visit(part, (sp) => {
                if (sp.uri !== xdr || sp.name !== 'sp') return
                const objectId = Number(one(one(sp, xdr, 'nvSpPr'), xdr, 'cNvPr').attrs.id)
                check(Number.isSafeInteger(objectId) && objectId > 0 && !ids.has(objectId))
                ids.add(objectId)
                let paragraph = 0
                for (const body of children(sp, xdr, 'txBody'))
                  for (const p of children(body, art, 'p')) {
                    paragraph++
                    const value = children(p, art, 'r')
                      .map((c) => one(c, art, 't').text)
                      .join('')
                    if (value.trim()) w.entries.push({ kind: 'shape', objectId, paragraph, value })
                  }
              })
            }
          }
      }
      w.status = 'ok'
    } catch (e) {
      if (e instanceof RangeError) throw e
      w.entries = []
    }
  }
  return { sheets, repaired }
}
function sourcePage(path: string, b: Buffer, cells: boolean, offset: number, limit: number) {
  const binary = /\.xls$/i.test(path)
  const { sheets, repaired } = binary
    ? { sheets: binarySources(b, cells), repaired: 0 }
    : xmlSources(localParts(path, b, false).parts, cells)
  const records: Record<string, unknown>[] = []
  let total = 0,
    size = 0,
    full = false
  const stats = sheets.map(({ entries, ...s }) => {
    for (const entry of entries) {
      if (total++ < offset || full) continue
      size += entry.value.length + s.sheet.length + 128
      if (records.length >= Math.min(limit, 1000) || (records.length && size > 160000)) {
        full = true
        continue
      }
      records.push({ ...entry, sheet: s.sheet, sheetIndex: s.sheetIndex })
    }
    return { ...s, count: entries.length }
  })
  check(offset <= total)
  return {
    summary: 'Located native records, limited coverage',
    detail: {
      diagnostic: cells ? 'located_cells' : 'located_objects',
      source: binary ? 'biff8' : 'ooxml',
      repaired,
      records,
      sheets: stats,
      total,
      offset,
      nextOffset: full ? offset + records.length : null,
      incomplete: true,
      text: '',
    },
  }
}
function links(parts: Parts, source: string) {
  const file = source
    ? posix.join(posix.dirname(source), '_rels', posix.basename(source) + '.rels')
    : '_rels/.rels'
  const root = xml(parts.get(file))
  check(root.name === 'Relationships' && root.uri === rel)
  const map = new Map<string, { kind: string; target: string }>()
  for (const r of children(root, rel, 'Relationship')) {
    const { Id, Type, Target, TargetMode } = r.attrs
    check(Id && Type && Target && !map.has(Id))
    if (TargetMode === 'External') {
      map.set(Id, { kind: 'external', target: '' })
      continue
    }
    check(
      (!TargetMode || TargetMode === 'Internal') &&
        !/[\\:%?#]/.test(Target) &&
        !Target.startsWith('//'),
    )
    const target = posix.normalize(
      Target.startsWith('/') ? Target.slice(1) : posix.join(posix.dirname(source), Target),
    )
    check(!target.startsWith('../') && target !== '..')
    map.set(Id, { kind: Type, target })
  }
  return map
}
function graph(parts: Parts, main: string, kind: string) {
  const roots = [...links(parts, '').values()].filter((r) => r.kind === office + '/officeDocument')
  check(roots.length === 1 && roots[0]!.target === main)
  const manifest = xml(parts.get('[Content_Types].xml'))
  check(manifest.name === 'Types' && manifest.uri === types)
  const overrides = new Map<string, string>()
  for (const o of children(manifest, types, 'Override')) {
    const { PartName, ContentType } = o.attrs
    check(PartName && ContentType && !overrides.has(PartName))
    overrides.set(PartName, ContentType)
  }
  const verify = (name: string, type: string) => {
    check(
      overrides.get('/' + name) ===
        'application/vnd.openxmlformats-officedocument.' + type + '+xml',
    )
  }
  verify(main, kind)
  return { rels: links(parts, main), verify }
}
function presentation(parts: Parts, add: (s: string) => void) {
  const main = 'ppt/presentation.xml'
  let slides: string[] = []
  const orphan = !parts.has(main)
  if (orphan) {
    check(
      !parts.has('_rels/.rels') &&
        !parts.has('ppt/_rels/presentation.xml.rels') &&
        !parts.has('[Content_Types].xml'),
    )
    slides = [...parts.keys()]
      .filter((s) => /^ppt\/slides\/slide[1-9]\d*\.xml$/.test(s))
      .sort((a, b) => a.localeCompare(b, 'en', { numeric: true }))
  } else {
    const { rels, verify } = graph(parts, main, 'presentationml.presentation.main')
    const root = xml(parts.get(main))
    check(root.uri === pres && root.name === 'presentation')
    for (const id of children(one(root, pres, 'sldIdLst'), pres, 'sldId')) {
      const r = rels.get(id.attrs['r:id']!)
      check(r?.kind === office + '/slide')
      verify(r.target, 'presentationml.slide')
      slides.push(r.target)
    }
  }
  check(slides.length && new Set(slides).size === slides.length)
  for (const s of slides) {
    const root = xml(parts.get(s))
    check(root.uri === pres && root.name === 'sld')
    const tree = one(one(root, pres, 'cSld'), pres, 'spTree')
    visit(tree, (p) => {
      if (p.uri === art && p.name === 'p')
        add(
          p.children
            .map((c) => (c.uri === art && c.name === 'r' ? one(c, art, 't').text : ''))
            .join(''),
        )
    })
  }
  return {
    diagnostic: orphan ? 'unlinked_slide_candidates' : 'linked_slides',
    counts: { slides: slides.length },
    uncovered: orphan ? ['membership', 'order', 'notes', 'media'] : ['notes', 'media'],
  }
}
function workbook(parts: Parts, add: (s: string) => void) {
  const main = 'xl/workbook.xml'
  const { rels, verify } = graph(parts, main, 'spreadsheetml.sheet.main')
  const root = xml(parts.get(main))
  check(root.name === 'workbook' && root.uri === sheet)
  const ss = [...rels.values()].filter((r) => r.kind === office + '/sharedStrings')
  check(ss.length <= 1)
  let strings: string[] = []
  if (ss.length) {
    const target = ss[0]!.target
    verify(target, 'spreadsheetml.sharedStrings')
    const s = xml(parts.get(target))
    check(s.name === 'sst' && s.uri === sheet)
    strings = children(s, sheet, 'si').map(rich)
  }
  const seen = new Set<string>()
  let cells = 0
  for (const item of children(one(root, sheet, 'sheets'), sheet, 'sheet')) {
    const r = rels.get(item.attrs['r:id']!)
    check(r?.kind === office + '/worksheet' && !seen.has(r.target))
    seen.add(r.target)
    verify(r.target, 'spreadsheetml.worksheet')
    const ws = xml(parts.get(r.target))
    check(ws.uri === sheet && ws.name === 'worksheet')
    for (const row of children(one(ws, sheet, 'sheetData'), sheet, 'row')) {
      for (const cell of children(row, sheet, 'c')) {
        if (children(cell, sheet, 'f').length) continue
        const t = cell.attrs.t
        if (t === 'inlineStr') {
          add(rich(one(cell, sheet, 'is')))
          cells++
          continue
        }
        const vs = children(cell, sheet, 'v')
        check(vs.length <= 1)
        const v = vs[0]?.text
        if (!v) continue
        if (t === 's') {
          check(/^\d+$/.test(v) && strings[Number(v)] !== undefined)
          add(strings[Number(v)]!)
        } else if (!t || ['n', 'str', 'd', 'b'].includes(t)) add(v)
        else continue
        cells++
      }
    }
  }
  check(seen.size)
  return {
    diagnostic: 'linked_cells',
    counts: { sheets: seen.size, cells },
    uncovered: ['formulas', 'objects', 'formatting'],
  }
}

function objects(parts: Parts, add: (s: string) => void) {
  const names = [...parts.keys()]
  const count = (re: RegExp) => names.filter((n) => re.test(n)).length
  if (!parts.has('xl/workbook.xml')) {
    const iwa = count(/^Index\/.*\.iwa$/)
    if (iwa) {
      try {
        const table = numbersTable(parts)
        const { lines, cells } = readStrings(table)
        for (const line of lines) add(line)
        return {
          diagnostic: 'numbers_linked_strings',
          counts: { iwa, rows: table.rows, columns: table.columns, cells },
          uncovered: ['styles', 'other_objects'],
        }
      } catch {
        /* unsupported variant */
      }
    }
    return {
      diagnostic: 'no_standard_workbook',
      counts: {
        parts: names.length,
        iwa,
        plist: count(/\.plist$/),
        jpeg: count(/\.jpe?g$/i),
        packageRelationships: count(/^_rels\/\.rels$/),
        contentTypes: count(/^\[Content_Types\]\.xml$/),
      },
      uncovered: ['nonstandard_package'],
    }
  }
  const counts = {
    worksheets: count(/^xl\/worksheets\/[^/]+\.xml$/),
    drawings: count(/^xl\/drawings\/[^/]+\.xml$/),
    vml: count(/\.vml$/),
    comments: 0,
    threaded: count(/^xl\/threadedComments\//),
    controls: count(/^xl\/ctrlProps\//),
    activeX: count(/^xl\/activeX\/[^/]+\.xml$/),
    media: count(/^xl\/media\//),
    embedded: count(/^xl\/embeddings\//),
    macros: count(/^xl\/vbaProject\.bin$/i),
    charts: count(/^xl\/charts\/chart\d+\.xml$/),
    shapes: 0,
    pictures: 0,
    headers: 0,
  }
  const uncovered = ['cells', 'unlinked_parts']
  const main = 'xl/workbook.xml',
    root = xml(parts.get(main))
  check(root.name === 'workbook' && root.uri === sheet)
  const rels = links(parts, main),
    seen = new Set<string>(),
    sheets = new Set<string>()
  const roots = [...links(parts, '').values()].filter((r) => r.kind === office + '/officeDocument')
  check(roots.length === 1 && roots[0]!.target === main)
  for (const item of children(one(root, sheet, 'sheets'), sheet, 'sheet')) {
    const ws = rels.get(item.attrs['r:id']!)
    if (ws?.kind !== office + '/worksheet') {
      uncovered.push('other_sheet')
      continue
    }
    check(!sheets.has(ws.target))
    sheets.add(ws.target)
    const w = xml(parts.get(ws.target))
    check(w.name === 'worksheet' && w.uri === sheet)
    counts.headers += children(w, sheet, 'headerFooter').length
    if (
      !parts.has(posix.join(posix.dirname(ws.target), '_rels', posix.basename(ws.target) + '.rels'))
    )
      continue
    for (const { kind, target } of links(parts, ws.target).values()) {
      if (![office + '/comments', office + '/drawing'].includes(kind) || seen.has(target)) continue
      seen.add(target)
      if (kind === office + '/comments') {
        check(/^xl\/comments\d*\.xml$/.test(target))
        const c = xml(parts.get(target))
        check(c.uri === sheet && c.name === 'comments')
        for (const comment of children(one(c, sheet, 'commentList'), sheet, 'comment')) {
          counts.comments++
          add(rich(one(comment, sheet, 'text')))
        }
      } else if (kind === office + '/drawing') {
        check(/^xl\/drawings\/drawing\d+\.xml$/.test(target))
        const drawing = xml(parts.get(target))
        const xdr = base + 'drawingml/2006/spreadsheetDrawing'
        check(drawing.uri === xdr && drawing.name === 'wsDr')
        visit(drawing, (p) => {
          if (p.uri === xdr && p.name === 'sp') counts.shapes++
          if (p.uri === xdr && p.name === 'pic') counts.pictures++
          if (p.uri === art && p.name === 'p')
            add(
              children(p, art, 'r')
                .map((c) => one(c, art, 't').text)
                .join(''),
            )
        })
      }
    }
  }
  for (const key of [
    'vml',
    'threaded',
    'controls',
    'activeX',
    'media',
    'embedded',
    'macros',
    'charts',
    'headers',
  ] as const)
    if (counts[key]) uncovered.push(key)
  return { diagnostic: 'object_inventory', counts, uncovered }
}
function binaryObjects(b: Buffer, add: (s: string) => void) {
  const opened = openOle2Container(b)
  check(opened.ok)
  const c = opened.container
  check(!c.streams().some((s) => /(^|\/)(encryptedpackage|encryptioninfo)$/i.test(s)))
  const stream = c.stream('Workbook') ?? c.stream('Book')
  check(stream)
  const book = Buffer.from(stream)
  check(book.readUInt16LE(0) === 0x809 && book.readUInt16LE(4) === 0x600)
  const counts = {
    comments: 0,
    drawings: 0,
    objects: 0,
    controls: 0,
    pictures: 0,
    textObjects: 0,
    media: 0,
    embedded: 0,
    macroStreams: 0,
    ocrImages: 0,
  }
  const uncovered = ['cells', 'other_streams', 'drawing_properties']
  let pending = 0,
    last = 0
  for (let i = 0; i < book.length;) {
    const tag = book.readUInt16LE(i),
      n = book.readUInt16LE(i + 2)
    i += 4
    check(tag !== 0x2f && i + n <= book.length)
    if (!tag && !n) {
      check(last === 10 && book.subarray(i).every((x) => !x))
      break
    }
    if (pending) {
      if (tag === 0x3c && n > 0 && book[i]! <= 1 && n === 1 + pending * (1 + book[i]!)) {
        const text = book.toString(book[i] ? 'utf16le' : 'latin1', i + 1, i + n)
        check(!/[\ud800-\udfff]/u.test(text))
        add(text)
      } else uncovered.push('continued_text')
      pending = 0
    }
    if (tag === 0x1c) counts.comments++
    if (tag === 0xec) counts.drawings++
    if (tag === 0x5d) {
      check(n >= 8 && book.readUInt16LE(i) === 0x15)
      counts.objects++
      const type = book.readUInt16LE(i + 4)
      if (type === 8) counts.pictures++
      if ([7, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20].includes(type)) counts.controls++
    }
    if (tag === 0x1b6) {
      check(n >= 14)
      counts.textObjects++
      pending = book.readUInt16LE(i + 10)
    }
    last = tag
    i += n
  }
  check(last === 10 && !pending)
  counts.embedded = c
    .streams()
    .filter((s) => /(^|\/)(Ole10Native|MBD|ObjectPool|Ole)/i.test(s.replaceAll('\x01', ''))).length
  counts.macroStreams = c.streams().filter((s) => /(^|\/)VBA(\/|$)/i.test(s)).length
  const meta = metafileInventory()
  const mediaTypes: Record<string, number> = {}
  try {
    counts.ocrImages = workbookDrawings(book, mediaTypes, meta.inspect).length
    counts.ocrImages += meta.bitmaps.length
    counts.media = Object.values(mediaTypes).reduce((a, b) => a + b, 0)
  } catch {
    uncovered.push('image_inventory')
  }
  if (counts.media || counts.pictures) uncovered.push('image_text')
  if (counts.embedded) uncovered.push('embedded')
  if (counts.macroStreams) uncovered.push('macros')
  return {
    diagnostic: 'biff8_objects',
    counts: { ...counts, mediaTypes, metafiles: meta.stats },
    uncovered: [...new Set(uncovered)],
  }
}
export function recoverOffice(path: string, flags: Record<string, string | true>) {
  const offset = Number(flags['text-offset'] ?? 0),
    limit = Number(flags['text-limit'] ?? 8192)
  const located = flags.recover === 'cells' || flags.recover === 'sources'
  const salvage = flags.recover === 'zip'
  const supported = salvage
    ? /\.(pptx|xlsx)$/i
    : located || flags.recover === 'objects'
      ? /\.(xls|xlsx|xlsm)$/i
      : null
  if (
    !supported?.test(path) ||
    !Number.isSafeInteger(offset) ||
    offset < 0 ||
    !Number.isInteger(limit) ||
    limit < 1 ||
    limit > 32768
  )
    throw new CliError(EXIT.usage, 'Invalid recovery options')
  try {
    check(statSync(path).size <= 64 * 1024 * 1024)
    const b = readFileSync(path)
    if (located) return sourcePage(path, b, flags.recover === 'cells', offset, limit)
    const lines: string[] = []
    let size = 0
    function add(s: string) {
      size += s.length + 1
      check(size <= 4000000)
      if (s.trim()) lines.push(s)
    }
    function inspect() {
      if (/\.xls$/i.test(path)) return binaryObjects(b, add)
      const { parts, central, truncated } = localParts(path, b, salvage)
      const result = !salvage
        ? objects(parts, add)
        : /\.pptx$/i.test(path)
          ? presentation(parts, add)
          : workbook(parts, add)
      return { ...result, central, truncated, verifiedParts: parts.size }
    }
    const result = inspect()
    const chars = Array.from(lines.join('\n'))
    check(offset <= chars.length)
    const page = chars.slice(offset, offset + limit).join('')
    const orphan = result.diagnostic === 'unlinked_slide_candidates'
    return {
      summary: salvage
        ? 'Read-only recovery, possibly incomplete'
        : 'Object inventory, limited coverage',
      detail: {
        ...result,
        incomplete: true,
        offset,
        nextOffset: offset + limit < chars.length ? offset + limit : null,
        text: orphan ? '' : page,
        ...(orphan ? { candidateText: page } : {}),
      },
    }
  } catch {
    throw new CliError(
      EXIT.file,
      'Cannot verify Office recovery data',
      { diagnostic: 'unverified_parts' },
      { reason: 'unsupported' },
    )
  }
}
