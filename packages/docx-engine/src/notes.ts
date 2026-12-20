import { applyLinkFieldEdits, blockLinkFields } from './link-fields'
import { decodeEntities } from './parse-xml-text'
import { eqRubyOf, inlineEqFieldResults, replaceEqFields } from './eq-field'
import { applyRevisionResolutions, deletedGuideXml } from './revision-xml'
import { patchParagraphTexts } from './text-patch'
import type { NoteInfo, NoteRun, NoteSeparator } from './types'
import { escapeXmlAttr, escapeXmlText } from './xml-utils'

/**
 * Footnotes / endnotes part handling (word/footnotes.xml, word/endnotes.xml).
 *
 * Both parts share one schema: a list of w:footnote / w:endnote elements.
 * Entries carrying a w:type attribute (separator, continuationSeparator, ...)
 * are structural and must be preserved; only typeless entries are real notes.
 */

export type NoteKind = 'footnote' | 'endnote'

const ROOT: Record<NoteKind, string> = { footnote: 'w:footnotes', endnote: 'w:endnotes' }
const ENTRY: Record<NoteKind, string> = { footnote: 'w:footnote', endnote: 'w:endnote' }

export const NOTE_PART_PATH: Record<NoteKind, string> = {
  footnote: 'word/footnotes.xml',
  endnote: 'word/endnotes.xml',
}

export const NOTE_REL_TYPE: Record<NoteKind, string> = {
  footnote: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes',
  endnote: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes',
}

export const NOTE_CONTENT_TYPE: Record<NoteKind, string> = {
  footnote: 'application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml',
  endnote: 'application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml',
}

const NOTE_NS =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'

/**
 * Root attributes for a regenerated part. Entries are spliced back in as original bytes, so
 * the root has to keep declaring whatever prefixes those bytes use: Word puts w14:paraId on
 * every paragraph it writes, and a literal namespace list leaves that prefix unbound.
 *
 * `required` lists namespaces the rebuild itself emits (e.g. w14 on rebuilt comments): they
 * are appended when the reused original root does not declare them, since an original from
 * a non-Word producer may bind fewer prefixes than our generated markup uses.
 */
export function rootAttributes(
  originalXml: string | null,
  rootTag: string,
  fallback: string,
  required: Record<string, string> = {},
): string {
  const attrs = originalXml
    ? new RegExp(`<${rootTag}\\b([^>]*?)/?>`).exec(originalXml)?.[1]?.trim()
    : undefined
  const base = attrs && attrs.includes('xmlns:') ? attrs : fallback
  const missing = Object.entries(required)
    .filter(([prefix]) => !base.includes(`xmlns:${prefix}=`))
    .map(([prefix, uri]) => ` xmlns:${prefix}="${uri}"`)
    .join('')
  return base + missing
}

/**
 * The note's self-reference mark run (`<w:footnoteRef/>` / `<w:endnoteRef/>`).
 * Tolerates the spaced self-closing form (`<w:footnoteRef />`, .NET XmlWriter /
 * Open XML SDK output) and the open/close pair; the exact `<w:footnoteRef/>`
 * match hid every note number in such documents.
 */
const NOTE_REF_MARK_RE = /<w:(?:footnote|endnote)Ref\b\s*\/?>/

/** one note paragraph read through the document's run extraction and property resolver */
export interface NoteParagraph {
  /** display runs, the self-reference mark run excluded */
  runs: NoteRun[]
  /** w:pStyle of the paragraph */
  styleId?: string
  /** w:bidi through the style chain and docDefaults */
  bidi?: boolean
  /** before / after / line resolved through the style chain and docDefaults */
  spacing: NonNullable<NoteInfo['spacing']>
}

/** supplied by the document parser; without it notes carry plain text only */
export type NoteParagraphReader = (pXml: string) => NoteParagraph

/** real notes (separator entries excluded), in file order */
export function parseNotesXml(xml: string, kind: NoteKind, read?: NoteParagraphReader): NoteInfo[] {
  return noteEntriesOf(xml, kind).map(({ id, text, xml: entryXml }) => {
    const paras = read ? noteParagraphsOf(entryXml).map(read) : []
    const first = paras[0]
    const richParas = paras.map((p) => p.runs)
    const lead = read && first ? textBeforeRefMark(noteParagraphsOf(entryXml)[0], read) : ''
    if (lead.trim() !== '') {
      richParas[0] = withRefMarkRun(richParas[0], lead.length)
    } else if (richParas[0]?.[0]) {
      // the first paragraph opens with the self-reference mark and a spacer; a
      // spacer that was its own run empties out and is dropped entirely
      richParas[0][0] = { ...richParas[0][0], text: richParas[0][0].text.replace(/^\s+/, '') }
      if (richParas[0][0].text === '') richParas[0].shift()
    }
    const styleId = first ? first.styleId : /<w:pStyle w:val="([^"]+)"/.exec(entryXml)?.[1]
    // Word draws the entry number only where a self-reference mark run exists
    // (empty-body notes keep their line but show no numeral — Word probe 2026-09-01)
    const noRefMark = !NOTE_REF_MARK_RE.test(entryXml)
    const bookmarks = Array.from(
      entryXml.matchAll(/<w:bookmarkStart\b[^>]*\bw:name=(["'])(.*?)\1/g),
      (m) => decodeEntities(m[2]),
    )
    const linkFields = blockLinkFields(entryXml)
    return {
      id,
      text,
      ...(first ? { richParas } : {}),
      ...(styleId ? { styleId } : {}),
      ...(/ADDIN\s+(?:ZOTERO_|CSL_)/.test(entryXml) ? { zoteroField: true as const } : {}),
      ...(first ? { spacing: first.spacing } : {}),
      ...(noRefMark ? { noRefMark: true as const } : {}),
      ...(first?.bidi ? { bidi: true as const } : {}),
      ...(bookmarks.length > 0 ? { bookmarks } : {}),
      ...(linkFields.length > 0 ? { linkFields } : {}),
    }
  })
}

/** the text a note paragraph holds ahead of its self-reference mark ("(" of a "(1)" mark) */
function textBeforeRefMark(pXml: string | undefined, read: NoteParagraphReader): string {
  const at = pXml ? pXml.search(NOTE_REF_MARK_RE) : -1
  if (!pXml || at <= 0) return ''
  const runStart = Math.max(pXml.lastIndexOf('<w:r>', at), pXml.lastIndexOf('<w:r ', at))
  if (runStart <= 0) return ''
  return read(`${pXml.slice(0, runStart)}</w:p>`)
    .runs.map((r) => r.text)
    .join('')
}

/** the runs with a mark run `offset` characters in (a merged "()" run splits around it) */
function withRefMarkRun(runs: NoteRun[], offset: number): NoteRun[] {
  const out: NoteRun[] = []
  let seen = 0
  let placed = false
  for (const run of runs) {
    const cut = offset - seen
    seen += run.text.length
    if (placed || cut > run.text.length) {
      out.push(run)
      continue
    }
    placed = true
    if (cut > 0) out.push({ ...run, text: run.text.slice(0, cut) })
    out.push({ text: '', refMark: true })
    if (cut < run.text.length) out.push({ ...run, text: run.text.slice(cut) })
  }
  return placed ? out : runs
}

/** the separator entry (w:type="separator"): a paragraph whose pPr chain sizes the row above a page's notes */
export function parseNoteSeparator(
  xml: string,
  kind: NoteKind,
  read: NoteParagraphReader,
): NoteSeparator | undefined {
  const entry = ENTRY[kind]
  // the attribute run must not end in "/": a self-closing separator entry is not an opener
  const m = new RegExp(
    `<${entry}\\s(?=[^>]*w:type=(?:"separator"|'separator'))[^>]*[^/>]>([\\s\\S]*?)</${entry}>`,
  ).exec(xml)
  const pXml = m ? noteParagraphsOf(m[1])[0] : undefined
  if (!pXml) return undefined
  const para = read(pXml)
  return { ...(para.styleId ? { styleId: para.styleId } : {}), spacing: para.spacing }
}

/** the entry's paragraph slices in order (self-closing form first: the
 *  open-to-close alternative would swallow it) */
const NOTE_PARAGRAPH_RE = /<w:p(?:\s[^>]*)?\/>|<w:p[\s>][\s\S]*?<\/w:p>/g
function noteParagraphsOf(entryXml: string): string[] {
  return entryXml.match(NOTE_PARAGRAPH_RE) ?? []
}

/** typeless (real) note entries with their exact XML slice + plain text */
function noteEntriesOf(
  xml: string,
  kind: NoteKind,
): Array<{ id: string; text: string; xml: string }> {
  const out: Array<{ id: string; text: string; xml: string }> = []
  const entry = ENTRY[kind]
  // the attribute run must not end in "/" so a self-closing empty entry
  // ("<w:footnote w:id="1"/>") is not read as an open tag over the next entry
  const re = new RegExp(`<${entry}(\\s[^>]*[^/>])?>([\\s\\S]*?)</${entry}>`, 'g')
  let m: RegExpExecArray | null
  while ((m = re.exec(xml)) !== null) {
    const attrs = m[1] ?? ''
    if (/w:type=(?:"[^"]*"|'[^']*')/.test(attrs)) continue // separator / continuation entries
    const id = /w:id=(?:"([^"]+)"|'([^']+)')/.exec(attrs)?.slice(1, 3).find(Boolean)
    if (!id) continue
    out.push({ id, text: noteEntryPlainText(m[2]), xml: m[0] })
  }
  return out
}

/** paragraph texts joined with newlines; the first paragraph starts with the self-reference mark + a spacer */
function noteEntryPlainText(innerXml: string): string {
  const paras = noteParagraphsOf(innerXml).map(notePlainText)
  if (paras.length > 0) paras[0] = paras[0].replace(/^\s+/, '')
  return paras.join('\n')
}

function notePlainText(xml: string): string {
  // Word stores legacy readings in the instruction, with no cached w:t.
  // Native readings live in w:rt and must not be counted as base text.
  xml = inlineEqFieldResults(xml, true).replace(/<w:rt>[\s\S]*?<\/w:rt>/g, '')
  const texts: string[] = []
  const re = /<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/g
  let m: RegExpExecArray | null
  while ((m = re.exec(xml)) !== null) texts.push(m[1])
  return decodeEntities(texts.join(''))
}

/** default separator entries required by Word when the part is created fresh */
function separatorEntries(kind: NoteKind): string {
  const entry = ENTRY[kind]
  return (
    `<${entry} w:type="separator" w:id="-1"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:separator/></w:r></w:p></${entry}>` +
    `<${entry} w:type="continuationSeparator" w:id="0"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:continuationSeparator/></w:r></w:p></${entry}>`
  )
}

/** Wrappers belong outside w:r. Keep the complete original (including EQ
 * instructions and formatting) so rejecting the edit can restore it. */
function replaceGuideXml(
  old: string,
  next: string,
  attrs: NoteRevAttrs,
  revision?: NoteRev,
): string {
  if (!revision) return next
  return (
    (next ? `<w:ins${attrs(revision)}>${next}</w:ins>` : '') +
    `<w:del${attrs(revision)}>${deletedGuideXml(old)}</w:del>`
  )
}

/** Keep the note's paragraph properties, bookmarks and unedited fields. A legacy
 * guide becomes native ruby only when its settings or text were changed. */
function patchNoteGuides(xml: string, paragraphs: NoteRun[][], attrs: NoteRevAttrs): string {
  const live = paragraphs.map((runs) => runs.filter((r) => !r.del))
  const native: NoteRun[] = []
  const legacy: NoteRun[] = []
  for (const run of live.flat()) {
    if (run.editedGuide === 'new') continue
    if (!run.ruby && !run.editedGuide) continue
    const kind = run.editedGuide ?? (run.ruby?.eqXml ? 'eq' : 'ruby')
    if (kind === 'eq') legacy.push(run)
    else native.push(run)
  }
  const content = (run: NoteRun) =>
    run.ruby?.xml ?? '<w:t xml:space="preserve">' + escapeXmlText(run.text) + '</w:t>'
  let i = 0
  const patched = xml.replace(
    /(<w:r(?:\s[^>]*)?>\s*(?:<w:rPr\b[^>]*\/>|<w:rPr\b[^>]*>(?:(?!<\/w:rPr>)[\s\S])*<\/w:rPr>)?\s*)?(<w:ruby\b[^>]*>[\s\S]*?<\/w:ruby>)(\s*<\/w:r>)?/g,
    (original, open, ruby, close) => {
      if (ruby.includes('<w:delText')) return original
      const run = native[i++]
      if (!run?.editedGuide) return original
      if (run.ins && !(open && close)) throw new Error('Cannot track a guide sharing a run')
      let next = (open ?? '') + content(run) + (close ?? '')
      // Unwrap the base runs verbatim when they carry their own formatting.
      if (!run.ruby && open && close) {
        const base = /<w:rubyBase>([\s\S]*?)<\/w:rubyBase>/.exec(ruby)?.[1]
        if (base?.includes('<w:rPr') && notePlainText(base) === run.text) next = base
      }
      return replaceGuideXml(original, next, attrs, run.ins)
    },
  )
  let j = 0
  const updated = replaceEqFields(patched, (instr, rPr, original) => {
    if (!eqRubyOf(instr)) return undefined
    const run = legacy[j++]
    return run?.editedGuide
      ? replaceGuideXml(original, '<w:r>' + rPr + content(run) + '</w:r>', attrs, run.ins)
      : undefined
  })
  // New guides have no original slot. Insert them after patching the old ones
  // so they can never shift the indexes of native or legacy guides.
  let index = 0
  return updated.replace(NOTE_PARAGRAPH_RE, (para) => {
    const runs = live[index++]
    if (!runs?.some((r) => r.editedGuide === 'new' && r.ruby)) return para
    return insertNoteGuides(para, runs, index === 1, attrs)
  })
}

/** Splice guides into plain w:t spans, keeping the paragraph, marks and surrounding runs intact. */
function insertNoteGuides(
  para: string,
  runs: NoteRun[],
  first: boolean,
  attrs: NoteRevAttrs,
): string {
  const text = notePlainText(para)
  let offset = first ? text.length - text.trimStart().length : 0
  const guides: { start: number; end: number; xml: string; ins?: NoteRev }[] = []
  for (const run of runs) {
    if (run.editedGuide === 'new' && run.ruby)
      guides.push({ start: offset, end: offset + run.text.length, xml: run.ruby.xml, ins: run.ins })
    offset += run.text.length
  }
  if (runs.map((r) => r.text).join('') !== (first ? text.trimStart() : text))
    throw new Error('Save note text edits separately before adding a phonetic guide')

  const plain = (s: string) => '<w:t xml:space="preserve">' + escapeXmlText(s) + '</w:t>'
  // Existing ruby and field caches are indivisible. Count their displayed
  // bases in the gaps between editable text nodes, never their readings.
  const tokens =
    /<w:ruby\b[^>]*>[\s\S]*?<\/w:ruby>|<w:fldChar\b[^>]*>|(<w:r(?:\s[^>]*)?>)(\s*<w:rPr(?:\s[^>]*)?\/>|\s*<w:rPr(?:\s[^>]*)?>[\s\S]*?<\/w:rPr>)?|<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g
  let depth = 0
  let open = ''
  let props = ''
  let runStart = 0
  let cursor = 0
  let pos = 0
  let current = 0
  let covered = 0
  const patched = para.replace(tokens, (token, run, rPr, raw, at) => {
    if (run) {
      open = run
      props = rPr ?? ''
      runStart = at + token.length
    } else if (token.startsWith('<w:fldChar')) {
      if (/\bw:fldCharType=["']begin["']/.test(token)) depth++
      if (/\bw:fldCharType=["']end["']/.test(token)) depth--
    }
    if (depth || raw === undefined || current >= guides.length) return token
    const value = decodeEntities(raw)
    const start = pos + notePlainText(para.slice(cursor, at)).length
    cursor = at + token.length
    pos = start + value.length
    if (guides[current].start >= pos) return token
    const pieces: string[] = []
    let left = start
    while (current < guides.length && guides[current].start < pos) {
      const g = guides[current]
      if (g.start > left) pieces.push(plain(value.slice(left - start, g.start - start)))
      const ruby = g.start >= start ? g.xml.replace('<w:rubyBase><w:r>', (tag) => tag + props) : ''
      if (g.ins) {
        const wrap = (s: string) => open + props + s + '</w:r>'
        const old = plain(value.slice(Math.max(0, g.start - start), g.end - start))
        pieces.push(replaceGuideXml(wrap(old), ruby ? wrap(ruby) : '', attrs, g.ins))
      } else if (ruby) pieces.push(ruby)
      covered += Math.max(0, Math.min(g.end, pos) - Math.max(g.start, start))
      left = g.end
      if (g.end > pos) break
      current++
    }
    if (left < pos) pieces.push(plain(value.slice(left - start)))
    // A Word run may have several w:t children. A guide needs its own run
    // even when the chosen text fills one of those children exactly.
    if (pieces[0]?.startsWith('<w:ruby>') && para.slice(runStart, at).trim()) pieces.unshift('')
    if (pieces.at(-1)?.startsWith('<w:ruby>') && !para.startsWith('</w:r>', cursor)) pieces.push('')
    let result = ''
    let inRun = true
    for (const [i, piece] of pieces.entries()) {
      const revision = /^<w:(?:ins|del)\b/.test(piece)
      if (inRun && (revision || i)) result += '</w:r>'
      if (!revision && (!inRun || i)) result += open + props
      result += piece
      inRun = !revision
    }
    return inRun ? result : result + open + props
  })
  if (
    covered !== guides.reduce((n, g) => n + g.end - g.start, 0) ||
    notePlainText(patched) !== text
  )
    throw new Error('Cannot insert a phonetic guide across a field or protected note content')
  return patched
}

/** one rich display run → run XML (size/font/bold…; save-side of NoteRun) */
function noteRunXml(run: NoteRun): string {
  if (run.ruby) {
    const xml = run.ruby.eqXml ?? '<w:r>' + run.ruby.xml + '</w:r>'
    return run.del && !run.del.move ? deletedGuideXml(xml) : xml
  }
  const props: string[] = []
  const fonts: string[] = []
  if (run.fontAscii) {
    fonts.push(
      `w:ascii="${escapeXmlAttr(run.fontAscii)}" w:hAnsi="${escapeXmlAttr(run.fontAscii)}"`,
    )
  }
  if (run.font) fonts.push(`w:eastAsia="${escapeXmlAttr(run.font)}"`)
  if (fonts.length > 0) props.push(`<w:rFonts ${fonts.join(' ')}/>`)
  if (run.bold) props.push('<w:b/>')
  if (run.italic) props.push('<w:i/>')
  if (run.underline) props.push('<w:u w:val="single"/>')
  if (run.strike) props.push('<w:strike/>')
  if (run.color) props.push(`<w:color w:val="${escapeXmlAttr(run.color)}"/>`)
  if (run.sizeHalfPoints) {
    props.push(`<w:sz w:val="${run.sizeHalfPoints}"/><w:szCs w:val="${run.sizeHalfPoints}"/>`)
  }
  const rPr = props.length > 0 ? `<w:rPr>${props.join('')}</w:rPr>` : ''
  const textTag = run.del ? 'w:delText' : 'w:t'
  return `<w:r>${rPr}<${textTag} xml:space="preserve">${escapeXmlText(run.text)}</${textTag}></w:r>`
}

type NoteRev = NonNullable<NoteRun['ins']>
const noteRevKey = (r: NoteRun) =>
  r.ins || r.del ? JSON.stringify([r.ins ?? null, r.del ?? null]) : ''

/** w:ins / w:del attributes with ids unique across one notes part (kept
 *  original entries included, so a rebuilt entry never reuses their ids) */
type NoteRevAttrs = (info: NoteRev) => string
function noteRevAllocator(originalXml: string | null): NoteRevAttrs {
  let seq = 7001
  const emitted = new Set<string>()
  for (const m of (originalXml ?? '').matchAll(/<w:(?:ins|del)\s[^>]*?\bw:id="([^"]*)"/g)) {
    emitted.add(m[1])
  }
  return (info) => {
    let id = info.id && !emitted.has(info.id) ? info.id : String(seq++)
    while (emitted.has(id)) id = String(seq++)
    emitted.add(id)
    return (
      ` w:id="${escapeXmlAttr(id)}" w:author="${escapeXmlAttr(info.author)}"` +
      (info.date ? ` w:date="${escapeXmlAttr(info.date)}"` : '')
    )
  }
}

/** rich runs → run XML; consecutive runs of one tracked change share a w:ins / w:del wrapper */
function noteRunsXml(runs: NoteRun[], attrs: NoteRevAttrs): string {
  let out = ''
  for (let g = 0; g < runs.length;) {
    const key = noteRevKey(runs[g])
    let end = g
    while (end < runs.length && noteRevKey(runs[end]) === key) end++
    const { ins, del } = runs[g]
    const inner = runs.slice(g, end).map(noteRunXml).join('')
    const wrapped = del ? `<w:del${attrs(del)}>${inner}</w:del>` : inner
    out += ins ? `<w:ins${attrs(ins)}>${wrapped}</w:ins>` : wrapped
    g = end
  }
  return out
}

/** the opening run of a rebuilt entry: the self-reference mark, a custom mark, or nothing */
function noteLeadXml(kind: NoteKind, note: NoteInfo, szXml: string): { xml: string; skip: number } {
  const superscript = `<w:rPr><w:vertAlign w:val="superscript"/>${szXml}</w:rPr>`
  if (note.customMark && note.text.startsWith(note.customMark)) {
    const mark = `<w:r>${superscript}<w:t xml:space="preserve">${escapeXmlText(note.customMark)}</w:t></w:r>`
    return { xml: mark, skip: note.customMark.length }
  }
  // Word numbers an entry only where the mark run exists: a note without one stays without
  if (note.noRefMark) return { xml: '', skip: 0 }
  const refTag = kind === 'footnote' ? 'w:footnoteRef' : 'w:endnoteRef'
  return {
    xml:
      `<w:r>${superscript}<${refTag}/></w:r>` +
      `<w:r>${szXml ? `<w:rPr>${szXml}</w:rPr>` : ''}<w:t xml:space="preserve"> </w:t></w:r>`,
    skip: 0,
  }
}

function noteEntryXml(kind: NoteKind, note: NoteInfo, revAttrs: NoteRevAttrs): string {
  const entry = ENTRY[kind]
  if (note.richParas?.length && !note.customMark) {
    // rich rebuild (P17): runs keep their measured size/font, the reference
    // mark + spacer shrink to the first run's size, and the paragraph pins
    // single spacing — a note rendered from measured source content must not
    // inflate past its source area via template docDefaults (after=120,
    // line=276) or a body-sized marker run
    const paras = note.richParas.map((runs, i) => {
      const sz = runs[0]?.sizeHalfPoints
      const szXml = sz ? `<w:sz w:val="${sz}"/><w:szCs w:val="${sz}"/>` : ''
      const refRun = i === 0 ? noteLeadXml(kind, note, szXml).xml : ''
      const pPr = '<w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'
      return `<w:p>${pPr}${refRun}${noteRunsXml(runs, revAttrs)}</w:p>`
    })
    return `<${entry} w:id="${escapeXmlAttr(note.id)}">${paras.join('')}</${entry}>`
  }
  const paras = note.text.split('\n').map((line, i) => {
    // OOXML convention: the note body starts with the self-reference mark
    const lead = i === 0 ? noteLeadXml(kind, note, '') : { xml: '', skip: 0 }
    const rest = line.slice(lead.skip)
    const textRun =
      rest === '' ? '' : `<w:r><w:t xml:space="preserve">${escapeXmlText(rest)}</w:t></w:r>`
    return `<w:p>${lead.xml}${textRun}</w:p>`
  })
  return `<${entry} w:id="${escapeXmlAttr(note.id)}">${paras.join('')}</${entry}>`
}

/**
 * A note entry's bytes rewritten for the other notes part (Convert): the entry
 * element, its id and the self-reference mark change kind; note styles follow
 * only where the document defines the target style.
 */
function convertedEntryXml(
  xml: string,
  from: NoteKind,
  to: NoteKind,
  id: string,
  styleIds: ReadonlySet<string>,
): string {
  const cap = (k: NoteKind) => (k === 'footnote' ? 'Footnote' : 'Endnote')
  let out = xml
    .replace(new RegExp(`^<${ENTRY[from]}\\b[^>]*>`), `<${ENTRY[to]} w:id="${escapeXmlAttr(id)}">`)
    .replace(new RegExp(`</${ENTRY[from]}>$`), `</${ENTRY[to]}>`)
    .replace(new RegExp(`<w:${from}Ref\\b(\\s*/?>)`, 'g'), `<w:${to}Ref$1`)
    .replace(new RegExp(`</w:${from}Ref>`, 'g'), `</w:${to}Ref>`)
  for (const suffix of ['Text', 'Reference']) {
    if (!styleIds.has(`${cap(to)}${suffix}`)) continue
    out = out.replace(
      new RegExp(`(<w:[pr]Style w:val=")${cap(from)}${suffix}(")`, 'g'),
      `$1${cap(to)}${suffix}$2`,
    )
  }
  return out
}

/**
 * Regenerate the notes part from the full desired list. Structural entries
 * (separator/continuation) from the original part are kept byte-identical;
 * when there is no original part, standard separators are created.
 * Surgical: existing entries whose text is unchanged keep their original bytes (inline
 * formatting, images, and hyperlinks are preserved); entries with changed text first try
 * an in-paragraph w:t-level patch (formatting still preserved), and only fall back to a
 * plain-text rebuild when patching fails (paragraph count changed, etc.).
 */
export function buildNotesXml(
  kind: NoteKind,
  notes: NoteInfo[],
  originalXml: string | null,
  /** the other notes part and the document's style ids: where converted notes (NoteInfo.origin) come from */
  other?: { xml: string | null; styleIds: ReadonlySet<string> },
): string {
  const entry = ENTRY[kind]
  let structural = ''
  const originals = new Map<string, { text: string; xml: string }>()
  if (originalXml) {
    const re = new RegExp(
      `<${entry}\\s[^>]*w:type=(?:"[^"]*"|'[^']*')[^>]*>[\\s\\S]*?</${entry}>`,
      'g',
    )
    structural = (originalXml.match(re) ?? []).join('')
    for (const e of noteEntriesOf(originalXml, kind)) originals.set(e.id, e)
  }
  const otherKind: NoteKind = kind === 'footnote' ? 'endnote' : 'footnote'
  const foreign = new Map(
    other?.xml ? noteEntriesOf(other.xml, otherKind).map((e) => [e.id, e] as const) : [],
  )
  const originalOf = (n: NoteInfo) => {
    if (!n.origin) return n.created ? undefined : originals.get(n.id)
    if (n.origin.kind === kind) {
      const own = originals.get(n.origin.id)
      return own && { ...own, xml: convertedEntryXml(own.xml, kind, kind, n.id, new Set()) }
    }
    const from = foreign.get(n.origin.id)
    return (
      from && {
        ...from,
        xml: convertedEntryXml(from.xml, otherKind, kind, n.id, other?.styleIds ?? new Set()),
      }
    )
  }
  if (!structural) structural = separatorEntries(kind)
  const revAttrs = noteRevAllocator(originalXml)
  const body = notes
    .map((n) => {
      let orig = originalOf(n)
      if (!orig) return noteEntryXml(kind, n, revAttrs)
      if (n.revisionsResolved?.length) {
        const xml = applyRevisionResolutions(orig.xml, n.revisionsResolved)
        const inner = new RegExp(`^<${entry}[^>]*>([\\s\\S]*)</${entry}>$`).exec(xml)?.[1] ?? ''
        orig = { text: noteEntryPlainText(inner), xml }
      }
      // a field's instruction is no text of the note: the edit stands whatever was typed
      if (n.linkFieldEdits) orig = { ...orig, xml: applyLinkFieldEdits(orig.xml, n.linkFieldEdits) }
      if (n.richParas?.some((para) => para.some((run) => run.editedGuide))) {
        const xml = patchNoteGuides(orig.xml, n.richParas, revAttrs)
        orig = { xml, text: noteEntryPlainText(xml) }
      }
      if (orig.text === n.text) return orig.xml
      const patched = patchParagraphTexts(orig.xml, n.text, {
        stripFirstParaLeadingSpace: true,
      })
      // A plain w:t patch cannot see an EQ base. Never duplicate the base
      // by inserting it as text alongside the original field.
      if (
        patched &&
        (!/<w:(?:ruby|instrText)\b/.test(orig.xml) || noteEntryPlainText(patched) === n.text)
      )
        return patched
      return noteEntryXml(kind, n, revAttrs)
    })
    .join('')
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    `<${ROOT[kind]} ${rootAttributes(originalXml, ROOT[kind], NOTE_NS)}>${structural}${body}</${ROOT[kind]}>`
  )
}

/** next free numeric note id (separator ids -1/0 and existing notes considered) */
export function nextNoteId(notes: NoteInfo[]): string {
  let max = 0
  for (const note of notes) {
    const n = parseInt(note.id, 10)
    if (Number.isFinite(n)) max = Math.max(max, n)
  }
  return String(max + 1)
}
