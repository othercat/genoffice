import { RUBY_ALIGNS, type NoteInfo, type NoteRun, type RubyAlign } from '@genoffice/docx-engine'
import type { AiNotesAccess } from '../../../../apps/docs/src/renderer/ai/note-ops'
import type { RubyEdit } from '../../../../apps/docs/src/renderer/editor/phonetic-guide'
import type { JsonSchema } from '../op-catalog'
import type { OpenDocument } from './docx'

const location = {
  blockIndex: { type: 'integer' },
  kind: { type: 'string', enum: ['footnote', 'endnote'] },
  id: { type: 'string' },
}
const fields = {
  reading: { type: 'string' },
  font: { type: 'string' },
  sizePt: { type: 'number' },
  offsetPt: { type: 'number' },
  align: { type: 'string', enum: [...RUBY_ALIGNS] },
}
const existing = { ...location, guideIndex: { type: 'integer' } }

export const GUIDE_SCHEMAS = {
  add_phonetic_guide: {
    type: 'object',
    properties: {
      ...location,
      base: { type: 'string' },
      occurrence: { type: 'integer' },
      ...fields,
    },
    required: ['base', 'reading'],
  },
  set_phonetic_guide: { type: 'object', properties: { ...existing, ...fields } },
  delete_phonetic_guide: { type: 'object', properties: existing, required: ['guideIndex'] },
} satisfies Record<string, JsonSchema>

type GuideOp = keyof typeof GUIDE_SCHEMAS
export function isGuideOp(name: string): name is GuideOp {
  return Object.hasOwn(GUIDE_SCHEMAS, name)
}

/** Use exactly the text exposed by docs_read, including existing bases but excluding note marks. */
export function plainLeafText(leaf: {
  type: { name: string }
  attrs: Record<string, unknown>
}): string {
  if (leaf.type.name === 'docRuby') return String(leaf.attrs.base ?? '')
  if (leaf.type.name !== 'hardBreak') return ''
  const { pageBreak, colBreak, wrapBreak, mathBreak } = leaf.attrs ?? {}
  return pageBreak || colBreak || wrapBreak || mathBreak ? '' : '\n'
}

const index = (n: unknown): n is number =>
  typeof n === 'number' && Number.isSafeInteger(n) && n >= 0
const points = (n: unknown, min: number): n is number =>
  typeof n === 'number' && n >= min && n <= 100 && Number.isInteger(n * 2)
const line = (s: unknown): s is string =>
  typeof s === 'string' && !/[\p{Cc}\p{Cs}\uFFFE\uFFFF]/u.test(s)

/** Like add_comment, count exact matches from one. Never silently choose among duplicates. */
function findBase(text: string, base: string, occurrence: unknown): number | string {
  if (occurrence !== undefined && (!index(occurrence) || occurrence < 1))
    return 'occurrence must be a positive integer (1 = first match)'
  let at = text.indexOf(base)
  if (at < 0) return 'No exact match for base'
  if (occurrence === undefined && text.indexOf(base, at + 1) >= 0)
    return 'Ambiguous base: specify occurrence (1 = first match)'
  for (let i = 1; i < (occurrence ?? 1); i++) {
    at = text.indexOf(base, at + 1)
    if (at < 0) return 'occurrence is out of range'
  }
  return at
}

/** Split only the matched plain span. The old guides retain their original XML slot numbers. */
function addToNote(
  doc: OpenDocument,
  note: NoteInfo,
  base: string,
  occurrence: unknown,
  edit: RubyEdit,
): NoteInfo | string {
  const start = findBase(note.text, base, occurrence)
  if (typeof start === 'string') return start
  const paras = note.richParas ?? note.text.split('\n').map((text): NoteRun[] => [{ text }])
  const richParas = paras.slice()
  let offset = 0
  for (const [i, runs] of paras.entries()) {
    const next: NoteRun[] = []
    let added = false
    for (const run of runs) {
      const from = Math.max(0, start - offset)
      const to = Math.min(run.text.length, start + base.length - offset)
      offset += run.text.length
      if (from >= to) {
        if (run.refMark && offset > start && offset < start + base.length)
          return 'Base cannot cross a note reference'
        next.push(run)
        continue
      }
      if (run.ruby || run.del || run.ins) return 'Base overlaps an existing guide or revision'
      if (run.editedGuide && run.editedGuide !== 'new' && (run.text !== base || added))
        return 'Save the removed note guide before annotating a different span'
      if (from) next.push({ ...run, text: run.text.slice(0, from) })
      if (!added) {
        const xml = doc.mods.phonetic.newRubyXml(base, run.sizeHalfPoints, edit)
        next.push({
          ...run,
          text: base,
          ruby: { rt: edit.rt, xml },
          editedGuide: run.editedGuide ?? 'new',
        })
        added = true
      }
      if (to < run.text.length) next.push({ ...run, text: run.text.slice(to) })
    }
    if (added) {
      richParas[i] = next
      if (richParas.map((p) => p.map((r) => r.text).join('')).join('\n') !== note.text)
        return 'Base must be within one plain note paragraph'
      return { ...note, richParas }
    }
    offset++
  }
  return 'No matching plain text in note'
}

export function applyGuide(
  doc: OpenDocument,
  notes: AiNotesAccess,
  name: GuideOp,
  op: Record<string, unknown>,
): string | null {
  const { blockIndex, kind, id, base, occurrence, reading, align, font, sizePt, offsetPt } = op
  const add = name === 'add_phonetic_guide'
  const remove = name === 'delete_phonetic_guide'
  const api = doc.mods.phonetic
  const unexpected = Object.keys(op).find(
    (key) => key !== 'op' && !Object.hasOwn(GUIDE_SCHEMAS[name].properties, key),
  )
  if (unexpected) return 'Unexpected guide parameter: ' + unexpected
  const guideIndex = op.guideIndex === undefined && !remove ? 0 : op.guideIndex
  if (!index(guideIndex)) return 'Expected a non-negative guideIndex'
  const needle = line(base) ? base : ''
  if (add && (!needle.trim() || needle.length > api.RUBY_BASE_MAX))
    return 'Expected a nonblank base of at most ' + api.RUBY_BASE_MAX + ' characters'
  if ((add || reading !== undefined) && (!line(reading) || !reading.trim()))
    return 'Expected a nonblank, single-line reading. Use delete_phonetic_guide to remove it.'
  if (align !== undefined && !RUBY_ALIGNS.includes(align as RubyAlign))
    return 'Invalid guide alignment'
  if (font !== undefined && (!line(font) || font.length > 128)) return 'Invalid font'
  if (sizePt !== undefined && !points(sizePt, 1)) return 'sizePt must be 1–100 in half points'
  if (offsetPt !== undefined && !points(offsetPt, 0)) return 'offsetPt must be 0–100 in half points'
  if (!remove && [reading, align, font, sizePt, offsetPt].every((v) => v === undefined))
    return 'Specify a reading or guide style to change'
  const edit = (current: string): RubyEdit => ({
    rt: remove ? '' : typeof reading === 'string' ? reading.trim() : current,
    align: align as RubyAlign | undefined,
    reading:
      font === undefined && sizePt === undefined && offsetPt === undefined
        ? undefined
        : { font, sizePt, offsetPt },
  })

  if (kind !== undefined || id !== undefined) {
    if (
      blockIndex !== undefined ||
      (kind !== 'footnote' && kind !== 'endnote') ||
      typeof id !== 'string'
    )
      return 'Specify blockIndex or a note kind and id'
    const note = notes.list(kind).find((n) => n.id === id)
    if (!note) return 'No such note'
    let next: NoteInfo | string
    if (add) {
      next = addToNote(doc, note, needle, occurrence, edit(''))
    } else {
      const run = note.richParas?.flat().filter((r) => r.ruby)[guideIndex]
      if (!run?.ruby) return 'No such guide in note'
      const change = edit(run.ruby.rt)
      if (!remove && !change.rt.trim()) return 'Specify a nonblank reading'
      next = api.applyNoteRuby(note, run, change)
    }
    if (typeof next === 'string') return next
    if (next === note || !notes.replace(kind, id, next)) return 'Could not update note guide'
    return null
  }

  const root = doc.editor.state.doc
  if (!index(blockIndex) || blockIndex >= root.childCount) return 'Invalid blockIndex'
  const block = root.child(blockIndex)
  const at = root.resolve(0).posAtIndex(blockIndex) + 1
  if (add) {
    const text = block.textBetween(0, block.content.size, '', plainLeafText)
    const start = findBase(text, needle, occurrence)
    if (typeof start === 'string') return start
    let offset = 0
    let from: number | undefined
    block.descendants((node, pos) => {
      if (!node.isLeaf) return
      const next = offset + (node.text ?? plainLeafText(node)).length
      // An atom, reference, field or change of marks must never be swallowed by a guide.
      if (
        node.isText &&
        offset <= start &&
        start + needle.length <= next &&
        !node.marks.some((m) =>
          ['del', 'ins', 'instrField', 'refField', 'ctrlCheckbox', 'docSym'].includes(m.type.name),
        )
      )
        from = at + pos + start - offset
      offset = next
    })
    if (from === undefined)
      return 'Base must be plain text with uniform formatting, outside guides, fields and revisions'
    doc.editor.commands.setTextSelection({ from, to: from + needle.length })
  } else {
    const positions: number[] = []
    block.descendants((node, pos) => {
      if (node.type.name === 'docRuby') positions.push(at + pos)
    })
    const pos = positions[guideIndex]
    if (pos === undefined) return 'No such guide in block'
    doc.editor.commands.setNodeSelection(pos)
  }
  const target = api.rubyTargetOf(doc.editor.state)
  if (!target || (add && target.base !== base)) return 'Could not select the guide target'
  const change = edit(target.rt)
  if (!remove && !change.rt.trim()) return 'Specify a nonblank reading'
  if (!api.applyRuby(doc.editor, target, change, 'zh-CN')) return 'Could not update guide'
  doc.mods.tools.markDocSeen(doc.editor)
  return null
}
