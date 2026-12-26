import {
  DEFAULT_BASE_HALF_POINTS,
  restRaise,
  rubyReadingOf,
  type RubyReading,
} from './ruby-reading'
export { rubyReadingOf, type RubyReading } from './ruby-reading'
import type { CSSProperties } from 'react'
import type { Editor } from '@tiptap/core'
import type { Mark } from '@tiptap/pm/model'
import { NodeSelection, type EditorState } from '@tiptap/pm/state'
import { revisionDateNow } from './revisions'
import { cssAnnotationFontFamily } from '../text-layout/font-rules/css-chains'
import {
  generateRubyXml,
  rubyAlignOf,
  rubyReadingStyleOf,
  setRubyAlignXml,
  setRubyBaseXml,
  setRubyReadingStyleXml,
  setRubyReadingXml,
  type RubyAlign,
  type NoteInfo,
  type NoteRun,
} from '@genoffice/docx-engine'

/** what a phonetic guide would be put on: a run of selected text, or a guide already there */
export interface RubyTarget {
  from: number
  to: number
  base: string
  /** the reading the selected guide has; empty for plain text */
  rt: string
  /** the alignment the selected guide has; null when it names none the dialog offers */
  align: RubyAlign | null
  /** how the reading is set: what the guide says, or what a new one on this text would get */
  reading: RubyReading
}

/** the inline style of a guide's reading on the page; empty for one that says nothing */
export function rubyReadingCss(xml: string, reading: string): string {
  const style = rubyReadingStyleOf(xml)
  const { font, sizePt, offsetPt } = rubyReadingOf(xml)
  return [
    style.sizeHalfPoints ? `font-size:${sizePt}pt` : '',
    font ? `font-family:${cssAnnotationFontFamily(font, undefined, reading)}` : '',
    // moved, not padded: the line keeps its height
    offsetPt > 0 ? `position:relative;bottom:${offsetPt}pt` : '',
  ]
    .filter(Boolean)
    .join(';')
}

/** Capture the rendered base typography, including inherited paragraph styles.
 * The dialog sits outside the document's zoomed canvas, so its caller supplies
 * the page zoom separately. The preview must not substitute a UI font or size.
 */
export function rubyPreviewBaseStyle(node: Node | null): CSSProperties {
  const element = node?.nodeType === 1 ? (node as Element) : node?.parentElement
  if (!element) return { fontSize: `${DEFAULT_BASE_HALF_POINTS / 2}pt` }
  const base = element.matches('ruby.doc-ruby')
    ? (element.querySelector('.doc-ruby-base') ?? element)
    : element
  const style = getComputedStyle(base)
  return {
    fontSize: style.fontSize || `${DEFAULT_BASE_HALF_POINTS / 2}pt`,
    fontFamily: style.fontFamily,
    fontWeight: style.fontWeight,
    fontStyle: style.fontStyle,
    letterSpacing: style.letterSpacing,
  }
}

/** Resolve the first run (the same run whose marks applyRuby preserves). */
export function rubyPreviewStyleAt(editor: Editor, from: number): CSSProperties {
  const view = editor.view
  const at = view.nodeDOM(from)
  if (at) return rubyPreviewBaseStyle(at)
  const { node, offset } = view.domAtPos(from, 1)
  return rubyPreviewBaseStyle(node.nodeType === 1 ? (node.childNodes[offset] ?? node) : node)
}

/** Word's limit on the base text of one guide */
export const RUBY_BASE_MAX = 30

/** the selected guide, or the selected text when it is one stretch inside one paragraph */
export function rubyTargetOf(state: EditorState): RubyTarget | null {
  const { selection } = state
  if (selection instanceof NodeSelection) {
    const { node } = selection
    if (node.type.name !== 'docRuby') return null
    return {
      from: selection.from,
      to: selection.to,
      base: String(node.attrs.base ?? ''),
      rt: String(node.attrs.rt ?? ''),
      align: rubyAlignOf(String(node.attrs.xml ?? '')),
      reading: rubyReadingOf(String(node.attrs.xml ?? ''), sizeOf(node.marks)),
    }
  }
  const { from, to, $from, $to } = selection
  if (from === to || !$from.sameParent($to) || !$from.parent.isTextblock) return null
  let plain = true
  state.doc.nodesBetween(from, to, (node) => {
    if (node.isInline && !node.isText) plain = false
  })
  const base = state.doc.textBetween(from, to)
  if (!plain || !base.trim() || base.length > RUBY_BASE_MAX) return null
  const size = sizeOf(state.doc.nodeAt(from)?.marks ?? [])
  return { from, to, base, rt: '', align: null, reading: rubyReadingOf('', size) }
}

function sizeOf(marks: readonly Mark[]): number | undefined {
  const size = Number(marks.find((m) => m.type.name === 'docTextStyle')?.attrs.sizeHalfPoints)
  return size > 0 ? size : undefined
}

/** the guide as the dialog leaves it; a base or alignment left alone is not passed */
export interface RubyEdit {
  rt: string
  base?: string
  align?: RubyAlign
  reading?: Partial<RubyReading>
}

/** The guide on a note row uses the same dialog and half-point units as body text. */
export function noteRubyTarget(run: NoteRun): RubyTarget | null {
  if (!run.ruby) return null
  return {
    from: 0,
    to: 0,
    base: run.text,
    rt: run.ruby.rt,
    align: rubyAlignOf(run.ruby.xml),
    reading: rubyReadingOf(run.ruby.xml, run.sizeHalfPoints),
  }
}

/** Like the editor's inline recorder, put the proposed run before the struck original. */
export function noteGuideReplacement(before: NoteRun, after: NoteRun, author?: string): NoteRun[] {
  if (!author) return [after]
  const revision = { author, date: revisionDateNow() }
  return [
    { ...after, ins: revision },
    { ...before, del: revision },
  ]
}

export function applyNoteRuby(
  note: NoteInfo,
  target: NoteRun,
  edit: RubyEdit,
  author?: string,
): NoteInfo {
  if (
    !note.richParas ||
    !target.ruby ||
    target.ins ||
    target.del ||
    !note.richParas.some((p) => p.includes(target))
  )
    return note
  const base = edit.base?.trim() ? edit.base : target.text
  const rt = edit.rt.trim()
  const xml = rt ? editedRubyXml(target.ruby.xml, edit) : ''
  if (rt && !xml) return note
  const updated: NoteRun = {
    ...target,
    text: base,
    editedGuide: target.editedGuide ?? (target.ruby.eqXml ? 'eq' : 'ruby'),
    ruby: rt ? { rt, xml } : undefined,
  }
  const replacement = noteGuideReplacement(target, updated, author)
  const richParas = note.richParas.map((p) => p.flatMap((r) => (r === target ? replacement : [r])))
  const text =
    base === target.text
      ? note.text
      : richParas
          .map((p) =>
            p
              .filter((r) => !r.del)
              .map((r) => r.text)
              .join(''),
          )
          .join('\n')
  return { ...note, text, richParas }
}

/** the kept fragment with the edit applied; empty when a part it must change is not there */
function editedRubyXml(kept: string, edit: RubyEdit): string {
  let xml: string | null = setRubyReadingXml(kept, edit.rt.trim())
  if (xml && edit.base !== undefined) xml = setRubyBaseXml(xml, edit.base)
  if (xml && edit.align) xml = setRubyAlignXml(xml, edit.align)
  if (xml && edit.reading) xml = withReading(xml, edit.reading)
  return xml ?? ''
}

function withReading(xml: string, reading: Partial<RubyReading>): string | null {
  const base = rubyReadingStyleOf(xml).baseSizeHalfPoints ?? DEFAULT_BASE_HALF_POINTS
  return setRubyReadingStyleXml(xml, {
    ...(reading.font === undefined ? {} : { font: reading.font }),
    ...(reading.sizePt === undefined ? {} : { sizeHalfPoints: Math.round(reading.sizePt * 2) }),
    ...(reading.offsetPt === undefined
      ? {}
      : { raiseHalfPoints: restRaise(base) + Math.round(reading.offsetPt * 2) }),
  })
}

/** The dialog and headless note edits use the same initial size, raise and alignment. */
export function newRubyXml(
  base: string,
  size: number | undefined,
  edit: RubyEdit,
  lang = 'zh-CN',
): string {
  const xml = generateRubyXml(base, edit.rt.trim(), size, lang, edit.align)
  return edit.reading ? (withReading(xml, edit.reading) ?? xml) : xml
}

/**
 * Puts the reading on the target, keeping the formatting of the base text. An
 * empty reading takes the guide off and leaves the base as plain text.
 */
export function applyRuby(
  editor: Editor,
  target: RubyTarget,
  edit: RubyEdit,
  lang: string,
): boolean {
  const { state } = editor
  const { schema } = state
  const at = state.doc.nodeAt(target.from)
  const marks = at?.marks ?? []
  const reading = edit.rt.trim()
  const base = edit.base?.trim() ? edit.base : target.base
  if (!reading) {
    if (!target.rt && at?.type.name !== 'docRuby') return false
    return editor
      .chain()
      .focus()
      .command(({ tr }) => {
        tr.replaceWith(target.from, target.to, schema.text(base, marks))
        return true
      })
      .run()
  }
  // a guide that is already there keeps everything the dialog did not change
  const kept = at?.type.name === 'docRuby' ? String(at.attrs.xml ?? '') : ''
  const xml =
    (kept && editedRubyXml(kept, { ...edit, base: base === target.base ? undefined : base })) ||
    newRubyXml(
      base,
      sizeOf(marks),
      { ...edit, align: edit.align ?? target.align ?? 'center' },
      lang,
    )
  const ruby = schema.nodes.docRuby.create({ base, rt: reading, xml }, null, marks)
  return editor
    .chain()
    .focus()
    .command(({ tr }) => {
      tr.replaceWith(target.from, target.to, ruby)
      // the guide stays selected, so the dialog can be opened on it again
      tr.setSelection(NodeSelection.create(tr.doc, target.from))
      return true
    })
    .run()
}
