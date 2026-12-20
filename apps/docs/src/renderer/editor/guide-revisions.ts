import type { Node as PmNode } from '@tiptap/pm/model'
import type { NoteRun } from '@genoffice/docx-engine'

/** An inserted replacement followed by the struck original, with the same
 * base. Neither side can be resolved alone without duplicating or losing it. */
export interface GuideChange {
  key: string
  base: string
  before: string | null
  after: string | null
}

export function bodyGuideChange(block: PmNode, pos: number, node: PmNode): GuideChange | undefined {
  const del = node.marks.find((m) => m.type.name === 'del')
  if (!del || del.attrs.move || node.marks.some((m) => m.type.name === 'ins')) return
  const next = block.resolve(pos).nodeBefore
  if (!next || (next.type.name !== 'docRuby' && node.type.name !== 'docRuby')) return
  const ins = next.marks.find((m) => m.type.name === 'ins')
  if (
    !ins ||
    ins.attrs.move ||
    ins.attrs.author !== del.attrs.author ||
    ins.attrs.date !== del.attrs.date
  )
    return
  if (next.marks.some((m) => m.type.name === 'del')) return
  if ([node, next].some((n) => n.marks.some((m) => m.type.name === 'redaction'))) return
  const base = node.text ?? node.attrs.base
  if (!base || base !== (next.text ?? next.attrs.base)) return
  return { key: 'body:' + pos, base, before: node.attrs.rt ?? null, after: next.attrs.rt ?? null }
}

export function noteGuideChange(
  key: string,
  next: NoteRun,
  old?: NoteRun,
): GuideChange | undefined {
  if (!old?.del || !next.ins || old.ins || next.del || old.del.move || next.ins.move) return
  if (
    old.del.author !== next.ins.author ||
    old.del.date !== next.ins.date ||
    next.text !== old.text ||
    !(next.ruby || old.ruby)
  )
    return
  return { key, base: old.text, before: old.ruby?.rt ?? null, after: next.ruby?.rt ?? null }
}

/** Select both records, including when the caller picked just one id or type. */
export function withGuidePairs<T extends { guide?: GuideChange }>(
  live: readonly T[],
  picked: T[],
): T[] {
  const keys = new Set(picked.flatMap((r) => (r.guide ? [r.guide.key] : [])))
  if (!keys.size) return picked
  const selected = new Set(picked)
  return live.filter((r) => selected.has(r) || (r.guide && keys.has(r.guide.key)))
}
