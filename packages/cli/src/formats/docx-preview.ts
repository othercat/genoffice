import { clipText } from '../preview'
import {
  applyDocOps,
  closeDocument,
  countRevisionsElsewhere,
  describeDocument,
  listNotes,
  listRevisions,
  openDocument,
  saveDocument,
  type PhoneticGuide,
} from './docx'

export const REVISION_VIEWS = ['markup', 'accepted', 'rejected'] as const
export type RevisionView = (typeof REVISION_VIEWS)[number]

// Do not let a large ruby dictionary undo the MCP image response limit.
const LIMIT = 80
const brief = (s: string) => clipText(s, 120).text

/** Use the same review operations as docs_apply on an isolated editor. Only
 * the export process sees its serialized copy. Never save over the source. */
export async function docxPreview(
  bytes: Uint8Array,
  view: RevisionView,
  guides: boolean,
  scale = 1,
) {
  const doc = await openDocument(bytes)
  try {
    const revisions = listRevisions(doc)
    const changes = new Map<string, object>()
    if (guides) {
      for (const { guide, location, noteId, blockIndex, id } of revisions) {
        if (!guide || changes.has(guide.key)) continue
        changes.set(guide.key, {
          location: location ?? 'body',
          noteId,
          blockIndex,
          id,
          base: brief(guide.base),
          before: guide.before === null ? null : brief(guide.before),
          after: guide.after === null ? null : brief(guide.after),
        })
      }
    }
    let input: Uint8Array | undefined
    if (view !== 'markup' && (revisions.length || (await countRevisionsElsewhere(doc)))) {
      const op = view === 'accepted' ? 'accept_changes' : 'reject_changes'
      await applyDocOps(doc, [{ op, all: true }])
      input = await saveDocument(doc)
    }
    if (!guides) return { input }
    // Note decisions may be applied to the XML part at save time. Read
    // the same bytes as the renderer instead of the stale in-memory note.
    const visible = input ? await openDocument(input) : doc
    try {
      const items: Array<
        PhoneticGuide & {
          guideIndex: number
          nominalPx: { base: number | null; reading: number; offset: number }
        }
      > = []
      let count = 0
      for (const block of [...describeDocument(visible, undefined, 1), ...listNotes(visible)]) {
        const target =
          'id' in block
            ? { location: block.kind, noteId: block.id, blockIndex: block.blockIndex }
            : { location: 'body', blockIndex: block.index }
        block.phoneticGuides?.forEach((g, guideIndex) => {
          if (++count <= LIMIT)
            items.push({
              ...target,
              guideIndex,
              ...g,
              base: brief(g.base),
              reading: brief(g.reading),
              font: brief(g.font),
              nominalPx: {
                base: g.baseSizePt === null ? null : g.baseSizePt * scale,
                reading: g.sizePt * scale,
                offset: g.offsetPt * scale,
              },
            })
        })
      }
      return {
        input,
        phoneticGuides: {
          scope: 'document',
          pixelsPerPoint: scale,
          count,
          items,
          changeCount: changes.size,
          changes: [...changes.values()].slice(0, LIMIT),
          truncated: count > LIMIT || changes.size > LIMIT,
        },
      }
    } finally {
      if (visible !== doc) closeDocument(visible)
    }
  } finally {
    closeDocument(doc)
  }
}
