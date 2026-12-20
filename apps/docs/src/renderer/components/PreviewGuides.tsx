import { useMemo } from 'react'
import type { Node as PmNode } from '@tiptap/pm/model'
import type { NoteInfo } from '@genoffice/docx-engine'
import type { RevisionRange } from '../editor/revisions'
import { noteRunsInView, type RevisionDisplayMode } from '../editor/revision-view'
import { useI18n } from '../i18n/locale'

export function previewReadings(
  root: PmNode,
  footnotes: NoteInfo[],
  endnotes: NoteInfo[],
  mode: RevisionDisplayMode,
) {
  const groups: [string, string][][] = [[], [], []]
  root.descendants((node) => {
    if (node.type.name !== 'docRuby') return
    const excluded = mode === 'original' ? 'ins' : 'del'
    if (node.marks.some((m) => m.type.name === 'redaction' || m.type.name === excluded)) return
    groups[0].push([node.attrs.base, node.attrs.rt])
  })
  for (const [i, notes] of [footnotes, endnotes].entries()) {
    for (const note of notes) {
      for (const para of noteRunsInView(mode === 'all' ? 'none' : mode, note.richParas) ?? [])
        for (const run of para) if (run.ruby) groups[i + 1].push([run.text, run.ruby.rt])
    }
  }
  return groups
}

export function PreviewGuides({
  root,
  footnotes,
  endnotes,
  revisions,
  mode,
  onMode,
}: {
  root: PmNode
  footnotes: NoteInfo[]
  endnotes: NoteInfo[]
  revisions: RevisionRange[]
  mode: RevisionDisplayMode
  onMode: (mode: RevisionDisplayMode) => void
}) {
  const { t } = useI18n()
  const groups = useMemo(
    () => previewReadings(root, footnotes, endnotes, mode),
    [root, footnotes, endnotes, mode],
  )
  const changes = useMemo(
    () =>
      Array.from(
        new Map(
          revisions.flatMap((r) => (r.guide ? [[r.guide.key, r.guide] as const] : [])),
        ).values(),
      ),
    [revisions],
  )
  const total = groups.reduce((n, g) => n + g.length, 0)
  const labels = [t('ribbonStyleNormal'), t('appGoToFootnote'), t('appGoToEndnote')]
  return (
    <>
      {revisions.length > 0 && (
        <select
          className="pv-close"
          aria-label={t('ribbonRevDisplay')}
          value={mode}
          onChange={(e) => onMode(e.target.value as RevisionDisplayMode)}
        >
          <option value="all">{t('ribbonRevDisplayAll')}</option>
          <option value="simple">{t('ribbonRevDisplaySimple')}</option>
          <option value="none">{t('ribbonRevDisplayNone')}</option>
          <option value="original">{t('ribbonRevDisplayOriginal')}</option>
        </select>
      )}
      {(total > 0 || changes.length > 0) && (
        <details className="pv-guides">
          <summary className="pv-close">
            {t('ribbonPhoneticGuide')} · {total}
          </summary>
          <div className="pv-guides-list">
            {changes.length > 0 && (
              <strong>
                {t('ribbonRevDisplayAll')} · {changes.length}
              </strong>
            )}
            {changes.map((g) => (
              <div key={g.key}>
                <bdi>{g.base}</bdi>
                <span>
                  {g.before ?? '—'} → {g.after ?? '—'}
                </span>
              </div>
            ))}
            {groups.map(
              (group, i) =>
                group.length > 0 && (
                  <section key={labels[i]}>
                    <strong>
                      {labels[i]} · {group.length}
                    </strong>
                    {group.map(([base, reading], j) => (
                      <div key={j}>
                        <bdi>{base}</bdi>
                        <span>{reading}</span>
                      </div>
                    ))}
                  </section>
                ),
            )}
          </div>
        </details>
      )}
    </>
  )
}
