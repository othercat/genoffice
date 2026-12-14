import { useCallback, useEffect, useRef, useState } from 'react'
import {
  outlinePages,
  themes,
  type GuidedDeck,
  type PageBrief,
  type PresentationCommand,
  type PresentationTheme,
} from '../../shared/presentation'
import type { StudioView } from '../../shared/studio-api'
import { studioText, type StudioKey } from './i18n/studio'
import { useI18n } from './locale'
import './presentation.css'

interface Props {
  view: StudioView
  active?: string
  resume?: string
  close: () => void
  importFiles: () => void
  open: (id: string) => void
  save: (id: string) => void
}
export function PresentationWizard({
  view,
  active,
  resume,
  close,
  importFiles,
  open,
  save,
}: Props) {
  const { lang } = useI18n()
  const t = (key: StudioKey) => studioText(lang, key)
  const p = view.project
  const [stage, setStage] = useState(resume ? 3 : 0)
  const [name, setName] = useState('')
  const [outline, setOutline] = useState('')
  const [theme, setTheme] = useState<PresentationTheme>('ocean')
  const [materialId, setMaterialId] = useState<string>()
  const [svgIds, setSvgIds] = useState<string[]>([])
  const [pages, setPages] = useState<PageBrief[]>([])
  const [selected, select] = useState(0)
  const [id, setId] = useState(resume)
  const [deck, setDeck] = useState<GuidedDeck>()
  const [error, setError] = useState<StudioKey>()
  const [busy, setBusy] = useState(false)
  const [auto, setAuto] = useState(false)
  const [leaving, setLeaving] = useState(false)
  const running = useRef(false)
  const stop = useRef(false)
  const revision = useRef(p.revision)
  revision.current = Math.max(revision.current, p.revision)
  const working = id ? view.working[id] : undefined
  const ready =
    !!id && active === id && (working?.editor === 'clean' || working?.editor === 'dirty')
  const materials = p.artifacts.filter((a) => a.role === 'material' && view.files[a.id] === 'ok')
  const sources = materials.filter((a) => /\.(txt|md)$/i.test(a.title))
  const vectors = materials
    .filter((a) => /\.svg$/i.test(a.title))
    .sort((a, b) => a.title.localeCompare(b.title, undefined, { numeric: true }))
  const item = pages[selected]
  const status = deck?.pages[selected]
  const done = deck?.pages.filter((x) => x.index !== undefined).length ?? 0
  const steps = ['guideContent', 'guideChapters', 'guideStyle', 'guideCreate'] as const

  const hasDeck = !!deck
  const send = useCallback(
    async (command: PresentationCommand, quiet = false) => {
      if (running.current) return
      running.current = true
      if (!quiet) {
        setBusy(true)
        setError(undefined)
      }
      try {
        const result = await window.officeStudio.presentation({
          projectId: p.id,
          revision: revision.current,
          command,
        })
        if (result.revision) revision.current = result.revision
        if (result.documentId) setId(result.documentId)
        if (result.deck) {
          const fresh = result.deck
          setDeck(fresh)
          if (command.kind === 'start' || !hasDeck) {
            setName(fresh.plan.title)
            setPages(fresh.plan.pages)
            setTheme(fresh.plan.theme)
            setStage(3)
            const next = fresh.pages.findIndex((x) => x.index === undefined)
            select(next < 0 ? 0 : next)
          }
        }
        if (result.error) {
          if (!quiet || !['loading', 'busy', 'revision'].includes(result.error))
            setError(result.error as StudioKey)
          return
        }
        return result
      } catch {
        setError('ioError')
        return
      } finally {
        running.current = false
        if (!quiet) setBusy(false)
      }
    },
    [p.id, hasDeck],
  )
  useEffect(
    () => () => {
      stop.current = true
    },
    [],
  )
  useEffect(() => {
    if (id && ready && !auto && !running.current) void send({ kind: 'inspect', id }, true)
  }, [view, ready, id, auto, send])

  function go(to: number) {
    setError(undefined)
    if (to === 1 && stage === 0 && !pages.length) {
      const initial = svgIds.length
        ? vectors
            .filter((a) => svgIds.includes(a.id))
            .map((a) => {
              const title = a.title.replace(/\.svg$/i, '')
              return { chapter: title, title, body: '', notes: '', svgId: a.id }
            })
        : outlinePages(outline, name)
      if (!initial.length || initial.length > 100) {
        setError('guideInvalid')
        return
      }
      setPages(initial)
      select(0)
    }
    setStage(to)
  }
  function edit(field: keyof PageBrief, value: string) {
    setPages(pages.map((page, i) => (i === selected ? { ...page, [field]: value } : page)))
  }
  function choose(i: number) {
    select(i)
    setError(undefined)
    if (id && deck?.pages[i]?.index !== undefined && ready) void send({ kind: 'show', id, page: i })
  }
  async function generateRest(chapter?: string) {
    if (!id || running.current) return
    stop.current = false
    setAuto(true)
    try {
      for (let i = 0; i < pages.length && !stop.current; i++) {
        if (chapter !== undefined && pages[i].chapter !== chapter) continue
        if (deck?.pages[i].index !== undefined || deck?.pages[i].locked) continue
        select(i)
        const result = await send({ kind: 'append', id, page: i, brief: pages[i] })
        if (!result?.deck) break
      }
    } finally {
      setAuto(false)
    }
  }
  const pending = busy || auto
  const fill = (value: string) => {
    setOutline(value)
    setPages([])
    setSvgIds([])
  }
  const sample = () => {
    setName(t('guideSampleName'))
    fill(t('guideSampleText'))
    setMaterialId(undefined)
  }
  const block = stage === 3 && (!ready || !!status?.modified || !!status?.locked)
  const changed =
    deck && pages.some((page, i) => JSON.stringify(page) !== JSON.stringify(deck.plan.pages[i]))
  const exit = () =>
    changed || (!id && (pages.length || outline || name || svgIds.length))
      ? setLeaving(true)
      : close()
  const chapter = deck?.plan.pages[selected]?.chapter
  const chapterPages = deck?.pages.filter((_, i) => deck.plan.pages[i].chapter === chapter) ?? []
  const chapterLocked = chapterPages.every((s) => s.locked)
  const chapterChanged = pages.some((page, i) => page.chapter !== deck?.plan.pages[i]?.chapter)
  const canContinue =
    stage === 0
      ? !!name.trim() && (!!outline.trim() || svgIds.length > 0)
      : pages.length > 0 && pages.every((page) => page.title.trim() && page.chapter.trim())
  const selectedSvg = !!item?.svgId
  const sessionName = p.documents.find((d) => d.id === id)?.title

  return (
    <section className="presentation" aria-label={t('guide')}>
      <header>
        <button type="button" onClick={exit} disabled={pending} aria-label={t('guideExit')}>
          ‹
        </button>
        <strong>{t('guide')}</strong>
        <small>{stage + 1} / 4</small>
      </header>
      <ol aria-label={t('guide')}>
        {steps.map((s, i) => (
          <li key={s} aria-current={i === stage ? 'step' : undefined} data-past={i < stage}>
            {t(s)}
          </li>
        ))}
      </ol>
      {error && (
        <button className="studio-error" role="alert" onClick={() => setError(undefined)}>
          {t(error)} ×
        </button>
      )}
      {leaving && (
        <div className="presentation-content" role="alert">
          <strong>{t('guideDiscard')}</strong>
          <button className="studio-primary" onClick={() => setLeaving(false)}>
            {t('guideKeep')}
          </button>
          <button onClick={close}>{t('guideExit')}</button>
        </div>
      )}
      <div className="presentation-content" key={stage} hidden={leaving}>
        {stage === 0 && (
          <>
            <label>
              {t('guideTitle')}
              <input
                value={name}
                maxLength={100}
                placeholder={t('guideTitleHint')}
                onChange={(e) => setName(e.target.value)}
              />
            </label>
            <div className="presentation-tools">
              <button onClick={importFiles} disabled={busy}>
                {t('importFiles')}
              </button>
              <button onClick={sample} disabled={!!outline || !!name || svgIds.length > 0}>
                {t('guideSample')}
              </button>
            </div>
            {!!sources.length && (
              <label>
                {t('guideSource')}
                <select
                  value={materialId ?? ''}
                  disabled={busy}
                  onChange={async (e) => {
                    const key = e.target.value
                    if (!key) {
                      setMaterialId(undefined)
                      return
                    }
                    const result = await send({ kind: 'source', id: key })
                    if (result?.source !== undefined) {
                      fill(result.source)
                      setMaterialId(key)
                      if (!name)
                        setName(
                          sources.find((a) => a.id === key)?.title.replace(/\.[^.]+$/, '') ?? '',
                        )
                    }
                  }}
                >
                  <option value="">{t('guidePaste')}</option>
                  {sources.map((a) => (
                    <option key={a.id} value={a.id}>
                      {a.title}
                    </option>
                  ))}
                </select>
              </label>
            )}
            {!svgIds.length && (
              <label>
                {t('guideOutline')}
                <textarea
                  rows={9}
                  value={outline}
                  maxLength={262144}
                  placeholder={t('guideOutlineHint')}
                  onChange={(e) => fill(e.target.value)}
                />
              </label>
            )}
            <small>{t('guideInputHint')}</small>
            {!!vectors.length && (
              <details open={!!svgIds.length}>
                <summary>
                  {t('guideDesigns')} · {svgIds.length}/{vectors.length}
                </summary>
                <small>{t('guideSvgHint')}</small>
                {vectors.map((a) => (
                  <label key={a.id} className="presentation-choice">
                    <input
                      type="checkbox"
                      checked={svgIds.includes(a.id)}
                      onChange={(e) => {
                        setPages([])
                        setSvgIds(
                          e.target.checked
                            ? [...svgIds, a.id]
                            : svgIds.filter((key) => key !== a.id),
                        )
                      }}
                    />
                    {a.title}
                  </label>
                ))}
              </details>
            )}
          </>
        )}
        {stage === 3 && id && (
          <>
            <strong>{sessionName ?? name}</strong>
            <div className="presentation-progress" aria-live="polite">
              <span>
                {done} / {pages.length} · {auto ? t('guideBuilding') : t('guideReady')}
              </span>
              {working?.editor && <small>{t(working.editor)}</small>}
            </div>
            <progress max={pages.length || 1} value={done} />
            {!ready && (
              <button className="studio-primary" onClick={() => open(id)} disabled={pending}>
                {t('guideOpen')}
              </button>
            )}
            {error === undefined && ready && done === pages.length && (
              <small>{t('guideFinished')}</small>
            )}
          </>
        )}
        {(stage === 1 || stage === 3) && item && (
          <>
            <div className="presentation-list">
              {pages.map((page, i) => {
                const state = deck?.pages[i]
                return (
                  <button
                    key={i}
                    aria-pressed={selected === i}
                    onClick={() => choose(i)}
                    disabled={pending}
                    title={page.title}
                  >
                    <span>{String(i + 1).padStart(2, '0')}</span>
                    <b>{page.title}</b>
                    {state && (
                      <small>
                        {state.locked
                          ? t('guideLocked')
                          : state.modified
                            ? t('guideEdited')
                            : state.index !== undefined
                              ? '✓'
                              : t('guideWaiting')}
                      </small>
                    )}
                  </button>
                )
              })}
            </div>
            {stage === 1 && (
              <div className="presentation-tools">
                <button
                  disabled={!selected}
                  onClick={() => {
                    const list = pages.slice()
                    list.splice(selected - 1, 0, ...list.splice(selected, 1))
                    setPages(list)
                    select(selected - 1)
                  }}
                >
                  {t('guideUp')}
                </button>
                <button
                  disabled={pages.length >= 100}
                  onClick={() => {
                    const list = pages.slice()
                    list.splice(selected + 1, 0, {
                      chapter: item.chapter,
                      title: '',
                      body: '',
                      notes: '',
                    })
                    setPages(list)
                    select(selected + 1)
                  }}
                >
                  {t('guideAdd')}
                </button>
                <button
                  disabled={pages.length < 2}
                  onClick={() => {
                    setPages(pages.filter((_, i) => i !== selected))
                    select(Math.max(0, selected - 1))
                  }}
                >
                  {t('guideRemove')}
                </button>
              </div>
            )}
            {stage === 3 && id && status && (
              <div className="presentation-tools">
                <button
                  disabled={!ready || pending}
                  onClick={() =>
                    void send({ kind: 'lock', id, page: selected, locked: !status.locked })
                  }
                >
                  {t(status.locked ? 'guideUnlock' : 'guideLock')}
                </button>
                {chapterPages.length > 1 && !chapterChanged && (
                  <button
                    disabled={!ready || pending}
                    onClick={() =>
                      void send({
                        kind: 'lock',
                        id,
                        page: selected,
                        locked: !chapterLocked,
                        chapter: true,
                      })
                    }
                  >
                    {t(chapterLocked ? 'guideUnlockChapter' : 'guideLockChapter')}
                  </button>
                )}
                <button
                  disabled={!ready || pending || status.index === undefined}
                  onClick={() => choose(selected)}
                >
                  {t('guideLocate')}
                </button>
              </div>
            )}
            {stage === 3 &&
              chapterPages.length > 1 &&
              !chapterChanged &&
              chapterPages.some((s) => s.index === undefined && !s.locked) && (
                <button
                  className="presentation-make"
                  disabled={pending || !ready}
                  onClick={() => void generateRest(chapter)}
                >
                  {t('guideMakeChapter')} · {chapter}
                </button>
              )}
            {status?.modified ? (
              <small>{t('guideProtected')}</small>
            ) : (
              <>
                <fieldset disabled={pending || block}>
                  <label>
                    {t('guideChapter')}
                    <input
                      value={item.chapter}
                      maxLength={100}
                      onChange={(e) => edit('chapter', e.target.value)}
                    />
                  </label>
                  {!selectedSvg && (
                    <>
                      <label>
                        {t('guidePageTitle')}
                        <input
                          value={item.title}
                          maxLength={100}
                          onChange={(e) => edit('title', e.target.value)}
                        />
                      </label>
                      <label>
                        {t('guideBody')}
                        <textarea
                          rows={4}
                          value={item.body}
                          placeholder={t('guideDivider')}
                          onChange={(e) => edit('body', e.target.value)}
                        />
                      </label>
                    </>
                  )}
                  <label>
                    {t('guideNotes')}
                    <textarea
                      rows={2}
                      value={item.notes}
                      onChange={(e) => edit('notes', e.target.value)}
                    />
                  </label>
                </fieldset>
                {stage === 3 && id && (
                  <button
                    className="presentation-make"
                    disabled={pending || block || !item.title.trim() || !item.chapter.trim()}
                    onClick={async () => {
                      const append = status?.index === undefined
                      const result = await send({
                        kind: append ? 'append' : 'replace',
                        id,
                        page: selected,
                        brief: item,
                      })
                      if (result?.deck && append) {
                        const next = result.deck.pages.findIndex(
                          (x) => x.index === undefined && !x.locked,
                        )
                        if (next >= 0) select(next)
                      }
                    }}
                  >
                    {t(status?.index === undefined ? 'guideAppend' : 'guideReplace')}
                  </button>
                )}
                {changed && <small>{t('guideDraft')}</small>}
              </>
            )}
          </>
        )}
        {stage === 2 && (
          <>
            <strong>{name}</strong>
            <small>
              {new Set(pages.map((a) => a.chapter)).size} {t('guideChapters')} · {pages.length}{' '}
              {t('guidePages')} · 16∶9
            </small>
            {pages.some((a) => !a.svgId) &&
              themes.map((key) => (
                <button
                  key={key}
                  className="presentation-theme"
                  data-tone={key}
                  aria-pressed={theme === key}
                  onClick={() => setTheme(key)}
                >
                  <span>
                    <i />
                    Aa
                  </span>
                  <b>{t(key)}</b>
                  {key === theme ? '✓' : ''}
                </button>
              ))}
            {pages.some((a) => a.svgId) && <small>{t('guideOriginal')}</small>}
            <small>{t('guideConfirm')}</small>
          </>
        )}
      </div>
      <footer hidden={leaving}>
        <small>
          PPT Master {deck?.version ?? '7'} · {t('guideLocal')}
        </small>
        {stage < 3 ? (
          <div>
            <button disabled={pending} onClick={() => (stage ? go(stage - 1) : exit())}>
              {t(stage ? 'guideBack' : 'guideExit')}
            </button>
            <button
              className="studio-primary"
              disabled={pending || !canContinue}
              onClick={() => {
                if (stage < 2) go(stage + 1)
                else
                  void send({
                    kind: 'start',
                    plan: {
                      title: name,
                      theme,
                      pages,
                      materialId: svgIds.length ? undefined : materialId,
                    },
                  })
              }}
            >
              {t(busy ? 'guideBuilding' : stage === 2 ? 'guideStart' : 'guideNext')}
            </button>
          </div>
        ) : (
          <div>
            <button onClick={exit} disabled={pending}>
              {t('guideExit')}
            </button>
            {auto ? (
              <button
                className="studio-primary"
                onClick={() => {
                  stop.current = true
                }}
              >
                {t('guideStop')}
              </button>
            ) : (
              <>
                {!!deck?.pages.some((x) => x.index === undefined && !x.locked) && (
                  <button disabled={!ready || pending} onClick={() => void generateRest()}>
                    {t('guideAll')}
                  </button>
                )}
                <button
                  className="studio-primary"
                  disabled={!ready || pending || !id || working?.editor !== 'dirty'}
                  onClick={() => id && save(id)}
                >
                  {t('save')}
                </button>
              </>
            )}
          </div>
        )}
      </footer>
    </section>
  )
}
