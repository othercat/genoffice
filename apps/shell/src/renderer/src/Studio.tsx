import { useCallback, useEffect, useRef, useState } from 'react'
import type { StudioArtifact, StudioDocument } from '@genoffice/project-store/studio'
import {
  STUDIO_WIDTH,
  type StudioAction,
  type StudioApi,
  type StudioView,
} from '../../shared/studio-api'
import { studioText, type StudioKey } from './i18n/studio'
import { FileBadge } from './file-badge'
import { PresentationWizard } from './PresentationWizard'
import appIcon from './assets/app-icon.png'
import { useI18n } from './locale'
import './studio.css'

declare global {
  interface Window {
    officeStudio: StudioApi
  }
}
const extension = (name: string) => name.split('.').pop()?.toLowerCase() ?? ''
function OfficeMark() {
  return <img src={appIcon} width={22} height={22} alt="" draggable={false} />
}
export function StudioToggle({ open, toggle }: { open: boolean; toggle: () => void }) {
  const { lang } = useI18n()
  return (
    <button type="button" className="studio-toggle" aria-pressed={open} onClick={toggle}>
      <OfficeMark />
      {studioText(lang, 'studio')}
    </button>
  )
}

export function Studio({ activePath }: { activePath?: string }) {
  const { lang, dateLocale } = useI18n()
  const t = (key: StudioKey) => studioText(lang, key)
  const [view, setView] = useState<StudioView>()
  const [selected, setSelected] = useState('')
  const [wizard, setWizard] = useState<{ resume?: string }>()
  const [error, setError] = useState<string>()
  const [busy, setBusy] = useState(false)
  const pending = useRef(false)
  const sequence = useRef(0)
  const request = useCallback(async (action: StudioAction) => {
    if (pending.current) return
    const passive = action.kind === 'status'
    const token = ++sequence.current
    if (!passive) {
      pending.current = true
      setBusy(true)
      setError(undefined)
    }
    try {
      const result = await window.officeStudio.request(action)
      if (token !== sequence.current) return
      if (result.view) setView(result.view)
      if (result.error) setError(result.error)
      else if (
        passive &&
        result.view &&
        !Object.values(result.view.working).some(
          (w) => w.editor === 'dirty' || w.editor === 'failed',
        )
      )
        setError((previous) => (previous === 'dirty' ? undefined : previous))
    } catch {
      setError('ioError')
    } finally {
      if (!passive) {
        pending.current = false
        setBusy(false)
      }
    }
  }, [])
  useEffect(() => {
    void request({ kind: 'restore' })
    const refresh = () => void request({ kind: 'status' })
    const off = window.officeStudio.onChanged(refresh)
    const timer = window.setInterval(refresh, 1800)
    return () => {
      off()
      window.clearInterval(timer)
    }
  }, [request])
  const p = view?.project
  const active = p?.documents.find(
    (d) =>
      activePath?.replaceAll('\\', '/') === view?.root.replaceAll('\\', '/') + '/' + d.workingPath,
  )?.id
  useEffect(() => {
    if (active) setSelected(active)
  }, [active])
  const working = p?.documents.find((d) => d.id === selected)
  const item = view && p?.artifacts.find((a) => a.id === (working?.currentArtifactId ?? selected))
  const act = (
    kind: 'open' | 'save' | 'adopt' | 'copy' | 'retry' | 'reconcile',
    id: string,
    sha256?: string,
  ) => {
    if (p) void request({ kind, projectId: p.id, revision: p.revision, id, sha256 })
  }
  const choose = () => void request({ kind: 'choose' })
  const refresh = () => void request({ kind: 'refresh' })
  const importFiles = () =>
    p && void request({ kind: 'import', projectId: p.id, revision: p.revision })
  const documentLabel = (d: StudioDocument) =>
    p?.documents.some((other) => other.id !== d.id && other.title === d.title)
      ? d.title + ' · ' + d.id.slice(0, 8)
      : d.title
  const version = (a: StudioArtifact) => {
    const versions = p?.artifacts.filter(
      (i) => i.documentId === a.documentId && i.reviewStatus === 'accepted',
    )
    const index = versions?.findIndex((i) => i.id === a.id) ?? -1
    return index < 0 ? '' : 'V' + (index + 1)
  }
  function fileState(d: StudioDocument): StudioKey {
    const w = view!.working[d.id]
    if (w.health === 'conflict') return 'recovery'
    if (
      w.editor === 'saving' ||
      w.editor === 'busy' ||
      w.editor === 'failed' ||
      w.editor === 'reloadFailed'
    )
      return w.editor
    if (w.health !== 'ok') return w.health
    if (!w.savedInput) return 'missing'
    return w.editor ?? 'clean'
  }
  function review(a: StudioArtifact): StudioKey {
    if (view!.files[a.id] !== 'ok') return 'missing'
    if (view!.pdf[a.id]) return view!.pdf[a.id] as StudioKey
    if (a.role === 'candidate' && a.reviewStatus !== 'accepted') {
      if (!a.basedOn) return 'unknown'
      const w = view!.working[a.documentId!]
      if (
        w?.savedInput?.artifactId !== a.basedOn.artifactId ||
        w.savedInput.sha256 !== a.basedOn.sha256
      )
        return 'conflict'
      return a.reviewStatus
    }
    if (a.role === 'candidate') return 'accepted'
    return a.role
  }
  function row(a: StudioArtifact, d?: StudioDocument) {
    const key = d?.id ?? a.id
    const state = d ? fileState(d) : review(a)
    const doc = d ?? p?.documents.find((i) => i.id === a.documentId)
    const name = doc && a.role !== 'export' ? documentLabel(doc) : a.title
    const suffix = a.role === 'candidate' && !d ? ' · ' + a.id.slice(0, 6) : ''
    const label = d || a.documentId ? version(a) : ''
    const warn = [
      'conflict',
      'stale',
      'recovery',
      'failed',
      'changed',
      'missing',
      'reloadFailed',
      'unsaved',
      'pending',
    ].includes(state)
    return (
      <button
        type="button"
        key={key}
        className="studio-row"
        aria-pressed={selected === key}
        title={d?.workingPath ?? a.path}
        onClick={() => {
          setSelected(key)
          setError(undefined)
          if (d && !d.pending && !d.reload) act('open', key)
        }}
        onDoubleClick={() => {
          if (!d) act('copy', key)
        }}
      >
        <FileBadge ext={extension(a.path)} size={25} />
        <span>
          <b>{name}</b>
          <small data-warn={warn}>
            {t(state)}
            {suffix}
          </small>
        </span>
        {label && <code>{label}</code>}
      </button>
    )
  }
  function group(title: StudioKey, list: StudioArtifact[], expanded: boolean) {
    return (
      <details className="studio-group" open={expanded} key={title}>
        <summary>
          {t(title)} <span>{list.length}</span>
        </summary>
        {list.length ? list.map((a) => row(a)) : <p>{t('empty')}</p>}
      </details>
    )
  }
  function inspector(a: StudioArtifact, s: StudioView) {
    const doc = s.project.documents.find((d) => d.id === a.documentId)
    const w = doc && s.working[doc.id]
    const run = s.project.runs.find((r) => r.id === a.runId)
    const state = working ? fileState(working) : review(a)
    const base = a.basedOn ?? a.derivedFrom
    const parent = s.project.artifacts.find((i) => i.id === base?.artifactId)
    const canAdopt = !working && a.role === 'candidate' && a.reviewStatus === 'unreviewed' && !!base
    const title = doc && a.role !== 'export' ? documentLabel(doc) : a.title
    return (
      <section className="studio-inspector" key={selected}>
        <header>
          <b title={title}>{title}</b>
          <code>{version(a)}</code>
        </header>
        <div className="studio-caption">
          {t(working ? 'working' : a.role)} · {t(state)}
        </div>
        <div className="studio-actions">
          {working ? (
            working.reload ? (
              <button onClick={() => act('retry', working.id)}>{t('retry')}</button>
            ) : w?.health === 'changed' ? (
              <button onClick={() => act('reconcile', working.id, w.sha256)}>
                {t('reconcile')}
              </button>
            ) : (
              <button
                disabled={
                  busy || w?.health !== 'ok' || w?.editor === 'saving' || w?.editor === 'busy'
                }
                onClick={() => act('save', working.id)}
              >
                {t('save')}
              </button>
            )
          ) : (
            <button disabled={busy || s.files[a.id] !== 'ok'} onClick={() => act('copy', a.id)}>
              {t('copy')}
            </button>
          )}
          {canAdopt && (
            <button
              className="studio-primary"
              disabled={busy || state !== 'unreviewed' || !!doc?.reload}
              onClick={() => act('adopt', a.id)}
            >
              {t('adopt')}
            </button>
          )}
        </div>
        {parent && (
          <button className="studio-base" onClick={() => setSelected(parent.id)}>
            {t('base')} · {doc ? documentLabel(doc) : parent.title} {version(parent)} ·{' '}
            {parent.sha256.slice(0, 8)}
          </button>
        )}
        <details>
          <summary>{t('details')}</summary>
          <div className="studio-meta">
            <span>
              {new Date(a.createdAt).toLocaleString(dateLocale)} ·{' '}
              {a.sizeBytes.toLocaleString(dateLocale)} B
            </span>
            <span>
              {t('path')} · {working?.workingPath ?? a.path}
            </span>
            {doc && (
              <span>
                {t('working')} ID · {doc.id}
              </span>
            )}
            <span>ID · {a.id}</span>
            <span>SHA-256 · {a.sha256}</span>
            {a.role === 'candidate' && <span>{a.title}</span>}
            {base && (
              <span>
                {t('base')} · {base.artifactId} · {base.sha256}
              </span>
            )}
            {a.exportInfo && (
              <strong>
                {a.exportInfo.renderer} {a.exportInfo.version} · {a.exportInfo.scope}
              </strong>
            )}
            {run ? (
              <>
                <strong>
                  {t('runs')} · {run.executor.kind} {run.executor.version} ·{' '}
                  {t(run.status === 'failed' ? 'runFailed' : run.status)}
                </strong>
                <span>{run.summary}</span>
                <span>
                  {t('checked')} · {run.checks.join(' · ')}
                </span>
                {run.workflowId && (
                  <span>
                    {run.workflowId} · {run.workflowHash}
                  </span>
                )}
                <span>
                  {t('result')} · {run.outputArtifactIds.join(', ')}
                </span>
              </>
            ) : (
              a.role === 'candidate' && <span>{t('external')}</span>
            )}
            {s.project.artifacts
              .filter((other) => other.derivedFrom?.artifactId === a.id)
              .map((pdf) => (
                <button key={pdf.id} onClick={() => setSelected(pdf.id)}>
                  {pdf.title} · {t(review(pdf))}
                </button>
              ))}
          </div>
        </details>
      </section>
    )
  }
  if (wizard && view && p)
    return (
      <aside aria-label={t('studio')} className="studio" style={{ width: STUDIO_WIDTH }}>
        <PresentationWizard
          key={p.id}
          view={view}
          active={active}
          resume={wizard.resume}
          close={() => setWizard(undefined)}
          importFiles={importFiles}
          open={(id) => act('open', id)}
          save={(id) => act('save', id)}
        />
        {error && (
          <button role="alert" className="studio-error" onClick={() => setError(undefined)}>
            {t(error as StudioKey)} ×
          </button>
        )}
      </aside>
    )
  return (
    <aside aria-label={t('studio')} className="studio" style={{ width: STUDIO_WIDTH }}>
      <div className="studio-head">
        <div>
          <span>{t('local')}</span>
          <b title={view?.root}>{p?.title ?? t('studio')}</b>
        </div>
        {p && (
          <>
            <button title={t('refreshHint')} aria-label={t('refresh')} onClick={refresh}>
              ↻
            </button>
            <button className="studio-switch" onClick={choose}>
              {t('switchProject')}
            </button>
          </>
        )}
      </div>
      {error && (
        <button role="alert" className="studio-error" onClick={() => setError(undefined)}>
          {t(error as StudioKey)} ×
        </button>
      )}
      {view && p ? (
        <>
          <div className="presentation-entry">
            <button disabled={busy} onClick={() => setWizard({})}>
              ＋ {t('guide')}
            </button>
            {working?.presentation && (
              <button
                disabled={busy}
                onClick={() => {
                  if (active !== working.id) act('open', working.id)
                  setWizard({ resume: working.id })
                }}
              >
                {t('guideResume')} ›
              </button>
            )}
          </div>
          <div className="studio-bar">
            <button className="studio-primary" disabled={busy} onClick={importFiles}>
              ＋ {t('importFiles')}
            </button>
            <code title={p.id}>r{p.revision}</code>
          </div>
          <nav className="studio-nav" key={p.id}>
            <details className="studio-group" open>
              <summary>
                {t('working')} <span>{p.documents.length}</span>
              </summary>
              {p.documents.length ? (
                p.documents.map((d) =>
                  row(
                    p.artifacts.find((a) => a.id === d.currentArtifactId)!,
                    d,
                  ),
                )
              ) : (
                <p>{t('start')}</p>
              )}
            </details>
            {group('candidates', p.artifacts.filter((a) => a.role === 'candidate').reverse(), true)}
            {group(
              'deliveries',
              p.artifacts.filter((a) => extension(a.path) === 'pdf').reverse(),
              true,
            )}
            {group(
              'sources',
              p.artifacts.filter((a) => a.role === 'material' || a.role === 'source'),
              false,
            )}
            {group(
              'history',
              p.artifacts.filter((a) => a.documentId && a.reviewStatus === 'accepted').reverse(),
              false,
            )}
            <details className="studio-group">
              <summary>
                {t('runs')} <span>{p.runs.length}</span>
              </summary>
              {p.runs.length ? (
                p.runs
                  .slice()
                  .reverse()
                  .map((run) => (
                    <button
                      className="studio-row"
                      key={run.id}
                      onClick={() => setSelected(run.outputArtifactIds[0])}
                    >
                      <span>
                        <b>{run.executor.kind}</b>
                        <small>
                          {t(run.status === 'failed' ? 'runFailed' : run.status)} · {run.summary}
                        </small>
                      </span>
                    </button>
                  ))
              ) : (
                <p>{t('noRuns')}</p>
              )}
            </details>
          </nav>
          {item ? inspector(item, view) : <p>{t('historyHint')}</p>}
        </>
      ) : (
        <div className="studio-empty">
          <OfficeMark />
          <p>{t('intro')}</p>
          <button className="studio-primary" disabled={busy} onClick={choose}>
            {t('choose')}
          </button>
          <div className="presentation-entry">
            <button
              disabled={busy}
              onClick={() => {
                setWizard({})
                choose()
              }}
            >
              ＋ {t('guide')}
            </button>
          </div>
        </div>
      )}
    </aside>
  )
}
