import type { WebContents } from 'electron'
import { readFileSync } from 'node:fs'
import {
  byId,
  StudioError,
  studioHash,
  type StudioDocument,
  type StudioStore,
} from '@genoffice/project-store/studio'
import { sessions } from '../../../slides/src/main/session-state'
import { runLiveSlidesTxn } from './mcp/slides-bridge'
import {
  convertPage,
  describePages,
  firstPage,
  pageStamp,
  parsePlan,
  planForEdit,
  readPlan,
} from './presentation-engine'
import type { PresentationRequest, PresentationReply } from '../shared/presentation'

interface Host {
  open(path: string): boolean
  active(document: StudioDocument): WebContents
  // A replacement must not race a pending edit overlay or a native save.
  guard(wc: WebContents, document: StudioDocument, work: () => void): Promise<void>
}

export async function present(
  owner: StudioStore,
  request: PresentationRequest,
  host: Host,
): Promise<PresentationReply> {
  const p = owner.read()
  const cmd = request.command
  if (p.id !== request.projectId || p.revision !== request.revision)
    throw new StudioError('revision')
  if (cmd.kind === 'source') {
    const a = byId(p.artifacts, cmd.id)
    if (a.role !== 'material' || !/\.(md|txt)$/i.test(a.title) || a.sizeBytes > 256 * 1024)
      throw new StudioError('guideInvalid')
    return {
      source: owner
        .bytes(a)
        .toString('utf8')
        .replace(/^\uFEFF/, ''),
    }
  }
  if (cmd.kind === 'start') {
    const plan = parsePlan(cmd.plan)
    const source = await convertPage(owner, plan, 0)
    const first = await firstPage(source.source)
    const stem = Array.from(plan.title.replace(/[\\/:*?"<>|]/g, '-'))
      .slice(0, 50)
      .join('')
    const materials = plan.pages.flatMap((item) => (item.svgId ? [item.svgId] : []))
    if (plan.materialId) materials.push(plan.materialId)
    const documentId = await owner.startPresentation(p.revision, {
      title: stem + '.pptx',
      plan: Buffer.from(JSON.stringify(plan)),
      materials,
      version: source.version,
      workflowHash: source.workflowHash,
      ...first,
    })
    const current = owner.read()
    const d = byId(current.documents, documentId)
    const opened = host.open(owner.path(d.workingPath))
    return {
      documentId,
      revision: current.revision,
      ...(!opened ? { error: 'openFirst' } : {}),
      deck: {
        documentId,
        plan,
        version: source.version,
        pages: plan.pages.map((_, i) => ({
          ...(!i ? { index: 0 } : {}),
          locked: false,
          modified: false,
        })),
      },
    }
  }
  const doc = byId(p.documents, cmd.id)
  if (!doc.presentation || doc.pending || doc.reload) throw new StudioError('conflict')
  const wc = host.active(doc)
  const session = sessions.get(wc.id)
  const path = owner.path(doc.workingPath)
  if (!session || session.path !== path) throw new StudioError('openFirst')
  const live = () => {
    if (
      host.active(doc) !== wc ||
      sessions.get(wc.id) !== session ||
      session.path !== path ||
      session.masterEdit ||
      session.historyBatch ||
      session.transformPreview ||
      session.readOnly
    )
      throw new StudioError('busy')
    if (studioHash(readFileSync(path)) !== byId(p.artifacts, doc.currentArtifactId).sha256)
      throw new StudioError('changed')
    if (session.opened.deck.size.cx !== 12192000 || session.opened.deck.size.cy !== 6858000)
      throw new StudioError('guideSize')
  }
  let plan = readPlan(owner, doc)
  let current = p
  if (cmd.kind !== 'inspect') {
    const i = cmd.page
    if (!Number.isSafeInteger(i) || !plan.pages[i]) throw new StudioError('guideInvalid')
    live()
    if (cmd.kind === 'show') {
      const index = describePages(session.opened, plan, doc.presentation)[i].index
      if (index === undefined) throw new StudioError('guideInvalid')
      wc.send('slides:studio-page', index)
    } else if (cmd.kind === 'lock') {
      current = owner.updatePresentation(p.revision, doc.id, (state) => {
        const locked = new Set(state.locked)
        plan.pages.forEach((page, n) => {
          if (n !== i && !(cmd.chapter === true && page.chapter === plan.pages[i].chapter)) return
          if (cmd.locked === true) locked.add(n)
          else locked.delete(n)
        })
        state.locked = [...locked]
      })
    } else if (cmd.kind === 'append' || cmd.kind === 'replace') {
      const edit = planForEdit(plan, doc.presentation, session.opened, i, cmd.kind, cmd.brief)
      const output = await convertPage(owner, edit.plan, i)
      if (output.version !== doc.presentation.version) throw new StudioError('guideVersion')
      // Inserting before an existing slide shifts the editor's selection.
      // Freeze pending overlays for this case just as for replacement.
      const beforeExisting =
        planForEdit(plan, doc.presentation, session.opened, i, cmd.kind, cmd.brief).at <
        session.opened.deck.slides.length
      const apply = () => {
        live()
        current = owner.updatePresentation(
          p.revision,
          doc.id,
          (state) => {
            // Resolve again after Python returns. The author may have reordered,
            // locked or edited a page while the conversion was in progress.
            const { at } = planForEdit(plan, state, session.opened, i, cmd.kind, cmd.brief)
            const result = runLiveSlidesTxn(
              wc.id,
              {
                ops: [
                  {
                    op: 'insertSlidePptx',
                    source: output.source,
                    at,
                    replace: cmd.kind === 'replace',
                  },
                ],
              },
              { refreshAnnotations: beforeExisting },
            )
            if (!result.applied) throw new StudioError('guideConversion')
            state.stamps[i] = pageStamp(session.opened, at)
          },
          Buffer.from(JSON.stringify(edit.plan)),
        )
        plan = edit.plan
      }
      if (beforeExisting) await host.guard(wc, doc, apply)
      else apply()
    } else throw new StudioError('guideInvalid')
  }
  const state = byId(current.documents, doc.id).presentation!
  return {
    revision: current.revision,
    deck: {
      documentId: doc.id,
      plan,
      version: state.version,
      pages: describePages(session.opened, plan, state),
    },
  }
}
