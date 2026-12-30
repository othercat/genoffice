import { randomUUID } from 'node:crypto'
import { existsSync, readFileSync, realpathSync, writeFileSync } from 'node:fs'
import { basename, dirname, extname, join, resolve, sep } from 'node:path'
import { setTimeout as delay } from 'node:timers/promises'
import {
  app,
  dialog,
  ipcMain,
  shell,
  webContents,
  type BrowserWindow,
  type WebContents,
} from 'electron'
import { observeOfficeSessions } from '@genoffice/electron-utils/office-session'
import type { EditorProbe, EditorReply } from '@genoffice/electron-utils/office-probe'
import {
  byId,
  pdfState,
  studioHash,
  StudioError,
  StudioStore,
  type StudioDocument,
  type StudioSnapshot,
} from '@genoffice/project-store/studio'
import type { StudioAction, StudioResult, StudioView } from '../shared/studio-api'
import type { PresentationRequest, PresentationReply } from '../shared/presentation'
import { present } from './presentation'
import type { TabManager } from './tab-manager'
import type { DirectoryWatch } from './directory-watch'
import { readAppSettings, writeAppSetting } from './app-settings'
import { OfficeWrites, matchesReply, verifiedLoad, type LoadedVersion } from './studio-handoff'

interface Host {
  watchDirectory: DirectoryWatch
  window: () => BrowserWindow | null
  tabs: () => TabManager
  open: (path: string) => boolean
  detached: (path: string) => unknown
}
const canonical = (path: string) => {
  try {
    return realpathSync(path)
  } catch {
    return resolve(path)
  }
}
const same = (a: string | undefined, b: string) => !!a && canonical(a) === b
const settings = () => join(app.getPath('userData'), 'app-settings.json')
const key = 'officeStudioRoot'
const failure = (error: unknown) =>
  error instanceof StudioError
    ? error.code
    : (error as NodeJS.ErrnoException)?.code === 'ENOENT'
      ? 'missing'
      : 'ioError'

export function registerStudio(host: Host) {
  const writes = new OfficeWrites()
  const loaded = new Map<number, LoadedVersion>()
  const failed = new Map<string, number>()
  const replies = new Map<string, (sender: number, reply: EditorReply) => void>()
  let store: StudioStore | undefined
  let cached: StudioSnapshot | undefined
  let watchers: ReturnType<DirectoryWatch>[] = []
  let timer: ReturnType<typeof setTimeout> | undefined
  let operation = false
  function changed() {
    cached = undefined
    clearTimeout(timer)
    timer = setTimeout(() => {
      const win = host.window()
      if (win && !win.isDestroyed()) win.webContents.send('studio:changed')
    }, 90)
  }
  function select(root: string, create: boolean) {
    const next = new StudioStore(root)
    if (!app.isPackaged) {
      const checkout = resolve(app.getAppPath(), '../..')
      if (next.root === checkout || next.root.startsWith(checkout + sep))
        throw new StudioError('outside')
    }
    if (create) next.initialize()
    const p = next.read()
    if (p.documents.some((d) => d.pending)) next.recover(p.revision)
    const initial = next.inspect()
    writeAppSetting(settings(), key, next.root)
    for (const w of watchers) w.close()
    watchers = []
    store = next
    cached = initial
    for (const dir of ['.office-studio', 'work', 'artifacts', 'inputs', 'exports']) {
      try {
        const w = host.watchDirectory(
          join(next.root, dir),
          false,
          (name) => {
            if (dir !== '.office-studio' || !name || name === 'project.json') changed()
          },
          changed,
        )
        watchers.push(w)
      } catch {
        /* Refresh still re-hashes files on volumes without watch support. */
      }
    }
  }
  function managed(path: string) {
    const root = dirname(dirname(path))
    if (store?.root === root) return store
    return existsSync(join(root, '.office-studio', 'project.json'))
      ? new StudioStore(root)
      : undefined
  }
  function checkTarget(session: number, file: string) {
    const path = canonical(file)
    writes.check(session, path)
    const owner = managed(path)
    if (!owner) return
    const project = owner.read()
    if (project.artifacts.some((a) => owner.path(a.path) === path))
      throw new StudioError('immutable')
    const d = project.documents.find((i) => owner.path(i.workingPath) === path)
    if (!d) return
    if (d.reload || d.pending || loaded.get(session)?.path !== path)
      throw new StudioError('conflict')
    if (!writes.owns(session, path)) throw new StudioError('busy')
    if (loaded.get(session)?.sha256 !== studioHash(readFileSync(path)))
      throw new StudioError('changed')
  }
  observeOfficeSessions({
    loaded(session, file, sha256) {
      const path = canonical(file)
      const wc = webContents.fromId(session)
      if (!wc) return
      if (!loaded.has(session)) wc.once('destroyed', () => loaded.delete(session))
      loaded.set(session, { path, sha256 })
      if (store?.root === dirname(dirname(path))) changed()
    },
    checkTarget,
    begin(session, file) {
      const path = canonical(file)
      const owner = managed(path)
      if (!owner) return
      const p = owner.read()
      const doc = p.documents.find((d) => owner.path(d.workingPath) === path)
      if (!doc) {
        checkTarget(session, file)
        return
      }
      const release = writes.begin(session, path)
      try {
        checkTarget(session, file)
      } catch (error) {
        failed.set(path, session)
        release()
        changed()
        throw error
      }
      changed()
      return (ok, hash) => {
        try {
          if (!ok) {
            failed.set(path, session)
            return
          }
          failed.delete(path)
          const digest = hash ?? studioHash(readFileSync(path))
          if (loaded.get(session)?.path === path) loaded.set(session, { path, sha256: digest })
          const current = owner.read()
          const d = byId(current.documents, doc.id)
          if (d.currentArtifactId === doc.currentArtifactId && d.workingPath === doc.workingPath)
            owner.checkpoint(current.revision, doc.id, digest)
        } catch (error) {
          // A completed native write remains a success. Inspection will show
          // the uncaptured bytes and withhold savedInput until reconciled.
          console.warn('[studio] checkpoint pending', failure(error))
        } finally {
          release()
          changed()
        }
      }
    },
  })

  ipcMain.on('studio:reply', (event, r: EditorReply) => {
    if (r && typeof r.requestId === 'string') replies.get(r.requestId)?.(event.sender.id, r)
  })
  function probe(
    wc: WebContents,
    documentId: string,
    operationId: string,
    freeze: boolean,
    timeout = 750,
  ) {
    const ticket: EditorProbe = {
      session: wc.id,
      documentId,
      operationId,
      freeze,
      requestId: randomUUID(),
    }
    return new Promise<{ ticket: EditorProbe; reply: EditorReply } | undefined>((finish) => {
      const done = (reply?: EditorReply) => {
        clearTimeout(expiry)
        replies.delete(ticket.requestId)
        finish(reply ? { ticket, reply } : undefined)
      }
      const expiry = setTimeout(() => done(), timeout)
      replies.set(ticket.requestId, (sender, reply) => {
        if (matchesReply(ticket, sender, reply)) done(reply)
      })
      if (wc.isDestroyed()) done()
      else wc.send('studio:probe', ticket)
    })
  }
  function tabsFor(path: string) {
    return host
      .tabs()
      .list()
      .filter((t) => same(t.filePath, path))
  }
  async function view(refresh = false): Promise<StudioView | undefined> {
    if (!store) return
    const owner = store
    if (refresh || !cached) cached = owner.inspect()
    const baseWorking = cached.working
    const s: StudioView = { ...cached, working: {}, pdf: {} }
    await Promise.all(
      s.project.documents.map(async (d) => {
        const w = (s.working[d.id] = { ...baseWorking[d.id] })
        const path = owner.path(d.workingPath)
        if (writes.blocked(path)) w.editor = 'busy'
        else if (writes.saving(path)) w.editor = 'saving'
        else if (d.reload) w.editor = 'reloadFailed'
        else if (host.detached(path)) w.editor = 'busy'
        else {
          const tabs = tabsFor(path)
          const tab = tabs[0]
          if (tabs.length > 1) w.editor = 'busy'
          else if (tab && !tab.dormant) {
            const wc = host.tabs().webContentsForTab(tab.id)
            const answer = wc && (await probe(wc, d.id, randomUUID(), false))
            if (!wc || !answer || !same(answer.reply.path ?? undefined, path)) w.editor = 'loading'
            else if (failed.get(path) === wc.id) w.editor = 'failed'
            else if (answer.reply.dirty || host.tabs().studioDirty(tab.id)) w.editor = 'dirty'
            else w.editor = 'clean'
          } else w.editor = 'clean'
        }
      }),
    )
    for (const a of s.project.artifacts) if (/\.pdf$/i.test(a.path)) s.pdf[a.id] = pdfState(s, a)
    return s
  }
  async function handoff(owner: StudioStore, d: StudioDocument, candidateId?: string) {
    const tabs = host.tabs(),
      path = owner.path(d.workingPath)
    const op = d.reload?.operationId ?? randomUUID()
    const original = tabsFor(path)
    if (original.length > 1 || host.detached(path)) throw new StudioError('busy')
    const old = original[0]
    const wc = old && !old.dormant ? tabs.webContentsForTab(old.id) : undefined
    const resume = (contents: WebContents | undefined, operationId: string) => {
      if (contents && !contents.isDestroyed()) contents.send('studio:resume', operationId)
    }
    const attached = () =>
      !host.detached(path) &&
      tabsFor(path).length === original.length &&
      (!old ||
        (tabsFor(path)[0]?.id === old.id &&
          (old.dormant
            ? tabsFor(path)[0]?.dormant
            : !!wc &&
              !wc.isDestroyed() &&
              tabs.webContentsForTab(old.id) === wc &&
              tabs.canDetachTab(old.id))))
    try {
      await writes.guard(
        path,
        async () => {
          if (!wc) return
          const saving = writes.saving(path)
          const initial = await probe(wc, d.id, op, true, 2500)
          if (!initial) throw new StudioError('busy')
          if (initial.reply.dirty && !saving) throw new StudioError('dirty')
        },
        async () => {
          if (!attached()) throw new StudioError('busy')
          if (wc) {
            const status = await probe(wc, d.id, op, true, 2500)
            if (
              !status ||
              !same(status.reply.path ?? undefined, path) ||
              status.reply.dirty ||
              tabs.studioDirty(old.id) ||
              failed.get(path) === wc.id
            )
              throw new StudioError('dirty')
          }
          const current = owner.read()
          let doc = byId(current.documents, d.id)
          if (doc.workingPath !== d.workingPath || !attached()) throw new StudioError('conflict')
          if (candidateId) {
            const base = byId(current.artifacts, doc.currentArtifactId)
            if (wc && loaded.get(wc.id)?.sha256 !== base.sha256) throw new StudioError('changed')
            const result = owner.adopt(
              current.revision,
              d.id,
              candidateId,
              () => !!attached() && !writes.saving(path) && (!wc || !tabs.studioDirty(old.id)),
            )
            doc = byId(result.documents, d.id)
          }
          const tx = doc.reload
          if (
            !tx ||
            (!candidateId && tx.operationId !== op) ||
            studioHash(readFileSync(path)) !== tx.next.sha256
          )
            throw new StudioError('conflict')
          if (wc) writes.retire(wc.id)
          if (old && !tabs.closeTabWithoutPrompt(old.id)) throw new StudioError('reloadFailed')
          changed()
          if (wc && !wc.isDestroyed())
            await new Promise<void>((resolve) => {
              const expiry = setTimeout(resolve, 1500)
              wc.once('destroyed', () => {
                clearTimeout(expiry)
                resolve()
              })
            })
          if (tabsFor(path).length || host.detached(path) || !host.open(path))
            throw new StudioError('reloadFailed')
          const fresh = tabs.findTabByPath(path)
          if (!fresh || fresh.webContents === wc) throw new StudioError('reloadFailed')
          const next = fresh.webContents
          // Block input as soon as the new preload is ready, including the
          // interval between parsing the Office package and rendering it.
          const pause = () => next.send('studio:pause', tx.operationId)
          next.once('dom-ready', pause)
          const deadline = Date.now() + 20000
          try {
            while (!next.isDestroyed() && Date.now() < deadline) {
              const version = loaded.get(next.id)
              if (version) {
                const answer = await probe(next, d.id, tx.operationId, true)
                if (answer?.reply.path) {
                  if (
                    !verifiedLoad(
                      answer.ticket,
                      next.id,
                      answer.reply,
                      version,
                      path,
                      tx.next.sha256,
                    ) ||
                    loaded.get(next.id) !== version ||
                    tabsFor(path).length !== 1 ||
                    tabsFor(path)[0]?.id !== fresh.id ||
                    tabs.studioDirty(fresh.id)
                  )
                    break
                  owner.confirmReload(owner.read().revision, d.id, tx.operationId, tx.next.sha256)
                  return
                }
              }
              await delay(100)
            }
            throw new StudioError('reloadFailed')
          } finally {
            next.removeListener('dom-ready', pause)
            resume(next, tx.operationId)
          }
        },
      )
    } finally {
      resume(wc, op)
      changed()
    }
  }
  async function perform(action: StudioAction) {
    if (action.kind === 'restore') {
      if (!store) {
        const root = readAppSettings(settings())[key]
        if (typeof root === 'string') select(root, false)
      }
      return
    }
    if (action.kind === 'choose') {
      const result = await dialog.showOpenDialog(host.window()!, {
        properties: ['openDirectory', 'createDirectory'],
      })
      if (!result.canceled && result.filePaths[0]) select(result.filePaths[0], true)
      return
    }
    if (!('projectId' in action) || !store) throw new StudioError('invalidProject')
    const owner = store,
      p = owner.read()
    if (action.projectId !== p.id || action.revision !== p.revision)
      throw new StudioError('revision')
    if (action.kind === 'import') {
      const result = await dialog.showOpenDialog(host.window()!, {
        properties: ['openFile', 'multiSelections'],
      })
      if (!result.canceled) await owner.importFiles(p.revision, result.filePaths)
      return
    }
    if (action.kind === 'copy') {
      const a = byId(p.artifacts, action.id)
      const ext = extname(a.path).toLowerCase()
      if (
        !['.docx', '.xlsx', '.pptx', '.pdf', '.md', '.txt', '.png', '.jpg', '.jpeg'].includes(ext)
      ) {
        shell.showItemInFolder(owner.path(a.path))
        return
      }
      const title =
        a.role === 'candidate' && a.documentId ? byId(p.documents, a.documentId).title : a.title
      const copy = owner.path('runs/' + randomUUID().slice(0, 8) + '-' + basename(title))
      writeFileSync(copy, owner.bytes(a), { flag: 'wx' })
      if (!host.open(copy)) shell.showItemInFolder(copy)
      return
    }
    if (action.kind === 'adopt') {
      const a = byId(p.artifacts, action.id)
      if (!a.documentId || !a.basedOn) throw new StudioError('invalidBase')
      return handoff(owner, byId(p.documents, a.documentId), a.id)
    }
    const d = byId(p.documents, action.id),
      path = owner.path(d.workingPath)
    if (action.kind === 'retry') return handoff(owner, d)
    if (d.reload || d.pending) throw new StudioError('conflict')
    if (action.kind === 'open') {
      if (!host.open(path)) throw new StudioError('missing')
    } else if (action.kind === 'reconcile' && action.sha256) {
      if (tabsFor(path).some((t) => !t.dormant) || host.detached(path) || writes.saving(path))
        throw new StudioError('closeFirst')
      await owner.reconcile(p.revision, d.id, action.sha256)
    } else if (action.kind === 'save') {
      if (host.detached(path) || writes.blocked(path) || writes.saving(path))
        throw new StudioError('busy')
      const tab = host.tabs().findTabByPath(path)
      if (!tab || loaded.get(tab.webContents.id)?.path !== path) throw new StudioError('openFirst')
      host.tabs().activateTab(tab.id)
      const channel =
        d.format === 'docx' ? 'menu:command' : d.format === 'xlsx' ? 'menu:action' : 'slides:menu'
      tab.webContents.send(channel, 'save')
    }
  }
  ipcMain.handle(
    'studio:presentation',
    async (event, request: PresentationRequest): Promise<PresentationReply> => {
      if (event.sender !== host.window()?.webContents || !store) return { error: 'invalidProject' }
      if (operation) return { error: 'busy' }
      const owner = store
      const write = !['inspect', 'source', 'show'].includes(request.command.kind)
      operation = true
      try {
        return await present(owner, request, {
          open: host.open,
          active(d) {
            const path = owner.path(d.workingPath)
            const tabs = tabsFor(path)
            const tab = tabs[0]
            if (!tab?.active || tab.dormant || tab.kind !== 'slides')
              throw new StudioError('openFirst')
            if (tabs.length !== 1 || host.detached(path) || writes.saving(path))
              throw new StudioError('busy')
            const wc = host.tabs().webContentsForTab(tab.id)
            if (!wc || loaded.get(wc.id)?.path !== path) throw new StudioError('loading')
            if (failed.get(path) === wc.id) throw new StudioError('failed')
            if (
              loaded.get(wc.id)?.sha256 !== byId(owner.read().artifacts, d.currentArtifactId).sha256
            )
              throw new StudioError('changed')
            return wc
          },
          async guard(wc, d, apply) {
            const op = randomUUID(),
              path = owner.path(d.workingPath)
            try {
              await writes.guard(
                path,
                async () => {
                  const status = await probe(wc, d.id, op, true, 2500)
                  if (!status || !same(status.reply.path ?? undefined, path))
                    throw new StudioError('busy')
                  if (status.reply.dirty || host.tabs().studioDirty(tabsFor(path)[0]?.id ?? ''))
                    throw new StudioError('guideSaveFirst')
                },
                async () => apply(),
              )
            } finally {
              if (!wc.isDestroyed()) wc.send('studio:resume', op)
            }
          },
        })
      } catch (error) {
        return { error: failure(error) }
      } finally {
        operation = false
        if (write) changed()
      }
    },
  )
  ipcMain.on('studio:panel', (event, open: boolean) => {
    if (event.sender === host.window()?.webContents) host.tabs().setStudioPanel(open === true)
  })
  ipcMain.handle('studio:request', async (event, action: StudioAction): Promise<StudioResult> => {
    if (event.sender !== host.window()?.webContents) throw new StudioError('invalidProject')
    const write = action.kind !== 'status' && action.kind !== 'refresh'
    if (write && operation) return { error: 'busy' }
    if (write) operation = true
    let error: string | undefined
    try {
      if (write) await perform(action)
    } catch (e) {
      error = failure(e)
    } finally {
      if (write) {
        operation = false
        changed()
      }
    }
    try {
      return { view: await view(write || action.kind === 'refresh'), error }
    } catch (e) {
      return { error: error ?? failure(e) }
    }
  })
}
