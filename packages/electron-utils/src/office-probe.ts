import { contextBridge, ipcRenderer } from 'electron'

export interface EditorProbe {
  requestId: string
  documentId: string
  operationId: string
  session: number
  freeze: boolean
}
export interface EditorStatus {
  path: string | null
  dirty: boolean
}
export interface EditorReply extends EditorProbe, EditorStatus {}
declare global {
  interface Window {
    studioEditor?: { observe(read: () => EditorStatus): () => void }
  }
}

// Only the preload can echo a main-process ticket. The renderer supplies
// committed React state and live edit buffers, never its own session identity.
export function installOfficeProbe() {
  let readState: (() => EditorStatus) | undefined
  contextBridge.exposeInMainWorld('studioEditor', {
    observe(read: () => EditorStatus) {
      readState = read
      return () => {
        if (readState === read) readState = undefined
      }
    },
  })
  let frozenBy: string | undefined
  const pause = (operationId: string) => {
    frozenBy = operationId
    document.documentElement.inert = true
  }
  // Also stop document-level shortcuts that bypass focus on an inert element.
  for (const event of ['keydown', 'beforeinput', 'paste', 'drop']) {
    window.addEventListener(
      event,
      (e) => {
        if (!frozenBy) return
        e.preventDefault()
        e.stopImmediatePropagation()
      },
      true,
    )
  }
  ipcRenderer.on('studio:pause', (_, operationId: string) => pause(operationId))
  ipcRenderer.on('studio:probe', (_, ticket: EditorProbe) => {
    if (!readState) return
    // Setting inert can blur a cell or textbox and start an asynchronous
    // commit. Remember edits observed before blur as well as after it.
    const before = readState()
    if (ticket.freeze) pause(ticket.operationId)
    const { path, dirty } = ticket.freeze ? readState() : before
    ipcRenderer.send('studio:reply', { ...ticket, path, dirty: before.dirty || dirty })
  })
  ipcRenderer.on('studio:resume', (_, operationId: string) => {
    if (operationId === frozenBy) {
      document.documentElement.inert = false
      frozenBy = undefined
    }
  })
}
