import { join } from 'node:path'
import { BrowserWindow, ipcMain } from 'electron'
import type { UpdateCheckState, UpdateDialogState, UpdateUiState } from '../shared/update-api'
import { UPDATE_CHANNELS } from '../shared/update-api'

/**
 * The update window: a frameless card centered over the shell window —
 * non-modal since the settings entry landed, so it never blocks work; its
 * "minimize" action folds it away and Settings → About re-opens it on demand.
 * Content lives in renderer/update.html; this module owns the window
 * lifecycle, the pushed UI state, and the download / install / later IPC
 * surface, plus the settings-facing get-state / open-for-update entry — the
 * last two are registered at module load, since the shell window invokes them
 * before any update is known (see registerSettingsIpc).
 */

interface UpdateActions {
  onDownload: () => void
  onInstall: () => void
  onLater: () => void
  onOpenDownload: () => void
}

let updateWin: BrowserWindow | null = null
let currentState: UpdateUiState | null = null
let checkState: UpdateCheckState | null = null
let retryCheck: (() => void) | null = null
let actions: UpdateActions | null = null
let ipcRegistered = false
let parentGetter: () => BrowserWindow | null = () => null
/** fallback when no getter was registered (tests, direct callers) */
let lastParent: BrowserWindow | null = null

/** The shell window is recreated on macOS after close, so it is resolved per call, never cached. */
export function setUpdateParentWindow(getter: () => BrowserWindow | null): void {
  parentGetter = getter
}

function parentWindow(): BrowserWindow | null {
  const win = parentGetter() ?? lastParent
  return win && !win.isDestroyed() ? win : null
}

function broadcastState(): void {
  parentWindow()?.webContents.send(UPDATE_CHANNELS.stateChanged, currentState)
}

/**
 * The two channels the shell window invokes from Settings → About. That call
 * happens on mount — long before any update is known, which on a fresh launch
 * is every launch — so these cannot live behind showUpdateWindow: a handler
 * that only exists once the dialog has opened cannot answer the very first
 * invoke, and ipcRenderer.invoke rejects with "No handler registered".
 * currentState is null until the updater reports something, and null is the
 * answer ("no update known"), not an error, so module load is the right
 * registration point: this module is pulled in statically by updater.ts at
 * main-process start, long before any renderer exists.
 */
function registerSettingsIpc(): void {
  ipcMain.handle(UPDATE_CHANNELS.getState, (event) =>
    checkState && event.sender === updateWin?.webContents ? checkState : currentState,
  )
  // Settings → About "update to vX": surface the dialog again (it may have
  // been minimized) and, when nothing has started yet, start the download.
  // Returns false while no update is known — the settings button stays
  // hidden in that state, so callers treat it as a no-op.
  ipcMain.handle(UPDATE_CHANNELS.openForUpdate, (): boolean => {
    if (!currentState) return false
    if (checkState) {
      showUpdateWindow(parentWindow(), currentState, actions ?? dummyActions)
    } else if (updateWin && !updateWin.isDestroyed()) {
      updateWin.show()
      updateWin.focus()
    } else {
      const parent = parentWindow()
      if (parent) showUpdateWindow(parent, currentState, actions ?? dummyActions)
    }
    if (
      !currentState.restartAfterDownload &&
      (currentState.phase === 'available' || currentState.phase === 'error')
    )
      actions?.onDownload()
    return true
  })
}
registerSettingsIpc()

/**
 * The dialog's own channels. They stay here: only renderer/update.html loads
 * preload/update.js, and that file exists solely because showUpdateWindow
 * created the window, so nothing can reach these handlers before then. Their
 * callbacks read `actions`, which is only assigned alongside that window.
 */
function registerIpc(): void {
  if (ipcRegistered) return
  ipcRegistered = true
  ipcMain.handle(UPDATE_CHANNELS.retryCheck, (event) => {
    if (event.sender !== updateWin?.webContents) return
    if (checkState?.phase === 'timeout' || checkState?.phase === 'failed') retryCheck?.()
  })
  ipcMain.handle(UPDATE_CHANNELS.download, (event) => {
    if (
      checkState ||
      !updateWin ||
      updateWin.isDestroyed() ||
      event.sender !== updateWin.webContents
    )
      return
    actions?.onDownload()
  })
  ipcMain.handle(UPDATE_CHANNELS.install, (event) => {
    if (!checkState && event.sender === updateWin?.webContents) actions?.onInstall()
  })
  ipcMain.handle(UPDATE_CHANNELS.later, (event) => {
    if (event.sender !== updateWin?.webContents) return
    if (checkState) closeUpdateWindow()
    else actions?.onLater()
  })
  ipcMain.handle(UPDATE_CHANNELS.openDownload, (event) => {
    if (!checkState && event.sender === updateWin?.webContents) actions?.onOpenDownload()
  })
}

/** keeps the handler total when actions are missing (cannot happen today) */
const dummyActions: UpdateActions = {
  onDownload: () => {},
  onInstall: () => {},
  onLater: () => {},
  onOpenDownload: () => {},
}

/** the freshest pushed state (null before the first update was ever seen) */
export function currentUpdateUiState(): UpdateUiState | null {
  return currentState
}

/** Keep a manual check separate from the offer and download progress in Settings. */
export function showUpdateCheck(state: UpdateCheckState, retry: () => void): void {
  // Closing the check or receiving an offer supersedes a pending result.
  if (state.phase !== 'checking' && !checkState) return
  checkState = state
  retryCheck = retry
  presentWindow(parentWindow(), state)
}

export function showUpdateWindow(
  parent: BrowserWindow | null,
  state: UpdateUiState,
  windowActions: UpdateActions,
): void {
  checkState = null
  retryCheck = null
  currentState = state
  actions = windowActions
  if (parent && !parent.isDestroyed()) lastParent = parent
  broadcastState()
  presentWindow(parent, state)
}

function presentWindow(parent: BrowserWindow | null, state: UpdateDialogState): void {
  registerIpc()
  if (updateWin && !updateWin.isDestroyed()) {
    updateWin.webContents.send(UPDATE_CHANNELS.changed, state)
    if (!checkState || checkState.phase === 'checking') {
      updateWin.show()
      updateWin.focus()
    }
    return
  }

  const win = new BrowserWindow({
    width: 400,
    height: 430,
    ...(parent && !parent.isDestroyed() ? { parent } : {}),
    frame: false,
    transparent: true,
    backgroundColor: '#00000000',
    resizable: false,
    minimizable: false,
    maximizable: false,
    fullscreenable: false,
    show: false,
    title: 'strings' in state ? state.strings.title : state.title,
    webPreferences: {
      preload: join(__dirname, '../preload/update.js'),
      // The first check can open before macOS activates the relaunched app.
      backgroundThrottling: false,
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
    },
  })
  updateWin = win

  win.once('ready-to-show', () => {
    if (win === updateWin && !win.isDestroyed()) win.show()
  })
  win.on('closed', () => {
    // A programmatic close may already have been followed by a new window.
    if (win !== updateWin) return
    updateWin = null
    if (!checkState) actions?.onLater()
    checkState = null
    retryCheck = null
  })

  if (process.env.ELECTRON_RENDERER_URL) {
    void win.loadURL(`${process.env.ELECTRON_RENDERER_URL}/update.html`)
  } else {
    void win.loadFile(join(__dirname, '../renderer/update.html'))
  }
}

export function isUpdateWindowOpen(): boolean {
  return !checkState && updateWin !== null && !updateWin.isDestroyed()
}

export function pushUpdateState(patch: Partial<UpdateUiState>): void {
  if (!currentState) return
  currentState = { ...currentState, ...patch }
  if (isUpdateWindowOpen() && updateWin) {
    updateWin.webContents.send(UPDATE_CHANNELS.changed, currentState)
  }
  broadcastState()
}

/** Forget the known update (channel switch): About stops offering it and open-for-update answers false. */
export function clearUpdateState(): void {
  closeUpdateWindow()
  currentState = null
  broadcastState()
}

export function closeUpdateWindow(): void {
  const win = updateWin
  updateWin = null
  checkState = null
  retryCheck = null
  if (win && !win.isDestroyed()) win.close()
}
