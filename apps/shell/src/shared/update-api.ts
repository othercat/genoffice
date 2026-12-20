// Contract between the update window renderer (update.html) and the shell
// main process. Update-dialog IPC surface:
// get-state / download / install / later + a state-changed push event.

export const UPDATE_CHANNELS = {
  getState: 'update:get-state',
  download: 'update:download',
  install: 'update:install',
  later: 'update:later',
  openDownload: 'update:open-download',
  retryCheck: 'update:retry-check',
  changed: 'update:changed',
  /** pushed to the shell window so Settings → About can offer the update */
  stateChanged: 'update:state-changed',
  /** Settings → About "update to vX": re-open the (minimized) dialog and act */
  openForUpdate: 'update:open-for-update',
} as const

/** 'manual' = automatic updating is not working for this version (repeated
 * failures, e.g. a signing-identity change the installed app refuses) — the
 * dialog guides the user to download the installer from the releases page */
export type UpdatePhase = 'available' | 'downloading' | 'downloaded' | 'error' | 'manual'

/** window copy is localized in the main process (owner of UI language) */
export interface UpdateUiStrings {
  title: string
  headline: string
  desc: string
  download: string
  later: string
  install: string
  downloading: string
  failed: string
  retry: string
  manualDesc: string
  openDownload: string
}

export interface UpdateUiState {
  phase: UpdatePhase
  /** Require the card's explicit Update & Restart button even from Settings. */
  restartAfterDownload?: boolean
  version: string
  currentVersion: string
  /** 0-100, meaningful while downloading */
  percent: number
  /** BCP-47 tag for documentElement.lang (drives CJK font selection) */
  lang: string
  strings: UpdateUiStrings
}

/** Transient manual checks never represent an installable Settings offer. */
export interface UpdateCheckState {
  phase: 'checking' | 'current' | 'timeout' | 'failed'
  currentVersion: string
  lang: string
  title: string
  message: string
  retry: string
  close: string
}

export type UpdateDialogState = UpdateUiState | UpdateCheckState

/** Settings → About reads the update state and re-opens the dialog on demand */
export interface UpdateSettingsApi {
  getUpdateState(): Promise<UpdateUiState | null>
  onUpdateStateChanged(handler: (state: UpdateUiState) => void): () => void
  /** re-open the update dialog; a download that has not started also starts */
  openUpdateDialog(): Promise<boolean>
}

export interface UpdateWindowApi {
  getState(): Promise<UpdateDialogState | null>
  retryCheck(): void
  download(): void
  install(): void
  later(): void
  openDownload(): void
  onState(handler: (state: UpdateDialogState) => void): () => void
}

/** user-selectable update channel; 'stable' maps to the latest.yml feed, 'beta' to beta.yml */
export type UpdateChannel = 'stable' | 'beta'

export function isUpdateChannel(v: unknown): v is UpdateChannel {
  return v === 'stable' || v === 'beta'
}
