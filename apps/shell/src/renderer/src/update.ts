import type { UpdateDialogState, UpdateWindowApi } from '../../shared/update-api'

// exposed by src/preload/update.ts
const api = (window as unknown as { aiOfficeUpdate: UpdateWindowApi }).aiOfficeUpdate

const el = (id: string): HTMLElement => document.getElementById(id) as HTMLElement
const headline = el('headline')
const verCurrent = el('ver-current')
const verNew = el('ver-new')
const desc = el('desc')
const progress = el('progress')
const bar = el('bar')
const progressText = el('progress-text')
const percentText = el('percent')
const action = el('action') as HTMLButtonElement
const later = el('later') as HTMLButtonElement

let phase: UpdateDialogState['phase'] = 'checking'

function render(state: UpdateDialogState): void {
  phase = state.phase
  document.documentElement.lang = state.lang
  verCurrent.textContent = `v${state.currentVersion}`
  el('card').classList.toggle('check', !('strings' in state))
  el('spinner').hidden = phase !== 'checking'
  later.hidden = phase === 'current'
  if (!('strings' in state)) {
    const failed = phase === 'failed' || phase === 'timeout'
    document.title = headline.textContent = state.title
    desc.textContent = state.message
    desc.classList.toggle('error', failed)
    progress.style.display = 'none'
    action.style.display = phase === 'checking' ? 'none' : ''
    action.textContent = failed ? state.retry : state.close
    later.textContent = state.close
    return
  }
  const s = state.strings
  document.title = s.title
  headline.textContent = s.headline
  verNew.textContent = `v${state.version}`
  later.textContent = s.later

  desc.classList.toggle('error', state.phase === 'error' || state.phase === 'manual')

  switch (state.phase) {
    case 'available':
      desc.textContent = s.desc
      progress.style.display = 'none'
      action.style.display = ''
      action.textContent = s.download
      break
    case 'downloading': {
      desc.textContent = s.desc
      progress.style.display = 'flex'
      action.style.display = 'none'
      const pct = Math.max(0, Math.min(100, Math.round(state.percent)))
      bar.style.width = `${pct}%`
      progressText.textContent = s.downloading
      percentText.textContent = `${pct}%`
      break
    }
    case 'downloaded':
      desc.textContent = s.desc
      progress.style.display = 'none'
      action.style.display = ''
      action.textContent = s.install
      break
    case 'error':
      desc.textContent = s.failed
      progress.style.display = 'none'
      action.style.display = ''
      action.textContent = s.retry
      break
    case 'manual':
      desc.textContent = s.manualDesc
      progress.style.display = 'none'
      action.style.display = ''
      action.textContent = s.openDownload
      break
  }
}

action.addEventListener('click', () => {
  if (phase === 'checking') return
  if (phase === 'failed' || phase === 'timeout') api.retryCheck()
  else if (phase === 'current') api.later()
  else if (phase === 'downloaded') api.install()
  else if (phase === 'manual') api.openDownload()
  else api.download()
})
later.addEventListener('click', () => api.later())

document.addEventListener('keydown', (event) => {
  if (event.key === 'Escape' && el('card').classList.contains('check')) api.later()
})

// A newly launched window can miss the final push after reading "checking".
// Re-read only the main process snapshot, never start another network check.
let revision = 0
let refresh: number | undefined
function applyState(state: UpdateDialogState): void {
  revision++
  window.clearTimeout(refresh)
  render(state)
  if (phase === 'checking') refresh = window.setTimeout(readState, 1000)
}

async function readState(): Promise<void> {
  const requested = revision
  const state = await api.getState()
  if (state && requested === revision) applyState(state)
}

api.onState(applyState)
void readState()
