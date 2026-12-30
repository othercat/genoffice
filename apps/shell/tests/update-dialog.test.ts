// @vitest-environment jsdom
import { readFileSync } from 'node:fs'
import { afterEach, beforeEach, expect, it, vi } from 'vitest'
import type { UpdateCheckState, UpdateDialogState } from '../src/shared/update-api'

const checking: UpdateCheckState = {
  phase: 'checking',
  lang: 'zh',
  title: '软件更新',
  currentVersion: '0.14.15',
  message: '正在检查更新…',
  retry: '重试',
  close: '关闭',
}
const current: UpdateCheckState = { ...checking, phase: 'current', message: '已是最新版本' }
const getState = vi.fn<() => Promise<UpdateDialogState | null>>()
let push: (state: UpdateDialogState) => void

beforeEach(async () => {
  vi.useFakeTimers()
  vi.resetModules()
  document.body.innerHTML = readFileSync('src/renderer/update.html', 'utf8')
    .split('<body>')[1]!
    .split('</body>')[0]!
  getState.mockReset().mockResolvedValue(checking)
  vi.stubGlobal('aiOfficeUpdate', {
    getState,
    onState: (handler: typeof push) => {
      push = handler
    },
  })
  await import('../src/renderer/src/update')
})

afterEach(() => {
  vi.useRealTimers()
  vi.unstubAllGlobals()
})

it.each(['current', 'timeout', 'failed'] as const)(
  'recovers a missed %s push after startup',
  async (phase) => {
    expect(document.getElementById('desc')!.textContent).toBe(checking.message)
    getState.mockResolvedValue({ ...checking, phase, message: phase })
    await vi.advanceTimersByTimeAsync(2000)
    expect(document.getElementById('desc')!.textContent).toBe(phase)
    expect(document.getElementById('spinner')!.hidden).toBe(true)
    expect(document.getElementById('action')!.textContent).toBe(
      phase === 'current' ? '关闭' : '重试',
    )
    const calls = getState.mock.calls.length
    await vi.advanceTimersByTimeAsync(5000)
    expect(getState).toHaveBeenCalledTimes(calls)
  },
)

it('ignores a stale read when a push has already completed the check', async () => {
  const pending = Promise.withResolvers<UpdateDialogState>()
  getState.mockReturnValueOnce(pending.promise)
  await vi.advanceTimersByTimeAsync(1000)
  expect(getState).toHaveBeenCalledTimes(2)
  push(current)
  pending.resolve(checking)
  await vi.advanceTimersByTimeAsync(5000)
  expect(document.getElementById('desc')!.textContent).toBe(current.message)
  expect(getState).toHaveBeenCalledTimes(2)
})
