import { mkdtempSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { expect, it, vi } from 'vitest'
import { workerDirectoryWatch } from '../src/main/directory-watch'

it('delivers changes off-thread and isolates closed or failed subscriptions', async () => {
  const dir = mkdtempSync(join(tmpdir(), 'watch-startup-'))
  const watch = workerDirectoryWatch(resolve('src/main/directory-watch-worker.mjs'))
  const change = vi.fn()
  const failed = vi.fn()
  const cancelled = vi.fn()
  const missing = vi.fn()
  const live = watch(dir, false, change, failed)
  try {
    watch(dir, false, cancelled, failed).close()
    watch(join(dir, 'missing'), false, cancelled, missing)
    await vi.waitFor(() => expect(change).toHaveBeenCalledWith(null))
    await vi.waitFor(() => expect(missing).toHaveBeenCalledOnce())
    writeFileSync(join(dir, 'sample.txt'), 'sample')
    await vi.waitFor(() => expect(change).toHaveBeenCalledWith('sample.txt'))
    expect(cancelled).not.toHaveBeenCalled()
    expect(failed).not.toHaveBeenCalled()
  } finally {
    live.close()
    rmSync(dir, { recursive: true, force: true })
  }
})
