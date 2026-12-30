import { watch } from 'node:fs'
import { parentPort } from 'node:worker_threads'

// Each subscription owns a port. Closing it also cancels a watch whose
// synchronous open was still pending when the user switched folders.
parentPort.on('message', ({ dir, recursive, port }) => {
  try {
    const watcher = watch(dir, { recursive }, (_, filename) => port.postMessage(filename))
    watcher.on('error', () => port.close())
    port.on('close', () => watcher.close())
    port.start()
    port.postMessage(undefined) // ready: changes may have occurred during open
  } catch {
    port.close()
  }
})
