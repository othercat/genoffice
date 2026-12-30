import { watch } from 'node:fs'
import { MessageChannel, Worker } from 'node:worker_threads'

export type DirectoryWatch = (
  dir: string,
  recursive: boolean,
  change: (name: string | null) => void,
  failed: () => void,
) => { close(): void }

export const nativeDirectoryWatch: DirectoryWatch = (dir, recursive, change, failed) => {
  const watcher = watch(dir, { ...(recursive && { recursive }), persistent: false }, (_, name) =>
    change(name),
  )
  watcher.on('error', failed)
  return watcher
}

// On macOS uv_fs_event_start can block in open(2) during the first launch
// after an app replacement. Keep that wait off the menu and IPC event loop.
export function workerDirectoryWatch(workerPath: string): DirectoryWatch {
  let current: Worker | undefined
  return (dir, recursive, change, failed) => {
    if (!current) {
      const worker = new Worker(workerPath)
      worker.on('error', () => {
        // The subscription ports close on exit and notify their own clients.
      })
      worker.on('exit', () => {
        if (current === worker) current = undefined
      })
      worker.unref()
      current = worker
    }
    const { port1, port2 } = new MessageChannel()
    let closed = false
    port1.on('message', (name: string | null | undefined) => {
      if (!closed) change(name ?? null)
    })
    port1.on('close', () => {
      if (!closed) failed()
    })
    port1.unref()
    current.postMessage({ dir, recursive, port: port2 }, [port2])
    return {
      close() {
        closed = true
        port1.close()
      },
    }
  }
}
