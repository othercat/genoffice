import { createHash } from 'node:crypto'
import { createReadStream, statSync } from 'node:fs'

// Only the local stdio session owns this entry. Never persist extracted text.
type Entry = {
  path: string
  digest: string
  points: Uint32Array
  total: number
  hasBodyText: boolean
  objects: unknown
}

export class BodyCache {
  private entry?: Entry
  private timer?: NodeJS.Timeout

  clear() {
    clearTimeout(this.timer)
    this.entry = undefined
  }

  save(entry: Entry) {
    this.clear()
    this.entry = entry
    this.timer = setTimeout(() => this.clear(), 60000)
    this.timer.unref()
  }

  async resume(path: string, offset: number, limit: number) {
    const entry = this.entry
    if (!entry || entry.path !== path || offset === 0) return
    this.clear()
    if (entry.digest !== (await fingerprint(path))) return
    const { points, total, hasBodyText, objects } = entry
    const text = String.fromCodePoint(...points.subarray(offset, Math.min(total, offset + limit)))
    if (offset + limit < total) this.save(entry)
    return { text, total, hasBodyText, objects }
  }
}

export async function fingerprint(path: string) {
  const max = 32 * 1024 * 1024
  if (statSync(path).size > max) return
  const hash = createHash('sha256')
  let size = 0
  for await (const chunk of createReadStream(path)) {
    size += chunk.length
    if (size > max) return
    hash.update(chunk)
  }
  return hash.digest('hex')
}
