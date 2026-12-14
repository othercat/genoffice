import type { EditorProbe, EditorReply } from '@genoffice/electron-utils/office-probe'
import { StudioError } from '@genoffice/project-store/studio'

export interface LoadedVersion {
  path: string
  sha256: string
}
export function matchesReply(request: EditorProbe, sender: number, reply: EditorReply) {
  return (
    sender === request.session &&
    reply.session === request.session &&
    request.requestId === reply.requestId &&
    request.documentId === reply.documentId &&
    request.operationId === reply.operationId &&
    request.freeze === reply.freeze &&
    typeof reply.dirty === 'boolean'
  )
}
export function verifiedLoad(
  request: EditorProbe,
  sender: number,
  reply: EditorReply,
  version: LoadedVersion | undefined,
  path: string,
  expected: string,
) {
  return (
    matchesReply(request, sender, reply) &&
    reply.path === path &&
    !reply.dirty &&
    version?.path === path &&
    version.sha256 === expected
  )
}

// Synchronous admission precedes any native write. The guard closes admission
// first, then drains all previously admitted writes including checkpointing.
export class OfficeWrites {
  private readonly retired = new Set<number>()
  private readonly guarded = new Set<string>()
  private readonly writing = new Map<string, { session: number; done: Promise<void> }>()
  saving(path: string) {
    return this.writing.has(path)
  }
  owns(session: number, path: string) {
    return this.writing.get(path)?.session === session
  }
  blocked(path: string) {
    return this.guarded.has(path)
  }
  retire(session: number) {
    this.retired.add(session)
  }
  check(session: number, path: string) {
    if (
      this.retired.has(session) ||
      (this.blocked(path) && this.writing.get(path)?.session !== session)
    )
      throw new StudioError('busy')
  }
  begin(session: number, path: string) {
    this.check(session, path)
    if (this.saving(path) || this.blocked(path)) throw new StudioError('busy')
    let release!: () => void
    const done = new Promise<void>((resolve) => {
      release = resolve
    })
    this.writing.set(path, { session, done })
    return () => {
      if (this.writing.get(path)?.done === done) this.writing.delete(path)
      release()
    }
  }
  async guard<T>(path: string, freeze: () => Promise<void>, fn: () => Promise<T>) {
    if (this.blocked(path)) throw new StudioError('busy')
    this.guarded.add(path)
    try {
      const pending = this.writing.get(path)
      await freeze()
      await pending?.done
      return await fn()
    } finally {
      this.guarded.delete(path)
    }
  }
}
