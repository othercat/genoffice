import { expect, it } from 'vitest'
import { OfficeWrites, verifiedLoad } from '../src/main/studio-handoff'

it('waits for an existing native writer, refuses new saves and permanently retires the old session', async () => {
  const writes = new OfficeWrites()
  const finish = writes.begin(7, 'a')
  expect(writes.owns(8, 'a')).toBe(false)
  expect(writes.owns(7, 'a')).toBe(true)
  let adopted = false
  const op = writes.guard(
    'a',
    async () => {},
    async () => {
      expect(writes.saving('a')).toBe(false)
      writes.retire(7)
      adopted = true
    },
  )
  await Promise.resolve()
  expect(adopted).toBe(false)
  expect(() => writes.begin(8, 'a')).toThrow('busy')
  writes.begin(9, 'b')()
  finish()
  await op
  expect(adopted).toBe(true)
  expect(() => writes.begin(7, 'a')).toThrow('busy')
  writes.begin(8, 'a')()
})
it('rejects stale sessions, operations, documents, dirty canvases and incorrect loaded bytes', () => {
  const ticket = {
    requestId: 'request',
    documentId: 'doc',
    operationId: 'op',
    session: 4,
    freeze: true,
  }
  const reply = { ...ticket, path: '/file', dirty: false }
  const version = { path: '/file', sha256: 'new' }
  expect(verifiedLoad(ticket, 4, reply, version, '/file', 'new')).toBe(true)
  for (const wrong of [
    { requestId: 'old' },
    { operationId: 'old' },
    { documentId: 'other' },
    { session: 2 },
    { dirty: true },
    { path: '/copy' },
  ]) {
    expect(verifiedLoad(ticket, 4, { ...reply, ...wrong }, version, '/file', 'new')).toBe(false)
  }
  expect(verifiedLoad(ticket, 2, reply, version, '/file', 'new')).toBe(false)
  expect(verifiedLoad(ticket, 4, reply, version, '/file', 'old')).toBe(false)
})
