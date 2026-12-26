import assert from 'node:assert/strict'
import { randomUUID } from 'node:crypto'
import { readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { encryptOoxml } from '../packages/electron-utils/src/ooxml-encryption.ts'

/** Make a disposable fixture. All reads go through the packaged MCP server. */
export async function checkProtectedWorkbook(dir, tool) {
  const file = join(dir, 'protected.xlsx')
  const rows = [['Release sample', 17]]
  await tool('create_xlsx', { out: file, data: { sheets: [{ name: 'Sample', rows }] } })
  const password = randomUUID()
  const encrypted = encryptOoxml(await readFile(file), password)
  await writeFile(file, encrypted)
  const read = async (name, options = {}) => {
    const result = await tool(name, { file, password, ...options })
    assert(!result.includes(password), 'MCP echoed the opening password')
    return JSON.parse(result).detail
  }
  assert.equal((await read('info')).encrypted, true)
  assert.deepEqual((await read('sheet_read', { range: 'A1:B1', formats: true })).rows, rows)
  const first = await read('sheet_read', { sparse: true, page_size: 1 })
  assert.equal(first.cells[0].ref, 'A1')
  assert(first.nextCursor)
  const next = await read('sheet_read', { sparse: true, page_size: 1, cursor: first.nextCursor })
  assert.equal(next.cells[0].ref, 'B1')
  assert.equal((await read('sheet_check')).counts.error, 0)
  assert(encrypted.equals(await readFile(file)), 'MCP modified the encrypted input')
}
