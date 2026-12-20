import { createHash } from 'node:crypto'
import { readFileSync } from 'node:fs'
import { columnLabel, parseAddress } from '@genoffice/xlsx-gateway/domain/cell-address'
import { readStoredWorksheet, type StoredCell } from '@genoffice/xlsx-gateway/gateway/xlsx-gateway'
import { extension } from '../fs'
import { CliError, EXIT } from '../result'
import { parseRangeChecked } from './xlsx'

const PAGE_BYTES = 4 * 1024 * 1024

interface Options {
  sheet?: string
  range?: string
  pageSize?: number
  cursor?: string
  stats: boolean
}

function invalid(message: string): never {
  throw new CliError(EXIT.usage, message, undefined, { reason: 'invalid_argument' })
}

export async function readSparse(path: string, opts: Options) {
  if (!['xlsx', 'xlsm'].includes(extension(path))) invalid('--sparse requires .xlsx or .xlsm')
  if (opts.stats && (opts.pageSize !== undefined || opts.cursor !== undefined))
    invalid('--sparse --stats does not take pagination options')
  const limit = opts.pageSize ?? 2000
  if (limit > 50000) invalid('--page-size cannot exceed 50000')
  const range = opts.range === undefined ? undefined : parseRangeChecked(opts.range)
  const bytes = readFileSync(path)
  const source = await readStoredWorksheet(bytes, opts.sheet)
  if (!source)
    throw new CliError(EXIT.usage, 'Worksheet not found.', undefined, { reason: 'sheet_not_found' })
  const { sheet } = source
  const digest = createHash('sha256').update(bytes).digest('hex')
  const cursorFor = (n: number) =>
    n +
    '.' +
    createHash('sha256')
      .update(JSON.stringify([1, digest, sheet, range, n]))
      .digest('hex')
  const offset = opts.cursor === undefined ? 0 : Number(opts.cursor.split('.')[0])
  if (
    opts.cursor !== undefined &&
    (!Number.isSafeInteger(offset) || offset < 1 || opts.cursor !== cursorFor(offset))
  )
    invalid('Cursor does not match this workbook, sheet and range')

  const cells: StoredCell[] = []
  let count = 0,
    formulas = 0,
    nonEmpty = 0,
    withoutValue = 0,
    size = 0
  let top = Infinity,
    left = Infinity,
    bottom = -1,
    right = -1
  for (const cell of source.cells) {
    const { row, column } = parseAddress(cell.ref)
    if (
      range &&
      (row < range.startRow ||
        row > range.endRow ||
        column < range.startColumn ||
        column > range.endColumn)
    )
      continue
    if (opts.stats) {
      count++
      if (cell.formula !== undefined) formulas++
      if (cell.value === null) withoutValue++
      else if (cell.value !== '') nonEmpty++
      top = Math.min(top, row)
      left = Math.min(left, column)
      bottom = Math.max(bottom, row)
      right = Math.max(right, column)
      continue
    }
    if (count++ < offset) continue
    size += Buffer.byteLength(JSON.stringify(cell)) + 1
    if (cells.length >= limit || size > PAGE_BYTES) {
      if (!cells.length)
        throw new CliError(EXIT.file, 'Single cell exceeds page byte limit', undefined, {
          reason: 'resource_limit',
        })
      return { sheet, cells, truncated: true, nextCursor: cursorFor(offset + cells.length) }
    }
    cells.push(cell)
  }
  if (offset && !cells.length) invalid('Cursor is past the last cell')
  if (opts.stats) {
    const usedRange = count
      ? columnLabel(left) + (top + 1) + ':' + columnLabel(right) + (bottom + 1)
      : null
    return {
      sheet,
      stats: { count, nonEmpty, formulas, withoutValue, usedRange },
    }
  }
  return { sheet, cells, truncated: false, nextCursor: null }
}
