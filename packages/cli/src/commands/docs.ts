import { recoverOffice } from '../formats/recover-office'
import { readOcrPage } from '../formats/ocr-page'
import { basename, dirname } from 'node:path'
import { DEFAULT_COMPARE_AUTHOR } from '@genoffice/docx-engine'
import { flagBool, flagString } from '../args'
import {
  PREVIEW_CHARS,
  applyDocOps,
  type DocOpsOutcome,
  blockRangeHtml,
  closeDocument,
  compareDocxFiles,
  describeDocument,
  headerFooterState,
  listComments,
  listFields,
  listNotes,
  listProperties,
  listTableStyles,
  listRevisions,
  countRevisionsElsewhere,
  listStyles,
  openDocument,
  saveDocument,
} from '../formats/docx'
import { readBodyPage } from '../formats/body-page'
import { previewChars } from '../preview'
import { checkDocument, DOCS_CHECKS } from '../formats/docx-check'
import { listSections } from '../formats/docx-sections'
import { readInput, resolveInput, resolveOutput, writeOutput } from '../fs'
import { readOpsInput } from '../ops-input'
import type { CommandContext, CommandDef } from '../registry'
import { checkResult } from '../check'
import { CliError, EXIT, type CommandResult } from '../result'
import { BATCH_OPTIONS, batchCounts, batchMode, batchResult, failedBatch } from '../batch'
import { opSuggestion } from '../op-errors'

export const docsCommand: CommandDef = {
  name: 'docs',
  summary: 'Read or edit a .docx with the same ops the in-app AI uses.',
  usage:
    'docs <read|apply|check> <file.docx> [options] | docs compare <original.docx> <revised.docx> --out <path>',
  options: [
    {
      name: 'recover',
      value: 'mode',
      description: 'read: Mac stdio recovery',
    },
    {
      name: 'ocr-region',
      value: 'xyxy',
      description: 'review: normalized crop',
    },
    {
      name: 'ocr-page',
      value: 'n',
      description: 'read: Mac offline OCR of embedded image or rendered PNG/JPEG (1-based)',
    },
    {
      name: 'text-only',
      description:
        'read: extract only body text by signature (DOC, RTF, DOCX). Formatting and auxiliary stories omitted.',
    },
    {
      name: 'text-offset',
      value: 'n',
      description: 'read: resume text-only at nextOffset (Unicode characters)',
    },
    {
      name: 'text-limit',
      value: 'n',
      description: 'read: text-only page length (1-32768, default 8192)',
    },
    { name: 'range', value: 'a-b', description: 'read: block index range (default: all)' },
    { name: 'html', description: 'read: also return the range as restricted HTML' },
    { name: 'full', description: 'read: whole block text instead of a 200-character preview' },
    {
      name: 'max-chars',
      value: 'n',
      description: 'read: preview length per block (default 200); clipped text ends in …(+n chars)',
    },
    {
      name: 'comments',
      description: 'read: comments with id, parent, author, date, block, text and resolution',
    },
    {
      name: 'revisions',
      description:
        'read: pending changes and guide before/after readings. Either id resolves the pair.',
    },
    {
      name: 'styles',
      description: 'read: styles with id, type, parent and use count',
    },
    {
      name: 'header-footer',
      description: 'read: the header and footer text per variant ({PAGE} / {NUMPAGES} tokens)',
    },
    {
      name: 'sections',
      description: 'read: section page setups and block ranges',
    },
    {
      name: 'fields',
      description: 'read: fields with block, instruction, cached result and refresh flag',
    },
    {
      name: 'notes',
      description: 'read: notes with kind, id, anchor block, text and phoneticGuides',
    },
    {
      name: 'properties',
      description: 'read: core, app and custom properties with customTypes',
    },
    {
      name: 'ops',
      value: 'file',
      description:
        'apply: JSON array of ops (apply_ops entries, plus insert_content / replace_blocks with an html field, insert_image / insert_picture / insert_text_box, insert_chart / edit_chart, set_header_footer, set_page_setup / insert_section_break, set_watermark, define_style, add_comment / reply_comment / resolve_comment / delete_comment, accept_changes / reject_changes, insert_footnote / insert_endnote / edit_note / delete_note, add_phonetic_guide / set_phonetic_guide / delete_phonetic_guide, wrap_content_control / unwrap_content_control, remove_parts (strip customXml / web-extension package parts for metadata scrubs)); "-" reads stdin. See `genoffice guide docs`.',
    },
    {
      name: 'track',
      description:
        'apply: track content and phonetic guide edits in body and notes (default author "AI Assistant")',
    },
    {
      name: 'author',
      value: 'name',
      description:
        'apply --track / compare: author of the tracked changes (compare default: GenOffice)',
    },
    {
      name: 'date',
      value: 'iso',
      description: 'compare: timestamp recorded on every revision (default: now)',
    },
    {
      name: 'granularity',
      value: 'word|char',
      description: 'compare: at what granularity a changed paragraph is diffed (default: word)',
    },
    {
      name: 'ignore',
      value: 'list',
      description: 'compare: comma-separated list of what to ignore (formatting, case, whitespace)',
    },
    {
      name: 'dry-run',
      description: 'apply: run the batch in memory and report each step without writing',
    },
    ...BATCH_OPTIONS,
    {
      name: 'out',
      value: 'path',
      description:
        'apply: write here instead of in place; compare: the redline to write (required)',
    },
    {
      name: 'force',
      description:
        'apply / compare: overwrite an existing --out file, or write while GenOffice has the file open',
    },
  ],
  async run(args, ctx) {
    const [verb, file, second] = args.positionals
    switch (verb) {
      case 'read':
        return read(file, args, ctx)
      case 'apply':
        return apply(file, args, ctx)
      case 'check':
        return check(file, ctx)
      case 'compare':
        return compare(file, second, args, ctx)
      default:
        throw new CliError(
          EXIT.usage,
          'expected "docs read <file>", "docs apply <file>", "docs check <file>" or "docs compare <original> <revised>"',
          undefined,
          {
            reason: verb === undefined ? 'missing_argument' : 'invalid_argument',
            suggestion: 'run `genoffice help docs`',
          },
        )
    }
  },
}

type Args = Parameters<CommandDef['run']>[0]

function parseRange(spec: string | undefined, count: number): [number, number] | undefined {
  if (spec === undefined) return undefined
  const m = /^(\d+)(?:-(\d+))?$/.exec(spec)
  if (!m) {
    throw new CliError(EXIT.usage, '--range must look like 3 or 3-10 (block indexes)', undefined, {
      reason: 'invalid_argument',
    })
  }
  const start = Number(m[1])
  const end = m[2] === undefined ? start : Number(m[2])
  if (start > end || end >= count) {
    throw new CliError(
      EXIT.usage,
      `--range out of bounds (0-${count - 1})`,
      { valid_range: [0, count - 1] },
      { reason: 'out_of_range', suggestion: `use block indexes between 0 and ${count - 1}` },
    )
  }
  return [start, end]
}

async function read(
  file: string | undefined,
  args: Args,
  ctx: CommandContext,
): Promise<CommandResult> {
  const review = args.flags.recover === 'review',
    region = args.flags['ocr-region']
  if (region !== undefined && (!review || typeof region !== 'string'))
    throw new CliError(EXIT.usage, 'Invalid OCR region')
  if (args.flags.recover !== undefined) {
    const tiles = review || args.flags.recover === 'tiles',
      preview = args.flags.recover === 'preview'
    const allowed = [
      'json',
      'recover',
      ...(review ? ['ocr-region'] : []),
      ...(tiles || preview ? ['ocr-page'] : ['text-offset', 'text-limit']),
    ]
    if (
      process.platform !== 'darwin' ||
      !ctx.bodyCache ||
      Object.keys(args.flags).some((k) => !allowed.includes(k)) ||
      /\.partial(?:\.|$)/i.test(basename(file ?? ''))
    )
      throw new CliError(EXIT.usage, 'Invalid local recovery request')
    const path = resolveInput(file, ctx)
    if (tiles || preview)
      return readOcrPage(path, args.flags['ocr-page'] ?? true, tiles, true, preview, review, region)
    return recoverOffice(path, args.flags)
  }
  if (args.flags['ocr-page'] !== undefined && /\.partial$/i.test(file ?? ''))
    throw new CliError(EXIT.file, 'Incomplete file name')
  const path = resolveInput(file, ctx)
  if (args.flags['ocr-page'] !== undefined) {
    if (Object.keys(args.flags).some((k) => !['json', 'ocr-page'].includes(k)))
      throw new CliError(EXIT.usage, 'ocr-page must be used alone')
    return readOcrPage(path, args.flags['ocr-page'], false, !!ctx.bodyCache)
  }
  if (flagBool(args, 'text-only')) {
    if (
      Object.keys(args.flags).some(
        (k) => !['json', 'text-only', 'text-offset', 'text-limit'].includes(k),
      )
    )
      throw new CliError(EXIT.usage, 'text-only accepts only text-offset and text-limit')
    return readBodyPage(path, args.flags['text-offset'], args.flags['text-limit'], ctx.bodyCache)
  }
  if (flagBool(args, 'text-offset') || flagBool(args, 'text-limit'))
    throw new CliError(EXIT.usage, 'text pagination requires text-only')
  const doc = await openDocument(readInput(path))
  try {
    const count = doc.editor.state.doc.childCount
    const range = parseRange(flagString(args, 'range'), count)
    const blocks = describeDocument(doc, range, previewChars(args, PREVIEW_CHARS))
    const detail: Record<string, unknown> = {
      blocks: count,
      range: range ? `${range[0]}-${range[1]}` : `0-${count - 1}`,
      items: blocks,
      units: 'block indexes are 0-based positions in the body; ops target them',
    }
    if (blocks.some((b) => b.table)) detail.tableStyles = listTableStyles(doc)
    if (flagBool(args, 'html')) {
      const [s, e] = range ?? [0, count - 1]
      detail.html = blockRangeHtml(doc, s, e)
    }
    if (flagBool(args, 'comments')) detail.comments = listComments(doc)
    if (flagBool(args, 'revisions')) {
      detail.revisions = listRevisions(doc)
      const elsewhere = await countRevisionsElsewhere(doc)
      if (elsewhere)
        detail.revisionsElsewhere = {
          count: elsewhere,
          note: 'Includes note guide records already listed in revisions. Other non-body changes are reached by all, author, type or before.',
        }
    }
    if (flagBool(args, 'styles')) detail.styles = listStyles(doc)
    if (flagBool(args, 'header-footer')) detail.headerFooter = headerFooterState(doc)
    if (flagBool(args, 'sections')) detail.sections = listSections(doc)
    if (flagBool(args, 'fields')) detail.fields = listFields(doc)
    if (flagBool(args, 'notes')) detail.notes = listNotes(doc)
    if (flagBool(args, 'properties')) detail.properties = listProperties(doc)
    return { summary: `${basename(path)}: ${count} blocks`, detail }
  } finally {
    closeDocument(doc)
  }
}

async function check(file: string | undefined, ctx: CommandContext): Promise<CommandResult> {
  const path = resolveInput(file, ctx)
  const doc = await openDocument(readInput(path))
  try {
    return checkResult(path, checkDocument(doc), DOCS_CHECKS)
  } finally {
    closeDocument(doc)
  }
}

function trackFlag(args: Args): string | undefined {
  if (!flagBool(args, 'track')) return undefined
  return flagString(args, 'author')?.trim() || 'AI Assistant'
}

async function apply(
  file: string | undefined,
  args: Args,
  ctx: CommandContext,
): Promise<CommandResult> {
  const path = resolveInput(file, ctx)
  const { text, source } = readOpsInput(args, ctx)
  let parsed: unknown
  try {
    parsed = JSON.parse(text)
  } catch (err) {
    throw new CliError(
      EXIT.usage,
      `${source}: not valid JSON (${(err as Error).message})`,
      undefined,
      { reason: 'invalid_json' },
    )
  }
  const ops = Array.isArray(parsed)
    ? parsed
    : parsed && typeof parsed === 'object' && Array.isArray((parsed as { ops?: unknown }).ops)
      ? (parsed as { ops: unknown[] }).ops
      : null
  if (!ops?.length)
    throw new CliError(EXIT.usage, `${source}: expected a non-empty array of ops`, undefined, {
      reason: 'invalid_argument',
    })
  const dryRun = flagBool(args, 'dry-run')
  const mode = batchMode(args)
  const trackAuthor = trackFlag(args)
  const doc = await openDocument(readInput(path))
  try {
    let outcome: DocOpsOutcome
    try {
      outcome = await applyDocOps(doc, ops as Record<string, unknown>[], {
        ctx,
        mode,
        baseDir: source === 'stdin' ? undefined : dirname(source),
        ...(trackAuthor ? { trackAuthor } : {}),
      })
    } catch (err) {
      throw err instanceof CliError ? failedBatch(err, ops.length) : err
    }
    const { results, failures } = outcome
    const counts = batchCounts(ops.length, results.length, failures.length)
    if (!results.length) {
      const first = failures[0]!
      throw new CliError(
        EXIT.usage,
        `no ops were applied: op ${first.index} (${first.op}) rejected: ${first.error}`,
        { failures, batch: counts },
        { reason: first.reason, suggestion: opSuggestion(first, 'docs') },
      )
    }
    if (dryRun) {
      return batchResult(
        {
          summary: `dry run: ${results.length} of ${ops.length} ops validated, nothing written`,
          detail: {
            plan: results.map((r) => `${r.index}: ${r.op}: ${r.output.split('\n')[0]}`),
          },
        },
        counts,
        failures,
      )
    }
    const output = resolveOutput(flagString(args, 'out'), ctx, {
      fallback: path,
      force: flagBool(args, 'force'),
      // in-place edits overwrite by design; --out onto another existing file needs --force
      fresh: flagString(args, 'out') !== undefined,
    })
    writeOutput(output, await saveDocument(doc))
    return batchResult(
      {
        summary: `applied ${results.length} of ${ops.length} ops to ${basename(output)}`,
        outputPath: output,
        detail: { results, blocks: doc.editor.state.doc.childCount },
      },
      counts,
      failures,
    )
  } finally {
    closeDocument(doc)
  }
}

const COMPARE_GRANULARITIES = ['word', 'char'] as const
const COMPARE_IGNORES = ['formatting', 'case', 'whitespace'] as const
/** an ISO 8601 timestamp, the shape Word writes in w:date */
const ISO_DATE =
  /^\d{4}-\d{2}-\d{2}(?:[T ]\d{2}:\d{2}(?::\d{2}(?:\.\d+)?)?(?:Z|[+-]\d{2}:?\d{2})?)?$/

function parseGranularity(spec: string | undefined): (typeof COMPARE_GRANULARITIES)[number] {
  if (spec === undefined) return 'word'
  const value = spec.trim().toLowerCase()
  if (!COMPARE_GRANULARITIES.includes(value as (typeof COMPARE_GRANULARITIES)[number])) {
    throw new CliError(
      EXIT.usage,
      `--granularity must be one of ${COMPARE_GRANULARITIES.join(', ')}`,
      { valid: [...COMPARE_GRANULARITIES] },
      { reason: 'invalid_argument', suggestion: 'use --granularity word' },
    )
  }
  return value as (typeof COMPARE_GRANULARITIES)[number]
}

function parseIgnore(spec: string | undefined): (typeof COMPARE_IGNORES)[number][] {
  if (spec === undefined) return []
  const out: (typeof COMPARE_IGNORES)[number][] = []
  for (const part of spec.split(',')) {
    const value = part.trim().toLowerCase()
    if (!value) continue
    if (!COMPARE_IGNORES.includes(value as (typeof COMPARE_IGNORES)[number])) {
      throw new CliError(
        EXIT.usage,
        `--ignore takes a comma-separated list of ${COMPARE_IGNORES.join(', ')}`,
        { valid: [...COMPARE_IGNORES] },
        { reason: 'invalid_argument', suggestion: 'use --ignore case,whitespace' },
      )
    }
    out.push(value as (typeof COMPARE_IGNORES)[number])
  }
  return out
}

function parseDate(spec: string | undefined): string {
  if (spec === undefined) return new Date().toISOString()
  const value = spec.trim()
  if (!ISO_DATE.test(value) || Number.isNaN(Date.parse(value))) {
    throw new CliError(
      EXIT.usage,
      '--date must be an ISO timestamp, e.g. 2026-10-16T00:00:00Z',
      undefined,
      { reason: 'invalid_argument', suggestion: 'use --date 2026-10-16T00:00:00Z' },
    )
  }
  return value
}

/**
 * The redline of two documents: the revised one with the differences marked as
 * tracked insertions and deletions, the way Word's Review > Compare writes it.
 */
async function compare(
  originalFile: string | undefined,
  revisedFile: string | undefined,
  args: Args,
  ctx: CommandContext,
): Promise<CommandResult> {
  const originalPath = resolveInput(originalFile, ctx)
  const revisedPath = resolveInput(revisedFile, ctx)
  const granularity = parseGranularity(flagString(args, 'granularity'))
  const ignore = parseIgnore(flagString(args, 'ignore'))
  const date = parseDate(flagString(args, 'date'))
  const author = flagString(args, 'author')?.trim() || DEFAULT_COMPARE_AUTHOR
  const output = resolveOutput(flagString(args, 'out'), ctx, {
    force: flagBool(args, 'force'),
    fresh: true,
  })
  const { bytes, summary } = await compareDocxFiles(
    readInput(originalPath),
    readInput(revisedPath),
    { author, date, granularity, ignore },
  )
  writeOutput(output, bytes)
  return {
    summary:
      `${basename(originalPath)} vs ${basename(revisedPath)}: ` +
      `${summary.insertedParagraphs} inserted, ${summary.deletedParagraphs} deleted, ` +
      `${summary.changedParagraphs} changed paragraph(s) in ${basename(output)}`,
    outputPath: output,
    detail: {
      original: originalPath,
      revised: revisedPath,
      output,
      insertions: summary.insertions,
      deletions: summary.deletions,
      inserted_paragraphs: summary.insertedParagraphs,
      deleted_paragraphs: summary.deletedParagraphs,
      changed_paragraphs: summary.changedParagraphs,
      unchanged_paragraphs: summary.unchangedParagraphs,
      author,
      date,
      granularity,
      ignored: ignore,
    },
  }
}
