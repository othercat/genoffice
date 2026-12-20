import { convertPptToPptx, LegacyPptError } from '@genoffice/ppt2pptx'
import { hasPptxZipHeader, openPptx } from '@genoffice/pptx-engine'
import { CliError, EXIT } from '../result'
import { legacyDataFork } from './macbinary'

/** Preserve native presentations sent as .ppt without reserializing their parts. */
export async function convertLegacyPpt(input: Uint8Array): Promise<{
  bytes: Uint8Array
  detail: Record<string, unknown>
}> {
  if (hasPptxZipHeader(input)) {
    // A ZIP signature alone could also be a workbook or an arbitrary archive.
    const { deck } = await openPptx(input)
    return {
      bytes: input,
      detail: { slides: deck.slides.length, warnings: ['Already PPTX; kept the original bytes.'] },
    }
  }
  try {
    const result = await convertPptToPptx(legacyDataFork(input))
    return {
      bytes: result.bytes,
      detail: { slides: result.slideCount, warnings: result.warnings },
    }
  } catch (error) {
    // stable importer codes (encrypted, bad_container, ...) stay in detail for scripts
    if (error instanceof LegacyPptError)
      throw new CliError(EXIT.conversion, error.message, { reason: error.code })
    throw error
  }
}
