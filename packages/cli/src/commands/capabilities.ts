import {
  activeMediaProvider,
  activeSearchProvider,
  imageGenerationAvailable,
  mediaAnalysisAvailable,
} from '@genoffice/ai-provider'
import { readAiSettingsFile } from '@genoffice/ai-search'
import { aiSettingsPath, prepareCloud } from '../cloud'
import { installedFontMenu } from '../formats/font-menu'
import type { CommandDef } from '../registry'
import { appLaunch } from '../resources'

/**
 * What the cloud commands can do on this machine, decided from GenOffice's
 * own settings without a network call. Agents
 * check this once before planning work that needs photos or web facts.
 */
export const capabilitiesCommand: CommandDef = {
  name: 'capabilities',
  summary:
    'Report which cloud features (search, image search, image generation, media analysis) are configured in GenOffice, whether the app is installed, and the font families a deck style can name.',
  usage: 'capabilities',
  async run(_args, ctx) {
    await prepareCloud(ctx.env)
    const settings = readAiSettingsFile(aiSettingsPath(ctx.env))
    const searchProvider = activeSearchProvider(settings)
    const keyedImageSearch =
      searchProvider === 'serper' || searchProvider === 'serply' || searchProvider === 'searchapi'
    const image = activeMediaProvider(settings, 'image')
    const analysis =
      activeMediaProvider(settings, 'analysis') ?? activeMediaProvider(settings, 'video')
    const detail = {
      search: { available: !!searchProvider, via: searchProvider },
      image_search: { available: keyedImageSearch, via: keyedImageSearch ? searchProvider : null },
      image_generation: { available: imageGenerationAvailable(settings), via: image },
      media_analysis: { available: mediaAnalysisAvailable(settings), via: analysis },
      app: { available: appLaunch(ctx.env) !== null },
      fonts: installedFontMenu(),
      settings_path: aiSettingsPath(ctx.env),
    }
    const on = Object.entries(detail)
      .filter(([, v]) => (v as { available?: boolean }).available === true)
      .map(([k]) => k)
    return {
      summary: on.length
        ? `configured: ${on.join(', ')}`
        : 'no cloud feature configured; the app is not installed',
      detail,
    }
  },
}
