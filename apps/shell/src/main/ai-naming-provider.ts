import type { AiProviderConfig, AiProviderId } from '@genoffice/ai-provider'
import {
  activeProvider,
  defaultAiSettings,
  resolveAiSettings,
  resolveProfileCredential,
} from '@genoffice/ai-provider'

/** The provider to call, and the credentials to call it with. */
export interface NamingProvider {
  provider: AiProviderId
  config: AiProviderConfig
}

/** Do not send document text to an unconfigured provider. */
export function resolveNamingProvider(stored: unknown): NamingProvider | null {
  const settings = resolveAiSettings(stored, defaultAiSettings())
  const provider = activeProvider(settings)
  const config = resolveProfileCredential(settings.providers[provider])
  if (provider === 'custom' && !config.baseUrl?.trim()) return null
  if (provider !== 'codex' && (!config.model || (provider !== 'custom' && !config.apiKey)))
    return null
  return { provider, config }
}
