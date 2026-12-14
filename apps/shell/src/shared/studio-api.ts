import type { StudioSnapshot } from '@genoffice/project-store/studio'
import type { PresentationRequest, PresentationReply } from './presentation'

export const STUDIO_WIDTH = 292
export type StudioAction =
  | { kind: 'status' | 'refresh' | 'choose' | 'restore' }
  | { kind: 'import'; projectId: string; revision: number }
  | {
      kind: 'open' | 'save' | 'copy' | 'adopt' | 'retry' | 'reconcile'
      projectId: string
      revision: number
      id: string
      sha256?: string
    }
export interface StudioView extends StudioSnapshot {
  pdf: Record<string, string>
}
export interface StudioResult {
  view?: StudioView
  error?: string
}
export interface StudioApi {
  presentation(request: PresentationRequest): Promise<PresentationReply>
  request(action: StudioAction): Promise<StudioResult>
  panel(open: boolean): void
  onChanged(handler: () => void): () => void
}
