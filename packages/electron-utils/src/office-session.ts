// The unified shell installs this observer. Standalone editors retain their
// native open/save behavior and have no dependency on a project directory.
export interface OfficeSessionObserver {
  loaded(session: number, path: string, hash: string): void
  checkTarget(session: number, path: string): void
  begin(session: number, path: string): ((ok: boolean, hash?: string) => void) | undefined
}
let observer: OfficeSessionObserver | undefined
export function observeOfficeSessions(value: OfficeSessionObserver) {
  observer = value
}
export function officeLoaded(session: number, path: string, hash: string) {
  observer?.loaded(session, path, hash)
}
export function checkOfficeTarget(session: number, path: string) {
  observer?.checkTarget(session, path)
}
export function beginOfficeSave(session: number, path: string) {
  return observer?.begin(session, path)
}
