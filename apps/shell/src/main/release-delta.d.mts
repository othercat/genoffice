export function makeDelta(baseZip: string, newZip: string, delta: string): Promise<void>
export function restoreDelta(
  baseZip: string,
  delta: string,
  newZip: string,
  expectedSize: number,
  check?: () => void,
): Promise<void>
