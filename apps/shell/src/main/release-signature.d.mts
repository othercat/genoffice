export function validReleaseSignature(
  version: string,
  size: number,
  sha512: string,
  signature: unknown,
): signature is string
