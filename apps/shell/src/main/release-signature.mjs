import { createPublicKey, verify } from 'node:crypto'
import key from './release-key.json' with { type: 'json' }

const publicKey = createPublicKey({
  key: { kty: 'OKP', crv: 'Ed25519', x: Buffer.from(key.ed25519, 'base64').toString('base64url') },
  format: 'jwk',
})

// Authenticate the final ZIP, regardless of whether it came from a delta.
// The native installer uses the same domain and canonical field order.
export function releaseMessage(version, size, sha512) {
  return Buffer.from(`GenOffice macOS arm64 v1\n${version}\n${size}\n${sha512}\n`)
}

export function validReleaseSignature(version, size, sha512, signature) {
  return (
    typeof signature === 'string' &&
    /^[A-Za-z0-9+/]{86}==$/.test(signature) &&
    verify(null, releaseMessage(version, size, sha512), publicKey, Buffer.from(signature, 'base64'))
  )
}
