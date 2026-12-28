/**
 * Crossfoot Zero-Knowledge Client-Side AES-256-GCM Encrypted Share Pack (`.cfoot.enc`).
 *
 * Security Properties:
 *  - Pure WebCrypto `crypto.subtle` AES-256-GCM authenticated encryption (zero Node `Buffer`, zero server!)
 *  - Fresh cryptographically random 256-bit key + 96-bit IV per export
 *  - Authenticated Additional Data (AAD) binds the magic header `"CFOOTENC1"` so header tampering fails GCM tag verification
 *  - Bounded streaming inflate (512 KB cap) + strict ShareManifestV1 schema validator on decrypt (zip-bomb & injection proof!)
 *  - Binary wire format: [9B Magic "CFOOTENC1"][12B IV][Ciphertext + 16B GCM Auth Tag]
 */

import { deflateSync } from "fflate";
import {
  base64UrlToBytes,
  buildShareManifest,
  bytesToBase64Url,
  inflateBounded,
  sha256HexBytes,
  validateShareManifest,
} from "./share.ts";
import type { CrossfootReport, ShareManifestV1 } from "./types.ts";

const MAGIC_HEADER = new Uint8Array([0x43, 0x46, 0x4f, 0x4f, 0x54, 0x45, 0x4e, 0x43, 0x31]); // "CFOOTENC1"
const IV_LENGTH = 12;
const KEY_LENGTH_BYTES = 32;
const MAX_ENCRYPTED_PACK_BYTES = 2 * 1024 * 1024; // 2 MB cap
const MAX_DECRYPTED_JSON_BYTES = 512_000;

const TEXT_ENCODER = new TextEncoder();
const TEXT_DECODER = new TextDecoder("utf-8");

export interface EncryptedWorkpaperPack {
  /** Binary `.cfoot.enc` file bytes safe to email or send via Slack */
  fileBytes: Uint8Array;
  /** Out-of-band 256-bit key fragment (`#k=<base64url>`) — never stored inside `.cfoot.enc` */
  keyFragment: string;
  /** SHA-256 integrity hash of the ciphertext bundle */
  packSha256Hex: string;
}

function constantTimeMagicCheck(bytes: Uint8Array): boolean {
  if (bytes.byteLength < MAGIC_HEADER.byteLength + IV_LENGTH + 16) return false;
  let diff = 0;
  for (let i = 0; i < MAGIC_HEADER.byteLength; i++) {
    diff |= bytes[i]! ^ MAGIC_HEADER[i]!;
  }
  return diff === 0;
}

/** Encrypt a Crossfoot report into a zero-knowledge `.cfoot.enc` AES-256-GCM bundle. */
export async function encryptWorkpaperPack(report: CrossfootReport): Promise<EncryptedWorkpaperPack> {
  const manifest = buildShareManifest(report);
  const plainJson = TEXT_ENCODER.encode(JSON.stringify(manifest));
  const compressed = deflateSync(plainJson, { level: 9 });

  const rawKey = new Uint8Array(KEY_LENGTH_BYTES);
  const iv = new Uint8Array(IV_LENGTH);
  globalThis.crypto.getRandomValues(rawKey);
  globalThis.crypto.getRandomValues(iv);

  const cryptoKey = await globalThis.crypto.subtle.importKey(
    "raw",
    rawKey,
    { name: "AES-GCM" },
    false,
    ["encrypt"],
  );

  const cipherBuf = await globalThis.crypto.subtle.encrypt(
    { name: "AES-GCM", iv, additionalData: MAGIC_HEADER, tagLength: 128 },
    cryptoKey,
    compressed as BufferSource,
  );
  const cipherBytes = new Uint8Array(cipherBuf);

  const fileBytes = new Uint8Array(MAGIC_HEADER.byteLength + IV_LENGTH + cipherBytes.byteLength);
  fileBytes.set(MAGIC_HEADER, 0);
  fileBytes.set(iv, MAGIC_HEADER.byteLength);
  fileBytes.set(cipherBytes, MAGIC_HEADER.byteLength + IV_LENGTH);

  const packSha256Hex = await sha256HexBytes(fileBytes);
  return {
    fileBytes,
    keyFragment: `#k=${bytesToBase64Url(rawKey)}`,
    packSha256Hex,
  };
}

/** Decrypt & strictly validate a `.cfoot.enc` AES-256-GCM bundle with its out-of-band `#k=...` key. */
export async function decryptWorkpaperPack(
  fileBytes: Uint8Array,
  keyInput: string,
): Promise<ShareManifestV1 | null> {
  if (fileBytes.byteLength > MAX_ENCRYPTED_PACK_BYTES) return null;
  if (!constantTimeMagicCheck(fileBytes)) return null;

  const cleanKey = keyInput.trim().replace(/^#?k=/i, "");
  const rawKey = base64UrlToBytes(cleanKey);
  if (!rawKey || rawKey.byteLength !== KEY_LENGTH_BYTES) return null;

  const iv = fileBytes.slice(MAGIC_HEADER.byteLength, MAGIC_HEADER.byteLength + IV_LENGTH);
  const ciphertext = fileBytes.slice(MAGIC_HEADER.byteLength + IV_LENGTH);

  try {
    const cryptoKey = await globalThis.crypto.subtle.importKey(
      "raw",
      rawKey as BufferSource,
      { name: "AES-GCM" },
      false,
      ["decrypt"],
    );
    const decryptedBuf = await globalThis.crypto.subtle.decrypt(
      { name: "AES-GCM", iv, additionalData: MAGIC_HEADER, tagLength: 128 },
      cryptoKey,
      ciphertext as BufferSource,
    );
    const inflated = inflateBounded(new Uint8Array(decryptedBuf), MAX_DECRYPTED_JSON_BYTES);
    if (!inflated) return null;
    const parsed: unknown = JSON.parse(TEXT_DECODER.decode(inflated));
    return validateShareManifest(parsed);
  } catch {
    // Authentication tag mismatch, corrupted IV/header, or invalid JSON -> fail closed!
    return null;
  }
}
