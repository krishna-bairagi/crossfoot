/**
 * Crossfoot Zero-Knowledge Client-Side AES-256-GCM Encrypted Share Pack (`.cfoot.enc`).
 *
 * Hardened against RT2-04, RT2-09, RT2-24:
 *  - Identical enforced bounds on BOTH encrypt & decrypt (`MAX_SHARE_MANIFEST_ITEMS = 5000`,
 *    `MAX_DECRYPTED_JSON_BYTES = 2 MB`, `MAX_ENCRYPTED_PACK_BYTES = 4 MB`) so encrypt NEVER emits
 *    an un-decryptable file!
 *  - Pure WebCrypto `crypto.subtle` AES-256-GCM with fresh 256-bit key + 96-bit IV + AAD `"CFOOTENC1"`
 *  - Wipes raw key bytes (`rawKey.fill(0)`) immediately after `importKey` / Base64URL export
 *  - Accepts both `#k=...`, raw key, or full pasted URLs containing `#k=...`
 *  - Strict fatal UTF-8 decoding + `validateShareManifest` schema check!
 */

import { deflateSync } from "fflate";
import {
  MAX_SHARE_MANIFEST_ITEMS,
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
export const MAX_ENCRYPTED_PACK_BYTES = 4 * 1024 * 1024; // 4 MB cap
const MAX_DECRYPTED_JSON_BYTES = 2 * 1024 * 1024; // 2 MB cap

const TEXT_ENCODER = new TextEncoder();
const TEXT_DECODER = new TextDecoder("utf-8", { fatal: true });

export interface EncryptedWorkpaperPack {
  /** Binary `.cfoot.enc` file bytes safe to email or send via Slack */
  fileBytes: Uint8Array;
  /** Out-of-band 256-bit key fragment (`#k=<base64url>`) — never stored inside `.cfoot.enc` */
  keyFragment: string;
  /** SHA-256 integrity hash of the ciphertext bundle */
  packSha256Hex: string;
}

function hasMagicHeader(bytes: Uint8Array): boolean {
  if (bytes.byteLength < MAGIC_HEADER.byteLength + IV_LENGTH + 16) return false;
  for (let i = 0; i < MAGIC_HEADER.byteLength; i++) {
    if (bytes[i] !== MAGIC_HEADER[i]) return false;
  }
  return true;
}

function extractKeyToken(input: string): string {
  const trimmed = input.trim();
  const hashIdx = trimmed.lastIndexOf("#k=");
  if (hashIdx >= 0) return trimmed.slice(hashIdx + 3).split(/[&\s]/)[0] ?? "";
  return trimmed.replace(/^#?k=/i, "").split(/[&\s]/)[0] ?? "";
}

/** Encrypt a Crossfoot report (with optional cropped PDF evidence images!) into a zero-knowledge `.cfoot.enc` AES-256-GCM bundle. */
export async function encryptWorkpaperPack(
  report: CrossfootReport,
  opts?: { evidenceCrops?: Record<string, string> },
): Promise<EncryptedWorkpaperPack> {
  const manifest = buildShareManifest(report, opts);
  if (manifest.items.length > MAX_SHARE_MANIFEST_ITEMS) {
    throw new Error(
      `Workpaper has ${manifest.items.length} findings (limit ${MAX_SHARE_MANIFEST_ITEMS} for .cfoot.enc); export Offline .html or Audited .xlsx instead.`,
    );
  }
  let plainJson = TEXT_ENCODER.encode(JSON.stringify(manifest));
  // RT4-15: Optional evidence crops must NEVER push a valid report over the 2 MB .cfoot.enc JSON cap!
  if (plainJson.byteLength > MAX_DECRYPTED_JSON_BYTES) {
    for (let i = manifest.items.length - 1; i >= 0 && plainJson.byteLength > MAX_DECRYPTED_JSON_BYTES; i--) {
      if (manifest.items[i]!.img !== undefined) {
        delete manifest.items[i]!.img;
        plainJson = TEXT_ENCODER.encode(JSON.stringify(manifest));
      }
    }
  }
  if (plainJson.byteLength > MAX_DECRYPTED_JSON_BYTES) {
    throw new Error(
      `Workpaper manifest (${(plainJson.byteLength / 1048576).toFixed(2)} MB) exceeds 2 MB .cfoot.enc limit; export Offline .html instead.`,
    );
  }
  const compressed = deflateSync(plainJson, { level: 9 });

  const rawKey = new Uint8Array(KEY_LENGTH_BYTES);
  const iv = new Uint8Array(IV_LENGTH);
  globalThis.crypto.getRandomValues(rawKey);
  globalThis.crypto.getRandomValues(iv);

  let keyFragment = "";
  let fileBytes: Uint8Array;
  try {
    const cryptoKey = await globalThis.crypto.subtle.importKey(
      "raw",
      rawKey,
      { name: "AES-GCM" },
      false,
      ["encrypt"],
    );
    keyFragment = `#k=${bytesToBase64Url(rawKey)}`;
    const cipherBuf = await globalThis.crypto.subtle.encrypt(
      { name: "AES-GCM", iv, additionalData: MAGIC_HEADER, tagLength: 128 },
      cryptoKey,
      compressed as BufferSource,
    );
    const cipherBytes = new Uint8Array(cipherBuf);
    fileBytes = new Uint8Array(MAGIC_HEADER.byteLength + IV_LENGTH + cipherBytes.byteLength);
    fileBytes.set(MAGIC_HEADER, 0);
    fileBytes.set(iv, MAGIC_HEADER.byteLength);
    fileBytes.set(cipherBytes, MAGIC_HEADER.byteLength + IV_LENGTH);
  } finally {
    rawKey.fill(0); // RT2-24: zeroize raw key bytes in RAM
  }

  if (fileBytes.byteLength > MAX_ENCRYPTED_PACK_BYTES) {
    throw new Error("Encrypted .cfoot.enc pack exceeded 4 MB safety limit.");
  }

  const packSha256Hex = await sha256HexBytes(fileBytes);
  return {
    fileBytes,
    keyFragment,
    packSha256Hex,
  };
}

/** Decrypt & strictly validate a `.cfoot.enc` AES-256-GCM bundle with its out-of-band `#k=...` key. */
export async function decryptWorkpaperPack(
  fileBytes: Uint8Array,
  keyInput: string,
): Promise<ShareManifestV1 | null> {
  if (fileBytes.byteLength > MAX_ENCRYPTED_PACK_BYTES) return null;
  if (!hasMagicHeader(fileBytes)) return null;

  const cleanKey = extractKeyToken(keyInput);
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
    return null;
  } finally {
    rawKey.fill(0); // RT2-24: zeroize raw key bytes in RAM
  }
}
