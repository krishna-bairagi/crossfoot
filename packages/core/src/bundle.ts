/**
 * Crossfoot v1.7.0 — Complete Tamper-Evident Audit Workpaper Package (`.zip`).
 *
 * Hardened against RT7-04 & RT7-05:
 *  - RT7-04: Reconciles `06_Mapping_Recipe.json` policy fields (`roundingMode`, `materialityMicro`, `materialityBps`)
 *            strictly to `report` so `MANIFEST.json` and `06_Mapping_Recipe.json` NEVER contradict each other!
 *  - RT7-05: Validates binary signatures (`PK\x03\x04` for `.xlsx`, `%PDF-` for `.pdf`), enforces 100 MB combined
 *            cap, and produces 100% byte-deterministic `.zip` archives using `report.generatedAtIso` as fixed `mtime`!
 */

import { unzipSync, zipSync } from "fflate";
import {
  buildExecutiveMemoMarkdown,
  buildOfflineReviewerHtml,
  buildSignOffLedgerCsv,
  exportMappingRecipeJson,
  parseMappingRecipeJson,
  sha256HexBytes,
} from "./share.ts";
import { normalizeFinancialLabel } from "./accounting.ts";
import {
  CROSSFOOT_VERSION,
  type CrossfootReport,
  type MappingRecipe,
} from "./types.ts";

const TEXT_ENCODER = new TextEncoder();
const MAX_BUNDLE_INPUT_BYTES = 100 * 1024 * 1024; // 100 MB cap (RT7-05)
const MAX_MANIFEST_BYTES = 1 * 1024 * 1024; // 1 MB cap for MANIFEST.json (RT8-06)
const MAX_RECIPE_BYTES = 4 * 1024 * 1024; // 4 MB cap for 06_Mapping_Recipe.json (RT8-06)

/** RT8-04: Canonical 6 required deliverables shared between builder and verifier! */
export const REQUIRED_BUNDLE_FILES = [
  "01_Executive_Exception_Memo.md",
  "02_Audited_Model.xlsx",
  "03_Tickmarked_PDF_With_Partner_Memo.pdf",
  "04_Offline_Reviewer_Workpaper.html",
  "05_SOX_SignOff_Ledger.csv",
  "06_Mapping_Recipe.json",
] as const;

const VALID_BUNDLE_ROUNDING_MODES = new Set([
  "half-away-from-zero",
  "half-to-even",
  "half-up",
  "truncate",
]);
const CANONICAL_UINT_RE = /^(?:0|[1-9]\d{0,29})$/;
const CONTROL_CHAR_RE = /[\x00-\x1f\x7f]/;

export interface WorkpaperBundleInput {
  report: CrossfootReport;
  auditedXlsxBytes: Uint8Array;
  tickmarkedPdfBytes: Uint8Array;
  evidenceCrops?: Record<string, string>;
  recipe?: MappingRecipe;
}

export interface WorkpaperBundleManifest {
  schemaVersion: "crossfoot.bundle.v1";
  toolVersion: string;
  generatedAtIso: string;
  engagement?: CrossfootReport["engagement"];
  sourceDocuments: {
    pdfFileName: string;
    pdfSha256Hex: string;
    xlsxFileName: string;
    xlsxSha256Hex: string;
  };
  policy: {
    roundingMode: CrossfootReport["roundingMode"];
    materialityMicro: string;
    materialityBps: number;
  };
  summary: {
    totalChecks: number;
    redBreaks: number;
    amberReviews: number;
    greenVerified: number;
    xlsxStructuralIssues: number;
    footingBreaks: number;
    signOffCount: number;
    totalMaterialVarianceMicro: string;
  };
  files: Array<{
    path: string;
    bytes: number;
    sha256Hex: string;
  }>;
}

export interface WorkpaperBundleResult {
  zipBytes: Uint8Array;
  manifest: WorkpaperBundleManifest;
  bundleSha256Hex: string;
}

function hasZipMagic(b: Uint8Array): boolean {
  return b.byteLength >= 4 && b[0] === 0x50 && b[1] === 0x4b && b[2] === 0x03 && b[3] === 0x04;
}

function hasPdfMagic(b: Uint8Array): boolean {
  return b.byteLength >= 5 && b[0] === 0x25 && b[1] === 0x50 && b[2] === 0x44 && b[3] === 0x46 && b[4] === 0x2d;
}

/**
 * Build a complete, byte-deterministic, tamper-evident Crossfoot Audit Workpaper `.zip` archive containing:
 *  - `01_Executive_Exception_Memo.md`
 *  - `02_Audited_Model.xlsx`
 *  - `03_Tickmarked_PDF_With_Partner_Memo.pdf`
 *  - `04_Offline_Reviewer_Workpaper.html`
 *  - `05_SOX_SignOff_Ledger.csv`
 *  - `06_Mapping_Recipe.json`
 *  - `MANIFEST.json` (cryptographic SHA-256 inventory of all source docs & deliverables!)
 */
export async function buildAuditWorkpaperBundleZip(
  input: WorkpaperBundleInput,
): Promise<WorkpaperBundleResult> {
  const { report, auditedXlsxBytes, tickmarkedPdfBytes, evidenceCrops } = input;

  // RT7-05: Reject empty/corrupt binary artifacts and enforce combined size limit!
  if (!hasZipMagic(auditedXlsxBytes)) {
    throw new Error("Invalid auditedXlsxBytes: expected non-empty OOXML .xlsx binary (PK header).");
  }
  if (!hasPdfMagic(tickmarkedPdfBytes)) {
    throw new Error("Invalid tickmarkedPdfBytes: expected non-empty PDF binary (%PDF- header).");
  }
  if (auditedXlsxBytes.byteLength + tickmarkedPdfBytes.byteLength > MAX_BUNDLE_INPUT_BYTES) {
    throw new Error("Audit workpaper bundle inputs exceed 100 MB safety limit.");
  }

  // RT7-04: Always reconcile recipe policy fields strictly to `report` so MANIFEST & recipe never contradict!
  const recipe: MappingRecipe = input.recipe
    ? {
        ...input.recipe,
        roundingMode: report.roundingMode,
        materialityMicro: report.materialityMicro,
        materialityBps: report.materialityBps ?? 0,
      }
    : {
        schemaVersion: "crossfoot.recipe.v1",
        name: `${report.engagement?.clientName ? `${report.engagement.clientName} — ` : ""}${report.pdfFileName} Recipe`,
        createdAtIso: report.generatedAtIso,
        roundingMode: report.roundingMode,
        materialityMicro: report.materialityMicro,
        materialityBps: report.materialityBps ?? 0,
        entries: report.tieOuts
          .filter((t) => t.excelSheet && t.excelAddress)
          .map((t) => ({
            pdfLabelNormalized: normalizeFinancialLabel(t.label),
            pdfPeriodNormalized: t.period?.toLowerCase().replace(/[^a-z0-9]/g, "") || undefined,
            excelSheet: t.excelSheet!,
            excelAddress: t.excelAddress!,
          })),
      };

  const memoBytes = TEXT_ENCODER.encode(buildExecutiveMemoMarkdown(report));
  const htmlBytes = TEXT_ENCODER.encode(buildOfflineReviewerHtml(report, { evidenceCrops }));
  const csvBytes = TEXT_ENCODER.encode(buildSignOffLedgerCsv(report));
  const recipeBytes = TEXT_ENCODER.encode(exportMappingRecipeJson(recipe));

  // RT8-06: Include text deliverables in combined 100 MB safety cap!
  const totalInputBytes =
    auditedXlsxBytes.byteLength +
    tickmarkedPdfBytes.byteLength +
    memoBytes.byteLength +
    htmlBytes.byteLength +
    csvBytes.byteLength +
    recipeBytes.byteLength;
  if (totalInputBytes > MAX_BUNDLE_INPUT_BYTES) {
    throw new Error("Audit workpaper bundle deliverables exceed 100 MB safety limit.");
  }

  const entries: Array<[string, Uint8Array]> = [
    ["01_Executive_Exception_Memo.md", memoBytes],
    ["02_Audited_Model.xlsx", auditedXlsxBytes],
    ["03_Tickmarked_PDF_With_Partner_Memo.pdf", tickmarkedPdfBytes],
    ["04_Offline_Reviewer_Workpaper.html", htmlBytes],
    ["05_SOX_SignOff_Ledger.csv", csvBytes],
    ["06_Mapping_Recipe.json", recipeBytes],
  ];

  const fileRecords: WorkpaperBundleManifest["files"] = [];
  const zipMap: Record<string, Uint8Array> = {};
  for (const [path, data] of entries) {
    const sha256Hex = await sha256HexBytes(data);
    fileRecords.push({ path, bytes: data.byteLength, sha256Hex });
    zipMap[path] = data;
  }

  // RT7-05: Use deterministic timestamp from `report.generatedAtIso` for reproducible SHA-256 bundles!
  const parsedTime = Date.parse(report.generatedAtIso);
  const mtime = Number.isFinite(parsedTime) ? new Date(parsedTime) : new Date(0);

  const manifest: WorkpaperBundleManifest = {
    schemaVersion: "crossfoot.bundle.v1",
    toolVersion: CROSSFOOT_VERSION,
    generatedAtIso: report.generatedAtIso,
    engagement: report.engagement,
    sourceDocuments: {
      pdfFileName: report.pdfFileName,
      pdfSha256Hex: report.pdfSha256Hex,
      xlsxFileName: report.xlsxFileName,
      xlsxSha256Hex: report.xlsxSha256Hex,
    },
    policy: {
      roundingMode: report.roundingMode,
      materialityMicro: report.materialityMicro.toString(),
      materialityBps: report.materialityBps ?? 0,
    },
    summary: {
      totalChecks: report.summary.totalChecks,
      redBreaks: report.summary.redBreaks,
      amberReviews: report.summary.amberReviews,
      greenVerified: report.summary.greenVerified,
      xlsxStructuralIssues: report.summary.xlsxStructuralIssues,
      footingBreaks: report.summary.footingBreaks,
      signOffCount: report.signOffs.length,
      totalMaterialVarianceMicro: report.summary.totalMaterialVarianceMicro.toString(),
    },
    files: fileRecords,
  };

  zipMap["MANIFEST.json"] = TEXT_ENCODER.encode(JSON.stringify(manifest, null, 2));
  const zipBytes = zipSync(zipMap, { level: 6, mtime });
  const bundleSha256Hex = await sha256HexBytes(zipBytes);

  return { zipBytes, manifest, bundleSha256Hex };
}

export interface WorkpaperBundleFileCheck {
  path: string;
  status: "VERIFIED" | "HASH_MISMATCH" | "SIZE_MISMATCH" | "MISSING" | "UNMANIFESTED";
  expectedBytes?: number;
  actualBytes?: number;
  expectedSha256Hex?: string;
  actualSha256Hex?: string;
}

export interface WorkpaperBundleVerificationResult {
  status: "VERIFIED" | "TAMPERED" | "INVALID";
  bundleSha256Hex: string;
  manifest?: WorkpaperBundleManifest;
  fileChecks: WorkpaperBundleFileCheck[];
  errors: string[];
  warnings: string[];
}

const SHA256_RE = /^[0-9a-f]{64}$/;
const MAX_VERIFY_UNZIP_BYTES = 120 * 1024 * 1024;
const MAX_VERIFY_ENTRIES = 64;

function isSafeBundleEntryPath(p: string): boolean {
  if (!p || p.length > 260) return false;
  if (CONTROL_CHAR_RE.test(p)) return false;
  if (p.includes("\\") || p.includes("\0") || p.startsWith("/")) return false;
  const parts = p.split("/");
  return parts.every((seg) => seg.length > 0 && seg !== "." && seg !== "..");
}

function readU16LE(b: Uint8Array, off: number): number {
  return b[off]! | (b[off + 1]! << 8);
}

function readU32LE(b: Uint8Array, off: number): number {
  return ((b[off]! | (b[off + 1]! << 8) | (b[off + 2]! << 16) | (b[off + 3]! << 24)) >>> 0);
}

/**
 * RT8-01: Structural ZIP Central Directory + Local File Header validator!
 * Rejects duplicate entries (exact or case-insensitive), LFH/CD filename desync,
 * encrypted entries, ZIP64 mismatch, and malformed offsets BEFORE `unzipSync`!
 */
function validateZipStructureStrict(zipBytes: Uint8Array): string | null {
  if (zipBytes.byteLength < 22) return "ZIP archive is truncated (< 22 bytes).";
  // Locate End of Central Directory (EOCD: 0x06054b50)
  const minPos = Math.max(0, zipBytes.byteLength - 65557);
  let eocd = -1;
  for (let i = zipBytes.byteLength - 22; i >= minPos; i--) {
    if (readU32LE(zipBytes, i) === 0x06054b50) {
      const commentLen = readU16LE(zipBytes, i + 20);
      if (i + 22 + commentLen === zipBytes.byteLength) {
        eocd = i;
        break;
      }
    }
  }
  if (eocd === -1) return "Invalid ZIP structure: missing End of Central Directory (EOCD).";

  const diskNum = readU16LE(zipBytes, eocd + 4);
  const cdDisk = readU16LE(zipBytes, eocd + 6);
  const cdCountDisk = readU16LE(zipBytes, eocd + 8);
  const cdCountTotal = readU16LE(zipBytes, eocd + 10);
  const cdSize = readU32LE(zipBytes, eocd + 12);
  const cdOffset = readU32LE(zipBytes, eocd + 16);

  if (diskNum !== 0 || cdDisk !== 0 || cdCountDisk !== cdCountTotal) {
    return "Unsupported multi-disk or mismatched ZIP Central Directory.";
  }
  if (cdCountTotal === 0xffff || cdSize === 0xffffffff || cdOffset === 0xffffffff) {
    return "Unsupported ZIP64 archive in workpaper bundle.";
  }
  if (cdCountTotal > MAX_VERIFY_ENTRIES) {
    return `Archive exceeds maximum entry count (${MAX_VERIFY_ENTRIES}).`;
  }
  if (cdOffset + cdSize > eocd) {
    return "ZIP Central Directory extends past EOCD.";
  }

  const seenExact = new Set<string>();
  const seenLower = new Set<string>();
  const td = new TextDecoder("utf-8", { fatal: true });
  let pos = cdOffset;
  const cdEnd = cdOffset + cdSize;
  let parsedCount = 0;

  while (pos < cdEnd) {
    if (pos + 46 > cdEnd || readU32LE(zipBytes, pos) !== 0x02014b50) {
      return "Corrupt ZIP Central Directory entry header.";
    }
    const flags = readU16LE(zipBytes, pos + 8);
    if ((flags & 0x1) !== 0) {
      return "Encrypted ZIP entries are not permitted in workpaper bundles.";
    }
    const nameLen = readU16LE(zipBytes, pos + 28);
    const extraLen = readU16LE(zipBytes, pos + 30);
    const commentLen = readU16LE(zipBytes, pos + 32);
    const lfhOffset = readU32LE(zipBytes, pos + 42);

    const nameStart = pos + 46;
    const nameEnd = nameStart + nameLen;
    if (nameEnd + extraLen + commentLen > cdEnd) {
      return "Truncated ZIP Central Directory entry.";
    }
    const cdNameBytes = zipBytes.subarray(nameStart, nameEnd);
    let cdName: string;
    try {
      cdName = td.decode(cdNameBytes);
    } catch {
      return "Invalid UTF-8 filename in ZIP Central Directory.";
    }
    if (!isSafeBundleEntryPath(cdName)) {
      return `Unsafe archive entry path '${cdName}'.`;
    }
    const low = cdName.toLowerCase();
    if (seenExact.has(cdName) || seenLower.has(low)) {
      return `Duplicate or case-colliding ZIP entry '${cdName}' detected (smuggling rejected).`;
    }
    seenExact.add(cdName);
    seenLower.add(low);

    // Cross-check Local File Header (LFH) signature & exact byte-for-byte filename match!
    if (lfhOffset + 30 > cdOffset || readU32LE(zipBytes, lfhOffset) !== 0x04034b50) {
      return `Invalid Local File Header signature for '${cdName}'.`;
    }
    const lfhFlags = readU16LE(zipBytes, lfhOffset + 6);
    if ((lfhFlags & 0x1) !== 0) {
      return `Encrypted Local File Header for '${cdName}'.`;
    }
    const lfhNameLen = readU16LE(zipBytes, lfhOffset + 26);
    if (lfhNameLen !== nameLen || lfhOffset + 30 + lfhNameLen > cdOffset) {
      return `Local File Header filename length mismatch for '${cdName}'.`;
    }
    const lfhNameBytes = zipBytes.subarray(lfhOffset + 30, lfhOffset + 30 + lfhNameLen);
    for (let k = 0; k < nameLen; k++) {
      if (lfhNameBytes[k] !== cdNameBytes[k]) {
        return `Local File Header / Central Directory filename mismatch for '${cdName}'.`;
      }
    }

    pos = nameEnd + extraLen + commentLen;
    parsedCount++;
  }

  if (parsedCount !== cdCountTotal) {
    return `ZIP Central Directory entry count mismatch (${parsedCount} vs ${cdCountTotal}).`;
  }
  return null;
}

/**
 * Crossfoot v1.8.0 — Cryptographically verify a Crossfoot Audit Workpaper `.zip` bundle!
 *
 * Hardened against RT8-01, RT8-04, RT8-05, RT8-06:
 *  - Strict ZIP Central Directory + Local File Header validation (blocks duplicate-entry smuggling & LFH/CD desync!)
 *  - Zip-bomb, entry-count, and per-entry JSON size caps (`MANIFEST.json` <= 1 MB, `06_Mapping_Recipe.json` <= 4 MB)
 *  - Strict `MANIFEST.json` (`crossfoot.bundle.v1`) schema validation (toolVersion, generatedAtIso, summary, roundingMode enum, safe filenames)
 *  - Enforces presence of ALL 6 canonical deliverables (`REQUIRED_BUNDLE_FILES`)
 *  - Exact byte-count & SHA-256 verification of EVERY deliverable + rejection of unmanifested extra files
 *  - Cross-check of `06_Mapping_Recipe.json` policy (strict UTF-8 fatal decode) against `MANIFEST.json` policy
 *  - Binary magic-header validation for `.xlsx` (`PK\x03\x04`) & `.pdf` (`%PDF-`)
 */
export async function verifyAuditWorkpaperBundleZip(
  zipBytes: Uint8Array,
): Promise<WorkpaperBundleVerificationResult> {
  const bundleSha256Hex = await sha256HexBytes(zipBytes);
  const errors: string[] = [];
  const warnings: string[] = [];
  const fileChecks: WorkpaperBundleFileCheck[] = [];

  if (!hasZipMagic(zipBytes)) {
    return {
      status: "INVALID",
      bundleSha256Hex,
      fileChecks,
      errors: ["File is not a valid ZIP archive (missing PK\\x03\\x04 header)."],
      warnings,
    };
  }
  if (zipBytes.byteLength > MAX_BUNDLE_INPUT_BYTES) {
    return {
      status: "INVALID",
      bundleSha256Hex,
      fileChecks,
      errors: ["ZIP archive exceeds 100 MB safety limit."],
      warnings,
    };
  }

  // RT8-01: Structural ZIP Central Directory + LFH anti-smuggling check BEFORE unzipSync!
  const structErr = validateZipStructureStrict(zipBytes);
  if (structErr) {
    return {
      status: "TAMPERED",
      bundleSha256Hex,
      fileChecks,
      errors: [structErr],
      warnings,
    };
  }

  let unzipped: Record<string, Uint8Array>;
  try {
    let declaredTotal = 0;
    let entryCount = 0;
    const seenExact = new Set<string>();
    const seenLower = new Set<string>();
    unzipped = unzipSync(zipBytes, {
      filter(file) {
        entryCount++;
        if (entryCount > MAX_VERIFY_ENTRIES) {
          throw new Error(`Archive exceeds maximum entry count (${MAX_VERIFY_ENTRIES}).`);
        }
        if (!isSafeBundleEntryPath(file.name)) {
          throw new Error(`Unsafe archive entry path '${file.name}'.`);
        }
        const low = file.name.toLowerCase();
        if (seenExact.has(file.name) || seenLower.has(low)) {
          throw new Error(`Duplicate archive entry '${file.name}'.`);
        }
        seenExact.add(file.name);
        seenLower.add(low);
        if (file.name === "MANIFEST.json" && file.originalSize > MAX_MANIFEST_BYTES) {
          throw new Error("MANIFEST.json exceeds 1 MB safety limit.");
        }
        if (file.name === "06_Mapping_Recipe.json" && file.originalSize > MAX_RECIPE_BYTES) {
          throw new Error("06_Mapping_Recipe.json exceeds 4 MB safety limit.");
        }
        if (file.originalSize > MAX_VERIFY_UNZIP_BYTES) {
          throw new Error(`Archive entry '${file.name}' exceeds decompressed size cap.`);
        }
        declaredTotal += file.originalSize;
        if (declaredTotal > MAX_VERIFY_UNZIP_BYTES) {
          throw new Error("Archive exceeds 120 MB total decompressed size cap.");
        }
        return true;
      },
    });
  } catch (err) {
    return {
      status: "INVALID",
      bundleSha256Hex,
      fileChecks,
      errors: [`Failed to unpack ZIP archive safely: ${err instanceof Error ? err.message : String(err)}`],
      warnings,
    };
  }

  // Post-decompression actual byte cap check (guards against forged ZIP header originalSize!)
  let actualTotal = 0;
  for (const data of Object.values(unzipped)) {
    actualTotal += data.byteLength;
    if (actualTotal > MAX_VERIFY_UNZIP_BYTES) {
      return {
        status: "INVALID",
        bundleSha256Hex,
        fileChecks,
        errors: ["Archive decompressed payload exceeds 120 MB safety limit."],
        warnings,
      };
    }
  }

  const manifestRaw = unzipped["MANIFEST.json"];
  if (!manifestRaw) {
    return {
      status: "INVALID",
      bundleSha256Hex,
      fileChecks,
      errors: ["Missing required MANIFEST.json in archive."],
      warnings,
    };
  }
  if (manifestRaw.byteLength > MAX_MANIFEST_BYTES) {
    return {
      status: "INVALID",
      bundleSha256Hex,
      fileChecks,
      errors: ["MANIFEST.json exceeds 1 MB safety limit."],
      warnings,
    };
  }

  const isNonNegSafeInt = (v: unknown): v is number =>
    typeof v === "number" && Number.isSafeInteger(v) && v >= 0;

  let manifest: WorkpaperBundleManifest;
  try {
    const parsed = JSON.parse(new TextDecoder("utf-8", { fatal: true }).decode(manifestRaw)) as unknown;
    if (!parsed || typeof parsed !== "object" || Array.isArray(parsed)) {
      throw new Error("Manifest root must be a plain object.");
    }
    const m = parsed as Partial<WorkpaperBundleManifest>;
    if (m.schemaVersion !== "crossfoot.bundle.v1") {
      throw new Error(`Unsupported manifest schemaVersion '${String(m.schemaVersion)}'.`);
    }
    // RT8-05: Validate toolVersion, generatedAtIso, safe filenames, roundingMode enum, canonical materialityMicro & full summary!
    if (typeof m.toolVersion !== "string" || m.toolVersion.length === 0 || m.toolVersion.length > 32 || CONTROL_CHAR_RE.test(m.toolVersion)) {
      throw new Error("Invalid toolVersion in MANIFEST.json.");
    }
    if (typeof m.generatedAtIso !== "string" || m.generatedAtIso.length === 0 || m.generatedAtIso.length > 64 || !Number.isFinite(Date.parse(m.generatedAtIso))) {
      throw new Error("Invalid generatedAtIso in MANIFEST.json.");
    }
    if (
      !m.sourceDocuments ||
      typeof m.sourceDocuments.pdfFileName !== "string" ||
      m.sourceDocuments.pdfFileName.length === 0 ||
      m.sourceDocuments.pdfFileName.length > 260 ||
      CONTROL_CHAR_RE.test(m.sourceDocuments.pdfFileName) ||
      typeof m.sourceDocuments.xlsxFileName !== "string" ||
      m.sourceDocuments.xlsxFileName.length === 0 ||
      m.sourceDocuments.xlsxFileName.length > 260 ||
      CONTROL_CHAR_RE.test(m.sourceDocuments.xlsxFileName) ||
      !SHA256_RE.test(m.sourceDocuments.pdfSha256Hex ?? "") ||
      !SHA256_RE.test(m.sourceDocuments.xlsxSha256Hex ?? "")
    ) {
      throw new Error("Invalid sourceDocuments metadata or SHA-256 hashes in MANIFEST.json.");
    }
    if (
      !m.policy ||
      typeof m.policy.roundingMode !== "string" ||
      !VALID_BUNDLE_ROUNDING_MODES.has(m.policy.roundingMode) ||
      typeof m.policy.materialityMicro !== "string" ||
      !CANONICAL_UINT_RE.test(m.policy.materialityMicro) ||
      typeof m.policy.materialityBps !== "number" ||
      !Number.isInteger(m.policy.materialityBps) ||
      m.policy.materialityBps < 0 ||
      m.policy.materialityBps > 10_000
    ) {
      throw new Error("Invalid policy metadata in MANIFEST.json.");
    }
    if (
      !m.summary ||
      !isNonNegSafeInt(m.summary.totalChecks) ||
      !isNonNegSafeInt(m.summary.redBreaks) ||
      !isNonNegSafeInt(m.summary.amberReviews) ||
      !isNonNegSafeInt(m.summary.greenVerified) ||
      !isNonNegSafeInt(m.summary.xlsxStructuralIssues) ||
      !isNonNegSafeInt(m.summary.footingBreaks) ||
      !isNonNegSafeInt(m.summary.signOffCount) ||
      typeof m.summary.totalMaterialVarianceMicro !== "string" ||
      !CANONICAL_UINT_RE.test(m.summary.totalMaterialVarianceMicro)
    ) {
      throw new Error("Invalid or missing summary metadata in MANIFEST.json.");
    }
    if (!Array.isArray(m.files) || m.files.length === 0) {
      throw new Error("MANIFEST.json files list must be a non-empty array.");
    }
    manifest = m as WorkpaperBundleManifest;
  } catch (err) {
    return {
      status: "INVALID",
      bundleSha256Hex,
      fileChecks,
      errors: [`Malformed MANIFEST.json: ${err instanceof Error ? err.message : String(err)}`],
      warnings,
    };
  }

  const seenManifestPaths = new Set<string>();
  const seenManifestLower = new Set<string>();
  let tampered = false;

  for (const rec of manifest.files) {
    if (
      !rec ||
      typeof rec.path !== "string" ||
      !isSafeBundleEntryPath(rec.path) ||
      rec.path === "MANIFEST.json" ||
      typeof rec.bytes !== "number" ||
      !Number.isInteger(rec.bytes) ||
      rec.bytes < 0 ||
      typeof rec.sha256Hex !== "string" ||
      !SHA256_RE.test(rec.sha256Hex)
    ) {
      tampered = true;
      errors.push(`Invalid file entry in MANIFEST.json: '${String(rec?.path)}'.`);
      continue;
    }
    const lowPath = rec.path.toLowerCase();
    if (seenManifestPaths.has(rec.path) || seenManifestLower.has(lowPath)) {
      tampered = true;
      errors.push(`Duplicate or case-colliding path '${rec.path}' listed in MANIFEST.json.`);
      continue;
    }
    seenManifestPaths.add(rec.path);
    seenManifestLower.add(lowPath);

    const data = unzipped[rec.path];
    if (!data) {
      tampered = true;
      fileChecks.push({
        path: rec.path,
        status: "MISSING",
        expectedBytes: rec.bytes,
        expectedSha256Hex: rec.sha256Hex,
      });
      errors.push(`Missing manifested deliverable '${rec.path}'.`);
      continue;
    }

    const actualSha = await sha256HexBytes(data);
    if (actualSha !== rec.sha256Hex) {
      tampered = true;
      fileChecks.push({
        path: rec.path,
        status: "HASH_MISMATCH",
        expectedBytes: rec.bytes,
        actualBytes: data.byteLength,
        expectedSha256Hex: rec.sha256Hex,
        actualSha256Hex: actualSha,
      });
      errors.push(
        `SHA-256 mismatch on '${rec.path}' (expected ${rec.sha256Hex.slice(0, 12)}…, got ${actualSha.slice(0, 12)}…).`,
      );
      continue;
    }
    if (data.byteLength !== rec.bytes) {
      tampered = true;
      fileChecks.push({
        path: rec.path,
        status: "SIZE_MISMATCH",
        expectedBytes: rec.bytes,
        actualBytes: data.byteLength,
        expectedSha256Hex: rec.sha256Hex,
        actualSha256Hex: actualSha,
      });
      errors.push(`Byte-length mismatch on '${rec.path}' (expected ${rec.bytes}, got ${data.byteLength}).`);
      continue;
    }

    fileChecks.push({
      path: rec.path,
      status: "VERIFIED",
      expectedBytes: rec.bytes,
      actualBytes: data.byteLength,
      expectedSha256Hex: rec.sha256Hex,
      actualSha256Hex: actualSha,
    });
  }

  // RT8-04: Enforce ALL 6 canonical required deliverables are present & manifested!
  for (const reqPath of REQUIRED_BUNDLE_FILES) {
    if (!seenManifestPaths.has(reqPath)) {
      tampered = true;
      fileChecks.push({ path: reqPath, status: "MISSING" });
      errors.push(`Required canonical workpaper deliverable '${reqPath}' is missing from MANIFEST.json.`);
    }
  }

  // Flag ANY extra/unmanifested files inside the archive!
  for (const [entryPath, data] of Object.entries(unzipped)) {
    if (entryPath === "MANIFEST.json" || seenManifestPaths.has(entryPath)) continue;
    tampered = true;
    const actualSha = await sha256HexBytes(data);
    fileChecks.push({
      path: entryPath,
      status: "UNMANIFESTED",
      actualBytes: data.byteLength,
      actualSha256Hex: actualSha,
    });
    errors.push(`Unmanifested extra file '${entryPath}' found inside archive.`);
  }

  // Binary signature checks on known deliverables
  const xlsxEntry = unzipped["02_Audited_Model.xlsx"];
  if (xlsxEntry && !hasZipMagic(xlsxEntry)) {
    tampered = true;
    errors.push("Deliverable '02_Audited_Model.xlsx' does not have a valid OOXML PK header.");
  }
  const pdfEntry = unzipped["03_Tickmarked_PDF_With_Partner_Memo.pdf"];
  if (pdfEntry && !hasPdfMagic(pdfEntry)) {
    tampered = true;
    errors.push("Deliverable '03_Tickmarked_PDF_With_Partner_Memo.pdf' does not have a valid %PDF- header.");
  }

  // Cross-check embedded Mapping Recipe policy against MANIFEST.json policy (RT8-05/RT8-06: size cap + fatal UTF-8!)
  const recipeEntry = unzipped["06_Mapping_Recipe.json"];
  if (recipeEntry) {
    if (recipeEntry.byteLength > MAX_RECIPE_BYTES) {
      tampered = true;
      errors.push("Deliverable '06_Mapping_Recipe.json' exceeds 4 MB safety limit.");
    } else {
      let recipeStr: string | null = null;
      try {
        recipeStr = new TextDecoder("utf-8", { fatal: true }).decode(recipeEntry);
      } catch {
        tampered = true;
        errors.push("Deliverable '06_Mapping_Recipe.json' contains invalid UTF-8 bytes.");
      }
      if (recipeStr !== null) {
        const parsedRecipe = parseMappingRecipeJson(recipeStr);
        if (!parsedRecipe) {
          tampered = true;
          errors.push("Deliverable '06_Mapping_Recipe.json' failed schema validation.");
        } else if (
          parsedRecipe.roundingMode !== manifest.policy.roundingMode ||
          parsedRecipe.materialityMicro.toString() !== manifest.policy.materialityMicro ||
          (parsedRecipe.materialityBps ?? 0) !== manifest.policy.materialityBps
        ) {
          tampered = true;
          errors.push("Policy mismatch between MANIFEST.json and 06_Mapping_Recipe.json.");
        }
      }
    }
  }

  return {
    status: tampered ? "TAMPERED" : "VERIFIED",
    bundleSha256Hex,
    manifest,
    fileChecks,
    errors,
    warnings,
  };
}
