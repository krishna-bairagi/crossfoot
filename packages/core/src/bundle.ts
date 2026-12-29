/**
 * Crossfoot v1.7.0 — Complete Tamper-Evident Audit Workpaper Package (`.zip`).
 *
 * Hardened against RT7-04 & RT7-05:
 *  - RT7-04: Reconciles `06_Mapping_Recipe.json` policy fields (`roundingMode`, `materialityMicro`, `materialityBps`)
 *            strictly to `report` so `MANIFEST.json` and `06_Mapping_Recipe.json` NEVER contradict each other!
 *  - RT7-05: Validates binary signatures (`PK\x03\x04` for `.xlsx`, `%PDF-` for `.pdf`), enforces 100 MB combined
 *            cap, and produces 100% byte-deterministic `.zip` archives using `report.generatedAtIso` as fixed `mtime`!
 */

import { zipSync } from "fflate";
import {
  buildExecutiveMemoMarkdown,
  buildOfflineReviewerHtml,
  buildSignOffLedgerCsv,
  exportMappingRecipeJson,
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
