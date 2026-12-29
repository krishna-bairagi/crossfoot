/**
 * Crossfoot v1.7.0 Test Suite — Complete Audit Workpaper `.zip` Bundle (with SHA-256 MANIFEST.json),
 * Circular Reference / Volatile Function / Embedded Magic Plug AST Detectors, 72 Financial Excel Functions & CLI `--out-bundle`.
 */

import { describe, expect, test } from "bun:test";
import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { unzipSync } from "fflate";
import * as pdfjsLib from "pdfjs-dist/legacy/build/pdf.mjs";
import {
  buildAuditWorkpaperBundleZip,
  runCrossfootAudit,
  sha256HexBytes,
  type WorkpaperBundleManifest,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  exportSurgicalAuditedXlsx,
  parseXlsxBytes,
  prefixOoxmlFutureFunctions,
} from "../../packages/xlsx/src/index.ts";
import {
  exportTickmarkedPdf,
  extractPdfFinancials,
  generateSamplePackBinary,
  type PdfJsModuleLike,
} from "../../packages/pdf/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

const pdfjs = pdfjsLib as unknown as PdfJsModuleLike;

describe("Crossfoot v1.7.0 — Workpaper ZIP Bundle, AST Risks (Circular/Volatile/Plugs) & 72 Excel Functions", () => {
  test("buildAuditWorkpaperBundleZip packages all 6 deliverables + cryptographically verified SHA-256 MANIFEST.json", async () => {
    const pack = await generateSamplePackBinary("meridian-board-pack");
    const pdf = await extractPdfFinancials(pack.pdfBytes, pdfjs, { fileName: pack.pdfFileName });
    const xlsx = await parseXlsxBytes(pack.xlsxBytes, pack.xlsxFileName);
    const rep = runCrossfootAudit(pdf, xlsx, {
      engagement: { clientName: "Meridian Cloud", engagementPeriod: "Q4 2025", preparedBy: "KB" },
    });
    const auditedXlsxBytes = exportSurgicalAuditedXlsx(pack.xlsxBytes, rep);
    const tickmarkedPdfBytes = await exportTickmarkedPdf(pack.pdfBytes, rep);

    const bundle = await buildAuditWorkpaperBundleZip({
      report: rep,
      auditedXlsxBytes,
      tickmarkedPdfBytes,
    });
    expect(bundle.zipBytes.byteLength).toBeGreaterThan(2000);
    expect(bundle.manifest.files.length).toBe(6);

    const entries = unzipSync(bundle.zipBytes);
    expect(entries["MANIFEST.json"]).toBeDefined();
    const manifest = JSON.parse(new TextDecoder().decode(entries["MANIFEST.json"]!)) as WorkpaperBundleManifest;
    expect(manifest.schemaVersion).toBe("crossfoot.bundle.v1");
    expect(manifest.sourceDocuments.pdfSha256Hex).toBe(rep.pdfSha256Hex);

    // Independently verify SHA-256 of EVERY single file inside the .zip archive!
    for (const f of manifest.files) {
      const raw = entries[f.path]!;
      expect(raw).toBeDefined();
      expect(raw.byteLength).toBe(f.bytes);
      expect(await sha256HexBytes(raw)).toBe(f.sha256Hex);
    }
  });

  test("Excel AST detects CIRCULAR_REFERENCE (RED), VOLATILE_FUNCTION (AMBER), and MAGIC_CONSTANT_IN_FORMULA (AMBER) without false positives", async () => {
    const wbBytes = buildCleanXlsxBytes([
      {
        name: "Risks",
        rows: [
          ["Check", "Formula"],
          ["CycleA", { formula: "=B3+1" }],
          ["CycleB", { formula: "=B2+1" }],
          ["VolatileNow", { formula: "=TODAY()+30" }],
          ["MagicPlug", { formula: "=SUM(B6:B7)+450000" }],
          ["CleanA", 100000],
          ["CleanB", 200000],
          ["BenignScale", { formula: "=B6/1000+B7/1000" }],
          ["BenignMonths", { formula: "=B6/12" }],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(wbBytes, "risks.xlsx");
    const circ = wb.structuralFindings.filter((f) => f.kind === "CIRCULAR_REFERENCE");
    const vol = wb.structuralFindings.filter((f) => f.kind === "VOLATILE_FUNCTION");
    const plugs = wb.structuralFindings.filter((f) => f.kind === "MAGIC_CONSTANT_IN_FORMULA");

    expect(circ.length).toBeGreaterThanOrEqual(1);
    expect(circ[0]!.severity).toBe("RED");
    expect(circ[0]!.detail).toContain("->");
    expect(vol.length).toBe(1);
    expect(vol[0]!.severity).toBe("AMBER");
    expect(vol[0]!.detail).toContain("TODAY");
    expect(plugs.length).toBe(1);
    expect(plugs[0]!.address).toBe("B5");
    expect(plugs[0]!.detail).toContain("450000");
  });

  test("ECMA-376 _xlfn. prefixes for STDEV.P/VAR.P + Headless CLI `crossfoot audit --out-bundle`", async () => {
    expect(prefixOoxmlFutureFunctions("STDEV.P(A1:A5)")).toBe("_xlfn.STDEV.P(A1:A5)");
    expect(prefixOoxmlFutureFunctions("VAR.P(A1:A5)")).toBe("_xlfn.VAR.P(A1:A5)");
    expect(prefixOoxmlFutureFunctions("MAXIFS(C2:C5,A2:A5,\"Eng\")")).toBe("_xlfn.MAXIFS(C2:C5,A2:A5,\"Eng\")");

    const dir = mkdtempSync(join(tmpdir(), "cf-cli-bundle-"));
    try {
      const pack = await generateSamplePackBinary("meridian-board-pack");
      const pdfPath = join(dir, "deck.pdf");
      const xlsxPath = join(dir, "model.xlsx");
      const outZip = join(dir, "workpaper_bundle.zip");
      writeFileSync(pdfPath, pack.pdfBytes);
      writeFileSync(xlsxPath, pack.xlsxBytes);

      const origLog = console.log;
      console.log = () => {};
      let code = 0;
      try {
        code = await runCli(["audit", pdfPath, xlsxPath, "--out-bundle", outZip]);
      } finally {
        console.log = origLog;
      }
      expect(code).toBe(0);
      expect(existsSync(outZip)).toBe(true);
      const unzipped = unzipSync(new Uint8Array(readFileSync(outZip)));
      expect(Object.keys(unzipped).sort()).toEqual([
        "01_Executive_Exception_Memo.md",
        "02_Audited_Model.xlsx",
        "03_Tickmarked_PDF_With_Partner_Memo.pdf",
        "04_Offline_Reviewer_Workpaper.html",
        "05_SOX_SignOff_Ledger.csv",
        "06_Mapping_Recipe.json",
        "MANIFEST.json",
      ]);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
