/**
 * Crossfoot v1.8.0 Test Suite — Cryptographic Workpaper `.zip` Bundle Verifier,
 * 84 Institutional Financial Excel Functions (incl. YEARFRAC 5 bases, DB, ISPMT, FVSCHEDULE, PDURATION, RRI, DAYS, AVEDEV, DEVSQ, SKEW, KURT, PERCENTRANK.INC),
 * 3-Hop Interactive Formula Dependency Precedent Tree & Multi-Pair Batch Audit CLI (`crossfoot verify` + `crossfoot batch`).
 */

import { describe, expect, test } from "bun:test";
import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { unzipSync, zipSync } from "fflate";
import * as pdfjsLib from "pdfjs-dist/legacy/build/pdf.mjs";
import {
  buildAuditWorkpaperBundleZip,
  runCrossfootAudit,
  verifyAuditWorkpaperBundleZip,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  buildFormulaPrecedentTree,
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

describe("Crossfoot v1.8.0 — Bundle Verifier, 3-Hop Precedent Tree, 84 Excel Fns & Batch CLI", () => {
  test("verifyAuditWorkpaperBundleZip returns VERIFIED on genuine bundles and detects tampering, missing files, rogue extras & invalid archives", async () => {
    const pack = await generateSamplePackBinary("meridian-board-pack");
    const pdf = await extractPdfFinancials(pack.pdfBytes, pdfjs, { fileName: pack.pdfFileName });
    const xlsx = await parseXlsxBytes(pack.xlsxBytes, pack.xlsxFileName);
    const rep = runCrossfootAudit(pdf, xlsx);
    const auditedXlsxBytes = exportSurgicalAuditedXlsx(pack.xlsxBytes, rep);
    const tickmarkedPdfBytes = await exportTickmarkedPdf(pack.pdfBytes, rep);

    const bundle = await buildAuditWorkpaperBundleZip({
      report: rep,
      auditedXlsxBytes,
      tickmarkedPdfBytes,
    });

    // 1. Genuine bundle -> VERIFIED
    const ok = await verifyAuditWorkpaperBundleZip(bundle.zipBytes);
    expect(ok.status).toBe("VERIFIED");
    expect(ok.errors).toEqual([]);
    expect(ok.fileChecks.length).toBe(6);
    expect(ok.fileChecks.every((f) => f.status === "VERIFIED")).toBe(true);

    // 2. Single-byte tamper on Memo -> TAMPERED (HASH_MISMATCH)
    const entries1 = unzipSync(bundle.zipBytes);
    const memoCopy = new Uint8Array(entries1["01_Executive_Exception_Memo.md"]!);
    memoCopy[0] = memoCopy[0]! ^ 0x01;
    entries1["01_Executive_Exception_Memo.md"] = memoCopy;
    const tamperedHash = await verifyAuditWorkpaperBundleZip(zipSync(entries1));
    expect(tamperedHash.status).toBe("TAMPERED");
    expect(tamperedHash.fileChecks.find((f) => f.path === "01_Executive_Exception_Memo.md")?.status).toBe(
      "HASH_MISMATCH",
    );

    // 3. Missing deliverable -> TAMPERED (MISSING)
    const entries2 = unzipSync(bundle.zipBytes);
    delete entries2["05_SOX_SignOff_Ledger.csv"];
    const tamperedMissing = await verifyAuditWorkpaperBundleZip(zipSync(entries2));
    expect(tamperedMissing.status).toBe("TAMPERED");
    expect(tamperedMissing.fileChecks.find((f) => f.path === "05_SOX_SignOff_Ledger.csv")?.status).toBe("MISSING");

    // 4. Extra rogue file injected -> TAMPERED (UNMANIFESTED)
    const entries3 = unzipSync(bundle.zipBytes);
    entries3["ROGUE_BACKDOOR.txt"] = new TextEncoder().encode("surprise");
    const tamperedExtra = await verifyAuditWorkpaperBundleZip(zipSync(entries3));
    expect(tamperedExtra.status).toBe("TAMPERED");
    expect(tamperedExtra.fileChecks.find((f) => f.path === "ROGUE_BACKDOOR.txt")?.status).toBe("UNMANIFESTED");

    // 5. Non-ZIP input -> INVALID
    const invalid = await verifyAuditWorkpaperBundleZip(new Uint8Array([1, 2, 3, 4, 5]));
    expect(invalid.status).toBe("INVALID");
  });

  test("buildFormulaPrecedentTree traces 3-hop cross-sheet formulas, surfaces AST risks & guards cycles", async () => {
    const wbBytes = buildCleanXlsxBytes([
      {
        name: "Inputs",
        rows: [
          ["Metric", "Value"],
          ["BaseRev", 1000],
          ["Growth", 250],
        ],
      },
      {
        name: "Calc",
        rows: [
          ["Line", "Amount"],
          ["AdjRev", { formula: "=Inputs!B2+Inputs!B3+50000" }], // MAGIC_CONSTANT_IN_FORMULA!
        ],
      },
      {
        name: "Summary",
        rows: [
          ["KPI", "Total"],
          ["BoardRev", { formula: "=Calc!B2*2" }],
          ["CycleA", { formula: "=B4+1" }],
          ["CycleB", { formula: "=B3+1" }],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(wbBytes, "tree.xlsx");

    const tree = buildFormulaPrecedentTree(wb, "Summary", "B2", { maxDepth: 3 });
    expect(tree).not.toBeNull();
    expect(tree!.children.length).toBe(1);
    const hop1 = tree!.children[0]!;
    expect(hop1.sheet).toBe("Calc");
    expect(hop1.address).toBe("B2");
    expect(hop1.riskKinds).toContain("MAGIC_CONSTANT_IN_FORMULA");
    expect(hop1.children.map((c) => `${c.sheet}!${c.address}`)).toEqual(["Inputs!B2", "Inputs!B3"]);

    const cycleTree = buildFormulaPrecedentTree(wb, "Summary", "B3", { maxDepth: 4 });
    expect(cycleTree!.children[0]!.address).toBe("B4");
    expect(cycleTree!.children[0]!.children[0]!.isCycle).toBe(true);
  });

  test("YEARFRAC all 5 ISDA/Excel day-count bases & ECMA-376 _xlfn. prefixes for PDURATION/RRI/DAYS/PERCENTRANK.INC", async () => {
    expect(prefixOoxmlFutureFunctions("PDURATION(0.05,100,200)")).toBe("_xlfn.PDURATION(0.05,100,200)");
    expect(prefixOoxmlFutureFunctions("RRI(5,100,200)")).toBe("_xlfn.RRI(5,100,200)");
    expect(prefixOoxmlFutureFunctions("DAYS(B2,A2)")).toBe("_xlfn.DAYS(B2,A2)");
    expect(prefixOoxmlFutureFunctions("PERCENTRANK.INC(A1:A5,3)")).toBe("_xlfn.PERCENTRANK.INC(A1:A5,3)");

    // 45658 = 2025-01-01, 45839 = 2025-07-01 (181 actual days; 180 30/360 days)
    const wbBytes = buildCleanXlsxBytes([
      {
        name: "Dates",
        rows: [
          ["Basis", "Result"],
          ["US_30_360", { formula: "=YEARFRAC(45658,45839,0)" }],
          ["ACT_ACT", { formula: "=YEARFRAC(45658,45839,1)" }],
          ["ACT_360", { formula: "=YEARFRAC(45658,45839,2)" }],
          ["ACT_365", { formula: "=YEARFRAC(45658,45839,3)" }],
          ["EU_30_360", { formula: "=YEARFRAC(45658,45839,4)" }],
          ["LEAP_ACT_ACT", { formula: "=YEARFRAC(45292,45658,1)" }], // 2024-01-01 to 2025-01-01 (366 days in leap year!)
        ],
      },
    ]);
    const wb = await parseXlsxBytes(wbBytes, "dates.xlsx");
    const s = wb.sheets[0]!;
    expect(Number(s.cells.get("B2")?.evaluatedValue)).toBeCloseTo(0.5, 8);
    expect(Number(s.cells.get("B3")?.evaluatedValue)).toBeCloseTo(181 / 365, 8);
    expect(Number(s.cells.get("B4")?.evaluatedValue)).toBeCloseTo(181 / 360, 8);
    expect(Number(s.cells.get("B5")?.evaluatedValue)).toBeCloseTo(181 / 365, 8);
    expect(Number(s.cells.get("B6")?.evaluatedValue)).toBeCloseTo(0.5, 8);
    expect(Number(s.cells.get("B7")?.evaluatedValue)).toBeCloseTo(1.0, 8);
  });

  test("CLI `crossfoot verify` & `crossfoot batch --out-dir` end-to-end", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v18-cli-"));
    try {
      const pack1 = await generateSamplePackBinary("meridian-board-pack");
      const pack2 = await generateSamplePackBinary("apex-10q-filing");
      writeFileSync(join(dir, "p1.pdf"), pack1.pdfBytes);
      writeFileSync(join(dir, "x1.xlsx"), pack1.xlsxBytes);
      writeFileSync(join(dir, "p2.pdf"), pack2.pdfBytes);
      writeFileSync(join(dir, "x2.xlsx"), pack2.xlsxBytes);

      const manifestPath = join(dir, "batch.json");
      const outDir = join(dir, "bundles");
      writeFileSync(
        manifestPath,
        JSON.stringify({
          clientName: "Portfolio Co",
          engagementPeriod: "Q4 2025",
          pairs: [
            { name: "Meridian Board", pdf: "p1.pdf", xlsx: "x1.xlsx" },
            { name: "Apex 10-Q", pdf: "p2.pdf", xlsx: "x2.xlsx" },
          ],
        }),
      );

      const origLog = console.log;
      const origErr = console.error;
      const outLines: string[] = [];
      console.log = (...a: unknown[]) => outLines.push(a.map(String).join(" "));
      console.error = () => {};
      let batchCode = 0;
      try {
        batchCode = await runCli(["batch", manifestPath, "--out-dir", outDir, "--json", "--fail-on-red"]);
      } finally {
        console.log = origLog;
        console.error = origErr;
      }
      expect(batchCode).toBe(2); // Sample packs have seeded RED breaks!
      const parsedOut = JSON.parse(outLines.join("\n"));
      expect(parsedOut.pairCount).toBe(2);
      expect(parsedOut.totalRedBreaks).toBeGreaterThan(0);
      expect(existsSync(parsedOut.results[0].bundlePath)).toBe(true);
      expect(existsSync(parsedOut.results[1].bundlePath)).toBe(true);

      // Now run `crossfoot verify` on the first generated bundle -> exit 0!
      console.log = () => {};
      console.error = () => {};
      let verifyOkCode = -1;
      try {
        verifyOkCode = await runCli(["verify", parsedOut.results[0].bundlePath]);
      } finally {
        console.log = origLog;
        console.error = origErr;
      }
      expect(verifyOkCode).toBe(0);

      // Tamper the bundle and run `crossfoot verify` -> exit 2 (TAMPERED)!
      const entries = unzipSync(new Uint8Array(readFileSync(parsedOut.results[0].bundlePath)));
      entries["01_Executive_Exception_Memo.md"] = new TextEncoder().encode("TAMPERED MEMO");
      const tamperedPath = join(dir, "tampered.zip");
      writeFileSync(tamperedPath, zipSync(entries));
      console.log = () => {};
      console.error = () => {};
      let verifyTamperedCode = -1;
      try {
        verifyTamperedCode = await runCli(["verify", tamperedPath]);
      } finally {
        console.log = origLog;
        console.error = origErr;
      }
      expect(verifyTamperedCode).toBe(2);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
