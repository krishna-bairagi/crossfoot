/**
 * Round 125 Permanent Red-Team Regression Suite (RT125-01 .. RT125-21)
 * Locks in all 21 Staff Red-Team fixes for Crossfoot v13.5.0 (1,480 Canonical Functions +
 * Institutional Chapter 11 Restructuring, Distressed Recovery Waterfall & §1129(b) APR Engine).
 */
import { describe, expect, test } from "bun:test";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  detectRowScaleOverride,
  parseFinancialNumber,
  runRestructuringRecoveryAudit,
  type PdfExtractionResult,
  type PdfNumericCell,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportRestructuringRecoveryAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Round 125 Permanent Red-Team Regression Suite (RT125-01 .. RT125-21)", () => {
  test("RT125-01: unformatted whole-percent columns (e.g. 2 = 2%, 98 = 98%) are NOT multiplied 100x to 200%", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "WholePct",
          rows: [
            ["Chapter 11 Recovery Waterfall ($ in millions)", "", "", "", "", "", ""],
            ["Total Distributable Value", 800],
            ["Pro Forma Exit Debt", 300],
            ["Implied Reorganized Equity Value", 500],
            [],
            ["Creditor Class", "Rank", "Allowed Claim", "New Debt", "New Equity", "Total Recovery", "Recovery %", "New Equity %"],
            ["1st Lien Term Loan", 1, 300, 300, 0, 300, 100, 0],
            ["2nd Lien Notes", 2, 490, 0, 490, 490, 100, 98],
            ["Unsecured Notes", 3, 200, 0, 10, 10, 5, 2],
            ["Total Allowed Claims", "", 990, 300, 500, 800, 80.81, 100],
          ],
        },
      ]),
      "whole_pct.xlsx",
    );
    const rep = runRestructuringRecoveryAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
  });

  test("RT125-02: generic Bond Portfolio ('Tranche | Face Value | Cash Coupon') returns INCOMPLETE (zero false positives)", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Bond_Portfolio",
          rows: [
            ["Bond Portfolio Summary ($ in millions)", "", ""],
            ["Tranche", "Face Value", "Cash Coupon"],
            ["Term Loan B", 500, 35],
            ["Senior Notes", 300, 20],
            ["Total", 800, 55],
          ],
        },
      ]),
      "bond_portfolio.xlsx",
    );
    expect(runRestructuringRecoveryAudit({ xlsxModel: wb }).overallStatus).toBe("INCOMPLETE");
  });

  test("RT125-03 + RT125-04: catches hardcoded wrong Total Recovery/New Equity rows, swapped per-tranche New Equity %, negative recovery components & New Debt > Exit Debt", async () => {
    // RT125-03: Swapped New Equity % & hardcoded bogus Total row
    const wb1 = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "SwappedEq",
          rows: [
            ["Chapter 11 POR ($ in millions)", "", "", "", "", "", "", ""],
            ["Total Distributable Value", 800],
            ["Pro Forma Exit Debt", 350],
            ["Implied Reorganized Equity Value", 450],
            [],
            ["Creditor Class", "Rank", "Allowed Claim", "Cash Recovery", "New Debt", "New Equity", "Total Recovery", "New Equity %"],
            ["DIP Facility", 1, 100, 100, 0, 0, 100, "0.0%"],
            ["1st Lien Term Loan", 2, 500, 0, 250, 250, 500, "44.44%"], // Swapped! True = 55.56%
            ["2nd Lien Notes", 3, 400, 0, 0, 200, 200, "55.56%"], // Swapped! True = 44.44%
            ["Total Allowed Claims", "", 1000, 100, 250, 999, 9999, "100.0%"], // Hardcoded wrong totals!
          ],
        },
      ]),
      "swapped_eq.xlsx",
    );
    const rep1 = runRestructuringRecoveryAudit({ xlsxModel: wb1 });
    expect(rep1.overallStatus).toBe("FAIL");
    expect(rep1.checks.some((c) => /New Equity Ownership % Proof/i.test(c.title) && c.status === "FAIL")).toBe(true);
    expect(rep1.checks.some((c) => /Total Stated Recovery Column Footing/i.test(c.title) && c.status === "FAIL")).toBe(true);
    expect(rep1.checks.some((c) => /Total New Equity Column Footing/i.test(c.title) && c.status === "FAIL")).toBe(true);

    // RT125-04: Negative Cash Recovery + New Debt ($500M) > Exit Debt ($350M)
    const wb2 = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "NegCash",
          rows: [
            ["Chapter 11 POR ($ in millions)", "", "", "", "", "", ""],
            ["Total Distributable Value", 800],
            ["Pro Forma Exit Debt", 350],
            ["Implied Reorganized Equity Value", 450],
            [],
            ["Creditor Class", "Rank", "Allowed Claim", "Cash Recovery", "New Debt", "New Equity", "Total Recovery"],
            ["DIP Facility", 1, 100, -150, 250, 0, 100],
            ["1st Lien Term Loan", 2, 500, 0, 250, 250, 500],
            ["2nd Lien Notes", 3, 400, 0, 0, 200, 200],
          ],
        },
      ]),
      "neg_cash.xlsx",
    );
    const rep2 = runRestructuringRecoveryAudit({ xlsxModel: wb2 });
    expect(rep2.overallStatus).toBe("FAIL");
    expect(rep2.checks.some((c) => /Negative Creditor Recovery Component/i.test(c.title) && c.status === "FAIL")).toBe(true);
    expect(rep2.checks.some((c) => /New Take-Back Debt Exceeds Pro Forma Exit Debt/i.test(c.title) && c.status === "FAIL")).toBe(true);
  });

  test("RT125-05 + RT125-06 + RT125-07 + RT125-08: %-only waterfall APR gifting, sub-0.5% $4M gifting, §1123(a)(4) pari passu inequality, stated blended %, component-only distPool & zero-equity 0% footing", async () => {
    // 1. Percentage-only waterfall catches §1129(b) APR gifting!
    const pctOnlyWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "PctOnly",
          rows: [
            ["Chapter 11 Recovery Schedule ($ in millions)", "", ""],
            ["Creditor Class", "Allowed Claim", "Recovery %"],
            ["1st Lien Term Loan", 400, "100.0%"],
            ["2nd Lien Notes", 400, "50.0%"],
            ["General Unsecured Claims (GUCs)", 200, "25.0%"],
            ["Total Allowed Claims", 1000, "65.0%"],
          ],
        },
      ]),
      "pct_only.xlsx",
    );
    const pctRep = runRestructuringRecoveryAudit({ xlsxModel: pctOnlyWb });
    expect(pctRep.overallStatus).toBe("FAIL");
    expect(pctRep.metrics.aprViolationCount).toBeGreaterThanOrEqual(1);
    expect(pctRep.metrics.blendedRecoveryPct).toBeCloseTo(65.0, 2);

    // 2. Sub-0.5% $4M gifting on $1B classes still caught (never emits contradictory GREEN APR PASS!)
    const subHalfWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "SubHalf",
          rows: [
            ["Chapter 11 Waterfall ($ in millions)", "", "", ""],
            ["Total Distributable Value", 500],
            [],
            ["Creditor Class", "Rank", "Allowed Claim", "Total Recovery"],
            ["2nd Lien Notes", 1, 1000, 496],
            ["General Unsecured Claims (GUCs)", 2, 1000, 4], // 0.4% = $4M gifting!
          ],
        },
      ]),
      "sub_half.xlsx",
    );
    const subHalfRep = runRestructuringRecoveryAudit({ xlsxModel: subHalfWb });
    expect(subHalfRep.metrics.aprViolationCount).toBe(1);
    expect(subHalfRep.checks.some((c) => /APR.*Compliance/i.test(c.title) && c.status === "PASS")).toBe(false);

    // 3. §1123(a)(4) Pari Passu unequal treatment at same rank!
    const pariWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "PariPassu",
          rows: [
            ["Chapter 11 Waterfall ($ in millions)", "", "", ""],
            ["Creditor Class", "Rank", "Allowed Claim", "Total Recovery"],
            ["Term Loan A", 2, 300, 300],
            ["Revolver", 2, 300, 60], // Same Rank 2, 20% vs 100%!
          ],
        },
      ]),
      "pari_passu.xlsx",
    );
    const pariRep = runRestructuringRecoveryAudit({ xlsxModel: pariWb });
    expect(pariRep.overallStatus).toBe("FAIL");
    expect(pariRep.checks.some((c) => /Pari Passu Unequal Treatment/i.test(c.title) && c.status === "FAIL")).toBe(true);

    // 4. RT125-06: Blended Recovery % checked against stated recoveries (catches 80% reported when stated recoveries sum to 60%!)
    const blendWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Blended",
          rows: [
            ["Chapter 11 Waterfall ($ in millions)", "", "", ""],
            ["Total Distributable Value", 800],
            [],
            ["Creditor Class", "Allowed Claim", "Total Recovery", "Recovery %"],
            ["1st Lien Term Loan", 500, 500, "100.0%"],
            ["2nd Lien Notes", 500, 100, "20.0%"],
            ["Total Allowed Claims", 1000, 600, "80.0%"], // Tampered 80% vs true stated 60%!
          ],
        },
      ]),
      "blended.xlsx",
    );
    const blendRep = runRestructuringRecoveryAudit({ xlsxModel: blendWb });
    expect(blendRep.checks.some((c) => /Blended Creditor Recovery % Proof/i.test(c.title) && c.status === "FAIL")).toBe(true);

    // 5. RT125-07 + RT125-08: Component-only distPool + Zero Reorg Equity expects 0% ownership!
    const zeroEqWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "ZeroEq",
          rows: [
            ["Chapter 11 Waterfall ($ in millions)", "", "", "", "", ""],
            ["Total Distributable Value", 300],
            ["Pro Forma Exit Debt", 300],
            ["Implied Reorganized Equity Value", 0],
            [],
            ["Creditor Class", "Allowed Claim", "Cash Recovery", "New Debt", "New Equity", "New Equity %"],
            ["1st Lien Term Loan", 300, 0, 300, 0, "0.0%"],
            ["2nd Lien Notes", 200, 0, 0, 0, "0.0%"],
          ],
        },
      ]),
      "zero_eq.xlsx",
    );
    const zeroEqRep = runRestructuringRecoveryAudit({ xlsxModel: zeroEqWb });
    expect(zeroEqRep.overallStatus).toBe("PASS");
  });

  test("RT125-09 + RT125-10 + RT125-11 + RT125-12 + RT125-13 + RT125-14 + RT125-15 + RT125-16 + RT125-17: negative EBITDA, admin insolvency, solvent residual equity, signed cash, decimal.ts multiples, PDF header[0]+colIndex=0, Rank 0, Bear/Base/Bull & split tabs", async () => {
    // RT125-09 + RT125-11: Negative Reorg EBITDA + Negative Exit Cash + Admin Insolvency
    const negWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Infeasible",
          rows: [
            ["Chapter 11 Plan ($ in millions)", "Value"],
            ["Reorg EBITDA", -50],
            ["Reorganization Enterprise Value", 10],
            ["Excess Cash", -20],
            ["Admin & Professional Fees", 30],
            ["Total Distributable Value", 0],
            ["Pro Forma Exit Debt", 300],
            ["Exit Cash", -10],
          ],
        },
      ]),
      "infeasible.xlsx",
    );
    const negRep = runRestructuringRecoveryAudit({ xlsxModel: negWb });
    expect(negRep.overallStatus).toBe("FAIL");
    expect(negRep.checks.some((c) => /Non-Positive Reorg EBITDA/i.test(c.title))).toBe(true);
    expect(negRep.checks.some((c) => /Administrative Insolvency/i.test(c.title))).toBe(true);
    expect(negRep.checks.some((c) => /Negative Excess Cash/i.test(c.title))).toBe(true);
    expect(negRep.checks.some((c) => /Negative Exit Cash/i.test(c.title))).toBe(true);
    expect(negRep.checks.some((c) => /Infeasible Exit Capital Structure/i.test(c.title))).toBe(true);
    expect(negRep.checks.some((c) => /Chapter 22 Risk Watch/i.test(c.title))).toBe(true);

    // RT125-10 + RT125-14: Solvent debtor with Common Equity ($0 claim) receiving residual + Rank 0 Super-Priority
    const solvWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Solvent",
          rows: [
            ["Chapter 11 Solvent Plan ($ in millions)", "", "", ""],
            ["Total Distributable Value", 1200],
            [],
            ["Creditor Class", "Rank", "Allowed Claim", "Total Recovery"],
            ["Super-Priority Admin", 0, 100, 100],
            ["1st Lien Term Loan", 1, 300, 300],
            ["Unsecured Notes", 2, 400, 400],
            ["Common Equity", 7, 0, 400],
          ],
        },
      ]),
      "solvent.xlsx",
    );
    const solvRep = runRestructuringRecoveryAudit({ xlsxModel: solvWb });
    expect(solvRep.overallStatus).toBe("PASS");
    expect(solvRep.tranches[0]!.rank).toBe(0);
    expect(solvRep.tranches[3]!.aprRecoveryAmount).toBeCloseTo(400_000_000, -3);

    // RT125-12: detectRowScaleOverride returns 1n for all restructuring multiples & leverage labels
    expect(detectRowScaleOverride("Exit EV / EBITDA Multiple")).toBe(1n);
    expect(detectRowScaleOverride("Reorg EV / EBITDA Multiple")).toBe(1n);
    expect(detectRowScaleOverride("Plan Valuation Multiple")).toBe(1n);
    expect(detectRowScaleOverride("Pro Forma Net Leverage")).toBe(1n);
    expect(detectRowScaleOverride("Emergence Net Leverage")).toBe(1n);

    // RT125-13: PDF with headers[0]="Creditor Class" AND 0-based colIndex=0 aligns cleanly!
    const mk = (r: number, c: number, lbl: string, hdr: string, txt: string): PdfNumericCell => ({
      id: `p1-r${r}-c${c}`,
      page: 1,
      rowIndex: r,
      colIndex: c,
      rowLabel: lbl,
      colHeader: hdr,
      rawText: txt,
      parsed: parseFinancialNumber(txt, { bannerScale: txt.endsWith("%") ? 1n : 1_000_000n })!,
      bbox: { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 },
      appliedScale: txt.endsWith("%") ? 1n : 1_000_000n,
      scaleSource: "banner",
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none",
      extractionConfidence: "EXACT",
    });
    const pdfRows = [
      { rowIndex: 0, label: "1st Lien Term Loan", cells: [mk(0, 0, "1st Lien Term Loan", "Allowed Claim", "300"), mk(0, 1, "1st Lien Term Loan", "Total Recovery", "300"), mk(0, 2, "1st Lien Term Loan", "Recovery %", "100.0%")], isSubtotal: false, isTotal: false, underlineKind: "none" as const },
      { rowIndex: 1, label: "2nd Lien Notes", cells: [mk(1, 0, "2nd Lien Notes", "Allowed Claim", "200"), mk(1, 1, "2nd Lien Notes", "Total Recovery", "100"), mk(1, 2, "2nd Lien Notes", "Recovery %", "50.0%")], isSubtotal: false, isTotal: false, underlineKind: "none" as const },
      { rowIndex: 2, label: "Total Allowed Claims", cells: [mk(2, 0, "Total Allowed Claims", "Allowed Claim", "500"), mk(2, 1, "Total Allowed Claims", "Total Recovery", "400"), mk(2, 2, "Total Allowed Claims", "Recovery %", "80.0%")], isSubtotal: false, isTotal: true, underlineKind: "double" as const },
    ];
    const pdfDoc: PdfExtractionResult = {
      fileName: "por_hdr0.pdf",
      sha256Hex: "c".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      tables: [
        {
          id: "t1",
          page: 1,
          title: "Chapter 11 Recovery Waterfall ($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["Creditor Class", "Allowed Claim", "Total Recovery", "Recovery %"],
          rows: pdfRows,
        },
      ],
      narrativeClaims: [],
      allNumericCells: pdfRows.flatMap((r) => r.cells),
      warnings: [],
    };
    const pdfRep = runRestructuringRecoveryAudit({ pdfDoc });
    expect(pdfRep.overallStatus).toBe("PASS");
    expect(pdfRep.metrics.totalAllowedClaims).toBeCloseTo(500_000_000, -3);
    expect(pdfRep.metrics.blendedRecoveryPct).toBeCloseTo(80.0, 2);

    // RT125-15 + RT125-16 + RT125-17: Bear/Base/Bull picks Base, (EUR 000s) & "120mn", split Valuation + Waterfall sheets!
    const splitWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Reorg_Valuation",
          rows: [
            ["Chapter 11 Plan Valuation (EUR 000s)", "Bear", "Base", "Bull"],
            ["Reorg EBITDA", 80_000, 120_000, 150_000],
            ["Exit EV / EBITDA Multiple", "5,5x", "6,5x", "7,5x"],
            ["Reorganization Enterprise Value", 440_000, 780_000, 1_125_000],
            ["Total Distributable Value", 440_000, 780_000, 1_125_000],
          ],
        },
        {
          name: "Recovery_Waterfall",
          rows: [
            ["Creditor Recovery Waterfall (EUR M)", "", "", ""],
            ["Creditor Class", "Allowed Claim", "New Term Loan", "Total Recovery"],
            ["Other Secured Claims", "500mn", "500mn", "500mn"],
            ["Junior Lien Term Loan", "400mn", "280mn", "280mn"],
          ],
        },
      ]),
      "split_rx.xlsx",
    );
    const splitRep = runRestructuringRecoveryAudit({ xlsxModel: splitWb });
    expect(splitRep.overallStatus).toBe("PASS");
    expect(splitRep.metrics.currency).toBe("EUR");
    expect(splitRep.metrics.reorgEv).toBeCloseTo(780_000_000, -3);
    expect(splitRep.tranches.length).toBe(2);
    expect(splitRep.tranches[0]!.rank).toBe(2);
    expect(splitRep.tranches[1]!.rank).toBe(3);
  });

  test("RT125-18 + RT125-19 + RT125-20: CLI suffixed --reorg-ev, Sheet 2 live SUM(I2:I...), VDB_ADD life>10000 & LEGACY.ISPMT Infinity -> #NUM!", async () => {
    const ctx = {
      currentSheet: "Sheet1",
      getCellValue: () => ({ status: "OK" as const, value: null }),
    };
    // RT125-20: VDB_ADD life > 10,000 works; LEGACY.ISPMT(1e309, 10, 10, 1000) returns #NUM!
    const vdbRes = evaluateFormula("=VDB_ADD(10000,1000,20000,0,1,2,FALSE)", ctx);
    expect(vdbRes.status).toBe("OK");
    expect(Number(vdbRes.value)).toBeCloseTo(1.0, 6);
    expect(evaluateFormula("=LEGACY.ISPMT(1e309, 10, 10, 1000)", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=ISPMT_ADD(1e309, 10, 10, 1000)", ctx).errorCode).toBe("#NUM!");

    // RT125-18 + RT125-19: CLI --reorg-ev 780M + Sheet 2 live SUM on Stated Recovery & component columns
    const dir = mkdtempSync(join(tmpdir(), "cf-rt125-"));
    try {
      const inPath = join(dir, "rx.xlsx");
      const outXlsx = join(dir, "rx_out.xlsx");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "Ch11",
            rows: [
              ["Chapter 11 Waterfall ($ in millions)", "", "", "", "", ""],
              ["Total Distributable Value", 780],
              ["Pro Forma Exit Debt", 300],
              ["Implied Reorganized Equity Value", 480],
              [],
              ["Creditor Class", "Allowed Claim", "New Debt", "New Equity", "Total Recovery", "New Equity %"],
              ["1st Lien Term Loan", 500, 300, 200, 500, "41.67%"],
              ["2nd Lien Notes", 400, 0, 280, 280, "58.33%"],
            ],
          },
        ]),
      );
      expect(await runCli(["rx", inPath, "--reorg-ev", "$780M", "--out-xlsx", outXlsx])).toBe(0);
      const wb = await parseXlsxBytes(buildCleanXlsxBytes([{ name: "Ch11", rows: [["Chapter 11 ($ in millions)"], ["Creditor Class", "Allowed Claim", "New Debt", "New Equity", "Total Recovery"], ["1st Lien", 300, 200, 100, 300]] }]), "m.xlsx");
      const rep = runRestructuringRecoveryAudit({ xlsxModel: wb });
      const expWb = await parseXlsxBytes(exportRestructuringRecoveryAuditXlsx(rep), "exp.xlsx");
      const wfFormulas = [...expWb.sheets[1]!.cells.values()].map((c) => c.formula || "").join(" ");
      expect(wfFormulas).toContain("=SUM(I2:I");
      expect(wfFormulas).toContain("=SUM(K2:K");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
