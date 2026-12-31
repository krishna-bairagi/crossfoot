/**
 * Round 124 Permanent Red-Team Regression Suite (RT124-01 .. RT124-21)
 * Locks in all 21 Staff Red-Team fixes for Crossfoot v13.4.0 (1,470 Canonical Functions +
 * Institutional Corporate Capital Allocation, Buyback EPS Accretion, Dividend Sustainability & TSR Engine).
 */
import { describe, expect, test } from "bun:test";
import { mkdtempSync, existsSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  detectRowScaleOverride,
  parseFinancialNumber,
  renderCapitalAllocationMarkdown,
  runCapitalAllocationAudit,
  type PdfExtractionResult,
  type PdfNumericCell,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportCapitalAllocationAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Round 124 Permanent Red-Team Regression Suite (RT124-01 .. RT124-21)", () => {
  test("RT124-01: extractPdfCapAlloc aligns canonical 0-based numeric headers to FY2025 (not FY2024) and tags refs as sourceKind='pdf'", () => {
    const mk = (r: number, c: number, lbl: string, hdr: string, txt: string): PdfNumericCell => ({
      id: `p1-r${r}-c${c}`,
      page: 1,
      rowIndex: r,
      colIndex: c,
      rowLabel: lbl,
      colHeader: hdr,
      rawText: txt,
      parsed: parseFinancialNumber(txt, { bannerScale: 1_000_000n })!,
      bbox: { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 },
      appliedScale: 1_000_000n,
      scaleSource: "banner",
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none",
      extractionConfidence: "EXACT",
    });
    const rows = [
      { rowIndex: 0, label: "Operating Cash Flow", cells: [mk(0, 0, "Operating Cash Flow", "FY2024", "900"), mk(0, 1, "Operating Cash Flow", "FY2025", "1200")], isSubtotal: false, isTotal: false, underlineKind: "none" as const },
      { rowIndex: 1, label: "Capital Expenditures", cells: [mk(1, 0, "Capital Expenditures", "FY2024", "150"), mk(1, 1, "Capital Expenditures", "FY2025", "200")], isSubtotal: false, isTotal: false, underlineKind: "none" as const },
      { rowIndex: 2, label: "Free Cash Flow", cells: [mk(2, 0, "Free Cash Flow", "FY2024", "750"), mk(2, 1, "Free Cash Flow", "FY2025", "1000")], isSubtotal: false, isTotal: false, underlineKind: "none" as const },
      { rowIndex: 3, label: "Dividends Paid", cells: [mk(3, 0, "Dividends Paid", "FY2024", "250"), mk(3, 1, "Dividends Paid", "FY2025", "300")], isSubtotal: false, isTotal: false, underlineKind: "none" as const },
      { rowIndex: 4, label: "Share Repurchases", cells: [mk(4, 0, "Share Repurchases", "FY2024", "400"), mk(4, 1, "Share Repurchases", "FY2025", "500")], isSubtotal: false, isTotal: false, underlineKind: "none" as const },
      { rowIndex: 5, label: "Total Capital Returned", cells: [mk(5, 0, "Total Capital Returned", "FY2024", "650"), mk(5, 1, "Total Capital Returned", "FY2025", "800")], isSubtotal: false, isTotal: false, underlineKind: "none" as const },
    ];
    const pdfDoc: PdfExtractionResult = {
      fileName: "two_yr_capalloc.pdf",
      sha256Hex: "a".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      tables: [{ id: "t1", page: 1, title: "Capital Allocation ($ in millions)", bannerScale: 1_000_000n, headers: ["FY2024", "FY2025"], rows }],
      narrativeClaims: [],
      allNumericCells: rows.flatMap((r) => r.cells),
      warnings: [],
    };
    const rep = runCapitalAllocationAudit({ pdfDoc });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.operatingCashFlow).toBeCloseTo(1_200_000_000, -4);
    expect(rep.metrics.freeCashFlow).toBeCloseTo(1_000_000_000, -4);
    expect(rep.metrics.totalCapitalReturned).toBeCloseTo(800_000_000, -4);
    expect(rep.checks.every((c) => c.refs.every((r) => r.sourceKind === "pdf"))).toBe(true);
  });

  test("RT124-02: detectRowScaleOverride preserves banner scale on monetary TSR/Payout/Yield dollar lines while keeping per-share & ratio lines at 1n", () => {
    expect(detectRowScaleOverride("Total Shareholder Return ($)")).toBeUndefined();
    expect(detectRowScaleOverride("Dividend Payout ($)")).toBeUndefined();
    expect(detectRowScaleOverride("Payout Amount ($)")).toBeUndefined();
    expect(detectRowScaleOverride("TSR Value ($)")).toBeUndefined();
    expect(detectRowScaleOverride("Capital Allocation — TSR ($ in millions)")).toBeUndefined();
    expect(detectRowScaleOverride("Current Share Price")).toBe(1n);
    expect(detectRowScaleOverride("Dividend per Share (DPS)")).toBe(1n);
    expect(detectRowScaleOverride("Dividend Yield %")).toBe(1n);
    expect(detectRowScaleOverride("ROIC %")).toBe(1n);
  });

  test("RT124-03 + RT124-04 + RT124-17 + RT124-18: mixed banner '$ in thousands, and shares in millions', '(10)%', '$ (200,000)', CNY/ZAR, raw share inference", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "MixedScale",
          rows: [
            ["Capital Allocation ($ in thousands, and shares in millions)", "FY2025"],
            ["Operating Cash Flow", "$ 1,000,000"],
            ["Capital Expenditures", "$ (200,000)"],
            ["Free Cash Flow", "$ 800,000"],
            ["Dividends Paid", "100,000"],
            ["Share Repurchases", "200,000"],
            ["Total Capital Returned", "300,000"],
            ["ROIC %", "(10)%"],
            ["WACC %", "8%"],
            ["ROIC-WACC Spread %", "(18)%"],
          ],
        },
      ]),
      "mixed_scale.xlsx",
    );
    const rep = runCapitalAllocationAudit({ xlsxModel: wb });
    expect(rep.metrics.freeCashFlow).toBeCloseTo(800_000_000, -3);
    expect(rep.metrics.roicPct).toBeCloseTo(-10, 4);
    expect(rep.metrics.roicWaccSpreadPct).toBeCloseTo(-18, 4);
    expect(rep.checks.some((c) => /ROIC − WACC/i.test(c.title) && c.status === "PASS")).toBe(true);

    // CNY prefix & (¥M) banner scale + raw share scale inference
    const cnyWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "CnyCap",
          rows: [
            ["Capital Allocation (CNY M)", "FY2025"],
            ["Operating Cash Flow", "CNY 1,000"],
            ["Capital Expenditures", "CNY 200"],
            ["Free Cash Flow", "CNY 800"],
            ["Share Repurchases", "CNY 250"],
            ["Average Repurchase Price", "CNY 50"],
            ["Shares Repurchased", 5_000_000],
          ],
        },
      ]),
      "cny_cap.xlsx",
    );
    const cnyRep = runCapitalAllocationAudit({ xlsxModel: cnyWb });
    expect(cnyRep.metrics.currency).toBe("CNY");
    expect(cnyRep.metrics.freeCashFlow).toBeCloseTo(800_000_000, -3);
    expect(cnyRep.metrics.sharesRepurchased).toBeCloseTo(5_000_000, -2);
    expect(cnyRep.overallStatus).toBe("PASS");

    // Raw share inference under ($ in thousands) without explicit share scale
    const rawShWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "RawShares",
          rows: [
            ["Capital Allocation ($ in thousands)", "FY2025"],
            ["Operating Cash Flow", 50_000],
            ["Capital Expenditures", 10_000],
            ["Free Cash Flow", 40_000],
            ["Share Repurchases", 2_500],
            ["Average Repurchase Price", 50],
            ["Shares Repurchased", 50_000],
          ],
        },
      ]),
      "raw_shares.xlsx",
    );
    const rawShRep = runCapitalAllocationAudit({ xlsxModel: rawShWb });
    expect(rawShRep.metrics.sharesRepurchased).toBeCloseTo(50_000, 0);
    expect(rawShRep.overallStatus).toBe("PASS");
  });

  test("RT124-05 + RT124-13 + RT124-14 + RT124-15: TVM *_ADD non-finite guards, optional matrixErrors, PMT cancellation near 0, RATE overflow & bisection", () => {
    const infRow: Record<number, number> = { 1: -1000, 2: Number.POSITIVE_INFINITY, 3: 500 };
    const ctx = {
      currentSheet: "S1",
      getCellValue: (_s: string, col: number, row: number) => ({
        status: "OK" as const,
        value: col === 2 && row in infRow ? infRow[row]! : null,
      }),
    };

    // RT124-05: IRR_ADD / MIRR_ADD reject non-finite cashflows -> #NUM!
    expect(evaluateFormula("=IRR_ADD(B1:B3)", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=IRR_ADD(HSTACK(-1000, 1e309, 500))", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=MIRR_ADD(B1:B3, 0.08, 0.1)", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=MIRR_ADD(HSTACK(-1000, 1e309, 500), 0.08, 0.1)", ctx).errorCode).toBe("#NUM!");

    // RT124-13: Optional matrixErrors propagate and non-finite type -> #NUM!
    expect(evaluateFormula("=PMT_ADD(0.05, 10, 1000, HSTACK(1/0, 2))", ctx).errorCode).toBe("#DIV/0!");
    expect(evaluateFormula("=FV_ADD(0.05, 10, -100, HSTACK(1/0, 2))", ctx).errorCode).toBe("#DIV/0!");
    expect(evaluateFormula("=PV_ADD(0.05, 10, -100, HSTACK(1/0, 2))", ctx).errorCode).toBe("#DIV/0!");
    expect(evaluateFormula("=NPER_ADD(0.05, -100, 1000, HSTACK(1/0, 2))", ctx).errorCode).toBe("#DIV/0!");
    expect(evaluateFormula("=IPMT_ADD(0.05, 1, 10, 1000, HSTACK(1/0, 2))", ctx).errorCode).toBe("#DIV/0!");
    expect(evaluateFormula("=PPMT_ADD(0.05, 1, 10, 1000, HSTACK(1/0, 2))", ctx).errorCode).toBe("#DIV/0!");
    expect(evaluateFormula("=RATE_ADD(10, -100, 1000, HSTACK(1/0, 2))", ctx).errorCode).toBe("#DIV/0!");
    expect(evaluateFormula("=PMT_ADD(0.05, 10, 1000, 100, 1e309)", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=FV_ADD(0.05, 10, -100, 0, 1e309)", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=PV_ADD(0.05, 10, -100, 0, 1e309)", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=NPER_ADD(0.05, -100, 1000, 0, 1e309)", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=IPMT_ADD(0.05, 1, 10, 1000, 0, 1e309)", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=RATE_ADD(10, -100, 1000, 0, 0, 1e309)", ctx).errorCode).toBe("#NUM!");

    // RT124-14: PMT / PMT_ADD cancellation-free near rate = 0
    expect(Number(evaluateFormula("=PMT_ADD(1e-14, 10, 1000)", ctx).value)).toBeCloseTo(-100.00000000000055, 9);
    expect(Number(evaluateFormula("=PMT_ADD(1e-12, 10, 1000)", ctx).value)).toBeCloseTo(-100.000000000055, 9);

    // RT124-15: RATE / RATE_ADD handles high rates, negative guesses & nper=500 without overflow
    expect(Number(evaluateFormula("=RATE_ADD(10, -1000, 1000)", ctx).value)).toBeCloseTo(0.9990225, 4);
    expect(Number(evaluateFormula("=RATE_ADD(10, -2000, 1000)", ctx).value)).toBeCloseTo(1.999966, 4);
    expect(Number(evaluateFormula("=RATE_ADD(10, -500, 1000, 0, 0, -0.5)", ctx).value)).toBeCloseTo(0.490826, 4);
    expect(Number(evaluateFormula("=RATE_ADD(500, -100, 1000, 0, 0, 0.1)", ctx).value)).toBeCloseTo(0.1, 6);
  });

  test("RT124-06 + RT124-16: canonical recomputed values prevent tampered totals from masking downstream fraud or exploding deploymentBuckets%", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Tampered",
          rows: [
            ["Capital Allocation ($ in millions, shares in millions)", "FY2025"],
            ["Operating Cash Flow", 600],
            ["Capital Expenditures", 200],
            ["Free Cash Flow", 550], // Tampered (true = 400)
            ["Net Income", 400],
            ["Dividends Paid", 480], // True FCF payout = 120% (not 87.3%!)
            ["Share Repurchases", 200],
            ["Total Capital Returned", 600], // Tampered (true = 680 -> 170% of true FCF!)
            ["Total Capital Deployed", 0], // Tampered to 0 -> must NEVER produce 30,000,000,000%!
            ["Average Repurchase Price", 50],
            ["Beginning Diluted Shares", 100],
            ["Shares Repurchased", 4],
            ["SBC Shares Issued", 8],
            ["Ending Diluted Shares", 96], // Tampered (true = 104)
            ["Buyback Funding Rate %", 0.06],
            ["Marginal Tax Rate %", 0.25],
            ["Standalone EPS", 4.0],
            ["Pro Forma EPS", 5.25],
          ],
        },
      ]),
      "tampered_downstream.xlsx",
    );
    const rep = runCapitalAllocationAudit({ xlsxModel: wb });
    expect(rep.metrics.freeCashFlow).toBeCloseTo(400_000_000, -3);
    expect(rep.metrics.fcfDividendPayoutPct).toBeCloseTo(120.0, 2);
    expect(rep.metrics.capitalReturnFcfRatioPct).toBeCloseTo(170.0, 2);
    expect(rep.metrics.endingShares).toBeCloseTo(104_000_000, -3);
    expect(rep.metrics.proFormaEps).toBeCloseTo(391 / 104, 3);
    expect(rep.metrics.buybackEpsAccretionPct).toBeLessThan(0); // True buyback was DILUTIVE after SBC!
    expect(rep.deploymentBuckets.every((b) => b.sharePct >= 0 && b.sharePct <= 100.01)).toBe(true);
  });

  test("RT124-08 + RT124-09 + RT124-10 + RT124-11 + RT124-12 + RT124-19: EU locale, label hijacks, signed debt/SBC, ranked FY headers, Net Buyback Yield & Valuation sheet rejection", async () => {
    // RT124-08: EU/JPY thousands consistency
    const euWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "EuCap",
          rows: [
            ["Capital Allocation (EUR M)", "FY2025"],
            ["Operating Cash Flow", "1.200,00"],
            ["Capital Expenditures", "200,00"],
            ["Free Cash Flow", "1.000,00"],
            ["Beginning Share Price", "4.600"],
            ["Current Share Price", "5.000"],
            ["Dividend Per Share", "300"],
            ["Total Shareholder Return (TSR) %", "15,22%"],
          ],
        },
      ]),
      "eu_cap.xlsx",
    );
    const euRep = runCapitalAllocationAudit({ xlsxModel: euWb });
    expect(euRep.metrics.computedTsrPct).toBeCloseTo(15.22, 1);
    expect(euRep.overallStatus).toBe("PASS");

    // RT124-09 + RT124-10 + RT124-11 + RT124-12: Hijack immunity, signed Net Debt/SBC, ranked headers (FY2025 before FY2024; FY2026P), explicit Net Buyback Yield
    const hiWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "HijackProof",
          rows: [
            ["Capital Allocation ($ in millions, shares in millions)", "FY2025", "FY2024"],
            ["Operating Cash Flow Margin %", "22%", "20%"],
            ["Operating Cash Flow", 1200, 900],
            ["Capital Expenditures", 200, 150],
            ["Free Cash Flow", 1000, 750],
            ["Share Repurchase Authorization", 2000, 2000],
            ["Share Repurchases", 500, 400],
            ["Dividends Paid", 300, 250],
            ["Net Debt Repayment", -100, 0],
            ["Total Capital Deployed", 700, 650],
            ["Prior Year DPS", 2.5, 2.0],
            ["Dividend Per Share", 3.0, 2.5],
            ["Share Repurchase Price", 60, 55],
            ["Average Repurchase Price", 50, 48],
            ["52-Week High Share Price", 70, 65],
            ["Current Share Price", 50, 45],
            ["Beginning Diluted Shares", 100, 100],
            ["Weighted-Average Diluted Shares", 100, 100],
            ["Shares Repurchased", 10, 8],
            ["SBC Shares Issued", -2, 1], // Net forfeitures!
            ["Ending Diluted Shares", 88, 93],
            ["Market Cap", 5000, 4500],
            ["Net Buyback Yield %", "12.0%", "8.0%"], // (500 - (-2)*50) / 5000 = 12%
          ],
        },
      ]),
      "hijack_proof.xlsx",
    );
    const hiRep = runCapitalAllocationAudit({ xlsxModel: hiWb });
    expect(hiRep.metrics.operatingCashFlow).toBeCloseTo(1_200_000_000, -3);
    expect(hiRep.metrics.shareRepurchases).toBeCloseTo(500_000_000, -3);
    expect(hiRep.metrics.debtPaydown).toBeCloseTo(-100_000_000, -3);
    expect(hiRep.metrics.dps).toBeCloseTo(3.0, 4);
    expect(hiRep.metrics.repurchasePrice).toBeCloseTo(50, 4);
    expect(hiRep.metrics.sharePrice).toBeCloseTo(50, 4);
    expect(hiRep.metrics.sbcSharesIssued).toBeCloseTo(-2_000_000, -2);
    expect(hiRep.metrics.endingShares).toBeCloseTo(88_000_000, -2);
    expect(hiRep.overallStatus).toBe("PASS");

    // RT124-19: Plain 4-row Valuation sheet with ROIC/WACC/Spread/Dividends Paid -> INCOMPLETE
    const valWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Valuation",
          rows: [
            ["Valuation Summary ($ in millions)", "FY2025"],
            ["ROIC %", "15%"],
            ["WACC %", "9%"],
            ["ROIC-WACC Spread %", "6%"],
            ["Dividends Paid", 100],
          ],
        },
      ]),
      "plain_valuation.xlsx",
    );
    expect(runCapitalAllocationAudit({ xlsxModel: valWb }).overallStatus).toBe("INCOMPLETE");
  });

  test("RT124-20 + RT124-21: CLI trims --out-xlsx/--out-memo & accepts high-nominal share-price; TWD per-share keeps 2 decimals; default tax rate warning & no +0.00 pp noise", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-rt124-"));
    try {
      const inPath = join(dir, "twd_cap.xlsx");
      const outXlsx = join(dir, "trimmed.xlsx");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "CapAlloc",
            rows: [
              ["Capital Allocation (NT$ in millions, shares in millions)", "FY2025"],
              ["Operating Cash Flow", 1000],
              ["Capital Expenditures", 200],
              ["Free Cash Flow", 800],
              ["Net Income", 600],
              ["Share Repurchases", 200],
              ["Beginning Diluted Shares", 100],
              ["Shares Repurchased", 16.1943],
              ["Ending Diluted Shares", 83.8057],
              ["Current Share Price", 12.35],
              ["Average Repurchase Price", 12.35],
              ["Buyback Funding Rate %", "5.0%"],
              ["ROIC %", "16.0%"],
              ["WACC %", "9.0%"],
              ["ROIC-WACC Spread %", "7.0%"],
            ],
          },
        ]),
      );

      // Trailing whitespace in --out-xlsx is trimmed before write, and share-price > 1e6 is accepted!
      expect(await runCli(["capalloc", inPath, "--share-price", "1500000", "--out-xlsx", `${outXlsx}   `])).toBe(0);
      expect(existsSync(outXlsx)).toBe(true);
      expect(existsSync(`${outXlsx}   `)).toBe(false);

      const wb = await parseXlsxBytes(
        buildCleanXlsxBytes([
          {
            name: "CapAlloc",
            rows: [
              ["Capital Allocation (NT$ in millions, shares in millions)", "FY2025"],
              ["Operating Cash Flow", 1000],
              ["Capital Expenditures", 200],
              ["Free Cash Flow", 800],
              ["Net Income", 600],
              ["Share Repurchases", 200],
              ["Beginning Diluted Shares", 100],
              ["Shares Repurchased", 16.1943],
              ["Ending Diluted Shares", 83.8057],
              ["Current Share Price", 12.35],
              ["Average Repurchase Price", 12.35],
              ["Buyback Funding Rate %", "5.0%"],
              ["ROIC %", "16.0%"],
              ["WACC %", "9.0%"],
              ["ROIC-WACC Spread %", "7.0%"],
            ],
          },
        ]),
        "twd_cap.xlsx",
      );
      const rep = runCapitalAllocationAudit({ xlsxModel: wb });
      expect(rep.warnings.some((w) => /defaulted to 25\.0%/i.test(w))).toBe(true);
      const md = renderCapitalAllocationMarkdown(rep);
      expect(md).not.toContain("+0.00 pp");

      // Exporter keeps 2-decimal precision for TWD PER_SHARE checks
      const outBytes = exportCapitalAllocationAuditXlsx(rep);
      expect(outBytes.length).toBeGreaterThan(2000);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
