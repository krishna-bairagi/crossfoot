/**
 * Crossfoot v13.4.0 — 1,470 CANONICAL FUNCTIONS! (100-Pillar IC Deal-Room [100×1%=100%])
 * Enterprise Platform Super-Engine #12: Institutional Corporate Capital Allocation,
 * Share Buyback EPS Accretion, Dividend Sustainability, SBC Stealth Dilution & TSR Audit Engine
 * + 10 Core Financial TVM *_ADD handlers (NPV_ADD, PMT_ADD, FV_ADD, PV_ADD, IRR_ADD,
 *   RATE_ADD, NPER_ADD, IPMT_ADD, PPMT_ADD, MIRR_ADD) + 1,470/1,470 Live Calc Oracle Rows!
 */
import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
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

function buildCleanCapAllocXlsx(): Uint8Array {
  return buildCleanXlsxBytes([
    {
      name: "Capital_Allocation",
      rows: [
        ["Atlas Industrials — Institutional Capital Allocation & TSR Schedule ($ in millions, shares in millions)", "FY2025"],
        ["Operating Cash Flow", 1_200],
        ["Capital Expenditures", 200],
        ["Free Cash Flow", { formula: "B2-B3", value: 1000 }],
        ["Net Income", 800],
        ["FCF Conversion %", { formula: "B4/B5", value: 1.25, styleIdx: 2 }],
        ["Dividends Paid", 300],
        ["Share Repurchases", 500],
        ["M&A Acquisitions", 100],
        ["Debt Paydown", 50],
        ["Total Capital Returned", { formula: "B7+B8", value: 800 }],
        ["Total Capital Deployed", { formula: "B7+B8+B9+B10", value: 950 }],
        ["FCF Dividend Payout %", { formula: "B7/B4", value: 0.3 }],
        ["Earnings Payout %", { formula: "B7/B5", value: 0.375 }],
        ["Dividend Coverage (x)", { formula: "B4/B7", value: 1000 / 300 }],
        ["Beginning Share Price", 46.0],
        ["Current Share Price", 50.0],
        ["Average Repurchase Price", 50.0],
        ["Dividend Per Share", 3.0],
        ["Dividend Yield %", { formula: "B19/B17", value: 0.06 }],
        ["Beginning Diluted Shares", 100.0],
        ["Shares Repurchased", { formula: "B8/B18", value: 10.0 }],
        ["SBC Shares Issued", 2.0],
        ["Ending Diluted Shares", { formula: "B21-B22+B23", value: 92.0 }],
        ["Net Share Reduction %", { formula: "(B21-B24)/B21", value: 0.08 }],
        ["Market Cap", { formula: "B17*B21", value: 5000.0 }],
        ["Buyback Yield %", { formula: "B8/B26", value: 0.1 }],
        ["Total Shareholder Yield %", { formula: "(B7+B8)/B26", value: 0.16 }],
        ["Buyback Funding Rate %", 0.05],
        ["Marginal Tax Rate %", 0.25],
        ["Standalone EPS", { formula: "B5/B21", value: 8.0 }],
        ["Pro Forma Net Income", { formula: "B5-B8*B29*(1-B30)", value: 781.25 }],
        ["Pro Forma EPS", { formula: "B32/B24", value: 781.25 / 92 }],
        ["Buyback EPS Accretion ($)", { formula: "B33-B31", value: 781.25 / 92 - 8 }],
        ["Buyback EPS Accretion %", { formula: "(B33-B31)/B31", value: (781.25 / 92 - 8) / 8, styleIdx: 2 }],
        ["Total Shareholder Return (TSR) %", { formula: "(B17-B16+B19)/B16", value: 7 / 46 }],
        ["ROIC %", 0.16],
        ["WACC %", 0.09],
        ["ROIC-WACC Spread %", { formula: "B37-B38", value: 0.07 }],
      ],
    },
  ]);
}

function buildTamperedCapAllocXlsx(): Uint8Array {
  return buildCleanXlsxBytes([
    {
      name: "Capital_Allocation",
      rows: [
        ["Broken Co — Capital Allocation ($ in millions, shares in millions)", "FY2025"],
        ["Operating Cash Flow", 600],
        ["Capital Expenditures", 200],
        ["Free Cash Flow", 550], // Wrong: should be 400
        ["Net Income", 400],
        ["Dividends Paid", 480], // >100% of FCF (120% payout -> unsustainable FAIL!)
        ["Share Repurchases", 200],
        ["Total Capital Returned", 600], // Wrong: should be 680
        ["Beginning Share Price", 50.0],
        ["Current Share Price", 45.0],
        ["Average Repurchase Price", 50.0],
        ["Dividend Per Share", 4.8],
        ["Beginning Diluted Shares", 100.0],
        ["Shares Repurchased", 4.0],
        ["SBC Shares Issued", 8.0], // Stealth dilution: SBC > Buybacks!
        ["Ending Diluted Shares", 96.0], // Wrong: omitted SBC, should be 104!
        ["Buyback Funding Rate %", 0.06],
        ["Marginal Tax Rate %", 0.25],
        ["Standalone EPS", 4.0],
        ["Pro Forma EPS", 5.25], // Inflated accretion!
        ["Total Shareholder Return (TSR) %", 0.25], // Inflated vs actual -0.4%
        ["ROIC %", 0.06],
        ["WACC %", 0.10], // Negative -4.0% value-destroying spread!
        ["Broken Ratio", { formula: "1/0" }],
      ],
    },
  ]);
}

describe("Crossfoot v13.4.0 — 1,470 CANONICAL FUNCTIONS & Institutional Capital Allocation, Buyback Accretion & TSR Engine", () => {
  test("clean Capital Allocation workbook achieves PASS (100/100 A+), exact buyback EPS accretion, TSR, ROIC spread & live 2-tab .xlsx export", async () => {
    const model = await parseXlsxBytes(buildCleanCapAllocXlsx(), "atlas_capalloc.xlsx");
    const rep = runCapitalAllocationAudit({ xlsxModel: model, sourceName: "atlas_capalloc.xlsx" });

    expect(rep.version).toMatch(/^(?:1[3-9]|[2-9]\d)\./);
    expect(CROSSFOOT_VERSION).toMatch(/^(?:1[3-9]|[2-9]\d)\./);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBeGreaterThanOrEqual(18);
    expect(rep.metrics.capScore).toBe(100);
    expect(rep.metrics.capGrade).toBe("A+");

    expect(rep.metrics.freeCashFlow).toBeCloseTo(1_000_000_000, -4);
    expect(rep.metrics.totalCapitalReturned).toBeCloseTo(800_000_000, -4);
    expect(rep.metrics.totalCapitalDeployed).toBeCloseTo(950_000_000, -4);
    expect(rep.metrics.fcfDividendPayoutPct).toBeCloseTo(30.0, 2);
    expect(rep.metrics.earningsPayoutPct).toBeCloseTo(37.5, 2);
    expect(rep.metrics.dividendCoverageX).toBeCloseTo(1000 / 300, 2);
    expect(rep.metrics.dividendYieldPct).toBeCloseTo(6.0, 2);
    expect(rep.metrics.sharesRepurchased).toBeCloseTo(10_000_000, -3);
    expect(rep.metrics.endingShares).toBeCloseTo(92_000_000, -3);
    expect(rep.metrics.netShareReductionPct).toBeCloseTo(8.0, 2);
    expect(rep.metrics.buybackYieldPct).toBeCloseTo(10.0, 2);
    expect(rep.metrics.totalShareholderYieldPct).toBeCloseTo(16.0, 2);
    expect(rep.metrics.standaloneEps).toBeCloseTo(8.0, 4);
    expect(rep.metrics.proFormaNetIncome).toBeCloseTo(781_250_000, -3);
    expect(rep.metrics.proFormaEps).toBeCloseTo(781.25 / 92, 4);
    expect(rep.metrics.buybackEpsAccretionPct).toBeCloseTo(((781.25 / 92 - 8) / 8) * 100, 2);
    expect(rep.metrics.computedTsrPct).toBeCloseTo((7 / 46) * 100, 2);
    expect(rep.metrics.roicWaccSpreadPct).toBeCloseTo(7.0, 2);
    expect(rep.deploymentBuckets.length).toBe(4);

    const md = renderCapitalAllocationMarkdown(rep, { clientName: "Atlas Industrials", engagementPeriod: "FY2025" });
    expect(md).toContain("Crossfoot Institutional Capital Allocation");
    expect(md).toContain("100/100 (Grade A+)");
    expect(md).toContain("Atlas Industrials");

    const xlsxOut = exportCapitalAllocationAuditXlsx(rep, { clientName: "Atlas Industrials" });
    const parsedOut = await parseXlsxBytes(xlsxOut, "capalloc_audit.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_CapAlloc_Audit", "_Crossfoot_CapAlloc_Mix"]);
    const f1 = [...parsedOut.sheets[0]!.cells.values()].map((c) => c.formula || "").join(" ");
    expect(f1).toContain("=COUNTA(");
    expect(f1).toContain("=COUNTIF(");
    const f2 = [...parsedOut.sheets[1]!.cells.values()].map((c) => c.formula || "").join(" ");
    expect(f2).toContain("=SUM(");
  });

  test("tampered Capital Allocation model flags broken FCF, unsustainable dividend, SBC stealth dilution, inflated accretion, negative ROIC spread & formula error", async () => {
    const model = await parseXlsxBytes(buildTamperedCapAllocXlsx(), "broken_capalloc.xlsx");
    const rep = runCapitalAllocationAudit({ xlsxModel: model });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.failCount).toBeGreaterThanOrEqual(5);
    expect(rep.checks.some((c) => c.kind === "CAP_EVAL_ERROR" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => /Free Cash Flow Identity/i.test(c.title) && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => /Total Capital Returned Footing/i.test(c.title) && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => /Dividend Cut Risk Watch/i.test(c.title) && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => /Stealth Dilution/i.test(c.title) && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => /Diluted Share Count Rollforward/i.test(c.title) && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => /Post-Buyback Pro Forma EPS/i.test(c.title) && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => /Total Shareholder Return/i.test(c.title) && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => /Value Destruction Watch/i.test(c.title) && c.status === "WARNING")).toBe(true);
  });

  test("PDF parity works cleanly and generic Balance Sheet produces INCOMPLETE (zero false positives)", async () => {
    const bs = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Balance_Sheet",
          rows: [
            ["Balance Sheet ($ in millions)", "FY2025"],
            ["Cash and Cash Equivalents", 120],
            ["Total Assets", 950],
            ["Total Liabilities", 450],
            ["Total Equity", 500],
          ],
        },
      ]),
      "generic_bs.xlsx",
    );
    const emptyRep = runCapitalAllocationAudit({ xlsxModel: bs });
    expect(emptyRep.overallStatus).toBe("INCOMPLETE");
    expect(emptyRep.checks.length).toBe(0);

    const makePdfCell = (rowIndex: number, rowLabel: string, rawText: string): PdfNumericCell => ({
      id: `p1-r${rowIndex}`,
      page: 1,
      rowIndex,
      colIndex: 0,
      rowLabel,
      colHeader: "FY2025",
      rawText,
      parsed: parseFinancialNumber(rawText, { bannerScale: 1_000_000n })!,
      bbox: { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 },
      appliedScale: 1_000_000n,
      scaleSource: "banner",
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none",
      extractionConfidence: "EXACT",
    });
    const pdfRows = [
      { rowIndex: 0, label: "Operating Cash Flow", cells: [makePdfCell(0, "Operating Cash Flow", "500")], isSubtotal: false, isTotal: false, underlineKind: "none" as const },
      { rowIndex: 1, label: "Capital Expenditures", cells: [makePdfCell(1, "Capital Expenditures", "100")], isSubtotal: false, isTotal: false, underlineKind: "none" as const },
      { rowIndex: 2, label: "Free Cash Flow", cells: [makePdfCell(2, "Free Cash Flow", "400")], isSubtotal: false, isTotal: false, underlineKind: "none" as const },
      { rowIndex: 3, label: "Dividends Paid", cells: [makePdfCell(3, "Dividends Paid", "120")], isSubtotal: false, isTotal: false, underlineKind: "none" as const },
      { rowIndex: 4, label: "Share Repurchases", cells: [makePdfCell(4, "Share Repurchases", "180")], isSubtotal: false, isTotal: false, underlineKind: "none" as const },
      { rowIndex: 5, label: "Total Capital Returned", cells: [makePdfCell(5, "Total Capital Returned", "300")], isSubtotal: false, isTotal: false, underlineKind: "none" as const },
    ];
    const pdfDoc: PdfExtractionResult = {
      fileName: "proxy_capalloc.pdf",
      sha256Hex: "0".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      tables: [
        {
          id: "t1",
          page: 1,
          title: "Capital Allocation ($ in millions)",
          bannerScale: 1_000_000n,
          bannerText: "Capital Allocation ($ in millions)",
          headers: ["FY2025"],
          rows: pdfRows,
        },
      ],
      narrativeClaims: [],
      allNumericCells: pdfRows.flatMap((r) => r.cells),
      warnings: [],
    };
    const pdfRep = runCapitalAllocationAudit({ pdfDoc, sourceName: "proxy_capalloc.pdf" });
    expect(pdfRep.overallStatus).toBe("PASS");
    expect(pdfRep.metrics.freeCashFlow).toBeCloseTo(400_000_000, -4);
    expect(pdfRep.metrics.totalCapitalReturned).toBeCloseTo(300_000_000, -4);
  });

  test("1,470 CANONICAL FUNCTIONS — all 10 new v13.4.0 Core Financial TVM *_ADD handlers + ARRAYFORMULA + strict guards + 1,470/1,470 unique oracle rows", () => {
    const cfByRow: Record<number, number> = { 2: -1000, 3: 300, 4: 400, 5: 500, 6: 200 };
    const ctx = {
      currentSheet: "Sheet1",
      getCellValue: (_sheet: string, col: number, row: number) => ({
        status: "OK" as const,
        value: col === 1 && row in cfByRow ? cfByRow[row]! : null,
      }),
    };

    expect(Number(evaluateFormula("=NPV_ADD(0.1, 300, 400, 500)", ctx).value)).toBeCloseTo(978.9631855747558, 6);
    expect(Number(evaluateFormula("=PMT_ADD(0.05, 10, 10000)", ctx).value)).toBeCloseTo(-1295.0457496545662, 6);
    expect(Number(evaluateFormula("=FV_ADD(0.05, 10, -100, -1000)", ctx).value)).toBeCloseTo(2886.683880332325, 6);
    expect(Number(evaluateFormula("=PV_ADD(0.05, 10, -100, -1000)", ctx).value)).toBeCloseTo(1386.0867461599907, 6);
    expect(Number(evaluateFormula("=IRR_ADD(A2:A6)", ctx).value)).toBeCloseTo(0.15322137877181552, 6);
    expect(Number(evaluateFormula("=RATE_ADD(10, -1295.0457496545662, 10000)", ctx).value)).toBeCloseTo(0.05, 6);
    expect(Number(evaluateFormula("=NPER_ADD(0.05, -1295.0457496545662, 10000)", ctx).value)).toBeCloseTo(10, 6);
    expect(Number(evaluateFormula("=IPMT_ADD(0.05, 1, 10, 10000)", ctx).value)).toBeCloseTo(-500, 6);
    expect(Number(evaluateFormula("=PPMT_ADD(0.05, 1, 10, 10000)", ctx).value)).toBeCloseTo(-795.0457496545662, 6);
    expect(Number(evaluateFormula("=MIRR_ADD(A2:A6, 0.08, 0.10)", ctx).value)).toBeCloseTo(0.1304893894971227, 6);

    // Exact IPMT_ADD + PPMT_ADD = PMT_ADD identity
    expect(
      Math.abs(
        Number(evaluateFormula("=IPMT_ADD(0.05, 1, 10, 10000)+PPMT_ADD(0.05, 1, 10, 10000)-PMT_ADD(0.05, 10, 10000)", ctx).value),
      ),
    ).toBeLessThan(1e-9);

    // Strict empty_arg, boolean, non-finite & LAMBDA guards
    expect(evaluateFormula("=PMT_ADD(TRUE, 10, 10000)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=NPV_ADD(0.1, TRUE, 400)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=FV_ADD(0.05, , -100)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=PV_ADD(0.05, 10, LAMBDA(x,x))", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=RATE_ADD(10, -100, TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=NPER_ADD(0.05, -100, 1e309)", ctx).errorCode).toBe("#NUM!");

    // ARRAYFORMULA broadcast on Core Financial TVM *_ADD
    const arrPmt = evaluateFormula("=ARRAYFORMULA(PMT_ADD(HSTACK(0.05,0.06), 10, 1000))", ctx);
    expect(arrPmt.status).toBe("OK");
    expect(Number(arrPmt.matrix?.[0]?.[0])).toBeCloseTo(-129.50457496545662, 6);
    expect(Number(arrPmt.matrix?.[0]?.[1])).toBeCloseTo(-135.8679582210955, 6);

    // Verify 1,470/1,470 strictly unique oracle rows
    const oracleSrc = readFileSync(join(import.meta.dir, "../oracle/libreoffice_xlsx_oracle.test.ts"), "utf8");
    const formulas = [...oracleSrc.matchAll(/\{\s*formula:\s*(?:"([^"]+)"|'([^']+)')\s*\}/g)].map((m) => (m[1] ?? m[2])!);
    expect(formulas.length).toBeGreaterThanOrEqual(1470);
    expect(new Set(formulas).size).toBe(formulas.length);
  });

  test("CLI `crossfoot capalloc` end-to-end + Web Studio v13.4.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v134-"));
    try {
      const cleanPath = join(dir, "atlas_capalloc.xlsx");
      const brokenPath = join(dir, "broken_capalloc.xlsx");
      const outXlsx = join(dir, "capalloc_out.xlsx");
      const outMemo = join(dir, "capalloc_out.md");
      writeFileSync(cleanPath, buildCleanCapAllocXlsx());
      writeFileSync(brokenPath, buildTamperedCapAllocXlsx());

      expect(await runCli(["capalloc", cleanPath, "--out-xlsx", outXlsx, "--out-memo", outMemo, "--fail-on-red"])).toBe(0);
      expect(readFileSync(outMemo, "utf8")).toContain("Crossfoot Institutional Capital Allocation");
      const outWb = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "capalloc_out.xlsx");
      expect(outWb.sheets.length).toBe(2);

      expect(await runCli(["capalloc", brokenPath, "--fail-on-red"])).toBe(2);
      expect(await runCli(["capalloc", cleanPath, "--bogus-flag"])).toBe(1);
      expect(await runCli(["capalloc", cleanPath, "--share-price", "0"])).toBe(1);
      expect(await runCli(["capalloc", cleanPath, "--out-xlsx", join(dir, "bad.txt")])).toBe(1);

      const html = readFileSync(join(import.meta.dir, "../../apps/web/public/index.html"), "utf8");
      expect(html).toContain('id="open-capalloc-btn"');
      expect(html).toContain('id="capalloc-panel"');
      expect(html).toMatch(/Crossfoot v(?:1[3-9]|[2-9]\d)\.\d+\.\d+/);
      expect(html).not.toMatch(/\sstyle="/);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
