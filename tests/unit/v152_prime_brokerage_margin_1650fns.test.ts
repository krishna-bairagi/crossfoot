import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  CROSSFOOT_VERSION,
  parseFinancialNumber,
  renderPrimeBrokerageMarkdown,
  runPrimeBrokerageMarginAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportPrimeBrokerageMarginAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot HISTORIC v15.2.0 — 30th Enterprise Super-Engine (Prime Brokerage, Reg T / TIMS Margin & Rule 15c3-3 Rehypothecation) + 1,650 Canonical Functions", () => {
  test("1. Clean Institutional Multi-Prime Long/Short Hedge Fund Margin Workbook passes 100/100 (A+) & exports live 2-tab .xlsx", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    // Scale: $ in millions
    // Long MV = 700, Short MV = 400, Cash = 50, Margin Debit = 250, Short Credit Proceeds = 400
    // NAV = 700 - 400 + 50 - 250 + 400 = 500
    // GMV = 1,100 (220% Gross), NMV = 300 (60% Net), L/S Ratio = 1.75x
    // Long Beta = 1.10, Short Beta = 1.05 -> Beta-Adj Net = (700*1.10 - 400*1.05)/500 = 350/500 = 70.00%
    // Reg T Initial Margin = 550 (50% of 1,100); House Portfolio Margin Req = 240 (48% Util); Excess Margin = 260 (52% Buffer); TIMS Stress Loss = 190
    // Margin Debit Interest = 250 * 5.80% = 14.50; Short Rebate = 400 * 4.50% = 18.00; HTB Short = 60 @ 8.50% = 5.10
    // Net Financing Drag = (14.50 + 5.10 - 18.00) / 500 * 10000 = 1.60 / 500 * 10000 = 32 bps!
    // Rehypothecated Collateral = 300 / Margin Debit 250 = 120.00% (<= 140% SEC Rule 15c3-3!)
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "Prime_Margin_Summary",
        rows: [
          ["Meridian Alpha Partners LP — Daily Prime Brokerage Margin & Exposure Statement ($ in millions)", "", ""],
          ["Metric", "FY2026", "Notes"],
          ["Long Market Value", 700, "Global Equities Long"],
          ["Short Market Value", 400, "Global Equities Short"],
          ["Free Cash Balance", 50, "Unencumbered Cash"],
          ["Margin Debit Balance", 250, "PB Debit Financing"],
          ["Short Credit Proceeds", 400, "Short Sale Credit"],
          ["Net Asset Value (NAV)", { formula: "=B3-B4+B5-B6+B7", value: 500 }, "Net Account Equity"],
          ["Gross Market Value", { formula: "=B3+B4", value: 1100 }, "Long + |Short|"],
          ["Net Market Value", { formula: "=B3-B4", value: 300 }, "Long - |Short|"],
          ["Gross Exposure (%)", { formula: "=B9/B8*100", value: 220.0 }, "GMV / NAV"],
          ["Net Exposure (%)", { formula: "=B10/B8*100", value: 60.0 }, "NMV / NAV"],
          ["Long / Short Ratio", { formula: "=B3/B4", value: 1.75 }, "L/S Multiple"],
          ["Long Book Beta", 1.1, "Portfolio Long Beta"],
          ["Short Book Beta", 1.05, "Portfolio Short Beta"],
          ["Beta-Adjusted Net Exposure (%)", { formula: "=(B3*B14-B4*B15)/B8*100", value: 70.0 }, "Beta-Adj Net"],
          ["Reg T Initial Margin", { formula: "=B9*0.5", value: 550 }, "50% Reg T"],
          ["Portfolio Margin Requirement", 240, "House TIMS Margin"],
          ["Excess Margin", { formula: "=B8-B18", value: 260 }, "Free Margin Equity"],
          ["Margin Utilization (%)", { formula: "=B18/B8*100", value: 48.0 }, "Margin Req / NAV"],
          ["Excess Liquidity Buffer (%)", { formula: "=B19/B8*100", value: 52.0 }, "Excess / NAV"],
          ["TIMS Stress Loss", 190, "±15% Equity Shock"],
          ["Margin Debit Financing Rate (%)", 5.8, "OBFR + 50bps"],
          ["Margin Debit Interest Cost", { formula: "=B6*B23/100", value: 14.5 }, "Annualized Debit Int"],
          ["Short Credit Rebate Rate (%)", 4.5, "GC Rebate"],
          ["Short Credit Rebate Income", { formula: "=B7*B25/100", value: 18.0 }, "Annualized Rebate"],
          ["HTB Short Market Value", 60, "Hard-to-Borrow Specials"],
          ["HTB Borrow Fee Rate (%)", 8.5, "Avg HTB Fee"],
          ["HTB Stock Loan Fees", { formula: "=B27*B28/100", value: 5.1 }, "Annualized HTB Cost"],
          ["Net Financing & Borrow Drag (bps)", { formula: "=(B24+B29-B26)/B8*10000", value: 32.0 }, "Bps of NAV"],
          ["Rehypothecated Collateral", 300, "Pledged Customer Securities"],
          ["SEC 15c3-3 Rehypothecation Ratio (%)", { formula: "=B31/B6*100", value: 120.0 }, "<= 140% Statutory Cap"],
        ],
      },
      {
        name: "Multi_Prime_Books",
        rows: [
          ["Multi-Prime Counterparty & Strategy Allocation ($ in millions)"],
          ["Book", "Prime Broker", "Long MV", "Short MV", "Gross MV", "Net MV", "Margin Requirement", "Excess Margin", "Avg Borrow Fee (bps)"],
          ["US Tech L/S", "Goldman Sachs PB", 280, 160, { formula: "=C3+D3", value: 440 }, { formula: "=C3-D3", value: 120 }, 96, 104, 45],
          ["Healthcare & Biotech", "Morgan Stanley PB", 240, 140, { formula: "=C4+D4", value: 380 }, { formula: "=C4-D4", value: 100 }, 84, 96, 120],
          ["Industrials & Quant", "J.P. Morgan PB", 180, 100, { formula: "=C5+D5", value: 280 }, { formula: "=C5-D5", value: 80 }, 60, 60, 35],
          ["Total", "—", { formula: "=SUM(C3:C5)", value: 700 }, { formula: "=SUM(D3:D5)", value: 400 }, { formula: "=SUM(E3:E5)", value: 1100 }, { formula: "=SUM(F3:F5)", value: 300 }, { formula: "=SUM(G3:G5)", value: 240 }, { formula: "=SUM(H3:H5)", value: 260 }, "—"],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(xlsxBytes, "meridian_prime_margin.xlsx");
    const rep = runPrimeBrokerageMarginAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBeGreaterThanOrEqual(28);
    expect(rep.metrics.primeScore).toBe(100);
    expect(rep.metrics.primeGrade).toBe("A+");
    expect(rep.metrics.grossExposurePct).toBeCloseTo(220.0, 2);
    expect(rep.metrics.marginUtilizationPct).toBeCloseTo(48.0, 2);
    expect(rep.metrics.rehypothecationRatioPct).toBeCloseTo(120.0, 2);
    expect(rep.metrics.netFinancingDragBps).toBeCloseTo(32.0, 1);
    expect(rep.metrics.maxSinglePrimeSharePct).toBeCloseTo(40.0, 1);
    expect(rep.books.length).toBe(3);

    const md = renderPrimeBrokerageMarkdown(rep, { clientName: "Meridian Alpha Partners LP", engagementPeriod: "2026-12-31" });
    expect(md).toContain("30th Enterprise Super-Engine");
    expect(md).toContain("100/100 (A+)");

    const expBytes = exportPrimeBrokerageMarginAuditXlsx(rep, { clientName: "Meridian Alpha Partners LP", engagementPeriod: "2026-12-31" });
    const parsedExp = await parseXlsxBytes(expBytes, "prime_audit.xlsx");
    expect(parsedExp.sheets.map((s) => s.name)).toEqual([
      "_Crossfoot_Prime_Margin_Audit",
      "_Crossfoot_Prime_Book_Schedule",
    ]);
    const aSheet = parsedExp.sheets[0]!;
    expect(aSheet.cells.get("B10")?.formula).toBe(`=COUNTA(A21:A${20 + rep.checks.length})`);
    expect(aSheet.cells.get("B10")?.evaluatedValue).toBe(rep.checks.length);
    expect(aSheet.cells.get("B11")?.formula).toBe(`=COUNTIF(G21:G${20 + rep.checks.length},"PASS")`);
    expect(aSheet.cells.get("B11")?.evaluatedValue).toBe(rep.passCount);
    const bSheet = parsedExp.sheets[1]!;
    expect(bSheet.cells.get("E5")?.formula).toBe("=SUM(E2:E4)");
    expect(bSheet.cells.get("G5")?.formula).toBe("=SUM(G2:G4)");
  });

  test("2. Detects Active Margin Call (< 0 Excess), Rule 15c3-3 > 140% Rehypothecation Breach, > 80% Single-Prime Concentration, Extreme Gross Leverage, Formula Error & rejects non-prime workbook", async () => {
    const breachWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Prime_Breach",
          rows: [
            ["Distressed Multi-Strat Fund ($ in millions)"],
            ["Net Asset Value (NAV)", 100],
            ["Long Market Value", 300],
            ["Short Market Value", 200],
            ["Gross Market Value", 500], // 500% Gross > 450% FAIL!
            ["Gross Exposure (%)", 500.0],
            ["Portfolio Margin Requirement", 125], // > 100 NAV -> Active Margin Call!
            ["Excess Margin", -25],
            ["Margin Utilization (%)", 125.0],
            ["TIMS Stress Loss", 140], // Under-margined vs TIMS!
            ["Margin Debit Balance", 200],
            ["Rehypothecated Collateral", 310], // 155% > 140% SEC Rule 15c3-3 BREACH!
            ["SEC 15c3-3 Rehypothecation Ratio (%)", 155.0],
            ["Broken Formula", { formula: "=1/0", value: 0 }],
            ["Book", "Prime Broker", "Long MV", "Short MV", "Gross MV", "Margin Requirement"],
            ["Main Book", "Single Prime A", 270, 180, 450, 110], // 90% single-prime concentration!
            ["Side Book", "Prime B", 30, 20, 50, 15],
          ],
        },
      ]),
      "distressed_prime.xlsx",
    );
    const rep = runPrimeBrokerageMarginAudit({ xlsxModel: breachWb });
    expect(rep.overallStatus).toBe("FAIL");
    const fails = new Set(rep.checks.filter((c) => c.status === "FAIL").map((c) => c.id));
    expect(fails.has("PRIME-ERR-1")).toBe(true);
    expect(fails.has("PRIME-GROSS-EXP-CAP")).toBe(true);
    expect(fails.has("PRIME-MARGIN-CALL-GATE")).toBe(true);
    expect(fails.has("PRIME-MARGIN-UTIL-CAP")).toBe(true);
    expect(fails.has("PRIME-TIMS-STRESS-COV")).toBe(true);
    expect(fails.has("PRIME-REHYPO-15C33-CAP")).toBe(true);
    expect(fails.has("PRIME-COUNTERPARTY-CONC")).toBe(true);

    // Reject unrelated corporate SaaS workbook cleanly
    const saasWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "SaaS",
          rows: [
            ["ARR", 80000000],
            ["Net Dollar Retention", 115],
            ["Gross Margin (%)", 80],
          ],
        },
      ]),
      "saas.xlsx",
    );
    expect(runPrimeBrokerageMarginAudit({ xlsxModel: saasWb }).overallStatus).toBe("INCOMPLETE");
  });

  test("3. Parses PDF Prime Brokerage Margin Statement without double-scaling + Multi-Prime table", () => {
    const mkCell = (colIndex: number, rowLabel: string, colHeader: string, rawText: string) => {
      const parsed = parseFinancialNumber(rawText, { bannerScale: 1_000_000n })!;
      return {
        id: `p-${rowLabel}-${colIndex}`,
        page: 1,
        rowIndex: 0,
        colIndex,
        rowLabel,
        colHeader,
        rawText,
        parsed,
        bbox: { page: 1, x: 0, y: 0, w: 50, h: 10, pageWidth: 612, pageHeight: 792 },
        appliedScale: parsed.scaleMultiplier,
        scaleSource: "banner" as const,
        isSubtotal: false,
        isTotal: false,
        underlineKind: "none" as const,
        extractionConfidence: "EXACT" as const,
      };
    };
    const mkRow = (rowIndex: number, label: string, vals: Array<[number, string, string]>) => ({
      rowIndex,
      label,
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      cells: vals.map(([ci, hdr, raw]) => ({ ...mkCell(ci, label, hdr, raw), rowIndex })),
    });
    const pdf: PdfExtractionResult = {
      fileName: "london_pb_statement.pdf",
      sha256Hex: "3".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      allNumericCells: [],
      warnings: [],
      tables: [
        {
          id: "T1",
          page: 1,
          title: "EuroQuant Fund — Prime Margin Summary (EUR in millions)",
          bannerScale: 1_000_000n,
          bannerText: "(EUR in millions)",
          headers: ["FY2026"],
          rows: [
            mkRow(0, "Net Asset Value (NAV)", [[0, "FY2026", "200"]]),
            mkRow(1, "Long Market Value", [[0, "FY2026", "260"]]),
            mkRow(2, "Short Market Value", [[0, "FY2026", "140"]]),
            mkRow(3, "Gross Market Value", [[0, "FY2026", "400"]]),
            mkRow(4, "Net Market Value", [[0, "FY2026", "120"]]),
            mkRow(5, "Gross Exposure (%)", [[0, "FY2026", "200.0%"]]),
            mkRow(6, "Portfolio Margin Requirement", [[0, "FY2026", "90"]]),
            mkRow(7, "Excess Margin", [[0, "FY2026", "110"]]),
            mkRow(8, "Margin Utilization (%)", [[0, "FY2026", "45.0%"]]),
          ],
        },
      ],
      narrativeClaims: [],
    };
    const rep = runPrimeBrokerageMarginAudit({ pdfModel: pdf });
    expect(rep.sourceKind).toBe("pdf");
    expect(rep.metrics.currency).toBe("EUR");
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.netAssetValue).toBeCloseTo(200e6, -3);
    expect(rep.metrics.grossMarketValue).toBeCloseTo(400e6, -3);
  });

  test("4. CLI `crossfoot prime` executes end-to-end (--json, --out-xlsx, --out-memo, --max-rehypo-pct, flag guards)", () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-prime-cli-"));
    try {
      const inPath = join(dir, "prime_model.xlsx");
      const outXlsx = join(dir, "prime_out.xlsx");
      const outMemo = join(dir, "prime_out.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "Prime_Summary",
            rows: [
              ["Net Asset Value (NAV)", 200000000],
              ["Long Market Value", 250000000],
              ["Short Market Value", 150000000],
              ["Gross Market Value", 400000000],
              ["Portfolio Margin Requirement", 90000000],
              ["Excess Margin", 110000000],
              ["Margin Debit Balance", 100000000],
              ["Rehypothecated Collateral", 125000000],
            ],
          },
        ]),
      );

      const okRes = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "prime",
          inPath,
          "--client",
          "Apex Multi-Strat",
          "--period",
          "2026-12-31",
          "--out-xlsx",
          outXlsx,
          "--out-memo",
          outMemo,
          "--json",
          "--fail-on-red",
        ],
        { cwd: process.cwd(), encoding: "utf-8" },
      );
      expect(okRes.status).toBe(0);
      const parsed = JSON.parse(okRes.stdout) as { overallStatus: string; metrics: { rehypothecationRatioPct: number } };
      expect(parsed.overallStatus).toBe("PASS");
      expect(parsed.metrics.rehypothecationRatioPct).toBeCloseTo(125.0, 2);
      expect(readFileSync(outMemo, "utf-8")).toContain("Apex Multi-Strat");
      expect(readFileSync(outXlsx).length).toBeGreaterThan(1000);

      // Tightened --max-rehypo-pct 120 -> 125% fails -> exit 2!
      const breachRes = spawnSync(
        "bun",
        ["run", "packages/cli/src/index.ts", "prime", inPath, "--max-rehypo-pct", "120", "--fail-on-red"],
        { cwd: process.cwd(), encoding: "utf-8" },
      );
      expect(breachRes.status).toBe(2);

      // Reject unknown flag & empty --client
      expect(spawnSync("bun", ["run", "packages/cli/src/index.ts", "prime", inPath, "--bogus", "1"], { cwd: process.cwd() }).status).toBe(1);
      expect(spawnSync("bun", ["run", "packages/cli/src/index.ts", "prime", inPath, "--client", "  "], { cwd: process.cwd() }).status).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("5. All 10 new HISTORIC v15.2.0 *_ADD Canonical Functions (1,650 Fns!) evaluate with exact Calc parity & strict guards", () => {
    const ctx: EvalContext = {
      currentSheet: "Sheet1",
      getCellValue: () => ({ status: "OK", value: null }),
      getSheetIndex: (s) => (s.toLowerCase() === "sheet1" ? 1 : undefined),
    };

    // Banker's rounding half-to-even ties!
    expect(evaluateFormula("=ROUNDBANK_ADD(2.5,0)", ctx)).toEqual({ status: "OK", value: 2 });
    expect(evaluateFormula("=ROUNDBANK_ADD(3.5,0)", ctx)).toEqual({ status: "OK", value: 4 });
    expect(evaluateFormula("=ROUNDBANK_ADD(3.24,1)", ctx)).toEqual({ status: "OK", value: 3.2 });
    const gdur = evaluateFormula("=G_DURATION_ADD(0.04,1000,1500)", ctx);
    expect(gdur.status).toBe("OK");
    expect(Math.abs(Number(gdur.value) - Math.log(1.5) / Math.log(1.04))).toBeLessThan(1e-9);
    expect(evaluateFormula("=WEEKNUM_OOO_ADD(DATE(2026,6,15),2)", ctx)).toEqual({ status: "OK", value: 25 });
    expect(evaluateFormula("=USDOLLAR_ADD(1650.25,2)", ctx)).toEqual({ status: "OK", value: "$1,650.25" });
    expect(evaluateFormula("=PERMUTA_ADD(7,3)", ctx)).toEqual({ status: "OK", value: 343 });
    expect(evaluateFormula("=CEILING.XCL_ADD(27.3,5)", ctx)).toEqual({ status: "OK", value: 30 });
    expect(evaluateFormula("=FLOOR.XCL_ADD(27.8,5)", ctx)).toEqual({ status: "OK", value: 25 });
    const bs = evaluateFormula('=OPT_BS_ADD(105,0.25,0.04,0,1,100,"c")', ctx);
    expect(bs.status).toBe("OK");
    expect(Number(bs.value)).toBeGreaterThan(14.5);
    const delta = evaluateFormula('=OPT_BS_GREEKS_ADD(105,0.25,0.04,0,1,100,"c","d")', ctx);
    expect(delta.status).toBe("OK");
    expect(Number(delta.value)).toBeGreaterThan(0.65);
    const bp = evaluateFormula("=B_ADD(10,0.4,2,4)", ctx);
    expect(bp.status).toBe("OK");
    expect(Math.abs(Number(bp.value) - 0.586745856)).toBeLessThan(1e-8);

    // Strict guards
    expect(evaluateFormula("=PERMUTA_ADD(TRUE,2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=CEILING.XCL_ADD(5,-2)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=FLOOR.XCL_ADD(5,0)", ctx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });
    expect(evaluateFormula("=B_ADD(10,0.4,5,3)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=USDOLLAR_ADD(TRUE,2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=PERMUTA_ADD(HSTACK(3,1/0),2)", ctx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });
  });
});
