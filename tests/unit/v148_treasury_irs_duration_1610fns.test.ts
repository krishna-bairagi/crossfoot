import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  parseFinancialNumber,
  renderTreasuryIrsMarkdown,
  runTreasuryIrsDurationAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  exportTreasuryIrsAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v14.8.0 — 1,610 Canonical Functions & 26th Enterprise Super-Engine (Institutional Treasury Cash Pooling, IRS / SOFR Curve & Duration / DV01 / Convexity)", () => {
  test("1. Clean $2.0B Corporate Treasury Cash Pool, IRS/SOFR Hedge, CSA Collateral, Duration/DV01/Convexity & 4-Instrument Book -> 100/100 (A+) + live-formula 2-tab .xlsx", async () => {
    // Exact math ($ in millions; DV01 in $ raw):
    // Cash & Liquidity:
    //   Unrestricted Cash = $400M, Restricted Cash = $50M -> Gross Cash = $450M (Trapped = 11.11% <= 25%)
    //   Undrawn Revolver = $600M -> Available Liquidity = $1,000M
    //   Notional Cash Pool: Gross Pooled Cash = $320M, Pooled Overdrafts = $70M -> Net Cash Pool = $250M
    //   Short-Term Debt / CP = $400M -> Liquidity Coverage = 1000 / 400 = 2.50x (>= 1.25x)
    // Debt & IRS Hedging:
    //   Fixed-Rate Debt = $1,000M, Floating-Rate Debt = $1,000M -> Gross Debt = $2,000M
    //   Pay-Fixed IRS Notional = $600M, Receive-Fixed IRS Notional = $100M -> Net Pay-Fixed IRS = $500M
    //   Post-Swap Fixed Debt = $1,500M (75.00% in [50%, 110%]), Post-Swap Floating Debt = $500M
    //   SOFR = 5.00%, Credit Spread = 175 bps -> All-In Floating Rate = 6.75%
    //   Swap Fixed Rate = 3.80%, Annualized Pay-Fixed IRS Net Carry = $600M * (5.00% - 3.80%) = $7.20M
    //   Swap Asset MtM = $35M, Swap Liability MtM = $10M -> Net Swap MtM = $25M
    //   CSA Threshold = $15M -> Required Collateral = $20M <= Collateral Posted $22M
    // Duration, DV01 & Convexity:
    //   Portfolio Yield = 5.00% (semiannual freq = 2), Macaulay Duration = 4.6125 yrs
    //   Modified Duration = 4.6125 / (1 + 0.05/2) = 4.50 yrs (<= 8.0 yrs)
    //   Portfolio DV01 = $2,000,000,000 * 4.50 * 0.0001 = $900,000
    //   Convexity = 26.0 -> +100 bps Shock = (-4.50 * 0.01 + 0.5 * 26 * 0.0001) * 100 = -4.50% + 0.13% = -4.37%
    //   +100 bps Annual Interest Expense Sensitivity = $500M * 1% = $5.00M
    const bytes = buildCleanXlsxBytes([
      {
        name: "Treasury_IRS_Risk",
        rows: [
          ["Meridian Global Treasury — Cash Pool, IRS & Duration Pack ($ in millions)", "Q4 2026"],
          ["Unrestricted Cash", 400],
          ["Restricted Cash", 50],
          ["Total Gross Cash", { formula: "=B2+B3", value: 450 }],
          ["Trapped Cash Share (%)", { formula: "=B3/B4*100", value: 11.1111 }],
          ["Undrawn Revolving Credit", 600],
          ["Total Available Liquidity", { formula: "=B2+B6", value: 1000 }],
          ["Gross Pooled Cash", 320],
          ["Pooled Overdrafts", 70],
          ["Net Cash Pool Position", { formula: "=B8-B9", value: 250 }],
          ["Short-Term Debt Maturities", 400],
          ["Short-Term Liquidity Coverage", { formula: "=B7/B11", value: 2.5 }],
          ["Fixed-Rate Debt", 1000],
          ["Floating-Rate Debt", 1000],
          ["Total Gross Debt", { formula: "=B13+B14", value: 2000 }],
          ["Pay-Fixed IRS Notional", 600],
          ["Receive-Fixed IRS Notional", 100],
          ["Net Pay-Fixed IRS Notional", { formula: "=B16-B17", value: 500 }],
          ["Post-Swap Fixed Debt", { formula: "=B13+B18", value: 1500 }],
          ["Post-Swap Floating Debt", { formula: "=B14-B18", value: 500 }],
          ["Post-Swap Fixed Debt Share (%)", { formula: "=B19/B15*100", value: 75.0 }],
          ["SOFR Benchmark Rate (%)", 5.0],
          ["Credit Spread (bps)", 175],
          ["All-In Floating Rate (%)", { formula: "=B22+B23/100", value: 6.75 }],
          ["Swap Fixed Rate (%)", 3.8],
          ["Annualized Net Swap Carry", { formula: "=B18*(B22-B25)/100", value: 6.0 }],
          ["Swap Asset Fair Value", 35],
          ["Swap Liability Fair Value", 10],
          ["Net Swap MtM", { formula: "=B27-B28", value: 25 }],
          ["CSA Threshold", 15],
          ["CSA Collateral Held", 22],
          ["Portfolio Yield (%)", 5.0],
          ["Compounding Frequency", 2],
          ["Macaulay Duration (yrs)", 4.6125],
          ["Modified Duration (yrs)", { formula: "=B34/(1+B32/100/B33)", value: 4.5 }],
          ["Portfolio DV01 ($)", 900000],
          ["Portfolio Convexity", 26.0],
          ["+100 bps Parallel Rate Shock (%)", { formula: "=(-B35*0.01+0.5*B37*0.0001)*100", value: -4.37 }],
          ["+100 bps Annual Interest Sensitivity", { formula: "=B20*0.01", value: 5.0 }],
          [],
          ["Instrument", "Type", "Notional ($M)", "Coupon (%)", "Mod Duration", "DV01 ($)", "MtM ($M)"],
          ["2031 Senior Notes", "Fixed Debt", 1000, 5.25, 4.8, 480000, 1005],
          ["Term Loan B (SOFR+175)", "Floating Debt", 1000, 6.75, 0.25, 25000, 1000],
          ["5Y Pay-Fixed IRS #1", "Pay-Fixed IRS", 600, 3.8, 4.5, 270000, 35],
          ["Total Book", "Summary", 2600, 5.3, 3.2, 1000000, 2040],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "meridian_treasury_irs.xlsx");
    const report = runTreasuryIrsDurationAudit({ xlsxModel: wb });

    expect(report.version).toBe(CROSSFOOT_VERSION);
    expect(report.overallStatus).toBe("PASS");
    expect(report.failCount).toBe(0);
    expect(report.warningCount).toBe(0);
    expect(report.metrics.treasuryScore).toBe(100);
    expect(report.metrics.treasuryGrade).toBe("A+");
    expect(report.metrics.availableLiquidity).toBeCloseTo(1_000_000_000, 0);
    expect(report.metrics.postSwapFixedPct).toBeCloseTo(75.0, 2);
    expect(report.metrics.modifiedDurationYrs).toBeCloseTo(4.5, 3);
    expect(report.metrics.dv01).toBeCloseTo(900_000, 0);
    expect(report.metrics.instrumentCount).toBe(3);
    expect(report.checks.length).toBeGreaterThanOrEqual(21);

    // Export 2-tab live-formula .xlsx & verify live formulas
    const exported = exportTreasuryIrsAuditXlsx(report, {
      clientName: "Meridian Global Treasury",
      engagementPeriod: "Q4 2026",
    });
    const expWb = await parseXlsxBytes(exported, "out.xlsx");
    expect(expWb.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Treasury_IRS_Audit", "_Crossfoot_Swap_Debt_Book"]);
    expect(Array.from(expWb.sheets[0]!.cells.values()).some((c) => c.formula?.startsWith("=COUNTA("))).toBe(true);
    expect(Array.from(expWb.sheets[0]!.cells.values()).some((c) => c.formula?.startsWith("=COUNTIF("))).toBe(true);
    expect(Array.from(expWb.sheets[1]!.cells.values()).some((c) => c.formula?.startsWith("=SUM("))).toBe(true);

    // Markdown memo check
    const md = renderTreasuryIrsMarkdown(report, { clientName: "Meridian Global Treasury" });
    expect(md).toContain("| ID | Category | Proof | Expected | Actual | Status | Cells | Detail |");
    expect(md).toContain("100/100 (A+)");
    expect(md).toContain("2031 Senior Notes");
  });

  test("2. Adverse Over-Hedging (>110%), Trapped Cash (>50%), ST Coverage <1x, ModDur > MacDur Contradiction & CSA Deficit -> FAIL <= 40 (F)", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Treasury_IRS",
        rows: [
          ["Adverse Treasury Model ($ in millions)"],
          ["Unrestricted Cash", 100],
          ["Restricted Cash", 150], // 60% trapped cash > 50% CRITICAL FAIL!
          ["Total Gross Cash", 250],
          ["Undrawn Revolving Credit", 50],
          ["Total Available Liquidity", 150],
          ["Short-Term Debt Maturities", 250], // 0.60x coverage < 1.00x CRITICAL FAIL!
          ["Fixed-Rate Debt", 600],
          ["Floating-Rate Debt", 400],
          ["Total Gross Debt", 1000],
          ["Pay-Fixed IRS Notional", 700], // Post-swap fixed = 1300 / 1000 = 130% > 110% SPECULATIVE OVER-HEDGE!
          ["Post-Swap Fixed Debt", 1300],
          ["Post-Swap Fixed Debt Share (%)", 130.0],
          ["Swap Asset Fair Value", 40],
          ["CSA Threshold", 10],
          ["CSA Collateral Held", 12], // Deficit $18M FAIL!
          ["Portfolio Yield (%)", 5.5],
          ["Macaulay Duration (yrs)", 4.0],
          ["Modified Duration (yrs)", 5.2], // > MacDur contradiction FAIL!
          ["+100 bps Parallel Rate Shock (%)", -1.0], // Contradicts -5.2% FAIL!
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "adverse_treasury.xlsx");
    const rep = runTreasuryIrsDurationAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.failCount).toBeGreaterThanOrEqual(6);
    expect(rep.metrics.treasuryScore).toBeLessThanOrEqual(40);
    expect(rep.metrics.treasuryGrade).toBe("F");
    expect(rep.checks.some((c) => /Trapped Cash Concentration/i.test(c.title) && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => /Liquidity Coverage Floor/i.test(c.title) && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => /Policy Band/i.test(c.title) && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => /CSA Asset-Side Collateral Held/i.test(c.title) && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => /Modified Duration <= Macaulay Duration/i.test(c.title) && c.status === "FAIL")).toBe(true);
  });

  test("3. Fail-Closed Formula Integrity Gate & Non-Treasury Corporate P&L Rejection (INCOMPLETE)", async () => {
    const errWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Treasury_IRS",
          rows: [
            ["Total Gross Debt ($M)", 1000],
            ["Modified Duration (yrs)", 4.5],
            ["Portfolio DV01 ($)", { formula: "=1/0" }],
          ],
        },
      ]),
      "err_treasury.xlsx",
    );
    const errRep = runTreasuryIrsDurationAudit({ xlsxModel: errWb });
    expect(errRep.overallStatus).toBe("FAIL");
    expect(errRep.checks.some((c) => c.kind === "TREASURY_EVAL_ERROR" && c.status === "FAIL")).toBe(true);
    expect(errRep.metrics.treasuryScore).toBeLessThanOrEqual(40);

    const corpWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Income_Statement",
          rows: [
            ["Acme Retail Corp ($M)", "FY2026"],
            ["Revenue", 900],
            ["Cost of Sales", 520],
            ["EBITDA", 180],
            ["Net Income", 95],
          ],
        },
      ]),
      "corp_retail.xlsx",
    );
    const corpRep = runTreasuryIrsDurationAudit({ xlsxModel: corpWb });
    expect(corpRep.overallStatus).toBe("INCOMPLETE");
    expect(corpRep.checks.length).toBe(0);
    expect(corpRep.metrics.treasuryScore).toBe(0);
  });

  test("4. Multi-Instrument PDF Treasury Parity (EUR) & CLI `crossfoot treasury` E2E", async () => {
    const bbox = { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 };
    let seq = 1;
    const mkCell = (rawText: string, colIndex = 0, appliedScale = 1_000_000n) => ({
      id: `tr-${seq++}`,
      page: 1,
      rowIndex: 0,
      colIndex,
      rowLabel: "",
      colHeader: "",
      rawText,
      parsed: parseFinancialNumber(rawText, { bannerScale: appliedScale }) ?? parseFinancialNumber("0")!,
      appliedScale,
      scaleSource: (appliedScale > 1n ? "banner" : "none") as "banner" | "none",
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      extractionConfidence: "EXACT" as const,
      bbox,
    });
    const mkRow = (rowIndex: number, label: string, cells: ReturnType<typeof mkCell>[]) => ({
      rowIndex,
      label,
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      cells,
    });
    const pdfDoc: PdfExtractionResult = {
      fileName: "euro_treasury_irs.pdf",
      sha256Hex: "c".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      narrativeClaims: [],
      allNumericCells: [],
      warnings: [],
      tables: [
        {
          id: "t1",
          page: 1,
          title: "Euro Corporate Debt & Swap Book (EUR millions)",
          bannerScale: 1_000_000n,
          headers: ["Instrument", "Notional (EUR M)", "Rate (%)", "Mod Duration", "DV01 (EUR)"],
          rows: [
            mkRow(0, "2030 Senior Bond", [mkCell("€600", 0), mkCell("3.50%", 1, 1n), mkCell("4.00", 2, 1n), mkCell("240,000", 3, 1n)]),
            mkRow(1, "Floating Term Loan", [mkCell("€400", 0), mkCell("4.50%", 1, 1n), mkCell("0.25", 2, 1n), mkCell("10,000", 3, 1n)]),
          ],
        },
        {
          id: "t2",
          page: 1,
          title: "Treasury Hedge Summary (EUR millions)",
          bannerScale: 1_000_000n,
          headers: ["FY2026"],
          rows: [
            mkRow(0, "Fixed-Rate Debt", [mkCell("€600", 0)]),
            mkRow(1, "Floating-Rate Debt", [mkCell("€400", 0)]),
            mkRow(2, "Total Gross Debt", [mkCell("€1,000", 0)]),
            mkRow(3, "Pay-Fixed IRS Notional", [mkCell("€200", 0)]),
            mkRow(4, "Post-Swap Fixed Debt", [mkCell("€800", 0)]),
            mkRow(5, "Post-Swap Fixed Debt Share (%)", [mkCell("80.0%", 0, 1n)]),
          ],
        },
      ],
    };

    const pdfRep = runTreasuryIrsDurationAudit({ pdfModel: pdfDoc });
    expect(pdfRep.sourceKind).toBe("pdf");
    expect(pdfRep.overallStatus).toBe("PASS");
    expect(pdfRep.metrics.currency).toBe("EUR");
    expect(pdfRep.metrics.instrumentCount).toBe(2);

    const tmp = mkdtempSync(join(tmpdir(), "cf-treasury-cli-"));
    try {
      const inPath = join(tmp, "tr_cli.xlsx");
      const outXlsx = join(tmp, "tr_out.xlsx");
      const outMemo = join(tmp, "tr_out.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "Treasury_IRS",
            rows: [
              ["Treasury Summary ($ in millions)"],
              ["Fixed-Rate Debt", 700],
              ["Floating-Rate Debt", 300],
              ["Total Gross Debt", 1000],
              ["Pay-Fixed IRS Notional", 100],
              ["Post-Swap Fixed Debt", 800],
              ["Post-Swap Fixed Debt Share (%)", 80.0],
              ["Modified Duration (yrs)", 4.0],
              ["Portfolio DV01 ($)", 400000],
            ],
          },
        ]),
      );
      const code = await runCli([
        "treasury",
        inPath,
        "--min-fixed-pct",
        "60",
        "--max-hedge-pct",
        "105",
        "--max-duration-yrs",
        "6.5",
        "--max-trapped-cash-pct",
        "20",
        "--min-liquidity-cov",
        "1.5",
        "--currency",
        "USD",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--fail-on-red",
      ]);
      expect(code).toBe(0);
      expect(readFileSync(outMemo, "utf-8")).toContain("100/100 (A+)");
      const expWb = await parseXlsxBytes(readFileSync(outXlsx), "tr_out.xlsx");
      expect(expWb.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Treasury_IRS_Audit", "_Crossfoot_Swap_Debt_Book"]);

      // Reject unknown flag
      expect(await runCli(["treasury", inPath, "--max-te-pct", "5"])).toBe(1);
    } finally {
      rmSync(tmp, { recursive: true, force: true });
    }
  });

  test("5. All +10 v14.8.0 Calc-24.2-native *_ADD Aggregate, Text & Reference-Meta handlers (1,610 Canonical Functions!) + strict guards", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Data",
        rows: [
          ["SOFR", 100],
          ["IRS", 200],
          ["Swap", 300],
          ["Cap", 400],
        ],
      },
      {
        name: "Sheet2",
        rows: [["Other", 999]],
      },
      {
        name: "Tests",
        rows: [
          ["SUBTOTAL_ADD", { formula: "=SUBTOTAL_ADD(1, Data!B1:B4)" }], // 250
          ["AGGREGATE_ADD", { formula: "=AGGREGATE_ADD(14, 6, Data!B1:B4, 2)" }], // 300
          ["CONCAT_ADD", { formula: '=CONCAT_ADD("SOFR","+","175")' }], // "SOFR+175"
          ["TEXTJOIN_ADD", { formula: '=TEXTJOIN_ADD("-", TRUE, "USD", "", "5Y", "IRS")' }], // "USD-5Y-IRS"
          ["ISFORMULA_ADD", { formula: "=ISFORMULA_ADD(B1)" }], // true
          ["ISREF_ADD", { formula: "=ISREF_ADD(Data!B1:B4)" }], // true
          ["FORMULATEXT_ADD", { formula: "=FORMULATEXT_ADD(B1)" }], // "=SUBTOTAL_ADD(1, Data!B1:B4)"
          ["SHEET_ADD", { formula: "=SHEET_ADD(Data!B1)" }], // 1
          ["SHEETS_ADD", { formula: "=SHEETS_ADD(Data!A1:B4)" }], // 1
          ["AREAS_ADD", { formula: "=AREAS_ADD(Data!A1:B4)" }], // 1
          ["ERR_3D_SUB", { formula: "=SUBTOTAL_ADD(9, Data:Sheet2!B1:B2)" }], // #VALUE!
          ["ERR_BOOL_AGG", { formula: "=AGGREGATE_ADD(TRUE, 6, Data!B1:B4)" }], // #VALUE!
          ["ERR_EMPTY_TJ", { formula: '=TEXTJOIN_ADD("-", , "A", "B")' }], // #VALUE!
          ["ERR_LAMBDA_SHT", { formula: "=SHEET_ADD(LAMBDA(x, x))" }], // #VALUE!
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "v148_treasury_add.xlsx");
    const sheet = wb.sheets.find((s) => s.name === "Tests")!;
    const val = (addr: string) => {
      const c = sheet.cells.get(addr);
      return c?.evaluatedValue !== undefined ? c.evaluatedValue : c?.cachedValue;
    };
    const err = (addr: string) => {
      const c = sheet.cells.get(addr);
      if (c?.staleCheckStatus !== "EVAL_ERROR") return undefined;
      const sf = wb.structuralFindings.find((f) => f.kind === "FORMULA_ERROR" && f.sheet === "Tests" && f.address === addr);
      return sf?.detail?.match(/#[A-Z0-9/!?]+/)?.[0] ?? "EVAL_ERROR";
    };

    expect(val("B1")).toBe(250);
    expect(val("B2")).toBe(300);
    expect(val("B3")).toBe("SOFR+175");
    expect(val("B4")).toBe("USD-5Y-IRS");
    expect(val("B5")).toBe(true);
    expect(val("B6")).toBe(true);
    expect(val("B7")).toBe("=SUBTOTAL_ADD(1, Data!B1:B4)");
    expect(val("B8")).toBe(1);
    expect(val("B9")).toBe(1);
    expect(val("B10")).toBe(1);
    expect(err("B11")).toBe("#VALUE!");
    expect(err("B12")).toBe("#VALUE!");
    expect(err("B13")).toBe("#VALUE!");
    expect(err("B14")).toBe("#VALUE!");
  });
});
