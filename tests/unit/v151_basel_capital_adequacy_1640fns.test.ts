import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  CROSSFOOT_VERSION,
  parseFinancialNumber,
  renderBaselCapitalMarkdown,
  runBaselCapitalAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportBaselCapitalAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v15.1.0 — Enterprise Super-Engine #29 (Basel III / IV Capital Adequacy, RWA Floor, SLR/LCR/NSFR & CCAR) + 1,640 Canonical Functions", () => {
  test("1. Full Institutional G-SIB Basel III / IV Pillar 3 + CCAR + 4-Segment RWA Workbook passes 100/100 (A+) & exports live 2-tab .xlsx", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    // Scale: $ in millions (banner)
    // Common Equity = 185,000; Regulatory Deductions = 25,000 -> CET1 = 160,000
    // AT1 = 20,000 -> Tier 1 = 180,000; Tier 2 = 30,000 -> Total Capital = 210,000
    // Credit RWA = 800,000; Market RWA = 120,000; Op RWA = 160,000; CVA RWA = 20,000 -> Total RWA = 1,100,000
    // Standardized RWA = 1,450,000 -> 72.5% Output Floor RWA = 1,051,250 (Total RWA 1,100,000 >= 1,051,250 PASS!)
    // Total Assets = 2,200,000 -> RWA Density = 50.00%
    // CET1 Ratio = 160,000 / 1,100,000 = 14.5455%
    // Tier 1 Ratio = 180,000 / 1,100,000 = 16.3636%
    // Total Capital Ratio = 210,000 / 1,100,000 = 19.0909%
    // SCB = 4.00%, G-SIB = 2.50%, CCyB = 0.00% -> Required CET1 = 4.5 + 4.0 + 2.5 = 11.00%, Headroom = +355 bps!
    // Total Leverage Exposure = 2,600,000 -> SLR = 180,000 / 2,600,000 = 6.9231%
    // HQLA = 640,000; Net Cash Outflows = 500,000 -> LCR = 128.00%
    // ASF = 1,420,000; RSF = 1,200,000 -> NSFR = 118.33%
    // CCAR Stressed CET1 = 10.95%, Drawdown = 360 bps, 4Q Planned Dividend Add-On = 0.40% -> Implied SCB = 4.00%
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "Basel_Pillar3_Capital",
        rows: [
          ["Meridian Global Bancorp — Basel III / IV Pillar 3 Capital & Liquidity Summary ($ in millions)", "", ""],
          ["Metric", "FY2026", "Notes"],
          ["Common Stockholders' Equity", 185000, "GAAP Common Equity"],
          ["Regulatory Deductions", 25000, "Goodwill, Intangibles & DTAs"],
          ["CET1 Capital", { formula: "=B3-B4", value: 160000 }, "Common Equity Tier 1"],
          ["Additional Tier 1 Capital", 20000, "Perpetual Preferred / AT1 CoCo"],
          ["Tier 1 Capital", { formula: "=B5+B6", value: 180000 }, "CET1 + AT1"],
          ["Tier 2 Capital", 30000, "Subordinated Debt + Qualifying ACL"],
          ["Total Regulatory Capital", { formula: "=B7+B8", value: 210000 }, "Tier 1 + Tier 2"],
          ["Credit Risk RWA", 800000, "IRB + Standardized Credit"],
          ["Market Risk RWA", 120000, "FRTB Trading Book"],
          ["Operational Risk RWA", 160000, "SMA Operational Risk"],
          ["CVA Risk RWA", 20000, "BA-CVA / SA-CVA"],
          ["Total RWA", { formula: "=SUM(B10:B13)", value: 1100000 }, "Total Risk-Weighted Assets"],
          ["Standardized RWA", 1450000, "Basel IV Standardized Benchmark"],
          ["Output Floor RWA", { formula: "=B15*0.725", value: 1051250 }, "72.5% Output Floor"],
          ["Total Consolidated Assets", 2200000, "Balance Sheet Total Assets"],
          ["RWA Density (%)", { formula: "=B14/B17*100", value: 50.0 }, "Total RWA / Total Assets"],
          ["CET1 Ratio (%)", { formula: "=B5/B14*100", value: 14.545454545454545 }, "CET1 / Total RWA"],
          ["Tier 1 Capital Ratio (%)", { formula: "=B7/B14*100", value: 16.363636363636363 }, "Tier 1 / Total RWA"],
          ["Total Capital Ratio (%)", { formula: "=B9/B14*100", value: 19.09090909090909 }, "Total Cap / Total RWA"],
          ["Stress Capital Buffer (%)", 4.0, "Fed CCAR SCB"],
          ["G-SIB Surcharge (%)", 2.5, "Method 2 G-SIB"],
          ["Countercyclical Buffer (%)", 0.0, "CCyB"],
          ["Required All-In CET1 Ratio (%)", { formula: "=4.5+B22+B23+B24", value: 11.0 }, "4.5% + SCB + G-SIB + CCyB"],
          ["CET1 MDA Headroom (bps)", { formula: "=(B19-B25)*100", value: 354.5454545454545 }, "Headroom above MDA"],
          ["Total Leverage Exposure", 2600000, "On + Off-BS SLR Exposure"],
          ["Supplementary Leverage Ratio (%)", { formula: "=B7/B27*100", value: 6.923076923076923 }, "Tier 1 / SLR Exposure"],
          ["High-Quality Liquid Assets (HQLA)", 640000, "Level 1 + Level 2A/2B"],
          ["Total 30-Day Net Cash Outflows", 500000, "LCR Denominator"],
          ["Liquidity Coverage Ratio (%)", { formula: "=B29/B30*100", value: 128.0 }, "HQLA / Net Outflows"],
          ["Available Stable Funding (ASF)", 1420000, "NSFR Numerator"],
          ["Required Stable Funding (RSF)", 1200000, "NSFR Denominator"],
          ["Net Stable Funding Ratio (%)", { formula: "=B32/B33*100", value: 118.33333333333333 }, "ASF / RSF"],
          ["Severely Adverse Min Stressed CET1 (%)", 10.95, "CCAR 9Q Trough"],
          ["Peak-to-Trough CET1 Drawdown (bps)", { formula: "=(B19-B35)*100", value: 359.5454545454545 }, "Drawdown bps"],
          ["4Q Planned Dividend Add-On (%)", 0.4, "Planned Common Dividends"],
        ],
      },
      {
        name: "RWA_Segment_Schedule",
        rows: [
          ["Portfolio RWA Decomposition ($ in millions)"],
          ["Portfolio Segment", "Approach", "Exposure (EAD)", "Avg Risk Weight (%)", "Modeled RWA", "Standardized RWA", "Floor-Adjusted RWA", "Allocated CET1"],
          ["Wholesale & Corporate", "A-IRB", 1000000, 50.0, { formula: "=C3*D3/100", value: 500000 }, 650000, { formula: "=MAX(E3,F3*0.725)", value: 500000 }, 72727],
          ["Retail Mortgages & Cards", "R-IRB", 750000, 40.0, { formula: "=C4*D4/100", value: 300000 }, 400000, { formula: "=MAX(E4,F4*0.725)", value: 300000 }, 43636],
          ["Markets & Trading Book", "FRTB-IMA", 240000, 50.0, { formula: "=C5*D5/100", value: 120000 }, 160000, { formula: "=MAX(E5,F5*0.725)", value: 120000 }, 17455],
          ["Operational & CVA Risk", "SMA/CVA", 180000, 100.0, { formula: "=C6*D6/100", value: 180000 }, 240000, { formula: "=MAX(E6,F6*0.725)", value: 180000 }, 26182],
          ["Total", "—", { formula: "=SUM(C3:C6)", value: 2170000 }, 50.69, { formula: "=SUM(E3:E6)", value: 1100000 }, { formula: "=SUM(F3:F6)", value: 1450000 }, { formula: "=SUM(G3:G6)", value: 1100000 }, { formula: "=SUM(H3:H6)", value: 160000 }],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(xlsxBytes, "meridian_basel_pillar3.xlsx");
    const report = runBaselCapitalAudit({ xlsxModel: wb });

    expect(report.overallStatus).toBe("PASS");
    expect(report.failCount).toBe(0);
    expect(report.warningCount).toBe(0);
    expect(report.passCount).toBeGreaterThanOrEqual(25);
    expect(report.metrics.baselScore).toBe(100);
    expect(report.metrics.baselGrade).toBe("A+");
    expect(report.metrics.cet1Capital).toBeCloseTo(160e9, -6);
    expect(report.metrics.cet1RatioPct).toBeCloseTo(14.5455, 2);
    expect(report.metrics.requiredCet1Pct).toBeCloseTo(11.0, 2);
    expect(report.metrics.cet1HeadroomBps).toBeCloseTo(354.55, 1);
    expect(report.metrics.lcrPct).toBeCloseTo(128.0, 2);
    expect(report.metrics.nsfrPct).toBeCloseTo(118.33, 2);
    expect(report.segments.length).toBe(4);

    const md = renderBaselCapitalMarkdown(report, { clientName: "Meridian Global Bancorp", engagementPeriod: "FY2026" });
    expect(md).toContain("Basel III / IV Bank Capital Adequacy");
    expect(md).toContain("Meridian Global Bancorp");
    expect(md).toContain("100/100 (A+)");

    // Verify 2-tab live-formula export parses back cleanly with exact live formulas!
    const expBytes = exportBaselCapitalAuditXlsx(report, { clientName: "Meridian Global Bancorp", engagementPeriod: "FY2026" });
    const parsedExp = await parseXlsxBytes(expBytes, "basel_audit.xlsx");
    expect(parsedExp.sheets.map((s) => s.name)).toEqual([
      "_Crossfoot_Basel_Capital_Audit",
      "_Crossfoot_Basel_RWA_Schedule",
    ]);
    const auditSheet = parsedExp.sheets[0]!;
    expect(auditSheet.cells.get("B10")?.formula).toBe(`=COUNTA(A21:A${20 + report.checks.length})`);
    expect(auditSheet.cells.get("B10")?.evaluatedValue).toBe(report.checks.length);
    expect(auditSheet.cells.get("B11")?.formula).toBe(`=COUNTIF(G21:G${20 + report.checks.length},"PASS")`);
    expect(auditSheet.cells.get("B11")?.evaluatedValue).toBe(report.passCount);
    const schedSheet = parsedExp.sheets[1]!;
    expect(schedSheet.cells.get("C6")?.formula).toBe("=SUM(C2:C5)");
    expect(schedSheet.cells.get("D6")?.formula).toBe("=IF(C6>0,H6/C6,0)");
    expect(schedSheet.cells.get("H6")?.formula).toBe("=SUM(H2:H5)");
  });

  test("2. Detects MDA Trigger Breach, Binding Basel IV 72.5% Output Floor Understatement, LCR/NSFR < 100%, CCAR < 4.5%, Formula Error & rejects non-bank model", async () => {
    const breachBytes = buildCleanXlsxBytes([
      {
        name: "Basel_Stress",
        rows: [
          ["Stressed Regional Bank ($ in millions)"],
          ["CET1 Capital", 8000],
          ["Additional Tier 1 Capital", 1000],
          ["Tier 1 Capital", 9000],
          ["Tier 2 Capital", 1500],
          ["Total Regulatory Capital", 10500],
          ["Total RWA", 100000], // Understates 72.5% Output Floor of 150,000 * 72.5% = 108,750!
          ["Standardized RWA", 150000],
          ["CET1 Ratio (%)", 8.0], // Below Required 4.5 + 3.5 + 1.0 = 9.0% -> MDA BREACH!
          ["Stress Capital Buffer (%)", 3.5],
          ["G-SIB Surcharge (%)", 1.0],
          ["Total Leverage Exposure", 350000],
          ["Supplementary Leverage Ratio (%)", 2.57], // Below 3.0% floor!
          ["HQLA", 42000],
          ["Total 30-Day Net Cash Outflows", 50000],
          ["Liquidity Coverage Ratio (%)", 84.0], // Below 100% floor!
          ["Available Stable Funding (ASF)", 90000],
          ["Required Stable Funding (RSF)", 100000],
          ["Net Stable Funding Ratio (%)", 90.0], // Below 100% floor!
          ["Severely Adverse Min Stressed CET1 (%)", 3.9], // Below 4.5% statutory floor!
          ["Broken Formula Cell", { formula: "=1/0", value: 0 }],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(breachBytes, "breach_bank.xlsx");
    const rep = runBaselCapitalAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    const ids = new Set(rep.checks.filter((c) => c.status === "FAIL").map((c) => c.id));
    expect(ids.has("BASEL-ERR-1")).toBe(true);
    expect(ids.has("BASEL-CET1-ADEQUACY")).toBe(true);
    expect(ids.has("BASEL-FLOOR-BINDING")).toBe(true);
    expect(ids.has("BASEL-SLR-FLOOR")).toBe(true);
    expect(ids.has("BASEL-LCR-FLOOR")).toBe(true);
    expect(ids.has("BASEL-NSFR-FLOOR")).toBe(true);
    expect(ids.has("BASEL-CCAR-STRESS-FLOOR")).toBe(true);

    // Unrelated generic SaaS workbook must return INCOMPLETE cleanly (zero false positives!)
    const nonBankBytes = buildCleanXlsxBytes([
      {
        name: "SaaS_KPIs",
        rows: [
          ["Metric", "FY2026"],
          ["ARR", 50000000],
          ["Net Dollar Retention", 118],
          ["CAC Payback Months", 14],
          ["Gross Margin (%)", 82],
        ],
      },
    ]);
    const nonBankWb = await parseXlsxBytes(nonBankBytes, "saas.xlsx");
    const nonBankRep = runBaselCapitalAudit({ xlsxModel: nonBankWb });
    expect(nonBankRep.overallStatus).toBe("INCOMPLETE");
    expect(nonBankRep.checks.length).toBe(0);
  });

  test("3. Parses PDF Pillar 3 Bank Capital Disclosure with Tabular Segment RWA Schedule", () => {
    const mkCell = (colIndex: number, rowLabel: string, colHeader: string, rawText: string) => ({
      id: `c-${rowLabel}-${colIndex}`,
      page: 1,
      rowIndex: 0,
      colIndex,
      rowLabel,
      colHeader,
      rawText,
      parsed: parseFinancialNumber(rawText)!,
      bbox: { page: 1, x: 0, y: 0, w: 50, h: 10, pageWidth: 612, pageHeight: 792 },
      appliedScale: 1_000_000n,
      scaleSource: "banner" as const,
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      extractionConfidence: "EXACT" as const,
    });
    const mkRow = (rowIndex: number, label: string, vals: Array<[number, string, string]>) => ({
      rowIndex,
      label,
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      cells: vals.map(([ci, hdr, raw]) => ({ ...mkCell(ci, label, hdr, raw), rowIndex })),
    });
    const pdf: PdfExtractionResult = {
      fileName: "pillar3_q4_2026.pdf",
      sha256Hex: "0".repeat(64),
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
          title: "EuroBank AG — Pillar 3 Capital Adequacy Disclosure",
          bannerScale: 1_000_000n,
          bannerText: "(EUR in millions)",
          headers: ["Metric", "FY2026"],
          rows: [
            mkRow(0, "CET1 Capital", [[1, "FY2026", "48,000"]]),
            mkRow(1, "Additional Tier 1 Capital", [[1, "FY2026", "6,000"]]),
            mkRow(2, "Tier 1 Capital", [[1, "FY2026", "54,000"]]),
            mkRow(3, "Tier 2 Capital", [[1, "FY2026", "9,000"]]),
            mkRow(4, "Total Regulatory Capital", [[1, "FY2026", "63,000"]]),
            mkRow(5, "Total RWA", [[1, "FY2026", "320,000"]]),
            mkRow(6, "Standardized RWA", [[1, "FY2026", "410,000"]]),
            mkRow(7, "CET1 Ratio", [[1, "FY2026", "15.00%"]]),
            mkRow(8, "Tier 1 Capital Ratio", [[1, "FY2026", "16.88%"]]),
            mkRow(9, "Total Capital Ratio", [[1, "FY2026", "19.69%"]]),
            mkRow(10, "Capital Conservation Buffer", [[1, "FY2026", "2.50%"]]),
            mkRow(11, "G-SIB Surcharge", [[1, "FY2026", "1.50%"]]),
            mkRow(12, "Total Leverage Exposure", [[1, "FY2026", "1,000,000"]]),
            mkRow(13, "Supplementary Leverage Ratio", [[1, "FY2026", "5.40%"]]),
            mkRow(14, "High-Quality Liquid Assets", [[1, "FY2026", "260,000"]]),
            mkRow(15, "Net Cash Outflows", [[1, "FY2026", "200,000"]]),
            mkRow(16, "Liquidity Coverage Ratio", [[1, "FY2026", "130.00%"]]),
            mkRow(17, "Available Stable Funding", [[1, "FY2026", "580,000"]]),
            mkRow(18, "Required Stable Funding", [[1, "FY2026", "500,000"]]),
            mkRow(19, "Net Stable Funding Ratio", [[1, "FY2026", "116.00%"]]),
          ],
        },
        {
          id: "T2",
          page: 1,
          title: "Portfolio Segment RWA Schedule",
          bannerScale: 1_000_000n,
          bannerText: "(EUR in millions)",
          headers: ["Portfolio Segment", "Exposure (EAD)", "Avg RW %", "Modeled RWA", "Std RWA"],
          rows: [
            mkRow(0, "Corporate Lending", [
              [1, "Exposure (EAD)", "400,000"],
              [2, "Avg RW %", "50.0%"],
              [3, "Modeled RWA", "200,000"],
              [4, "Std RWA", "250,000"],
            ]),
            mkRow(1, "Retail & SME", [
              [1, "Exposure (EAD)", "300,000"],
              [2, "Avg RW %", "40.0%"],
              [3, "Modeled RWA", "120,000"],
              [4, "Std RWA", "160,000"],
            ]),
          ],
        },
      ],
      narrativeClaims: [],
    };
    const rep = runBaselCapitalAudit({ pdfModel: pdf });
    expect(rep.sourceKind).toBe("pdf");
    expect(rep.metrics.currency).toBe("EUR");
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.segments.length).toBe(2);
    expect(rep.metrics.cet1RatioPct).toBeCloseTo(15.0, 2);
    expect(rep.metrics.lcrPct).toBeCloseTo(130.0, 2);
  });

  test("4. CLI `crossfoot basel` executes end-to-end (--json, --out-xlsx, --out-memo, --min-slr-pct eSLR breach, flag guards)", () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-basel-cli-"));
    try {
      const inPath = join(dir, "bank_model.xlsx");
      const outXlsx = join(dir, "basel_out.xlsx");
      const outMemo = join(dir, "basel_out.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "Basel_Capital",
            rows: [
              ["CET1 Capital", 50000],
              ["Additional Tier 1 Capital", 5000],
              ["Tier 1 Capital", 55000],
              ["Total RWA", 400000],
              ["CET1 Ratio (%)", 12.5],
              ["Total Leverage Exposure", 1250000],
              ["Supplementary Leverage Ratio (%)", 4.4],
              ["HQLA", 150000],
              ["Net Cash Outflows", 120000],
              ["Liquidity Coverage Ratio (%)", 125.0],
            ],
          },
        ]),
      );

      // Standard Basel III 3% SLR -> PASS (exit 0)
      const okRes = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "basel",
          inPath,
          "--client",
          "Summit Bank",
          "--period",
          "Q4 2026",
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
      const parsed = JSON.parse(okRes.stdout) as { overallStatus: string; metrics: { cet1RatioPct: number } };
      expect(parsed.overallStatus).toBe("PASS");
      expect(parsed.metrics.cet1RatioPct).toBeCloseTo(12.5, 2);
      expect(readFileSync(outMemo, "utf-8")).toContain("Summit Bank");
      expect(readFileSync(outXlsx).length).toBeGreaterThan(1000);

      // US G-SIB eSLR 5.0% threshold -> SLR 4.4% fails -> exit 2 with --fail-on-red!
      const eslrRes = spawnSync(
        "bun",
        ["run", "packages/cli/src/index.ts", "basel", inPath, "--min-slr-pct", "5.0", "--fail-on-red"],
        { cwd: process.cwd(), encoding: "utf-8" },
      );
      expect(eslrRes.status).toBe(2);

      // Reject unknown flag & empty --client
      const badFlag = spawnSync("bun", ["run", "packages/cli/src/index.ts", "basel", inPath, "--bogus", "1"], {
        cwd: process.cwd(),
        encoding: "utf-8",
      });
      expect(badFlag.status).toBe(1);
      const emptyClient = spawnSync("bun", ["run", "packages/cli/src/index.ts", "basel", inPath, "--client", "   "], {
        cwd: process.cwd(),
        encoding: "utf-8",
      });
      expect(emptyClient.status).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("5. All 10 new v15.1.0 *_ADD Canonical Functions (1,640 Fns) evaluate with strict Calc parity & domain guards", () => {
    const grid = new Map<string, number | string | boolean | null>([
      ["A1", "Eng"],
      ["A2", "Sales"],
      ["A3", "Eng"],
      ["A4", "Ops"],
      ["B1", 1200],
      ["B2", 850],
      ["B3", 950],
      ["B4", 400],
      ["C1", 1],
      ["C2", 2],
      ["C3", 3],
      ["C4", 4],
      ["D1", 100],
      ["D2", 120],
      ["D3", 140],
      ["D4", 160],
    ]);
    const colLetter = (c: number) => String.fromCharCode(64 + c);
    const ctx: EvalContext = {
      currentSheet: "Sheet1",
      getCellValue: (_sheet, col, row) => ({ status: "OK", value: grid.get(`${colLetter(col)}${row}`) ?? null }),
      getSheetIndex: (s) => (s.toLowerCase() === "sheet1" ? 1 : undefined),
    };

    expect(evaluateFormula('=XLOOKUP_ADD("Sales",A1:A4,B1:B4,"Missing",0,1)', ctx)).toEqual({ status: "OK", value: 850 });
    expect(evaluateFormula('=XMATCH_ADD("Eng",A1:A4,0,-1)', ctx)).toEqual({ status: "OK", value: 3 });
    expect(evaluateFormula("=NA_ADD()", ctx)).toEqual({ status: "ERROR", errorCode: "#N/A" });
    expect(evaluateFormula("=NA_ADD(1)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=IFNA(NA_ADD(),1640)", ctx)).toEqual({ status: "OK", value: 1640 });
    const ets = evaluateFormula("=FORECAST.ETS_ADD(15,D1:D4,C1:C4,0)", ctx);
    expect(ets.status).toBe("OK");
    expect(Math.abs(Number(ets.value) - 380)).toBeLessThan(1e-9);
    expect(evaluateFormula("=BAHTTEXT_ADD(2026)", ctx)).toEqual({ status: "OK", value: "สองพันยี่สิบหกบาทถ้วน" });
    const lni = evaluateFormula("=LOGNORMINV_ADD(0.75,1.5,0.4)", ctx);
    expect(lni.status).toBe("OK");
    expect(Math.abs(Number(lni.value) - Math.exp(1.5 + 0.4 * 0.6744897501960817))).toBeLessThan(1e-7);
    const gln = evaluateFormula("=GAMMA.LN_ADD(10)", ctx);
    expect(gln.status).toBe("OK");
    expect(Math.abs(Number(gln.value) - Math.log(362880))).toBeLessThan(1e-9);
    const csd = evaluateFormula("=CHISQDIST_ADD(9.48772903678115,4,TRUE)", ctx);
    expect(csd.status).toBe("OK");
    expect(Math.abs(Number(csd.value) - 0.95)).toBeLessThan(1e-7);
    const csi = evaluateFormula("=CHISQINV_ADD(0.95,4)", ctx);
    expect(csi.status).toBe("OK");
    expect(Math.abs(Number(csi.value) - 9.48772903678115)).toBeLessThan(1e-6);
    const skp = evaluateFormula("=SKEWP_ADD(10,20,30,40,80)", ctx);
    expect(skp.status).toBe("OK");
    expect(Number(skp.value)).toBeGreaterThan(0.8);

    // Strict guards: empty args, booleans, 3D refs, domain errors
    expect(evaluateFormula("=BAHTTEXT_ADD(TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=GAMMA.LN_ADD(0)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=CHISQINV_ADD(1.5,4)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=LOGNORMINV_ADD(0.5,1,0)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula('=XLOOKUP_ADD("Eng",Sheet1:Sheet2!A1:A4,B1:B4)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
  });
});
