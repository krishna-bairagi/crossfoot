import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  parseFinancialNumber,
  renderQuantAttributionMarkdown,
  runQuantPortfolioAttributionAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  exportQuantAttributionAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v14.7.0 — HISTORIC 1,600 Canonical Functions & 25th Enterprise Super-Engine (Quant Multi-Factor Portfolio Attribution & Brinson-Hood-Beebower)", () => {
  test("1. Clean 4-sector Brinson-Hood-Beebower, Sharpe/Sortino/IR, CAPM/Jensen's Alpha, Active Share & Multi-Factor workbook -> 100/100 (A+) + live-formula 2-tab .xlsx export", async () => {
    // Exact math for 4 sectors (Brinson-Fachler allocation):
    // Tech:       wp=40%, wb=30% (+10%), rp=24%, rb=20% -> rb-Rb = 20 - 12.1 = +7.9%
    //   alloc = 0.10 * 7.9 = +0.79%, select = 0.30 * 4 = +1.20%, inter = 0.10 * 4 = +0.40%, tot = +2.39%
    // Healthcare: wp=25%, wb=25% (0%),   rp=14%, rb=10% -> rb-Rb = 10 - 12.1 = -2.1%
    //   alloc = 0.00%, select = 0.25 * 4 = +1.00%, inter = 0.00%, tot = +1.00%
    // Financials: wp=20%, wb=25% (-5%),  rp=11%, rb=12% -> rb-Rb = 12 - 12.1 = -0.1%
    //   alloc = -0.05 * -0.1 = +0.005%, select = 0.25 * -1 = -0.25%, inter = -0.05 * -1 = +0.05%, tot = -0.195%
    // Energy:     wp=15%, wb=20% (-5%),  rp=6%,  rb=3%  -> rb-Rb = 3 - 12.1 = -9.1%
    //   alloc = -0.05 * -9.1 = +0.455%, select = 0.20 * 3 = +0.60%, inter = -0.05 * 3 = -0.15%, tot = +0.905%
    // Totals:
    //   sum(wp) = 100%, sum(wb) = 100%
    //   Rp = 0.40*24 + 0.25*14 + 0.20*11 + 0.15*6 = 9.6 + 3.5 + 2.2 + 0.9 = 16.20%
    //   Rb = 0.30*20 + 0.25*10 + 0.25*12 + 0.20*3 = 6.0 + 2.5 + 3.0 + 0.6 = 12.10%
    //   Active Return = 16.20 - 12.10 = 4.10%
    //   sum(alloc)  = 0.79 + 0.00 + 0.005 + 0.455 = 1.25%
    //   sum(select) = 1.20 + 1.00 - 0.25 + 0.60 = 2.55%
    //   sum(inter)  = 0.40 + 0.00 + 0.05 - 0.15 = 0.30%
    //   sum(total)  = 1.25 + 2.55 + 0.30 = 4.10% EXACT!
    //   Sector Active Share lower bound = 0.5 * (10 + 0 + 5 + 5) = 10.0%; reported security Active Share = 74.5%
    // Risk & CAPM:
    //   Rf = 4.20%, Vol = 12.00%, Downside Dev = 7.50%, TE = 4.10%
    //   Sharpe = (16.20 - 4.20) / 12.00 = 1.00x
    //   Sortino = (16.20 - 4.20) / 7.50 = 1.60x
    //   IR = 4.10 / 4.10 = 1.00x
    //   Beta = 1.05, Treynor = (16.20 - 4.20) / 1.05 = 11.43%
    //   Max Drawdown = -10.80%, Calmar = 16.20 / 10.80 = 1.50x
    //   Upside Capture = 115.0%, Downside Capture = 80.0%, Capture Ratio = 115/80 = 1.44x
    //   CAPM Expected = 4.20 + 1.05 * (12.10 - 4.20) = 4.20 + 8.295 = 12.495% (~12.50%)
    //   Jensen's Alpha = 16.20 - 12.495 = 3.705% (~3.71%), R^2 = 88.5%
    //   Multi-Factor Excess Return (Rp - Rf = 12.00%):
    //     Market 8.30% + Size (SMB) 0.60% + Value (HML) -0.40% + Momentum (WML) 1.10% + Quality (RMW) 0.90% + Factor Alpha 1.50% = 12.00%
    //   GIPS Gross = 16.20%, Mgmt Fee = 0.75%, Perf Fee = 0.45%, Net Return = 15.00%
    const bytes = buildCleanXlsxBytes([
      {
        name: "Brinson_Attribution",
        rows: [
          ["Meridian Quantitative US Large-Cap Core — Institutional Attribution Pack ($ in millions)", "FY 2026"],
          ["Portfolio AUM ($M)", 2450],
          ["Gross Portfolio Return (%)", 16.2],
          ["Management Fee (%)", 0.75],
          ["Performance Fee (%)", 0.45],
          ["Net Portfolio Return (%)", 15.0],
          ["Portfolio Total Return (%)", 16.2],
          ["Benchmark Total Return (%)", 12.1],
          ["Active Return (%)", { formula: "=B7-B8", value: 4.1 }],
          ["Risk-Free Rate (%)", 4.2],
          ["Allocation Effect (%)", 1.25],
          ["Selection Effect (%)", 2.55],
          ["Interaction Effect (%)", 0.3],
          ["Total Attribution Effect (%)", { formula: "=B11+B12+B13", value: 4.1 }],
          ["Annualized Volatility (%)", 12.0],
          ["Downside Deviation (%)", 7.5],
          ["Tracking Error (%)", 4.1],
          ["Sharpe Ratio", { formula: "=(B7-B10)/B15", value: 1.0 }],
          ["Sortino Ratio", { formula: "=(B7-B10)/B16", value: 1.6 }],
          ["Information Ratio", { formula: "=B9/B17", value: 1.0 }],
          ["Portfolio Beta", 1.05],
          ["Treynor Ratio", { formula: "=(B7-B10)/B21", value: 11.4286 }],
          ["Max Drawdown (%)", -10.8],
          ["Calmar Ratio", { formula: "=B7/ABS(B23)", value: 1.5 }],
          ["Upside Capture (%)", 115.0],
          ["Downside Capture (%)", 80.0],
          ["Up/Down Capture Ratio", { formula: "=B25/B26", value: 1.4375 }],
          ["CAPM Expected Return (%)", { formula: "=B10+B21*(B8-B10)", value: 12.495 }],
          ["Jensen's Alpha (%)", { formula: "=B7-B28", value: 3.705 }],
          ["R-Squared (%)", 88.5],
          ["Active Share (%)", 74.5],
          ["Market Factor (%)", 8.3],
          ["Size Factor (SMB) (%)", 0.6],
          ["Value Factor (HML) (%)", -0.4],
          ["Momentum Factor (WML) (%)", 1.1],
          ["Quality Factor (RMW) (%)", 0.9],
          ["Factor Alpha (%)", 1.5],
          [],
          [
            "Sector",
            "Port Wt (%)",
            "Bmk Wt (%)",
            "Active Wt (%)",
            "Port Ret (%)",
            "Bmk Ret (%)",
            "Allocation (%)",
            "Selection (%)",
            "Interaction (%)",
            "Total Effect (%)",
          ],
          ["Information Technology", 40.0, 30.0, 10.0, 24.0, 20.0, 0.79, 1.2, 0.4, 2.39],
          ["Health Care", 25.0, 25.0, 0.0, 14.0, 10.0, 0.0, 1.0, 0.0, 1.0],
          ["Financials", 20.0, 25.0, -5.0, 11.0, 12.0, 0.005, -0.25, 0.05, -0.195],
          ["Energy", 15.0, 20.0, -5.0, 6.0, 3.0, 0.455, 0.6, -0.15, 0.905],
          ["Total Portfolio", 100.0, 100.0, 0.0, 16.2, 12.1, 1.25, 2.55, 0.3, 4.1],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "meridian_quant_attrib.xlsx");
    const report = runQuantPortfolioAttributionAudit({ xlsxModel: wb });

    expect(report.version).toBe(CROSSFOOT_VERSION);
    expect(report.overallStatus).toBe("PASS");
    expect(report.failCount).toBe(0);
    expect(report.warningCount).toBe(0);
    expect(report.metrics.attribScore).toBe(100);
    expect(report.metrics.attribGrade).toBe("A+");
    expect(report.metrics.portfolioAum).toBeCloseTo(2_450_000_000, 0);
    expect(report.metrics.activeReturnPct).toBeCloseTo(4.1, 2);
    expect(report.metrics.sharpeRatio).toBeCloseTo(1.0, 2);
    expect(report.metrics.informationRatio).toBeCloseTo(1.0, 2);
    expect(report.metrics.jensensAlphaPct).toBeCloseTo(3.705, 2);
    expect(report.metrics.sectorCount).toBe(4);
    expect(report.metrics.brinsonConvention).toBe("BF");
    expect(report.metrics.sectorActiveShareLowerBoundPct).toBeCloseTo(10.0, 2);
    expect(report.checks.length).toBeGreaterThanOrEqual(24);

    // Export 2-tab live-formula .xlsx & re-parse to verify live formulas
    const exported = exportQuantAttributionAuditXlsx(report, {
      clientName: "Meridian Quant Core",
      engagementPeriod: "FY 2026",
    });
    const expWb = await parseXlsxBytes(exported, "out.xlsx");
    expect(expWb.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Quant_Attribution", "_Crossfoot_Brinson_Sectors"]);
    const s0 = expWb.sheets[0]!;
    const s1 = expWb.sheets[1]!;
    expect(Array.from(s0.cells.values()).some((c) => c.formula?.startsWith("=COUNTA("))).toBe(true);
    expect(Array.from(s0.cells.values()).some((c) => c.formula?.startsWith("=COUNTIF("))).toBe(true);
    expect(Array.from(s1.cells.values()).some((c) => c.formula?.startsWith("=SUM("))).toBe(true);
    expect(Array.from(s1.cells.values()).some((c) => c.formula?.startsWith("=SUMPRODUCT("))).toBe(true);

    // Markdown memo includes Detail column & sector schedule
    const md = renderQuantAttributionMarkdown(report, { clientName: "Meridian Quant Core" });
    expect(md).toContain("| ID | Category | Proof | Expected | Actual | Status | Cells | Detail |");
    expect(md).toContain("Information Technology");
    expect(md).toContain("100/100 (A+)");
  });

  test("2. Adverse Attribution Plug + Downside Deviation > Total Vol + Closet Indexing (<20%) + TE/Drawdown Breach + GIPS Net > Gross -> FAIL <= 40 (F)", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Quant_Attribution",
        rows: [
          ["Adverse Closet-Indexer Fund"],
          ["Gross Portfolio Return (%)", 10.0],
          ["Net Portfolio Return (%)", 11.2], // GIPS Net > Gross FAIL!
          ["Portfolio Total Return (%)", 10.0],
          ["Benchmark Total Return (%)", 12.0],
          ["Active Return (%)", 1.5], // Contradicts 10 - 12 = -2.0% FAIL!
          ["Risk-Free Rate (%)", 4.0],
          ["Allocation Effect (%)", 0.5],
          ["Selection Effect (%)", 0.2],
          ["Interaction Effect (%)", 0.1], // Sum = 0.8% != Active Return -> Attribution Plug FAIL!
          ["Annualized Volatility (%)", 10.0],
          ["Downside Deviation (%)", 14.5], // > Total Vol contradiction FAIL!
          ["Tracking Error (%)", 15.0], // > 1.5 * 8% = 12% severe breach FAIL!
          ["Max Drawdown (%)", -35.0], // > 1.5 * 20% = 30% severe breach FAIL!
          ["Active Share (%)", 12.0], // < 20% CRITICAL Closet Indexing FAIL!
          ["R-Squared (%)", 115.0], // > 100% invalid R^2 FAIL!
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "adverse_attrib.xlsx");
    const report = runQuantPortfolioAttributionAudit({ xlsxModel: wb });

    expect(report.overallStatus).toBe("FAIL");
    expect(report.failCount).toBeGreaterThanOrEqual(7);
    expect(report.metrics.attribScore).toBeLessThanOrEqual(40);
    expect(report.metrics.attribGrade).toBe("F");
    expect(report.checks.some((c) => /Net Return <= Gross Return/i.test(c.title) && c.status === "FAIL")).toBe(true);
    expect(report.checks.some((c) => /Zero Plug/i.test(c.title) && c.status === "FAIL")).toBe(true);
    expect(report.checks.some((c) => /Downside Deviation <= Total Volatility/i.test(c.title) && c.status === "FAIL")).toBe(true);
    expect(report.checks.some((c) => /Closet-Indexing/i.test(c.title) && c.status === "FAIL")).toBe(true);
    expect(report.checks.some((c) => /R-Squared/i.test(c.title) && c.status === "FAIL")).toBe(true);
  });

  test("3. Fail-Closed Formula Integrity Gate (#DIV/0!) & Generic Corporate Financial Statement Rejection (INCOMPLETE)", async () => {
    const errBytes = buildCleanXlsxBytes([
      {
        name: "Portfolio_Attribution",
        rows: [
          ["Portfolio Total Return (%)", 12.5],
          ["Benchmark Total Return (%)", 10.0],
          ["Tracking Error (%)", 0],
          ["Information Ratio", { formula: "=(B1-B2)/B3" }],
        ],
      },
    ]);
    const errWb = await parseXlsxBytes(errBytes, "err_attrib.xlsx");
    const errReport = runQuantPortfolioAttributionAudit({ xlsxModel: errWb });
    expect(errReport.overallStatus).toBe("FAIL");
    expect(errReport.checks.some((c) => c.kind === "ATTRIB_EVAL_ERROR" && c.status === "FAIL")).toBe(true);
    expect(errReport.metrics.attribScore).toBeLessThanOrEqual(40);

    // Generic corporate P&L / BS must return INCOMPLETE (0 checks, score 0)
    const corpBytes = buildCleanXlsxBytes([
      {
        name: "Income_Statement",
        rows: [
          ["Acme Industrial Corp — Income Statement ($M)", "FY2026"],
          ["Revenue", 1250],
          ["Cost of Goods Sold", 700],
          ["Gross Profit", { formula: "=B2-B3", value: 550 }],
          ["Operating Expenses", 300],
          ["EBITDA", 280],
          ["Net Income", 180],
        ],
      },
    ]);
    const corpWb = await parseXlsxBytes(corpBytes, "corp_is.xlsx");
    const corpReport = runQuantPortfolioAttributionAudit({ xlsxModel: corpWb });
    expect(corpReport.overallStatus).toBe("INCOMPLETE");
    expect(corpReport.checks.length).toBe(0);
    expect(corpReport.metrics.attribScore).toBe(0);
    expect(corpReport.metrics.attribGrade).toBe("F");
  });

  test("4. Multi-Sector PDF Brinson Attribution Parity (with colIndex offset alignment) & CLI `crossfoot attrib` end-to-end", async () => {
    const bbox = { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 };
    let seq = 1;
    const mkCell = (rawText: string, colIndex = 0, appliedScale = 1n) => ({
      id: `q-${seq++}`,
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
      fileName: "endowment_brinson_q4.pdf",
      sha256Hex: "f".repeat(64),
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
          title: "Endowment Global Equity Brinson Sector Attribution (EUR millions)",
          bannerScale: 1_000_000n,
          headers: ["Sector", "Port Wt", "Bmk Wt", "Port Ret", "Bmk Ret", "Allocation", "Selection", "Interaction", "Total Effect"],
          rows: [
            mkRow(0, "Technology", [
              mkCell("60.0%", 0),
              mkCell("50.0%", 1),
              mkCell("18.0%", 2),
              mkCell("16.0%", 3),
              mkCell("0.50%", 4),
              mkCell("1.00%", 5),
              mkCell("0.20%", 6),
              mkCell("1.70%", 7),
            ]),
            mkRow(1, "Industrials", [
              mkCell("40.0%", 0),
              mkCell("50.0%", 1),
              mkCell("8.0%", 2),
              mkCell("6.0%", 3),
              mkCell("0.50%", 4),
              mkCell("1.00%", 5),
              mkCell("-0.20%", 6),
              mkCell("1.30%", 7),
            ]),
          ],
        },
        {
          id: "t2",
          page: 1,
          title: "Portfolio Performance & Risk Summary (EUR millions)",
          bannerScale: 1_000_000n,
          headers: ["FY2026"],
          rows: [
            mkRow(0, "Portfolio Total Return (%)", [mkCell("14.00%", 0)]),
            mkRow(1, "Benchmark Total Return (%)", [mkCell("11.00%", 0)]),
            mkRow(2, "Active Return (%)", [mkCell("3.00%", 0)]),
            mkRow(3, "Risk-Free Rate (%)", [mkCell("3.00%", 0)]),
            mkRow(4, "Annualized Volatility (%)", [mkCell("11.00%", 0)]),
            mkRow(5, "Sharpe Ratio", [mkCell("1.00", 0)]),
            mkRow(6, "Tracking Error (%)", [mkCell("3.00%", 0)]),
            mkRow(7, "Information Ratio", [mkCell("1.00", 0)]),
            mkRow(8, "Active Share (%)", [mkCell("68.0%", 0)]),
            mkRow(9, "Allocation Effect (%)", [mkCell("1.00%", 0)]),
            mkRow(10, "Selection Effect (%)", [mkCell("2.00%", 0)]),
            mkRow(11, "Interaction Effect (%)", [mkCell("0.00%", 0)]),
            mkRow(12, "Total Attribution Effect (%)", [mkCell("3.00%", 0)]),
          ],
        },
      ],
    };

    const pdfRep = runQuantPortfolioAttributionAudit({ pdfModel: pdfDoc });
    expect(pdfRep.sourceKind).toBe("pdf");
    expect(pdfRep.overallStatus).toBe("PASS");
    expect(pdfRep.metrics.currency).toBe("EUR");
    expect(pdfRep.metrics.sectorCount).toBe(2);
    expect(pdfRep.metrics.totalPortfolioWeightPct).toBeCloseTo(100, 1);
    expect(pdfRep.metrics.weightedPortfolioReturnPct).toBeCloseTo(14.0, 2);
    expect(pdfRep.metrics.weightedBenchmarkReturnPct).toBeCloseTo(11.0, 2);

    // End-to-end CLI `crossfoot attrib` check
    const tmp = mkdtempSync(join(tmpdir(), "cf-attrib-cli-"));
    try {
      const inPath = join(tmp, "attrib_cli.xlsx");
      const outXlsx = join(tmp, "attrib_out.xlsx");
      const outMemo = join(tmp, "attrib_out.md");
      const cliBytes = buildCleanXlsxBytes([
        {
          name: "Quant_Attribution",
          rows: [
            ["Portfolio Total Return (%)", 15.0],
            ["Benchmark Total Return (%)", 11.0],
            ["Active Return (%)", 4.0],
            ["Risk-Free Rate (%)", 4.0],
            ["Allocation Effect (%)", 1.5],
            ["Selection Effect (%)", 2.0],
            ["Interaction Effect (%)", 0.5],
            ["Total Attribution Effect (%)", 4.0],
            ["Annualized Volatility (%)", 11.0],
            ["Sharpe Ratio", 1.0],
            ["Tracking Error (%)", 4.0],
            ["Information Ratio", 1.0],
            ["Active Share (%)", 72.0],
          ],
        },
      ]);
      writeFileSync(inPath, cliBytes);
      const code = await runCli([
        "attrib",
        inPath,
        "--max-te-pct",
        "6.0",
        "--min-sharpe",
        "0.75",
        "--min-ir",
        "0.5",
        "--min-active-share-pct",
        "65",
        "--max-drawdown-pct",
        "18",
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
      const parsedOut = await parseXlsxBytes(readFileSync(outXlsx), "attrib_out.xlsx");
      expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Quant_Attribution", "_Crossfoot_Brinson_Sectors"]);
    } finally {
      rmSync(tmp, { recursive: true, force: true });
    }
  });

  test("5. All +10 v14.7.0 Calc-24.2-native *_ADD Lookup & Reference handlers (1,600 Canonical Functions!) + strict 3D / LAMBDA / ref-resolution guards", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Data",
        rows: [
          ["Alpha", 10, 100],
          ["Beta", 20, 200],
          ["Gamma", 30, 300],
          ["Delta", 40, 400],
        ],
      },
      {
        name: "Sheet2",
        rows: [["Other", 99, 999]],
      },
      {
        name: "Tests",
        rows: [
          ["INDEX_ADD", { formula: "=INDEX_ADD(Data!B1:C4, 3, 2)" }], // 300
          ["MATCH_ADD", { formula: '=MATCH_ADD("Gamma", Data!A1:A4, 0)' }], // 3
          ["VLOOKUP_ADD", { formula: '=VLOOKUP_ADD("Beta", Data!A1:C4, 3, FALSE)' }], // 200
          ["HLOOKUP_ADD", { formula: '=HLOOKUP_ADD("Alpha", Data!A1:C4, 2, FALSE)' }], // "Beta"
          ["LOOKUP_ADD", { formula: "=LOOKUP_ADD(25, Data!B1:B4, Data!C1:C4)" }], // 200
          ["ADDRESS_ADD", { formula: '=ADDRESS_ADD(4, 3, 1, TRUE, "Data")' }], // "Data!$C$4"
          ["COLUMN_ADD", { formula: "=COLUMN_ADD(Data!C2)" }], // 3
          ["COLUMNS_ADD", { formula: "=COLUMNS_ADD(Data!A1:C4)" }], // 3
          ["ROW_ADD", { formula: "=ROW_ADD(Data!B4)" }], // 4
          ["ROWS_ADD", { formula: "=ROWS_ADD(Data!A1:C4)" }], // 4
          ["INDEX_REF", { formula: "=ROW_ADD(INDEX_ADD(Data!B1:B4, 3))" }], // 3
          ["OFFSET_INDEX", { formula: "=OFFSET(INDEX_ADD(Data!B1:B4, 2), 1, 0)" }], // 30
          ["ARRAY_ADDR", { formula: "=ARRAYFORMULA(ADDRESS_ADD(VSTACK(1, 2), 2, 4))" }], // B1 / B2
          ["ERR_3D_VLOOKUP", { formula: '=VLOOKUP_ADD("Alpha", Data:Sheet2!A1:C1, 2, FALSE)' }], // #VALUE!
          ["ERR_3D_ROWS", { formula: "=ROWS_ADD(Data:Sheet2!A1:A4)" }], // #VALUE!
          ["ERR_LAMBDA", { formula: "=INDEX_ADD(LAMBDA(x, x), 1)" }], // #VALUE!
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "v147_lookup_add.xlsx");
    const sheet = wb.sheets.find((s) => s.name === "Tests")!;
    const cellVal = (addr: string) => {
      const c = sheet.cells.get(addr);
      return c?.evaluatedValue !== undefined ? c.evaluatedValue : c?.cachedValue;
    };
    const cellErr = (addr: string) => {
      const c = sheet.cells.get(addr);
      if (c?.staleCheckStatus !== "EVAL_ERROR") return undefined;
      const sf = wb.structuralFindings.find((f) => f.sheet === "Tests" && f.address === addr);
      const m = sf?.detail?.match(/#[A-Z0-9/!?]+/);
      return m ? m[0] : "EVAL_ERROR";
    };

    expect(cellVal("B1")).toBe(300);
    expect(cellVal("B2")).toBe(3);
    expect(cellVal("B3")).toBe(200);
    expect(cellVal("B4")).toBe("Beta");
    expect(cellVal("B5")).toBe(200);
    expect(cellVal("B6")).toBe("Data!$C$4");
    expect(cellVal("B7")).toBe(3);
    expect(cellVal("B8")).toBe(3);
    expect(cellVal("B9")).toBe(4);
    expect(cellVal("B10")).toBe(4);
    expect(cellVal("B11")).toBe(3);
    expect(cellVal("B12")).toBe(30);
    expect(cellVal("B13")).toBe("B1");
    expect(cellErr("B14")).toBe("#VALUE!");
    expect(cellErr("B15")).toBe("#VALUE!");
    expect(cellErr("B16")).toBe("#VALUE!");
  });
});
