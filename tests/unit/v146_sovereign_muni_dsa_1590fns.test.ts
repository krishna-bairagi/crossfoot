/**
 * Crossfoot v14.6.0 — Enterprise Platform Super-Engine #24 + 1,590 Canonical Functions Unit Tests
 * Covers:
 *  1. Clean Institutional Municipal / Sovereign Credit, IMF r-g DSA, 3-Series Bond Schedule, MADS/DSCR/DSRF & GASB 68 Pension Pack (100/100 A+)
 *  2. Unsustainable IMF r>g Snowball + DSCR < 1.00x Default + DSRF Deficiency + GASB 68 Funded < 50% + Reserve Exhaustion -> FAIL (<= 40 F)
 *  3. Fail-Closed Formula Integrity Gate + Non-Sovereign Corporate Rejection (`INCOMPLETE`)
 *  4. Multi-Series PDF Parity + CLI `crossfoot muni` End-to-End & Strict Flag Validation
 *  5. All 10 v14.6.0 Calc-24.2-Native `*_ADD` Logical, Selection & Formatting Handlers (`IF_ADD`, `IFERROR_ADD`, `IFNA_ADD`, `IFS_ADD`, `SWITCH_ADD`, `XOR_ADD`, `CHOOSE_ADD`, `TEXT_ADD`, `FIXED_ADD`, `DOLLAR_ADD`) + ARRAYFORMULA broadcast + strict 3D/circular/matrixErrors guards!
 */

import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  parseFinancialNumber,
  renderSovereignMuniDsaMarkdown,
  runSovereignMuniDsaAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportSovereignMuniDsaAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v14.6.0 — Enterprise Super-Engine #24 (Sovereign/Muni Bond Credit, IMF DSA & GASB 68 Pension) & 1,590 Fns", () => {
  test("1. Clean Institutional Sovereign/Municipal Credit, IMF DSA, 3-Series Bond Schedule, MADS/DSCR & GASB 68 Pension Pack passes 100/100 (A+)", async () => {
    // 3 Bond Series ($10,000M Gross Debt total, Par-Weighted Coupon = (5000*4.0 + 3000*4.5 + 2000*5.25)/10000 = 4.40%):
    //   Series 2021A GO: $5,000M, 4.00%, 2034, Annual DS $350M, DSCR 2.20x
    //   Series 2023B Water Rev: $3,000M, 4.50%, 2039, Annual DS $210M, DSCR 2.05x
    //   Series 2025C Airport Rev: $2,000M, 5.25%, 2044, Annual DS $140M, DSCR 1.85x
    //   Sum Par = $10,000M, Sum Annual DS = $700M
    // Macro & Fiscal ($ in millions):
    //   Nominal GDP = $20,000M, Nominal GDP Growth = 5.00%
    //   Total Revenues = $6,000M, Total Expenditures = $6,200M -> Fiscal Balance = -$200M (-1.00% of GDP, within -3%!)
    //   Gross Interest Expense = $440M (7.33% of Revenues <= 10%) -> Primary Balance = +$240M (+1.20% of GDP!)
    //   Effective Interest Rate = 4.40% (matches Par-Weighted Coupon 4.40%!)
    //   Unrestricted Reserves = $1,500M -> Net Public Debt = $8,500M; Debt-to-GDP = 50.00% (<= 60%), Debt-to-Revenue = 166.67%
    //   IMF Debt-Stabilizing Primary Balance = [(0.044 - 0.05) / 1.05] * 50% = -0.2857% of GDP (Primary +1.20% >> -0.29% -> PASS!)
    //   FX External Debt = $1,500M (15.00% <= 40%); Maturing Principal = $800M -> GFN = $200M + $800M = $1,000M (5.00% of GDP <= 15%)
    //   Unassigned General Fund Balance = $1,240M (20.00% of Expenditures >= 15% GFOA floor!)
    // Revenue Bond MADS / DSCR / DSRF:
    //   Gross Pledged Revenues = $2,100M, O&M Expenses = $700M -> Net Pledged = $1,400M
    //   Annual Debt Service = $700M -> DSCR = 2.00x (>= 1.25x); MADS = $800M -> MADS Coverage = 1.75x (>= 1.20x)
    //   DSRF Balance = $820M >= DSRF Requirement = $800M
    // GASB 68 Pension & Fixed Costs:
    //   TPL = $5,000M, Plan Assets = $4,100M -> NPL = $900M, Funded Ratio = 82.00% (>= 70%)
    //   Unfunded OPEB = $300M -> Total Adjusted Debt = $10,000M + $900M + $300M = $11,200M
    //   Pension Contribution = $220M, OPEB Contribution = $80M -> Fixed Costs = (700 + 220 + 80) / 6000 = 16.67% (<= 20%)
    const bytes = buildCleanXlsxBytes([
      {
        name: "Sovereign_Muni_DSA",
        rows: [
          ["Metro Commonwealth Authority — FY2026 ACFR & Debt Sustainability Pack ($ in millions)", "FY2026"],
          ["Bond Series", "Pledge", "Par Outstanding ($M)", "Coupon (%)", "Maturity Year", "Annual Debt Service ($M)", "DSCR"],
          ["Series 2021A GO", "General Obligation", 5000, { value: 0.04, styleIdx: 4 }, 2034, 350, 2.2],
          ["Series 2023B Water Rev", "Senior Water Lien", 3000, { value: 0.045, styleIdx: 4 }, 2039, 210, 2.05],
          ["Series 2025C Airport Rev", "Airport Revenue", 2000, { value: 0.0525, styleIdx: 4 }, 2044, 140, 1.85],
          [],
          ["Nominal GDP", 20000],
          ["Nominal GDP Growth (%)", { value: 0.05, styleIdx: 4 }],
          ["Total Government Revenues", 6000],
          ["Total Government Expenditures", 6200],
          ["Gross Interest Expense", 440],
          ["Overall Fiscal Balance", { formula: "=B9-B10", value: -200 }],
          ["Overall Fiscal Balance (% of GDP)", { formula: "=B12/B7", value: -0.01, styleIdx: 4 }],
          ["Primary Fiscal Balance", { formula: "=B12+B11", value: 240 }],
          ["Primary Fiscal Balance (% of GDP)", { formula: "=B14/B7", value: 0.012, styleIdx: 4 }],
          ["Unassigned General Fund Balance", 1240],
          ["Unassigned General Fund Balance (% of Expenditures)", { formula: "=B16/B10", value: 0.2, styleIdx: 4 }],
          [],
          ["Gross Public Debt", { formula: "=SUM(C3:C5)", value: 10000 }],
          ["Unrestricted Liquid Reserves", 1500],
          ["Net Public Debt", { formula: "=B19-B20", value: 8500 }],
          ["Debt-to-GDP Ratio (%)", { formula: "=B19/B7", value: 0.5, styleIdx: 4 }],
          ["Debt-to-Revenue Ratio (%)", { formula: "=B19/B9", value: 10000 / 6000, styleIdx: 4 }],
          ["Effective Interest Rate (%)", { value: 0.044, styleIdx: 4 }],
          ["Debt-Stabilizing Primary Balance (% of GDP)", { formula: "=((B24-B8)/(1+B8))*B22", value: ((0.044 - 0.05) / 1.05) * 0.5, styleIdx: 4 }],
          ["Interest Burden (% of Revenues)", { formula: "=B11/B9", value: 440 / 6000, styleIdx: 4 }],
          ["FX-Denominated Debt", 1500],
          ["FX Debt Share (%)", { formula: "=B27/B19", value: 0.15, styleIdx: 4 }],
          ["Maturing Debt Principal", 800],
          ["Gross Financing Need (GFN)", { formula: "=MAX(0,-B12)+B29", value: 1000 }],
          [],
          ["Gross Pledged Revenues", 2100],
          ["O&M Operating Expenses", 700],
          ["Net Pledged Revenues", { formula: "=B32-B33", value: 1400 }],
          ["Annual Debt Service", { formula: "=SUM(F3:F5)", value: 700 }],
          ["Maximum Annual Debt Service (MADS)", 800],
          ["Debt Service Coverage Ratio (DSCR)", { formula: "=B34/B35", value: 2.0 }],
          ["MADS Coverage Ratio", { formula: "=B34/B36", value: 1.75 }],
          ["DSRF Balance", 820],
          ["DSRF Requirement", 800],
          [],
          ["Total Pension Liability (TPL)", 5000],
          ["Fiduciary Net Position", 4100],
          ["Net Pension Liability (NPL)", { formula: "=B42-B43", value: 900 }],
          ["Pension Funded Ratio (%)", { formula: "=B43/B42", value: 0.82, styleIdx: 4 }],
          ["Unfunded OPEB Liability", 300],
          ["Total Adjusted Debt", { formula: "=B19+B44+B46", value: 11200 }],
          ["Annual Pension Contribution", 220],
          ["Annual OPEB Contribution", 80],
          ["Fixed-Cost Burden (%)", { formula: "=(B35+B48+B49)/B9", value: 1000 / 6000, styleIdx: 4 }],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "metro_acfr_dsa_2026.xlsx");
    const report = runSovereignMuniDsaAudit({ xlsxModel: wb, sourceName: wb.fileName });

    expect(report.version).toBe(CROSSFOOT_VERSION);
    expect(report.overallStatus).toBe("PASS");
    expect(report.failCount).toBe(0);
    expect(report.warningCount).toBe(0);
    expect(report.metrics.muniScore).toBe(100);
    expect(report.metrics.muniGrade).toBe("A+");
    expect(report.bondSchedule.length).toBe(3);
    expect(report.metrics.debtToGdpPct).toBeCloseTo(50.0, 2);
    expect(report.metrics.dscr).toBeCloseTo(2.0, 2);
    expect(report.metrics.madsCoverage).toBeCloseTo(1.75, 2);
    expect(report.metrics.pensionFundedRatioPct).toBeCloseTo(82.0, 2);

    // Export 2-tab live-formula Excel audit workbook & parse back to verify live formulas
    const exported = exportSovereignMuniDsaAuditXlsx(report);
    const parsedOut = await parseXlsxBytes(exported, "muni_out.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Sovereign_Muni_Audit", "_Crossfoot_Bond_Schedule"]);
    const schedSh = parsedOut.sheets[1]!;
    expect(schedSh.cells.get("C5")?.formula).toBe("=SUM(C2:C4)");
    expect(schedSh.cells.get("F5")?.formula).toBe("=SUM(F2:F4)");
    expect(schedSh.cells.get("G5")?.formula).toBe("=MIN(G2:G4)");

    // Markdown memo sanity
    const md = renderSovereignMuniDsaMarkdown(report);
    expect(md).toContain("Sovereign & Municipal Credit, DSA & GASB 68 Pension Audit Memo");
    expect(md).toContain("100/100 (A+)");
    expect(md).toContain("Series 2021A GO");
  });

  test("2. Unsustainable IMF r>g Snowball + DSCR < 1.00x Default + DSRF Deficiency + Pension Funded < 50% + Reserve Exhaustion -> FAIL (<= 40 F)", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Sovereign_DSA_Stress",
        rows: [
          ["Distressed Sovereign & Muni Credit Stress ($ in millions)", "FY2026"],
          ["Nominal GDP", 10000],
          ["Nominal GDP Growth (%)", { value: 0.02, styleIdx: 4 }],
          ["Total Government Revenues", 2500],
          ["Total Government Expenditures", 3200], // -7.0% GDP deficit -> FAIL!
          ["Gross Interest Expense", 600], // 24% of Revenues -> CRITICAL FAIL!
          ["Overall Fiscal Balance", -700],
          ["Primary Fiscal Balance", -100], // -1.0% GDP while r=7.5% > g=2% -> explosive snowball!
          ["Unassigned General Fund Balance", 96], // 3.0% of Expenditures (<5%) -> CRITICAL FAIL!
          ["Gross Public Debt", 11000], // 110% of GDP -> FAIL!
          ["Effective Interest Rate (%)", { value: 0.075, styleIdx: 4 }],
          ["Net Pledged Revenues", 380],
          ["Annual Debt Service", 420], // DSCR 0.90x < 1.00x -> CRITICAL DEFAULT!
          ["Maximum Annual Debt Service (MADS)", 480], // MADS 0.79x < 1.00x -> CRITICAL!
          ["DSRF Balance", 300],
          ["DSRF Requirement", 480], // Underfunded DSRF -> FAIL!
          ["Total Pension Liability (TPL)", 4000],
          ["Fiduciary Net Position", 1600], // 40% Funded < 50% -> CRITICAL PENSION DISTRESS!
          ["Net Pension Liability (NPL)", 2400],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "distressed_dsa.xlsx");
    const report = runSovereignMuniDsaAudit({ xlsxModel: wb });
    expect(report.overallStatus).toBe("FAIL");
    expect(report.metrics.muniScore).toBeLessThanOrEqual(40);
    expect(report.metrics.muniGrade).toBe("F");
    expect(report.checks.some((c) => c.title.includes("Snowball Debt Trajectory") && c.status === "FAIL")).toBe(true);
    expect(report.checks.some((c) => c.title.includes("Interest-to-Revenue") && c.status === "FAIL")).toBe(true);
    expect(report.checks.some((c) => c.title.includes("Rate Covenant DSCR") && c.status === "FAIL")).toBe(true);
    expect(report.checks.some((c) => c.title.includes("DSRF") && c.status === "FAIL")).toBe(true);
    expect(report.checks.some((c) => c.title.includes("GASB 68 Pension Funded") && c.status === "FAIL")).toBe(true);
    expect(report.checks.some((c) => c.title.includes("GFOA Unassigned") && c.status === "FAIL")).toBe(true);
  });

  test("3. Fail-Closed Formula Integrity Gate & Non-Sovereign Corporate Rejection (INCOMPLETE)", async () => {
    const errWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Muni_DSA",
          rows: [
            ["Muni Credit Pack ($ in millions)"],
            ["Gross Public Debt", { formula: "=1/0", value: "#DIV/0!" }],
            ["Nominal GDP", 5000],
            ["Net Pension Liability", 400],
          ],
        },
      ]),
      "err_muni.xlsx",
    );
    const errRep = runSovereignMuniDsaAudit({ xlsxModel: errWb });
    expect(errRep.overallStatus).toBe("FAIL");
    expect(errRep.metrics.muniScore).toBeLessThanOrEqual(40);
    expect(errRep.checks.some((c) => c.kind === "MUNI_EVAL_ERROR" && c.status === "FAIL")).toBe(true);

    // Ordinary corporate income statement & SaaS variance tab -> INCOMPLETE
    const corpWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Corporate_Debt_Summary",
          rows: [
            ["Acme SaaS Inc — Financial Summary ($M)"],
            ["Revenue", 250],
            ["EBITDA", 75],
            ["Bad Formula", { formula: "=1/0", value: "#DIV/0!" }],
          ],
        },
      ]),
      "corp.xlsx",
    );
    const corpRep = runSovereignMuniDsaAudit({ xlsxModel: corpWb });
    expect(corpRep.overallStatus).toBe("INCOMPLETE");
    expect(corpRep.checks.length).toBe(0);
  });

  test("4. Multi-Series PDF Parity + CLI `crossfoot muni` End-to-End & Strict Flag Validation", async () => {
    const bbox = { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 };
    let seq = 1;
    const mkCell = (rawText: string, colIndex = 0, appliedScale = 1_000_000n) => ({
      id: `m-${seq++}`,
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
      fileName: "euro_sovereign_dsa_2026.pdf",
      sha256Hex: "e".repeat(64),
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
          title: "Sovereign Bond Maturity Schedule (EUR in millions)",
          bannerScale: 1_000_000n,
          headers: ["Par Outstanding (EUR M)", "Coupon (%)", "Maturity Year", "Annual Debt Service (EUR M)", "DSCR"],
          rows: [
            mkRow(0, "Bund Series 2032", [mkCell("€6,000", 0), mkCell("3.00%", 1, 1n), mkCell("2032", 2, 1n), mkCell("€400", 3), mkCell("2.10x", 4, 1n)]),
            mkRow(1, "Bund Series 2038", [mkCell("€4,000", 0), mkCell("3.50%", 1, 1n), mkCell("2038", 2, 1n), mkCell("€300", 3), mkCell("1.90x", 4, 1n)]),
          ],
        },
        {
          id: "t2",
          page: 1,
          title: "Fiscal & DSA Summary (EUR in millions)",
          bannerScale: 1_000_000n,
          headers: ["FY2026"],
          rows: [
            mkRow(0, "Nominal GDP", [mkCell("€20,000", 0)]),
            mkRow(1, "Nominal GDP Growth (%)", [mkCell("4.00%", 0, 1n)]),
            mkRow(2, "Gross Public Debt", [mkCell("€10,000", 0)]),
            mkRow(3, "Debt-to-GDP Ratio (%)", [mkCell("50.00%", 0, 1n)]),
            mkRow(4, "Effective Interest Rate (%)", [mkCell("3.20%", 0, 1n)]),
            mkRow(5, "Total Government Revenues", [mkCell("€5,000", 0)]),
            mkRow(6, "Total Government Expenditures", [mkCell("€5,100", 0)]),
            mkRow(7, "Overall Fiscal Balance", [mkCell("-€100", 0)]),
            mkRow(8, "Gross Interest Expense", [mkCell("€320", 0)]),
            mkRow(9, "Primary Fiscal Balance", [mkCell("€220", 0)]),
          ],
        },
      ],
    };

    const pdfRep = runSovereignMuniDsaAudit({ pdfDoc });
    expect(pdfRep.overallStatus).toBe("PASS");
    expect(pdfRep.metrics.currency).toBe("EUR");
    expect(pdfRep.bondSchedule.length).toBe(2);
    expect(pdfRep.checks.every((c) => c.refs.every((r) => r.sourceKind === "pdf"))).toBe(true);

    // CLI `crossfoot muni` E2E
    const dir = mkdtempSync(join(tmpdir(), "cf-v146-muni-"));
    try {
      const inPath = join(dir, "muni.xlsx");
      const outMemo = join(dir, "muni_memo.md");
      const outXlsx = join(dir, "muni_audit.xlsx");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "Muni_Credit",
            rows: [
              ["City Water & Sewer Revenue Bonds ($ in millions)"],
              ["Gross Pledged Revenues", 320],
              ["O&M Operating Expenses", 120],
              ["Net Pledged Revenues", 200],
              ["Annual Debt Service", 100],
              ["Maximum Annual Debt Service (MADS)", 110],
              ["Debt Service Coverage Ratio (DSCR)", 2.0],
              ["MADS Coverage Ratio", 200 / 110],
              ["DSRF Balance", 115],
              ["DSRF Requirement", 110],
              ["Total Pension Liability (TPL)", 500],
              ["Fiduciary Net Position", 400],
              ["Net Pension Liability (NPL)", 100],
              ["Pension Funded Ratio (%)", { value: 0.8, styleIdx: 4 }],
            ],
          },
        ]),
      );

      const rc = await runCli([
        "muni",
        inPath,
        "--max-debt-gdp-pct",
        "60%",
        "--min-dscr",
        "1.25x",
        "--min-mads-cov",
        "1.20x",
        "--min-funded-pct",
        "70%",
        "--max-interest-rev-pct",
        "10%",
        "--out-memo",
        outMemo,
        "--out-xlsx",
        outXlsx,
        "--fail-on-red",
      ]);
      expect(rc).toBe(0);
      expect(readFileSync(outMemo, "utf8")).toContain("Sovereign & Municipal Credit, DSA & GASB 68 Pension Audit Memo");
      const parsedOut = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "muni_audit.xlsx");
      expect(parsedOut.sheets.some((s) => s.name === "_Crossfoot_Sovereign_Muni_Audit")).toBe(true);

      // Strict flag validation
      expect(await runCli(["muni", inPath, "--min-dscr", "1.25%"])).toBe(1);
      expect(await runCli(["muni", inPath, "--unknown-muni-flag", "1"])).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("5. All 10 v14.6.0 Calc-24.2-Native `*_ADD` Logical, Selection & Formatting Handlers + ARRAYFORMULA + Strict Guards (1,590 Fns!)", () => {
    const cells: Record<string, { status: "OK" | "ERROR"; value: string | number | boolean | null; errorCode?: "#N/A" | "#DIV/0!" }> = {
      "S!A1": { status: "OK", value: true },
      "S!A2": { status: "OK", value: 0 },
      "S!A3": { status: "OK", value: "Muni" },
      "S!B1": { status: "OK", value: 1234.56 },
      "S!B2": { status: "OK", value: 9876.54 },
    };
    const ctx = {
      currentSheet: "S",
      getCellValue: (sh: string, col: number, row: number) => {
        const key = `${sh.toUpperCase()}!${String.fromCharCode(64 + col)}${row}`;
        return cells[key] ?? { status: "OK" as const, value: null };
      },
      resolveDefinedName: (name: string) => {
        const up = name.toUpperCase();
        if (up === "CIRC") return "CIRC";
        if (up === "BAD3D") return "S1:S2!A1";
        if (up === "CASE_RNG") return "s!A1:S!A2";
        return undefined;
      },
    };

    // 1. IF_ADD
    expect(evaluateFormula("=IF_ADD(64.5<=70, 1, 0)", ctx).value).toBe(1);
    expect(evaluateFormula("=IF_ADD(BAD3D, 1, 0)", ctx).errorCode).toBe("#VALUE!");
    // 2. IFERROR_ADD (must NOT swallow circular defined name!)
    expect(evaluateFormula("=IFERROR_ADD(42/0, 185)", ctx).value).toBe(185);
    expect(evaluateFormula("=IFERROR_ADD(CIRC, 0)", ctx).status).toBe("ERROR");
    expect(evaluateFormula("=IFERROR_ADD(BAD3D, 0)", ctx).errorCode).toBe("#VALUE!");
    // 3. IFNA_ADD
    expect(evaluateFormula("=IFNA_ADD(NA(), 99)", ctx).value).toBe(99);
    expect(evaluateFormula("=IFNA_ADD(1/0, 99)", ctx).errorCode).toBe("#DIV/0!");
    expect(evaluateFormula("=IFNA_ADD(CIRC, 99)", ctx).status).toBe("ERROR");
    // 4. IFS_ADD
    expect(evaluateFormula("=IFS_ADD(2.35>=2, 1, TRUE, 0)", ctx).value).toBe(1);
    expect(evaluateFormula("=IFS_ADD(FALSE, 1, FALSE, 2)", ctx).errorCode).toBe("#N/A");
    expect(evaluateFormula("=IFS_ADD(BAD3D, 1)", ctx).errorCode).toBe("#VALUE!");
    // 5. SWITCH_ADD
    expect(evaluateFormula('=SWITCH_ADD(2, 1, "AAA", 2, "AA", 3, "A")', ctx).value).toBe("AA");
    expect(evaluateFormula('=SWITCH_ADD(9, 1, "AAA", "NR")', ctx).value).toBe("NR");
    expect(evaluateFormula('=SWITCH_ADD(BAD3D, 1, "AAA")', ctx).errorCode).toBe("#VALUE!");
    // 6. XOR_ADD
    expect(evaluateFormula("=XOR_ADD(1.45>=1.25, 68>90)", ctx).value).toBe(true);
    expect(evaluateFormula("=XOR_ADD(TRUE, TRUE)", ctx).value).toBe(false);
    expect(evaluateFormula("=XOR_ADD(CASE_RNG)", ctx).value).toBe(true);
    expect(evaluateFormula("=XOR_ADD(S1:S2!A1)", ctx).errorCode).toBe("#VALUE!");
    // 7. CHOOSE_ADD
    expect(evaluateFormula('=CHOOSE_ADD(3, "General", "Revenue", "Dedicated")', ctx).value).toBe("Dedicated");
    expect(evaluateFormula('=CHOOSE_ADD(TRUE, "A", "B")', ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula('=CHOOSE_ADD(BAD3D, "A", "B")', ctx).errorCode).toBe("#VALUE!");
    // 8. TEXT_ADD
    expect(evaluateFormula('=TEXT_ADD(0.0485, "0.00%")', ctx).value).toBe("4.85%");
    expect(evaluateFormula('=TEXT_ADD(HSTACK(0.05), "0.0%")', ctx).value).toBe("5.0%");
    expect(evaluateFormula('=TEXT_ADD(BAD3D, "0.0%")', ctx).errorCode).toBe("#VALUE!");
    // 9. FIXED_ADD
    expect(evaluateFormula("=FIXED_ADD(14825.678, 2, FALSE)", ctx).value).toBe("14,825.68");
    expect(evaluateFormula("=FIXED_ADD(TRUE, 2)", ctx).errorCode).toBe("#VALUE!");
    // 10. DOLLAR_ADD
    expect(evaluateFormula("=DOLLAR_ADD(2450.5, 2)", ctx).value).toBe("$2,450.50");
    expect(evaluateFormula("=DOLLAR_ADD(FALSE, 2)", ctx).errorCode).toBe("#VALUE!");

    // ARRAYFORMULA broadcast on FIXED_ADD, DOLLAR_ADD & TEXT_ADD
    expect(evaluateFormula("=ARRAYFORMULA(DOLLAR_ADD(S!B1:B2, 2))", ctx).matrix).toEqual([["$1,234.56"], ["$9,876.54"]]);
    expect(evaluateFormula('=ARRAYFORMULA(TEXT_ADD(HSTACK(0.04, 0.05), "0.0%"))', ctx).matrix).toEqual([["4.0%", "5.0%"]]);
  });
});
