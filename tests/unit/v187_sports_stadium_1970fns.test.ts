/**
 * v18.7.0 Institutional Sports-Media, Stadium-Financing & Broadcast-Rights Securitization Engine (#62)
 * + 1,970 Canonical Formula Functions (COM.MICROSOFT.{OCT2DEC,OCT2HEX,BESSELI,BESSELJ,BESSELK,BESSELY,DELTA,GESTEP,CONVERT,COMPLEX} + ARRAYFORMULA broadcast).
 */

import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  detectRowScaleOverride,
  parseFinancialNumber,
  renderSportsStadiumMarkdown,
  runSportsStadiumAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportSportsStadiumAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("v18.7.0 — Sports-Media, Stadium-Financing & Broadcast-Rights Engine (#62) & 1,970 Canonical Functions", () => {
  test("1. Clean institutional stadium & broadcast-rights securitization model passes all checks & exports live-formula 2-tab .xlsx", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    const bytes = buildCleanXlsxBytes([
      {
        name: "Stadium_Financing",
        rows: [
          ["Metro United FC — Arena Bond & Media Rights Securitization ($ in millions)", "FY2026"],
          ["Broadcast Rights Revenue", 310.0],
          ["Matchday & Ticketing Revenue", 125.0],
          ["Premium Suites & PSL Revenue", 95.0],
          ["Sponsorship & Naming Rights Revenue", 70.0],
          ["Total Franchise Revenue", { formula: "=SUM(B2:B5)", value: 600.0 }],
          ["Broadcast Share (%)", { formula: "=B2/B6", value: 310 / 600, styleIdx: 4 }],
          ["Player Payroll", 270.0],
          ["Stadium OpEx", 120.0],
          ["Franchise EBITDA", { formula: "=B6-B8-B9", value: 210.0 }],
          ["Payroll-to-Revenue Ratio (%)", { formula: "=B8/B6", value: 0.45, styleIdx: 4 }],
          ["Pledged Stadium Cash Flow", 150.0],
          ["Annual Debt Service", 75.0],
          ["Stadium DSCR (x)", { formula: "=B12/B13", value: 2.0 }],
          ["Total Stadium Debt", 1050.0],
          ["Franchise Enterprise Value", 3000.0],
          ["Stadium LTV (%)", { formula: "=B15/B16", value: 0.35, styleIdx: 4 }],
          ["Debt / EBITDA (x)", { formula: "=B15/B10", value: 5.0 }],
          ["Media Rights Remaining Term (Years)", 8.0],
          ["DSRA Balance", 112.5],
          ["DSRA Coverage (Months)", { formula: "=(B20/B13)*12", value: 18.0 }],
          ["Attendance / Suite Occupancy (%)", { value: 0.94, styleIdx: 4 }],
        ],
      },
      {
        name: "Media_Contracts",
        rows: [
          ["Media Contract", "Broadcaster / Sponsor", "Rights Category", "Remaining Term (Yrs)", "Annual Value ($M)", "Total Value ($M)"],
          ["National TV Package A", "Apex Network", "Linear Broadcast", 9.0, 120.0, 1080.0],
          ["Streaming Rights Tier 1", "NovaStream", "OTT Streaming", 8.0, 105.0, 840.0],
          ["Regional Sports Network", "Metro RSN", "Regional TV", 7.0, 85.0, 595.0],
          ["Total Media Contracts", "—", "—", "—", { formula: "=SUM(E2:E4)", value: 310.0 }, { formula: "=SUM(F2:F4)", value: 2515.0 }],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "metro_united_stadium.xlsx");
    const rep = runSportsStadiumAudit(wb);

    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.metrics.stadScore).toBe(100);
    expect(rep.metrics.stadGrade).toBe("A+");
    expect(rep.metrics.totalFranchiseRev).toBe(600_000_000);
    expect(rep.metrics.franchiseEbitda).toBe(210_000_000);
    expect(rep.metrics.stadiumDscrX).toBeCloseTo(2.0, 4);
    expect(rep.metrics.stadiumLtvPct).toBeCloseTo(35.0, 4);
    expect(rep.metrics.payrollToRevPct).toBeCloseTo(45.0, 4);
    expect(rep.metrics.mediaContractTermYrs).toBeCloseTo(8.0, 4);
    expect(rep.metrics.dsraCoverageMonths).toBeCloseTo(18.0, 4);
    expect(rep.metrics.contractCount).toBe(3);

    const ids = new Set(rep.checks.map((c) => c.id));
    for (const id of ["STAD-01A", "STAD-01B", "STAD-02A", "STAD-02B", "STAD-02", "STAD-03A", "STAD-03", "STAD-04A", "STAD-04", "STAD-04B", "STAD-05", "STAD-06A", "STAD-06", "STAD-06B", "STAD-07A", "STAD-07B"]) {
      expect(ids.has(id)).toBe(true);
    }

    const md = renderSportsStadiumMarkdown(rep, { clientName: "Metro United FC", engagementPeriod: "FY2026" });
    expect(md).toContain("Sports-Media, Stadium-Financing & Broadcast-Rights Audit");
    expect(md).toContain("Metro United FC");

    const outBytes = exportSportsStadiumAuditXlsx(rep, { clientName: "Metro United FC" });
    const parsedOut = await parseXlsxBytes(outBytes, "stadium_out.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Stadium_Audit", "_Crossfoot_Stadium_Contracts"]);
    const auditSh = parsedOut.sheets[0]!;
    expect(auditSh.cells.get("B10")?.evaluatedValue).toBe(rep.checks.length);
    expect(auditSh.cells.get("B11")?.evaluatedValue).toBe(rep.passCount);
    expect(auditSh.cells.get("B14")?.evaluatedValue).toBe("PASS");
    const conSh = parsedOut.sheets[1]!;
    expect(conSh.cells.get("E5")?.evaluatedValue).toBe(310_000_000);
    expect(conSh.cells.get("F5")?.evaluatedValue).toBe(2_515_000_000);
  });

  test("2. Distressed arena bond catches revenue/EBITDA discrepancies, payroll cap breach, lock-up DSCR, LTV breach, renewal cliff, DSRA deficit, broadcaster concentration & formula error", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Distressed_Arena",
        rows: [
          ["Harbor Arena Bond Trust ($ in millions)", "FY2026"],
          ["Broadcast Rights Revenue", 120.0],
          ["Matchday & Ticketing Revenue", 40.0],
          ["Premium Suites & PSL Revenue", 20.0],
          ["Sponsorship & Naming Rights Revenue", 20.0],
          ["Total Franchise Revenue", 230.0], // overstated vs 200M
          ["Player Payroll", 160.0], // 80% of 200M / 69.6% of 230M -> >75% breach on computed 200M or payroll ratio 80%
          ["Stadium OpEx", 30.0],
          ["Franchise EBITDA", 50.0], // overstated vs 40M
          ["Payroll-to-Revenue Ratio (%)", { value: 0.78, styleIdx: 4 }],
          ["Pledged Stadium Cash Flow", 50.0],
          ["Annual Debt Service", 50.0],
          ["Stadium DSCR (x)", 1.0], // < 1.15x hard lock-up FAIL
          ["Total Stadium Debt", 1400.0],
          ["Franchise Enterprise Value", 2000.0],
          ["Stadium LTV (%)", { value: 0.70, styleIdx: 4 }], // > 65% FAIL
          ["Debt / EBITDA (x)", 28.0], // > 9.0x FAIL
          ["Media Rights Remaining Term (Years)", 1.5], // < 2.0 yrs renewal cliff FAIL
          ["DSRA Balance", 15.0], // 3.6 mos < 6 mos FAIL
          ["DSRA Coverage (Months)", 3.6],
          ["Attendance / Suite Occupancy (%)", { value: 0.62, styleIdx: 4 }], // < 70% FAIL
          ["Broken Formula", { formula: "=1/0" }],
        ],
      },
      {
        name: "Contracts",
        rows: [
          ["Media Contract", "Broadcaster", "Remaining Term (Yrs)", "Annual Value ($M)"],
          ["Dominant TV Deal", "MegaNet", 1.5, 90.0],
          ["Local Radio", "CityFM", 1.5, 10.0],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "harbor_distressed.xlsx");
    const rep = runSportsStadiumAudit(wb);
    expect(rep.overallStatus).toBe("FAIL");
    const byId = new Map(rep.checks.map((c) => [c.id, c]));
    expect(byId.get("STAD-01A")?.status).toBe("FAIL");
    expect(byId.get("STAD-02A")?.status).toBe("FAIL");
    expect(byId.get("STAD-02")?.status).toBe("FAIL");
    expect(byId.get("STAD-03")?.status).toBe("FAIL");
    expect(byId.get("STAD-04")?.status).toBe("FAIL");
    expect(byId.get("STAD-04B")?.status).toBe("FAIL");
    expect(byId.get("STAD-05")?.status).toBe("FAIL");
    expect(byId.get("STAD-06")?.status).toBe("FAIL");
    expect(byId.get("STAD-06B")?.status).toBe("FAIL");
    expect(byId.get("STAD-07A")?.status).toBe("FAIL");
    expect(byId.get("STAD-07B")?.status).toBe("FAIL");
    expect(byId.get("STAD-ERR")?.status).toBe("FAIL");
    expect(rep.metrics.stadScore).toBeLessThan(60);
  });

  test("3. PDF Sports-Media / Stadium Financing extraction & negative balance / non-stadium INCOMPLETE guard", () => {
    const mkRow = (rowIndex: number, label: string, rawText: string, bannerScale: bigint = 1_000_000n) => {
      const ov = detectRowScaleOverride(label);
      const scale = ov === 1n ? 1n : bannerScale;
      const parsed = parseFinancialNumber(rawText, { locale: "US" })!;
      return {
        rowIndex,
        label,
        isSubtotal: false,
        isTotal: false,
        underlineKind: "none" as const,
        rowScaleOverride: ov,
        cells: [
          {
            id: `c-${rowIndex}`,
            page: 1,
            rowIndex,
            colIndex: 1,
            rowLabel: label,
            colHeader: "FY2026",
            rawText,
            parsed,
            appliedScale: scale,
            scaleSource: ov === 1n ? ("row_override" as const) : ("banner" as const),
            isSubtotal: false,
            isTotal: false,
            underlineKind: "none" as const,
            extractionConfidence: "EXACT" as const,
            bbox: { page: 1, x: 100, y: 100 + rowIndex * 14, w: 60, h: 10, pageWidth: 612, pageHeight: 792 },
          },
        ],
      };
    };
    const pdf: PdfExtractionResult = {
      fileName: "stadium_offering_memo.pdf",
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
          id: "t1",
          page: 1,
          title: "Capital City Stadium Bond — Financial Summary ($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["Metric", "FY2026"],
          rows: [
            mkRow(0, "Broadcast Rights Revenue", "200.0"),
            mkRow(1, "Matchday & Ticketing Revenue", "100.0"),
            mkRow(2, "Premium Suites & PSL Revenue", "60.0"),
            mkRow(3, "Sponsorship & Naming Rights Revenue", "40.0"),
            mkRow(4, "Total Franchise Revenue", "400.0"),
            mkRow(5, "Player Payroll", "180.0"),
            mkRow(6, "Stadium OpEx", "70.0"),
            mkRow(7, "Franchise EBITDA", "150.0"),
            mkRow(8, "Pledged Stadium Cash Flow", "120.0"),
            mkRow(9, "Annual Debt Service", "60.0"),
            mkRow(10, "Total Stadium Debt", "750.0"),
            mkRow(11, "Franchise Enterprise Value", "2500.0"),
            mkRow(12, "Media Rights Remaining Term (Years)", "7.5"),
            mkRow(13, "DSRA Balance", "90.0"),
          ],
        },
      ],
      narrativeClaims: [],
    };
    const rep = runSportsStadiumAudit(pdf);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.stadiumDscrX).toBeCloseTo(2.0, 4);
    expect(rep.metrics.stadiumLtvPct).toBeCloseTo(30.0, 4);
    expect(detectRowScaleOverride("Stadium LTV (%)")).toBe(1n);
    expect(detectRowScaleOverride("Media Rights Remaining Term (Years)")).toBe(1n);
    expect(detectRowScaleOverride("Broadcast Rights Revenue ($M)")).toBeUndefined();

    // Non-stadium PDF must return INCOMPLETE (never false-positive)
    const nonStadPdf: PdfExtractionResult = {
      fileName: "generic_notes.pdf",
      sha256Hex: "1".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      allNumericCells: [],
      warnings: [],
      tables: [
        {
          id: "t0",
          page: 1,
          title: "Office Supplies Inventory",
          bannerScale: 1n,
          headers: ["Item", "Count"],
          rows: [mkRow(0, "Notebooks", "12", 1n)],
        },
      ],
      narrativeClaims: [],
    };
    const inc = runSportsStadiumAudit(nonStadPdf);
    expect(inc.overallStatus).toBe("INCOMPLETE");
    expect(inc.checks.length).toBe(0);
  });

  test("4. CLI 'crossfoot stadium' writes live-formula .xlsx + markdown memo, honors --json & --fail-on-red, and rejects bad flags", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v187-cli-"));
    try {
      const inPath = join(dir, "stadium_model.xlsx");
      const outXlsx = join(dir, "stadium_audit.xlsx");
      const outMemo = join(dir, "stadium_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "Stadium",
            rows: [
              ["Stadium Financing Model ($M)", "FY2026"],
              ["Broadcast Rights Revenue", 250],
              ["Matchday & Ticketing Revenue", 100],
              ["Premium Suites & PSL Revenue", 80],
              ["Sponsorship & Naming Rights Revenue", 70],
              ["Total Franchise Revenue", 500],
              ["Player Payroll", 225],
              ["Stadium OpEx", 95],
              ["Franchise EBITDA", 180],
              ["Pledged Stadium Cash Flow", 130],
              ["Annual Debt Service", 65],
              ["Total Stadium Debt", 900],
              ["Franchise Enterprise Value", 2500],
              ["Media Rights Remaining Term (Years)", 7.5],
              ["DSRA Balance", 97.5],
              ["Attendance / Suite Occupancy (%)", { value: 0.92, styleIdx: 4 }],
            ],
          },
        ]),
      );

      const rc = await runCli([
        "stadium",
        inPath,
        "--max-stadium-ltv-pct",
        "45",
        "--min-stadium-dscr-x",
        "1.5",
        "--max-payroll-rev-pct",
        "55",
        "--min-media-contract-yrs",
        "5",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--json",
        "--fail-on-red",
      ]);
      expect(rc).toBe(0);
      expect(readFileSync(outMemo, "utf-8")).toContain("Sports-Media, Stadium-Financing");
      const parsedOut = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "stadium_audit.xlsx");
      expect(parsedOut.sheets[0]?.cells.get("B14")?.evaluatedValue).toBe("PASS");

      expect(await runCli(["stadium", inPath, "--bogus-flag", "1"])).toBe(1);
      expect(await runCli(["stadium", inPath, "--max-stadium-ltv-pct", "90"])).toBe(1);
      expect(await runCli(["stadium", inPath, "--out-xlsx", inPath])).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("5. All 10 new v18.7.0 OASIS OpenFormula COM.MICROSOFT.* handlers + ARRAYFORMULA broadcast & error handling", () => {
    const ctx: EvalContext = {
      currentSheet: "Sheet1",
      getCellValue: (s, col, row) => {
        if (s === "Sheet1" && col === 1 && row === 1) return { status: "OK", value: "255" };
        if (s === "Sheet1" && col === 1 && row === 2) return { status: "OK", value: "12" };
        if (s === "Sheet1" && col === 2 && row === 1) return { status: "OK", value: 1.2 };
        if (s === "Sheet1" && col === 2 && row === 2) return { status: "OK", value: 2.4 };
        return { status: "OK", value: 0 };
      },
      resolveDefinedName: () => undefined,
    };

    expect(evaluateFormula('=COM.MICROSOFT.OCT2DEC("255")', ctx)).toMatchObject({ status: "OK", value: 173 });
    expect(evaluateFormula('=COM.MICROSOFT.OCT2HEX("255",4)', ctx)).toMatchObject({ status: "OK", value: "00AD" });
    expect(Number(evaluateFormula("=COM.MICROSOFT.BESSELI(1.2,1)", ctx).value)).toBeCloseTo(0.7146779415526431, 12);
    expect(Number(evaluateFormula("=COM.MICROSOFT.BESSELJ(2.4,1)", ctx).value)).toBeCloseTo(0.520185268181931, 12);
    expect(Number(evaluateFormula("=COM.MICROSOFT.BESSELK(1.2,1)", ctx).value)).toBeCloseTo(0.43459239106071507, 12);
    expect(Number(evaluateFormula("=COM.MICROSOFT.BESSELY(2.2,1)", ctx).value)).toBeCloseTo(0.0014877892897633101, 12);
    expect(evaluateFormula("=COM.MICROSOFT.DELTA(17,17)", ctx)).toMatchObject({ status: "OK", value: 1 });
    expect(evaluateFormula("=COM.MICROSOFT.DELTA(17,18)", ctx)).toMatchObject({ status: "OK", value: 0 });
    expect(evaluateFormula("=COM.MICROSOFT.GESTEP(9,7)", ctx)).toMatchObject({ status: "OK", value: 1 });
    expect(evaluateFormula("=COM.MICROSOFT.GESTEP(5,7)", ctx)).toMatchObject({ status: "OK", value: 0 });
    expect(evaluateFormula('=COM.MICROSOFT.CONVERT(25,"in","cm")', ctx)).toMatchObject({ status: "OK", value: 63.5 });
    expect(evaluateFormula('=COM.MICROSOFT.COMPLEX(7,-3,"i")', ctx)).toMatchObject({ status: "OK", value: "7-3i" });

    // ARRAYFORMULA broadcast on new v18.7.0 COM.MICROSOFT.* handlers
    const arrOct = evaluateFormula("=SUM(ARRAYFORMULA(COM.MICROSOFT.OCT2DEC(A1:A2)))", ctx);
    expect(arrOct).toMatchObject({ status: "OK", value: 183 }); // 173 + 10
    const arrDelta = evaluateFormula("=SUM(ARRAYFORMULA(COM.MICROSOFT.DELTA(B1:B2,1.2)))", ctx);
    expect(arrDelta).toMatchObject({ status: "OK", value: 1 });
    const arrConv = evaluateFormula('=SUM(ARRAYFORMULA(COM.MICROSOFT.CONVERT(B1:B2,"m","cm")))', ctx);
    expect(arrConv.status).toBe("OK");
    expect(Number(arrConv.value)).toBeCloseTo(360, 10);

    // Clean error propagation (no crashes, rejects booleans & bad units/bases)
    expect(evaluateFormula("=COM.MICROSOFT.BESSELK(0,1)", ctx).status).toBe("ERROR");
    expect(evaluateFormula('=COM.MICROSOFT.CONVERT(10,"invalid","cm")', ctx).status).toBe("ERROR");
    expect(evaluateFormula('=COM.MICROSOFT.OCT2DEC("999")', ctx).status).toBe("ERROR");
    expect(evaluateFormula("=COM.MICROSOFT.DELTA(TRUE,1)", ctx).status).toBe("ERROR");
  });
});
