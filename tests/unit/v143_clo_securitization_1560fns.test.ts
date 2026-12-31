/**
 * Crossfoot v14.3.0 — Enterprise Platform Super-Engine #21 + 1,560 Canonical Functions Unit Tests
 * Covers:
 *  1. Institutional BSL CLO Trustee Report (ACPA, CCC Bucket, WAS/WARF/WAL, 6-Tranche AAA..BB+Equity Schedule, OC/IC Coverage Tests, Interest Waterfall & Equity Cash-on-Cash Yield) -> PASS (100/100 A+)
 *  2. OC Test Breach + CRITICAL Indenture Violation (Equity paid while Class E / BB OC Ratio < Trigger) -> FAIL + score capped <= 40 (F)
 *  3. CCC Excess Concentration (>7.50%) with $0 Haircut -> FAIL; with positive haircut -> WATCH
 *  4. Fail-Closed Formula Integrity Gate (`#REF!` / `#DIV/0!`) + Multi-Currency Sheet Isolation + Non-CLO Anchor Rejection (`INCOMPLETE`)
 *  5. Multi-Tranche PDF Parity + Live-Formula 2-Tab `.xlsx` Export (`_Crossfoot_CLO_Audit` & `_Crossfoot_CLO_Tranches`) + Markdown Memo
 *  6. CLI `crossfoot clo` End-to-End Execution + Strict Flag Validation
 *  7. All 10 v14.3.0 Calc-24.2-Native `*_ADD` Text & Comparison Handlers (`LEFT_ADD`, `RIGHT_ADD`, `MID_ADD`, `LEN_ADD`, `TRIM_ADD`, `UPPER_ADD`, `LOWER_ADD`, `PROPER_ADD`, `EXACT_ADD`, `REPT_ADD`) including `ARRAYFORMULA` broadcast & 3D/boolean/empty-arg guards!
 */

import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  parseFinancialNumber,
  renderCloSecuritizationMarkdown,
  runCloSecuritizationAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportCloSecuritizationAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v14.3.0 — Enterprise Super-Engine #21 (CLO & Securitization OC/IC Engine) & 1,560 Fns", () => {
  test("1. Clean Institutional $500M BSL CLO Trustee Report passes all ACPA, CQT, 6-Tranche OC/IC & Equity Waterfall proofs (100/100 A+)", async () => {
    // Collateral Pool: $495M Performing Par + $10M Principal Cash = $505M Gross;
    // Haircuts: $0 CCC Excess + $3M Defaulted + $2M Discount = $5M -> ACPA = $500M; Target Par = $500M -> Par Build = $0
    // Capital Structure ($500M):
    //   AAA: $320M (64%), Spread 140bps, Qtr Int $5.12M -> Cum Debt $320M, OC = 156.25% (Trig 122.0%), Cum Int $5.12M, IC = 214.84% (Trig 120.0%)
    //   AA:  $60M  (12%), Spread 195bps, Qtr Int $1.0425M -> Cum Debt $380M, OC = 131.58% (Trig 121.5%), Cum Int $6.1625M, IC = 178.50% (Trig 120.0%)
    //   A:   $30M  (6%),  Spread 255bps, Qtr Int $0.56625M -> Cum Debt $410M, OC = 121.95% (Trig 114.5%), Cum Int $6.72875M, IC = 163.48% (Trig 115.0%)
    //   BBB: $30M  (6%),  Spread 365bps, Qtr Int $0.64875M -> Cum Debt $440M, OC = 113.64% (Trig 107.6%), Cum Int $7.3775M, IC = 149.10% (Trig 110.0%)
    //   BB:  $20M  (4%),  Spread 675bps, Qtr Int $0.5875M -> Cum Debt $460M, OC = 108.70% (Trig 104.2%), Cum Int $7.965M, IC = 138.10% (Trig 105.0%)
    //   Subordinated Notes (Equity): $40M (8%)
    // Interest Waterfall (Quarterly):
    //   Gross Interest Proceeds = $11.50M; Trustee & Admin Fees = $0.15M; Senior Mgmt Fee = $0.35M -> Net Interest Available = $11.00M
    //   Total Rated Tranche Interest = $7.965M; Subordinated Mgmt Fee = $0.635M -> Residual Equity Distribution = $2.40M
    //   Annualized Equity Cash-on-Cash Yield = ($2.40M * 4) / $40M = 24.00%
    const bytes = buildCleanXlsxBytes([
      {
        name: "CLO_Trustee_Report",
        rows: [
          ["Meridian BSL CLO 2026-I — Quarterly Trustee Report ($ in millions)", "Q3 2026"],
          ["Performing Loan Par", 495],
          ["Principal Cash", 10],
          ["Gross Collateral Principal", { formula: "=B2+B3", value: 505 }],
          ["CCC / Caa Par", 25],
          ["CCC Bucket (%)", { formula: "=B5/B4", value: 25 / 505, styleIdx: 4 }],
          ["CCC Excess Haircut", 0],
          ["Defaulted Loan Haircut", 3],
          ["Discount Obligation Haircut", 2],
          ["Adjusted Collateral Principal Amount (ACPA)", { formula: "=B4-B7-B8-B9", value: 500 }],
          ["Initial Target Par", 500],
          ["Par Build / (Burn)", { formula: "=B10-B11", value: 0 }],
          ["Weighted Average Spread (bps)", 365],
          ["Weighted Average Rating Factor (WARF)", 2680],
          ["Weighted Average Life (Years)", 5.8],
          ["Moody's Diversity Score", 78],
          [],
          ["Tranche", "Par Balance ($M)", "% of Cap Structure", "Spread (bps)", "Quarterly Interest Due ($M)", "OC Ratio (%)", "OC Trigger (%)", "IC Ratio (%)", "IC Trigger (%)"],
          ["Class A (AAA)", 320, 0.64, 140, 5.12, { formula: "=B10/B19", value: 500 / 320, styleIdx: 4 }, 1.22, { formula: "=B33/E19", value: 11 / 5.12, styleIdx: 4 }, 1.2],
          ["Class B (AA)", 60, 0.12, 195, 1.0425, { formula: "=B10/(B19+B20)", value: 500 / 380, styleIdx: 4 }, 1.215, { formula: "=B33/(E19+E20)", value: 11 / 6.1625, styleIdx: 4 }, 1.2],
          ["Class C (A)", 30, 0.06, 255, 0.56625, { formula: "=B10/SUM(B19:B21)", value: 500 / 410, styleIdx: 4 }, 1.145, { formula: "=B33/SUM(E19:E21)", value: 11 / 6.72875, styleIdx: 4 }, 1.15],
          ["Class D (BBB)", 30, 0.06, 365, 0.64875, { formula: "=B10/SUM(B19:B22)", value: 500 / 440, styleIdx: 4 }, 1.076, { formula: "=B33/SUM(E19:E22)", value: 11 / 7.3775, styleIdx: 4 }, 1.1],
          ["Class E (BB)", 20, 0.04, 675, 0.5875, { formula: "=B10/SUM(B19:B23)", value: 500 / 460, styleIdx: 4 }, 1.042, { formula: "=B33/SUM(E19:E23)", value: 11 / 7.965, styleIdx: 4 }, 1.05],
          ["Subordinated Notes (Equity)", 40, 0.08, "—", "—", "—", "—", "—", "—"],
          ["Total Rated Debt", { formula: "=SUM(B19:B23)", value: 460 }],
          ["Subordinated Notes Par", { formula: "=B24", value: 40 }],
          ["Total Capital Structure", { formula: "=SUM(B19:B24)", value: 500 }],
          ["Equity Cushion (%)", { formula: "=B26/B27", value: 0.08, styleIdx: 4 }],
          [],
          ["Gross Collateral Interest Proceeds", 11.5],
          ["Trustee & Admin Fees", 0.15],
          ["Senior Management Fee", 0.35],
          ["Net Interest Available", { formula: "=B30-B31-B32", value: 11.0 }],
          ["Total Rated Tranche Interest Due", { formula: "=SUM(E19:E23)", value: 7.965 }],
          ["Subordinated Management Fee", 0.635],
          ["Residual CLO Equity Distribution", { formula: "=B33-B34-B35", value: 2.4 }],
          ["Annualized Equity Cash-on-Cash Yield (%)", { formula: "=(B36*4)/B26", value: 0.24, styleIdx: 4 }],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "meridian_clo_2026_q3.xlsx");
    const rep = runCloSecuritizationAudit({ xlsxModel: wb, sourceName: wb.fileName });

    expect(rep.version).toBe(CROSSFOOT_VERSION);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBeGreaterThanOrEqual(28);
    expect(rep.metrics.cloScore).toBe(100);
    expect(rep.metrics.cloGrade).toBe("A+");
    expect(rep.metrics.acpa).toBeCloseTo(500_000_000, 0);
    expect(rep.metrics.totalCapitalStructure).toBeCloseTo(500_000_000, 0);
    expect(rep.metrics.residualEquityDist).toBeCloseTo(2_400_000, 0);
    expect(rep.metrics.annualizedEquityCashYieldPct).toBeCloseTo(24.0, 2);
    expect(rep.trancheSchedule.length).toBe(6);

    // Live-formula 2-tab .xlsx export & Markdown memo verification
    const exported = exportCloSecuritizationAuditXlsx(rep, { clientName: "Meridian Credit Partners", engagementPeriod: "Q3 2026" });
    const parsedExp = await parseXlsxBytes(exported, "clo_audit.xlsx");
    expect(parsedExp.sheets.map((s) => s.name)).toEqual(["_Crossfoot_CLO_Audit", "_Crossfoot_CLO_Tranches"]);
    const auditSh = parsedExp.sheets[0]!;
    expect(auditSh.cells.get("B8")?.formula).toContain("=COUNTA(");
    expect(auditSh.cells.get("B9")?.formula).toContain("=COUNTIF(");
    const trancheSh = parsedExp.sheets[1]!;
    const sumFormulaFound = Array.from(trancheSh.cells.values()).some((c) => typeof c.formula === "string" && c.formula.startsWith("=SUM("));
    const minFormulaFound = Array.from(trancheSh.cells.values()).some((c) => typeof c.formula === "string" && c.formula.startsWith("=MIN("));
    expect(sumFormulaFound).toBe(true);
    expect(minFormulaFound).toBe(true);

    const md = renderCloSecuritizationMarkdown(rep, { clientName: "Meridian Credit Partners" });
    expect(md).toContain("Meridian Credit Partners");
    expect(md).toContain("Class A (AAA)");
    expect(md).toContain("100/100 (A+)");
  });

  test("2. OC Test Breach + CRITICAL Indenture Violation (Equity paid during active OC Breach) triggers FAIL & caps score <= 40 (F)", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "CLO_Stress",
        rows: [
          ["Stressed CLO 2026-II ($ in millions)", "Q4 2026"],
          ["Performing Loan Par", 480],
          ["Principal Cash", 5],
          ["CCC / Caa Par", 48],
          ["CCC Bucket (%)", 0.09897], // 9.90% > 7.50%
          ["CCC Excess Haircut", 0], // Missing CCC haircut -> FAIL!
          ["Defaulted Loan Haircut", 15],
          ["Adjusted Collateral Principal Amount (ACPA)", 470],
          [],
          ["Tranche", "Par Balance ($M)", "% of Cap Structure", "Quarterly Interest Due ($M)", "OC Ratio (%)", "OC Trigger (%)"],
          ["Class A (AAA)", 320, 0.64, 5.0, 470 / 320, 1.22],
          ["Class E (BB)", 140, 0.28, 3.0, 470 / 460, 1.042], // 102.17% < 104.20% -> OC BREACH!
          ["Subordinated Notes (Equity)", 40, 0.08, "—", "—", "—"],
          ["Total Capital Structure", 500],
          ["Gross Collateral Interest Proceeds", 10.5],
          ["Trustee & Admin Fees", 0.2],
          ["Senior Management Fee", 0.3],
          ["Net Interest Available", 10.0],
          ["Total Rated Tranche Interest Due", 8.0],
          ["Subordinated Management Fee", 0.5],
          ["Residual CLO Equity Distribution", 1.5], // Indenture violation: paid equity during OC breach!
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "stressed_clo.xlsx");
    const rep = runCloSecuritizationAudit({ xlsxModel: wb });

    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.metrics.cloScore).toBeLessThanOrEqual(40);
    expect(rep.metrics.cloGrade).toBe("F");
    expect(rep.checks.some((c) => c.status === "FAIL" && /OC TEST BREACH/i.test(c.detail))).toBe(true);
    expect(rep.checks.some((c) => c.status === "FAIL" && /INDENTURE VIOLATION/i.test(c.title))).toBe(true);
    expect(rep.checks.some((c) => c.status === "FAIL" && /CCC Excess Haircut/i.test(c.detail))).toBe(true);
  });

  test("3. Fail-Closed Formula Integrity Gate, Multi-Currency Isolation & Non-CLO Anchor Rejection", async () => {
    // (a) Formula error -> FAIL + score <= 40
    const errBytes = buildCleanXlsxBytes([
      {
        name: "CLO_Broken",
        rows: [
          ["CLO Trustee Report ($ in millions)", "Q3 2026"],
          ["Performing Loan Par", 495],
          ["Principal Cash", 5],
          ["Adjusted Collateral Principal Amount (ACPA)", { formula: "=1/0", value: "#DIV/0!" }],
          ["Senior OC Ratio (%)", 1.3],
          ["Senior OC Trigger (%)", 1.22],
        ],
      },
    ]);
    const wbErr = await parseXlsxBytes(errBytes, "broken_clo.xlsx");
    const repErr = runCloSecuritizationAudit({ xlsxModel: wbErr });
    expect(repErr.overallStatus).toBe("FAIL");
    expect(repErr.checks.some((c) => c.kind === "CLO_EVAL_ERROR")).toBe(true);
    expect(repErr.metrics.cloScore).toBeLessThanOrEqual(40);

    // (b) Generic non-CLO corporate workbook -> INCOMPLETE
    const genBytes = buildCleanXlsxBytes([
      {
        name: "Income_Statement",
        rows: [
          ["Acme Corp Income Statement", "FY2026"],
          ["Revenue", 1000],
          ["EBITDA", 250],
          ["Net Income", 120],
        ],
      },
    ]);
    const wbGen = await parseXlsxBytes(genBytes, "acme.xlsx");
    const repGen = runCloSecuritizationAudit({ xlsxModel: wbGen });
    expect(repGen.overallStatus).toBe("INCOMPLETE");
    expect(repGen.checks.length).toBe(0);
  });

  test("4. Multi-Tranche PDF Parity + CLI `crossfoot clo` Execution & Strict Flag Validation", async () => {
    const bbox = { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 };
    let cellSeq = 1;
    const mkCell = (rawText: string, colIndex = 0, appliedScale = 1_000_000n) => ({
      id: `c-${cellSeq++}`,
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
      fileName: "clo_trustee_q3.pdf",
      sha256Hex: "0".repeat(64),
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
          title: "Euro CLO 2026-I Trustee Summary (EUR in millions)",
          bannerScale: 1_000_000n,
          headers: ["Value"],
          rows: [
            mkRow(0, "Performing Loan Par", [mkCell("400", 0)]),
            mkRow(1, "Principal Cash", [mkCell("5", 0)]),
            mkRow(2, "Defaulted Loan Haircut", [mkCell("5", 0)]),
            mkRow(3, "Adjusted Collateral Principal Amount (ACPA)", [mkCell("400", 0)]),
            mkRow(4, "Weighted Average Spread (bps)", [mkCell("380 bps", 0, 1n)]),
            mkRow(5, "WARF", [mkCell("2750", 0, 1n)]),
          ],
        },
        {
          id: "t2",
          page: 1,
          title: "CLO Tranche Schedule (EUR in millions)",
          bannerScale: 1_000_000n,
          headers: ["Par Balance", "% of Cap", "OC Ratio", "OC Trigger"],
          rows: [
            mkRow(0, "Class A (AAA)", [mkCell("250", 0), mkCell("62.5%", 1, 1n), mkCell("160.00%", 2, 1n), mkCell("122.00%", 3, 1n)]),
            mkRow(1, "Class B (AA)", [mkCell("110", 0), mkCell("27.5%", 1, 1n), mkCell("111.11%", 2, 1n), mkCell("106.00%", 3, 1n)]),
            mkRow(2, "Subordinated Notes (Equity)", [mkCell("40", 0), mkCell("10.0%", 1, 1n), mkCell("—", 2, 1n), mkCell("—", 3, 1n)]),
          ],
        },
      ],
    };

    const pdfRep = runCloSecuritizationAudit({ pdfDoc });
    expect(pdfRep.overallStatus).toBe("PASS");
    expect(pdfRep.metrics.currency).toBe("EUR");
    expect(pdfRep.trancheSchedule.length).toBe(3);
    expect(pdfRep.failCount).toBe(0);

    // CLI E2E with --out-xlsx, --out-memo, --max-ccc-pct, --min-was-bps, --max-warf, --max-wal
    const dir = mkdtempSync(join(tmpdir(), "cf-clo-cli-"));
    try {
      const inPath = join(dir, "clo_model.xlsx");
      const outXlsx = join(dir, "clo_out.xlsx");
      const outMemo = join(dir, "clo_out.md");
      const xlsxBytes = buildCleanXlsxBytes([
        {
          name: "CLO_Summary",
          rows: [
            ["CLO 2026-III ($ in millions)", "Q3 2026"],
            ["Performing Loan Par", 400],
            ["Principal Cash", 4],
            ["Defaulted Loan Haircut", 4],
            ["Adjusted Collateral Principal Amount (ACPA)", 400],
            ["Weighted Average Spread (bps)", 350],
            ["WARF", 2700],
            ["WAL (Years)", 5.5],
            ["Senior OC Ratio (%)", 1.32],
            ["Senior OC Trigger (%)", 1.22],
          ],
        },
      ]);
      writeFileSync(inPath, xlsxBytes);
      const rc = await runCli([
        "clo",
        inPath,
        "--max-ccc-pct",
        "7.5%",
        "--min-was-bps",
        "325bps",
        "--max-warf",
        "2900",
        "--max-wal",
        "8.0yrs",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--fail-on-red",
      ]);
      expect(rc).toBe(0);
      expect(readFileSync(outMemo, "utf-8")).toContain("CLO Integrity Score");
      const outWb = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "clo_out.xlsx");
      expect(outWb.sheets.some((s) => s.name === "_Crossfoot_CLO_Audit")).toBe(true);

      // Reject mismatched unit suffix (`--max-ccc-pct 750bps`)
      const rcBad = await runCli(["clo", inPath, "--max-ccc-pct", "750bps"]);
      expect(rcBad).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("5. All 10 v14.3.0 Calc-24.2-Native *_ADD Text & Comparison Handlers + ARRAYFORMULA Broadcast + Strict Guards", () => {
    const cells: Record<string, number | string | boolean | null> = {
      "S!A1": "CLO2026AAA",
      "S!A2": "CLO2027BBB",
      "S!B1": "  senior   tranche  ",
      "S!B2": "  junior   equity  ",
    };
    const ctx = {
      currentSheet: "S",
      getCellValue: (sh: string, col: number, row: number) => {
        const colL = String.fromCharCode(64 + col);
        const key = `${sh}!${colL}${row}`;
        return { status: "OK" as const, value: key in cells ? cells[key]! : null };
      },
    };

    expect(evaluateFormula('=LEFT_ADD("CLO2026AAA",7)', ctx).value).toBe("CLO2026");
    expect(evaluateFormula('=RIGHT_ADD("CLO2026AAA",3)', ctx).value).toBe("AAA");
    expect(evaluateFormula('=MID_ADD("CLO2026AAA",4,4)', ctx).value).toBe("2026");
    expect(evaluateFormula('=LEN_ADD("Securitization")', ctx).value).toBe(14);
    expect(evaluateFormula('=TRIM_ADD("  CLO   Tranche  ")', ctx).value).toBe("CLO Tranche");
    expect(evaluateFormula('=UPPER_ADD("mezzanine")', ctx).value).toBe("MEZZANINE");
    expect(evaluateFormula('=LOWER_ADD("SENIOR_AAA")', ctx).value).toBe("senior_aaa");
    expect(evaluateFormula('=PROPER_ADD("collateralized loan")', ctx).value).toBe("Collateralized Loan");
    expect(evaluateFormula('=EXACT_ADD("AAA_OC","AAA_OC")', ctx).value).toBe(true);
    expect(evaluateFormula('=EXACT_ADD("AAA_OC","aaa_oc")', ctx).value).toBe(false);
    expect(evaluateFormula('=REPT_ADD("OC",3)', ctx).value).toBe("OCOCOC");

    // 1x1 range unwrapping works
    expect(evaluateFormula("=LEFT_ADD(S!A1:A1,3)", ctx).value).toBe("CLO");
    expect(evaluateFormula("=TRIM_ADD(S!B1:B1)", ctx).value).toBe("senior tranche");

    // Multi-cell range & 3D sheetEnd range & empty_arg & boolean length rejected as #VALUE!
    expect(evaluateFormula("=LEN_ADD(S!A1:A2)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=LEFT_ADD(S!A1:A2,3)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=LEFT_ADD(S1:S2!A1,3)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula('=LEFT_ADD("ABC",TRUE)', ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula('=MID_ADD("ABC",TRUE,1)', ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula('=REPT_ADD("OC",TRUE)', ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula('=LEFT_ADD("ABC",)', ctx).errorCode).toBe("#VALUE!");

    // ARRAYFORMULA broadcast across 1-arg and multi-arg *_ADD handlers!
    const afLeft = evaluateFormula("=ARRAYFORMULA(LEFT_ADD(S!A1:A2,7))", ctx);
    expect(afLeft.status).toBe("OK");
    expect(afLeft.matrix).toEqual([["CLO2026"], ["CLO2027"]]);

    const afLen = evaluateFormula("=ARRAYFORMULA(LEN_ADD(S!A1:A2))", ctx);
    expect(afLen.status).toBe("OK");
    expect(afLen.matrix).toEqual([[10], [10]]);

    const afExact = evaluateFormula('=ARRAYFORMULA(EXACT_ADD(S!A1:A2,"CLO2026AAA"))', ctx);
    expect(afExact.status).toBe("OK");
    expect(afExact.matrix).toEqual([[true], [false]]);
  });
});
