/**
 * Crossfoot v14.4.0 — Enterprise Platform Super-Engine #22 + 1,570 Canonical Functions Unit Tests
 * Covers:
 *  1. Clean $500M PE Fund-of-Funds & Secondary LP Portfolio (4 underlying funds, commitment roll-forward,
 *     over-commitment pacing, liquidity coverage, paid-in-weighted TVPI === DPI + RVPI, gross-to-net fee drag,
 *     secondary pricing bridge, Day-1 NAV uplift, KS-PME & Direct Alpha) -> PASS (100/100 A+)
 *  2. Simple-Average TVPI Manipulation Trap + KS-PME vs Direct Alpha Sign Contradiction + Capital-Call Default Risk (<0.25x) -> FAIL (<= 40 F)
 *  3. Fail-Closed Formula Integrity Gate + Non-LP Anchor Rejection (`INCOMPLETE`) + Gross/Net IRR Inversion
 *  4. Multi-Fund PDF Parity + CLI `crossfoot fof` End-to-End Execution & Strict Flag Validation
 *  5. All 10 v14.4.0 Calc-24.2-Native `*_ADD` Text, Conversion, Type & Logical Handlers (`FIND_ADD`, `SEARCH_ADD`, `SUBSTITUTE_ADD`, `REPLACE_ADD`, `VALUE_ADD`, `CONCATENATE_ADD`, `T_ADD`, `N_ADD`, `TYPE_ADD`, `NOT_ADD`) + ARRAYFORMULA broadcast + strict 3D/defined-name/matrixErrors guards!
 */

import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  parseFinancialNumber,
  renderPeSecondaryLpMarkdown,
  runPeSecondaryLpAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportPeSecondaryLpAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v14.4.0 — Enterprise Super-Engine #22 (PE FoF / Secondary LP Portfolio) & 1,570 Fns", () => {
  test("1. Clean $500M PE Fund-of-Funds & Secondary LP Portfolio passes all Commitment, Liquidity, Multi-Fund TVPI, Secondary & PME proofs (100/100 A+)", async () => {
    // 4 Underlying PE Funds ($500M total commitment, $400M paid-in, $100M unfunded, $260M dist, $480M NAV -> Total Value $740M):
    //   DPI = 260/400 = 0.65x; RVPI = 480/400 = 1.20x; TVPI = 740/400 = 1.85x (0.65 + 1.20 = 1.85x!)
    //   Target Allocation = $420M -> Over-Commitment Ratio = 500/420 = 119.05% (<= 130%)
    //   Liquid Reserves $45M + Credit Line $35M = $80M -> Liquidity Coverage = 80/100 = 0.80x (>= 0.50x)
    //   Gross IRR 22.50%, Net IRR 18.20%, Fee Drag 430 bps (<= 600 bps); Gross MOIC 2.15x >= Net TVPI 1.85x
    //   Secondary Purchase: Reference NAV $200M, 88.0% of NAV (12.0% discount) -> Purchase Price $176M,
    //   Day-1 Uplift $24M (+13.64% = 200/176 - 1), Deferred $36M -> Upfront $140M, Assumed Unfunded $24M -> Total Exposure $200M
    //   KS-PME = 1.24x, Direct Alpha = +415 bps (consistent!)
    const bytes = buildCleanXlsxBytes([
      {
        name: "FoF_LP_Portfolio",
        rows: [
          ["Horizon PE Fund-of-Funds IV — LP Portfolio Report ($ in millions)", "Q3 2026"],
          ["Fund Name", "Vintage", "Commitment ($M)", "Paid-In ($M)", "Unfunded ($M)", "Distributions ($M)", "NAV ($M)", "DPI", "RVPI", "TVPI", "Net IRR (%)", "KS-PME"],
          ["Apex Buyout VII", 2019, 150, 140, 10, 126, 154, { formula: "=F3/D3", value: 0.9 }, { formula: "=G3/D3", value: 1.1 }, { formula: "=H3+I3", value: 2.0 }, { value: 0.215, styleIdx: 4 }, 1.32],
          ["Summit Growth IV", 2020, 120, 100, 20, 70, 125, { formula: "=F4/D4", value: 0.7 }, { formula: "=G4/D4", value: 1.25 }, { formula: "=H4+I4", value: 1.95 }, { value: 0.192, styleIdx: 4 }, 1.26],
          ["Vanguard Tech V", 2021, 130, 100, 30, 50, 130, { formula: "=F5/D5", value: 0.5 }, { formula: "=G5/D5", value: 1.3 }, { formula: "=H5+I5", value: 1.8 }, { value: 0.168, styleIdx: 4 }, 1.18],
          ["Atlas Mid-Market III", 2022, 100, 60, 40, 14, 71, { formula: "=F6/D6", value: 14 / 60 }, { formula: "=G6/D6", value: 71 / 60 }, { formula: "=H6+I6", value: 85 / 60 }, { value: 0.145, styleIdx: 4 }, 1.15],
          [],
          ["Total Commitments", { formula: "=SUM(C3:C6)", value: 500 }],
          ["Paid-In Capital", { formula: "=SUM(D3:D6)", value: 400 }],
          ["Unfunded Commitments", { formula: "=SUM(E3:E6)", value: 100 }],
          ["Called (%)", { formula: "=B9/B8", value: 0.8, styleIdx: 4 }],
          ["Target Allocation", 420],
          ["Over-Commitment Ratio (%)", { formula: "=B8/B12", value: 500 / 420, styleIdx: 4 }],
          ["Cash & Liquid Reserves", 45],
          ["Credit Line Available", 35],
          ["Unfunded Liquidity Coverage Ratio", { formula: "=(B14+B15)/B10", value: 0.8 }],
          ["Cumulative Distributions", { formula: "=SUM(F3:F6)", value: 260 }],
          ["Residual NAV", { formula: "=SUM(G3:G6)", value: 480 }],
          ["Total Portfolio Value", { formula: "=B17+B18", value: 740 }],
          ["Net Gain / (Loss)", { formula: "=B19-B9", value: 340 }],
          ["DPI", { formula: "=B17/B9", value: 0.65 }],
          ["RVPI", { formula: "=B18/B9", value: 1.2 }],
          ["TVPI", { formula: "=B21+B22", value: 1.85 }],
          ["Gross MOIC", 2.15],
          ["Gross IRR (%)", { value: 0.225, styleIdx: 4 }],
          ["Net IRR (%)", { value: 0.182, styleIdx: 4 }],
          ["Gross-to-Net Fee Drag (bps)", 430],
          [],
          ["Reference NAV", 200],
          ["Purchase Price (% of NAV)", { value: 0.88, styleIdx: 4 }],
          ["Secondary Discount to NAV (%)", { value: 0.12, styleIdx: 4 }],
          ["Secondary Purchase Price", { formula: "=B29*B30", value: 176 }],
          ["Day-1 Implied Uplift ($M)", { formula: "=B29-B32", value: 24 }],
          ["Day-1 Implied Uplift (%)", { formula: "=B29/B32-1", value: 200 / 176 - 1, styleIdx: 4 }],
          ["Deferred Payment", 36],
          ["Upfront Equity Funded", { formula: "=B32-B35", value: 140 }],
          ["Assumed Unfunded Commitments", 24],
          ["Total Secondary Exposure", { formula: "=B32+B37", value: 200 }],
          ["KS-PME", 1.24],
          ["Direct Alpha (bps)", 415],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "horizon_fof_q3_2026.xlsx");
    const rep = runPeSecondaryLpAudit({ xlsxModel: wb, sourceName: wb.fileName });

    expect(rep.version).toBe(CROSSFOOT_VERSION);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBeGreaterThanOrEqual(24);
    expect(rep.metrics.lpScore).toBe(100);
    expect(rep.metrics.lpGrade).toBe("A+");
    expect(rep.fundSchedule.length).toBe(4);
    expect(rep.metrics.tvpi).toBeCloseTo(1.85, 2);
    expect(rep.metrics.day1UpliftPct).toBeCloseTo(13.636, 2);
    expect(rep.metrics.ksPme).toBeCloseTo(1.24, 2);

    // 2-tab live-formula .xlsx export & Markdown memo verification
    const exported = exportPeSecondaryLpAuditXlsx(rep, { clientName: "Horizon Endowment", engagementPeriod: "Q3 2026" });
    const parsedExp = await parseXlsxBytes(exported, "lp_fof_audit.xlsx");
    expect(parsedExp.sheets.map((s) => s.name)).toEqual(["_Crossfoot_LP_Portfolio_Audit", "_Crossfoot_LP_Funds"]);
    expect(parsedExp.sheets[0]!.cells.get("B8")?.formula).toContain("=COUNTA(");
    expect(parsedExp.sheets[0]!.cells.get("B9")?.formula).toContain("=COUNTIF(");
    const hasWeightedTvpiFormula = Array.from(parsedExp.sheets[1]!.cells.values()).some(
      (c) => typeof c.formula === "string" && c.formula.includes("+G") && c.formula.includes("/D"),
    );
    expect(hasWeightedTvpiFormula).toBe(true);

    const md = renderPeSecondaryLpMarkdown(rep, { clientName: "Horizon Endowment" });
    expect(md).toContain("Horizon Endowment");
    expect(md).toContain("Apex Buyout VII");
    expect(md).toContain("100/100 (A+)");
  });

  test("2. Simple-Average TVPI Trap + KS-PME/Direct Alpha Sign Contradiction + Capital-Call Default Risk -> FAIL & score <= 40 (F)", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Secondary_LP_Stress",
        rows: [
          ["Stressed LP Portfolio ($ in millions)", "Q4 2026"],
          ["Total Commitments", 400],
          ["Paid-In Capital", 200],
          ["Unfunded Commitments", 200],
          ["Cash & Liquid Reserves", 30], // Liquidity Coverage = 30 / 200 = 0.15x < 0.25x -> CRITICAL FAIL!
          ["Cumulative Distributions", 80],
          ["Residual NAV", 140],
          ["DPI", 0.4],
          ["RVPI", 0.7],
          ["TVPI", 1.5], // Manipulated simple-average TVPI (actual = 1.10x)!
          ["Gross IRR (%)", { value: 0.12, styleIdx: 4 }],
          ["Net IRR (%)", { value: 0.15, styleIdx: 4 }], // Net > Gross inversion -> FAIL!
          ["KS-PME", 1.18],
          ["Direct Alpha (bps)", -220], // Sign contradiction -> CRITICAL FAIL!
        ],
      },
    ]);
    const rep = runPeSecondaryLpAudit({ xlsxModel: await parseXlsxBytes(bytes, "stressed_lp.xlsx") });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.metrics.lpScore).toBeLessThanOrEqual(40);
    expect(rep.metrics.lpGrade).toBe("F");
    expect(rep.checks.some((c) => /CAPITAL-CALL DEFAULT RISK/i.test(c.detail))).toBe(true);
    expect(rep.checks.some((c) => /PME SIGN CONTRADICTION/i.test(c.detail))).toBe(true);
    expect(rep.checks.some((c) => /simple-average TVPI/i.test(c.detail))).toBe(true);
    expect(rep.checks.some((c) => /Net IRR.*exceeds Gross IRR/i.test(c.detail))).toBe(true);
  });

  test("3. Fail-Closed Formula Integrity Gate & Non-LP Anchor Rejection", async () => {
    const errBytes = buildCleanXlsxBytes([
      {
        name: "FoF_Broken",
        rows: [
          ["LP Portfolio ($ in millions)", "Q3 2026"],
          ["Paid-In Capital", 200],
          ["TVPI", { formula: "=1/0", value: "#DIV/0!" }],
          ["KS-PME", 1.15],
        ],
      },
    ]);
    const repErr = runPeSecondaryLpAudit({ xlsxModel: await parseXlsxBytes(errBytes, "broken_lp.xlsx") });
    expect(repErr.overallStatus).toBe("FAIL");
    expect(repErr.checks.some((c) => c.kind === "LP_EVAL_ERROR")).toBe(true);
    expect(repErr.metrics.lpScore).toBeLessThanOrEqual(40);

    const corpBytes = buildCleanXlsxBytes([
      {
        name: "Income_Statement",
        rows: [
          ["Retail Corp P&L", "FY2026"],
          ["Revenue", 500],
          ["COGS", 300],
          ["EBITDA", 120],
        ],
      },
    ]);
    const repCorp = runPeSecondaryLpAudit({ xlsxModel: await parseXlsxBytes(corpBytes, "corp.xlsx") });
    expect(repCorp.overallStatus).toBe("INCOMPLETE");
    expect(repCorp.checks.length).toBe(0);
  });

  test("4. Multi-Fund PDF Parity + CLI `crossfoot fof` End-to-End Execution & Strict Flag Validation", async () => {
    const bbox = { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 };
    let seq = 1;
    const mkCell = (rawText: string, colIndex = 0, appliedScale = 1_000_000n) => ({
      id: `lp-c-${seq++}`,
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
      fileName: "euro_fof_q3.pdf",
      sha256Hex: "b".repeat(64),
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
          title: "Euro PE Fund-of-Funds Summary (EUR in millions)",
          bannerScale: 1_000_000n,
          headers: ["Value"],
          rows: [
            mkRow(0, "Total Commitments", [mkCell("200", 0)]),
            mkRow(1, "Paid-In Capital", [mkCell("150", 0)]),
            mkRow(2, "Unfunded Commitments", [mkCell("50", 0)]),
            mkRow(3, "Cumulative Distributions", [mkCell("90", 0)]),
            mkRow(4, "Residual NAV", [mkCell("180", 0)]),
            mkRow(5, "DPI", [mkCell("0.60x", 0, 1n)]),
            mkRow(6, "RVPI", [mkCell("1.20x", 0, 1n)]),
            mkRow(7, "TVPI", [mkCell("1.80x", 0, 1n)]),
            mkRow(8, "KS-PME", [mkCell("1.19x", 0, 1n)]),
            mkRow(9, "Direct Alpha (bps)", [mkCell("340 bps", 0, 1n)]),
          ],
        },
        {
          id: "t2",
          page: 1,
          title: "Underlying Funds (EUR in millions)",
          bannerScale: 1_000_000n,
          headers: ["Commitment", "Paid-In", "Unfunded", "Distributions", "NAV", "DPI", "RVPI", "TVPI"],
          rows: [
            mkRow(0, "Nordic Buyout IV", [mkCell("100", 0), mkCell("80", 1), mkCell("20", 2), mkCell("56", 3), mkCell("104", 4), mkCell("0.70x", 5, 1n), mkCell("1.30x", 6, 1n), mkCell("2.00x", 7, 1n)]),
            mkRow(1, "DACH Growth III", [mkCell("100", 0), mkCell("70", 1), mkCell("30", 2), mkCell("34", 3), mkCell("76", 4), mkCell("0.49x", 5, 1n), mkCell("1.09x", 6, 1n), mkCell("1.57x", 7, 1n)]),
          ],
        },
      ],
    };

    const pdfRep = runPeSecondaryLpAudit({ pdfDoc });
    expect(pdfRep.overallStatus).toBe("PASS");
    expect(pdfRep.metrics.currency).toBe("EUR");
    expect(pdfRep.fundSchedule.length).toBe(2);
    expect(pdfRep.failCount).toBe(0);

    // CLI E2E
    const dir = mkdtempSync(join(tmpdir(), "cf-fof-cli-"));
    try {
      const inPath = join(dir, "fof_model.xlsx");
      const outXlsx = join(dir, "fof_out.xlsx");
      const outMemo = join(dir, "fof_out.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "LP_Summary",
            rows: [
              ["LP Portfolio ($ in millions)", "Q3 2026"],
              ["Total Commitments", 300],
              ["Paid-In Capital", 200],
              ["Unfunded Commitments", 100],
              ["Cumulative Distributions", 120],
              ["Residual NAV", 220],
              ["DPI", 0.6],
              ["RVPI", 1.1],
              ["TVPI", 1.7],
              ["KS-PME", 1.15],
              ["Direct Alpha (bps)", 280],
            ],
          },
        ]),
      );
      const rc = await runCli([
        "fof",
        inPath,
        "--max-overcommit-pct",
        "130%",
        "--min-liquidity-cov",
        "0.5x",
        "--min-pme",
        "1.0x",
        "--max-fee-drag-bps",
        "600bps",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--fail-on-red",
      ]);
      expect(rc).toBe(0);
      expect(readFileSync(outMemo, "utf-8")).toContain("LP Portfolio Integrity Score");
      const outWb = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "fof_out.xlsx");
      expect(outWb.sheets.some((s) => s.name === "_Crossfoot_LP_Portfolio_Audit")).toBe(true);

      // Reject mismatched unit suffix (`--max-overcommit-pct 130bps`)
      expect(await runCli(["fof", inPath, "--max-overcommit-pct", "130bps"])).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("5. All 10 v14.4.0 Calc-24.2-Native *_ADD Handlers + ARRAYFORMULA Broadcast + Strict 3D/Defined-Name/matrixErrors Guards", () => {
    const cells: Record<string, number | string | boolean | null> = {
      "S!A1": "FOF_LP_2026",
      "S!A2": "SEC_LP_2027",
      "S!B1": "1,250.50",
      "S!B2": "2,500.75",
    };
    const ctx = {
      currentSheet: "S",
      resolveDefinedName: (name: string) => {
        const up = name.toUpperCase();
        if (up === "ONECELL") return "S!A1:A1";
        if (up === "MULTIRANGE") return "S!A1:A2";
        return undefined;
      },
      getCellValue: (sh: string, col: number, row: number) => {
        const colL = String.fromCharCode(64 + col);
        const key = `${sh}!${colL}${row}`;
        return { status: "OK" as const, value: key in cells ? cells[key]! : null };
      },
    };

    expect(evaluateFormula('=FIND_ADD("LP","FOF_LP_2026")', ctx).value).toBe(5);
    expect(evaluateFormula('=SEARCH_ADD("pme","Direct_PME_Alpha")', ctx).value).toBe(8);
    expect(evaluateFormula('=SUBSTITUTE_ADD("DPI_RVPI_TVPI","_","/")', ctx).value).toBe("DPI/RVPI/TVPI");
    expect(evaluateFormula('=REPLACE_ADD("Secondary2025",10,4,"2026")', ctx).value).toBe("Secondary2026");
    expect(evaluateFormula('=VALUE_ADD("1,875.25")', ctx).value).toBe(1875.25);
    expect(evaluateFormula('=CONCATENATE_ADD("FoF","-","TVPI")', ctx).value).toBe("FoF-TVPI");
    expect(evaluateFormula('=T_ADD("JCurve")', ctx).value).toBe("JCurve");
    expect(evaluateFormula("=T_ADD(123)", ctx).value).toBe("");
    expect(evaluateFormula("=N_ADD(TRUE)", ctx).value).toBe(1);
    expect(evaluateFormula('=TYPE_ADD("PME")', ctx).value).toBe(2);
    expect(evaluateFormula("=TYPE_ADD(S!A1:A2)", ctx).value).toBe(64);
    expect(evaluateFormula("=NOT_ADD(FALSE)", ctx).value).toBe(true);

    // 1x1 matrix unwrapping, matrixErrors propagation, defined-name ranges, 3D ref rejection
    expect(evaluateFormula('=FIND_ADD("LP",HSTACK("FOF_LP_2026"))', ctx).value).toBe(5);
    expect(evaluateFormula("=VALUE_ADD(HSTACK(1/0))", ctx).errorCode).toBe("#DIV/0!");
    expect(evaluateFormula("=NOT_ADD(HSTACK(1/0))", ctx).errorCode).toBe("#DIV/0!");
    expect(evaluateFormula('=FIND_ADD("LP",OneCell)', ctx).value).toBe(5);
    expect(evaluateFormula('=FIND_ADD("LP",MultiRange)', ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula('=FIND_ADD("LP",S1:S2!A1)', ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula('=FIND_ADD("LP","FOF_LP",TRUE)', ctx).errorCode).toBe("#VALUE!");

    // ARRAYFORMULA broadcast across 1-arg and multi-arg v14.4.0 *_ADD handlers!
    const afFind = evaluateFormula('=ARRAYFORMULA(FIND_ADD("LP",S!A1:A2))', ctx);
    expect(afFind.status).toBe("OK");
    expect(afFind.matrix).toEqual([[5], [5]]);

    const afVal = evaluateFormula("=ARRAYFORMULA(VALUE_ADD(S!B1:B2))", ctx);
    expect(afVal.status).toBe("OK");
    expect(afVal.matrix).toEqual([[1250.5], [2500.75]]);
  });
});
