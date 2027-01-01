import { describe, expect, test } from "bun:test";
import { mkdtempSync, rmSync, writeFileSync, readFileSync } from "node:fs";
import { join } from "node:path";
import { tmpdir } from "node:os";
import {
  CROSSFOOT_VERSION,
  auditCpaceAssessmentBond,
  formatCpaceAssessmentBondMarkdown,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportCpaceAssessmentBondAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v20.3.0 — 78th Super-Engine (Commercial PACE / C-PACE Assessment Bond & ABS) + 2,130 Canonical Functions", () => {
  test("1. Clean $250M Nuveen/Petros-style C-PACE ABS Trust passes all 15 deterministic checks (Grade A+)", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    // Pool: $250M C-PACE Assessment on $1,400M Property Value (17.86% PACE LTV), $770M Senior Mortgage (72.86% CLTV), 100% Lender Consent
    // SIR: $400M Cumulative Energy Savings / $250M = 1.60x; Annual Energy Savings $13.0M over 25 yr term (<= 28 yr WUL)
    // Cap-I Reserve $36M / $22.5M Annual PACE Assessment = 19.2 mos
    // NOI $105M / ($52.5M Senior DS + $22.5M Annual PACE) = 1.40x Combined DSCR; Tax Collection 99.3%, Delinquency 0.7%
    // ABS: Class A $200M + Class B $30M = $230M Total Notes -> 8.0% Initial OC; WAC 7.40% - Note Coupon 5.85% - 30 bps Servicing = 125 bps Excess Spread
    // Reserve $6.9M = 3.0% of Notes; ABS DSCR = $22.5M / $17.5M = 1.29x
    // 8 diversified properties across 4 states (<= 15% per property, <= 35% per state)
    const bytes = buildCleanXlsxBytes([
      {
        name: "CPACE_ABS_Model",
        rows: [
          ["GreenBridge C-PACE Assessment Bond Trust 2027-1 ($ in millions)", "FY2027"],
          ["Pool C-PACE Assessment Balance ($M)", 250.0],
          ["As-Stabilized Property Value ($M)", 1400.0],
          ["Senior Mortgage Balance ($M)", 770.0],
          ["C-PACE LTV (%)", { formula: "=B2/B3", value: 250 / 1400, styleIdx: 4 }],
          ["Combined LTV (CLTV) (%)", { formula: "=(B4+B2)/B3", value: 1020 / 1400, styleIdx: 4 }],
          ["Senior Mortgage Lender Consent (%)", { value: 1.0, styleIdx: 4 }],
          ["Cumulative Energy Savings ($M)", 400.0],
          ["Annual Energy Savings ($M)", 13.0],
          ["Savings-to-Investment Ratio (SIR)", { formula: "=B8/B2", value: 1.6 }],
          ["Weighted-Average Useful Life (WUL) (yrs)", 28.0],
          ["C-PACE Assessment Term (yrs)", 25.0],
          ["Capitalized Interest Reserve ($M)", 36.0],
          ["Annual C-PACE Assessment ($M)", 22.5],
          ["Cap-I Reserve Runway (mos)", { formula: "=B13/B14*12", value: 19.2 }],
          ["Annual Property NOI ($M)", 105.0],
          ["Annual Senior Mortgage Debt Service ($M)", 52.5],
          ["Combined Property DSCR (x)", { formula: "=B16/(B17+B14)", value: 1.4 }],
          ["Municipal Tax Collection Rate (%)", { value: 0.993, styleIdx: 4 }],
          ["Property Tax Delinquency (%)", { value: 0.007, styleIdx: 4 }],
          ["Class A C-PACE ABS Notes ($M)", 200.0],
          ["Class B C-PACE ABS Notes ($M)", 30.0],
          ["Total C-PACE ABS Notes ($M)", { formula: "=B21+B22", value: 230.0 }],
          ["Initial Overcollateralization (%)", { formula: "=(B2-B23)/B2", value: 0.08, styleIdx: 4 }],
          ["Pool WAC (%)", { value: 0.074, styleIdx: 4 }],
          ["WA ABS Note Coupon (%)", { value: 0.0585, styleIdx: 4 }],
          ["Master Servicing Fee (bps)", 30],
          ["Initial Excess Spread (bps)", { formula: "=(B25-B26)*10000-B27", value: 125 }],
          ["Liquidity Reserve Account ($M)", 6.9],
          ["Liquidity Reserve (%)", { formula: "=B29/B23", value: 0.03, styleIdx: 4 }],
          ["Annual ABS Debt Service ($M)", 17.5],
          ["ABS Bond DSCR (x)", { formula: "=B14/B31", value: 22.5 / 17.5 }],
        ],
      },
      {
        name: "CPACE_Pool_Assets",
        rows: [
          ["C-PACE Assessment Pool Property Schedule ($ in millions)", "", "", "", "", "", "", "", ""],
          ["Property Name", "State", "Property Type", "Assessment Balance ($M)", "Property Value ($M)", "PACE LTV (%)", "SIR", "Lender Consent", "Share (%)"],
          ["Harborview Multifamily", "CA", "Multifamily", 35.0, 200.0, { value: 0.175, styleIdx: 4 }, 1.65, "Yes", { value: 0.14, styleIdx: 4 }],
          ["Midtown Medical Plaza", "NY", "Healthcare", 35.0, 195.0, { value: 35 / 195, styleIdx: 4 }, 1.55, "Yes", { value: 0.14, styleIdx: 4 }],
          ["Sunbelt Industrial Park", "TX", "Industrial", 32.5, 190.0, { value: 32.5 / 190, styleIdx: 4 }, 1.70, "Yes", { value: 0.13, styleIdx: 4 }],
          ["Bayfront Logistics Hub", "CA", "Industrial", 32.5, 185.0, { value: 32.5 / 185, styleIdx: 4 }, 1.60, "Yes", { value: 0.13, styleIdx: 4 }],
          ["Peachtree Green Hotel", "GA", "Hospitality", 30.0, 165.0, { value: 30 / 165, styleIdx: 4 }, 1.50, "Yes", { value: 0.12, styleIdx: 4 }],
          ["Lone Star Life Sciences", "TX", "Lab/LifeSci", 30.0, 165.0, { value: 30 / 165, styleIdx: 4 }, 1.62, "Yes", { value: 0.12, styleIdx: 4 }],
          ["Hudson River Mixed-Use", "NY", "Multifamily", 27.5, 155.0, { value: 27.5 / 155, styleIdx: 4 }, 1.58, "Yes", { value: 0.11, styleIdx: 4 }],
          ["Atlanta Tech Campus", "GA", "Industrial", 27.5, 145.0, { value: 27.5 / 145, styleIdx: 4 }, 1.56, "Yes", { value: 0.11, styleIdx: 4 }],
          ["Total C-PACE Pool", "", "", { formula: "=SUM(D3:D10)", value: 250.0 }, { formula: "=SUM(E3:E10)", value: 1400.0 }, "", "", "", { formula: "=SUM(I3:I10)", value: 1.0, styleIdx: 4 }],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "greenbridge_cpace_2027.xlsx");
    const rep = auditCpaceAssessmentBond(wb);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.watchCount).toBe(0);
    expect(rep.passCount).toBe(15);
    expect(rep.metrics.cpaceGrade).toBe("A+");
    expect(rep.metrics.paceLtvPct).toBeCloseTo(17.86, 1);
    expect(rep.metrics.combinedLtvPct).toBeCloseTo(72.86, 1);
    expect(rep.metrics.lenderConsentPct).toBe(100);
    expect(rep.metrics.savingsToInvestmentRatio).toBeCloseTo(1.6, 2);
    expect(rep.metrics.initialOcPct).toBeCloseTo(8.0, 2);
    expect(rep.metrics.excessSpreadBps).toBeCloseTo(125, 1);
    expect(rep.metrics.absDscr).toBeCloseTo(1.2857, 3);
    expect(rep.metrics.maxPropertySharePct).toBeCloseTo(14.0, 1);
    expect(rep.metrics.maxStateSharePct).toBeCloseTo(27.0, 1);
    expect(rep.assets.length).toBe(8);

    const md = formatCpaceAssessmentBondMarkdown(rep);
    expect(md).toContain("C-PACE");
    expect(md).toContain("Harborview Multifamily");

    // Live-formula 2-tab .xlsx export round-trip!
    const outXlsx = exportCpaceAssessmentBondAuditXlsx(rep, { clientName: "GreenBridge C-PACE 2027-1" });
    const parsedOut = await parseXlsxBytes(outXlsx, "cpace_out.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_CPACE_ABS", "_Crossfoot_CPACE_Assets"]);
    const s1 = parsedOut.sheets[0]!;
    expect(s1.cells.get("B10")?.evaluatedValue).toBe(15);
    expect(s1.cells.get("B11")?.evaluatedValue).toBe(15);
    expect(s1.cells.get("B14")?.evaluatedValue).toBe("PASS");
    const s2 = parsedOut.sheets[1]!;
    expect(s2.cells.get("D10")?.formula).toBe("=SUM(D2:D9)");
    expect(Number(s2.cells.get("D10")?.evaluatedValue)).toBeCloseTo(250e6, -3);
  });

  test("2. Distressed C-PACE ABS fails on unconsented lien, SIR < 1.0x, Term > Useful Life, high PACE LTV/CLTV, low OC/DSCR & concentrated single-state pool", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Distressed_CPACE",
        rows: [
          ["Stress C-PACE Bond Trust ($ in millions)", "FY2027"],
          ["Pool C-PACE Assessment Balance ($M)", 100.0],
          ["As-Stabilized Property Value ($M)", 250.0], // 40% PACE LTV -> FAIL
          ["Senior Mortgage Balance ($M)", 150.0], // 100% CLTV -> FAIL
          ["Senior Mortgage Lender Consent (%)", 80.0], // < 100% -> STATUTORY FAIL!
          ["Cumulative Energy Savings ($M)", 85.0], // SIR 0.85x -> STATUTORY FAIL!
          ["Annual Energy Savings ($M)", 3.0],
          ["Weighted-Average Useful Life (WUL) (yrs)", 20.0],
          ["C-PACE Assessment Term (yrs)", 25.0], // Term > WUL -> STATUTORY FAIL!
          ["Capitalized Interest Reserve ($M)", 2.0],
          ["Annual C-PACE Assessment ($M)", 9.0], // Cap-I 2.67 mos -> FAIL
          ["Annual Property NOI ($M)", 18.0],
          ["Annual Senior Mortgage Debt Service ($M)", 10.0], // Combined DSCR 0.95x -> FAIL
          ["Municipal Tax Collection Rate (%)", 92.0], // < 95% -> FAIL
          ["Property Tax Delinquency (%)", 8.0], // > 5% -> FAIL
          ["Class A C-PACE ABS Notes ($M)", 99.0],
          ["Total C-PACE ABS Notes ($M)", 99.0], // OC 1.0% -> FAIL
          ["Pool WAC (%)", 6.5],
          ["WA ABS Note Coupon (%)", 6.2],
          ["Master Servicing Fee (bps)", 40], // Excess spread -10 bps -> FAIL
          ["Liquidity Reserve Account ($M)", 0.5], // 0.51% -> FAIL
          ["Annual ABS Debt Service ($M)", 9.2], // ABS DSCR 0.98x -> FAIL
          ["Property Name", "State", "Assessment Balance ($M)", "SIR", "Lender Consent", "Share (%)"],
          ["Mega Mall Tower", "FL", 70.0, 0.85, "No", 70.0],
          ["Beachside Office", "FL", 30.0, 1.10, "Yes", 30.0],
        ],
      },
    ]);
    const rep = auditCpaceAssessmentBond(await parseXlsxBytes(bytes, "stress_cpace.xlsx"));
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.metrics.cpaceGrade).toBe("F");
    const failed = new Set(rep.checks.filter((c) => c.status === "FAIL").map((c) => c.id));
    for (const id of ["CPAC-01A", "CPAC-01B", "CPAC-01C", "CPAC-02A", "CPAC-02B", "CPAC-02C", "CPAC-03A", "CPAC-03B", "CPAC-04A", "CPAC-04B", "CPAC-04C", "CPAC-05A", "CPAC-05B", "CPAC-05C"]) {
      expect(failed.has(id)).toBe(true);
    }
  });

  test("3. Fail-closed formula error gate (CPAC-ERR), non-PACE rejection & PDF extraction parity", async () => {
    const errBytes = buildCleanXlsxBytes([
      {
        name: "CPACE_Err",
        rows: [
          ["C-PACE Assessment Bond Trust ($ in millions)", "FY2027"],
          ["Pool C-PACE Assessment Balance ($M)", 100.0],
          ["Total C-PACE ABS Notes ($M)", { formula: "=1/0", value: 0 }],
        ],
      },
    ]);
    const errRep = auditCpaceAssessmentBond(await parseXlsxBytes(errBytes, "err_cpace.xlsx"));
    expect(errRep.overallStatus).toBe("FAIL");
    expect(errRep.checks.some((c) => c.id === "CPAC-ERR" && c.status === "FAIL")).toBe(true);

    // Non-PACE generic corporate P&L -> INCOMPLETE
    const corpBytes = buildCleanXlsxBytes([
      {
        name: "P_and_L",
        rows: [
          ["TechCo Income Statement ($M)", "FY2027"],
          ["Revenue", 420],
          ["EBITDA", 110],
          ["Total Debt", 200],
        ],
      },
    ]);
    expect(auditCpaceAssessmentBond(await parseXlsxBytes(corpBytes, "corp.xlsx")).overallStatus).toBe("INCOMPLETE");

    // PDF extraction parity
    const mkRow = (rowIndex: number, label: string, raw: string, val: number, isPercent = false, appliedScale = 1_000_000n) => ({
      rowIndex,
      label,
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      cells: [
        {
          id: `c-${rowIndex}`,
          page: 1,
          rowIndex,
          colIndex: 1,
          rowLabel: label,
          colHeader: "FY2027",
          rawText: raw,
          bbox: { page: 1, x: 80, y: 100 + rowIndex * 16, w: 60, h: 12, pageWidth: 612, pageHeight: 792 },
          parsed: {
            raw,
            valueMicro: BigInt(Math.round(val * Number(appliedScale) * 1_000_000)),
            displayedValueMicro: BigInt(Math.round(val * 1_000_000)),
            unitStepMicro: 1_000_000n,
            scaleMultiplier: appliedScale,
            displayedDecimals: 2,
            isPercent,
            isBps: false,
            isZeroDash: false,
            isNegativeParen: val < 0,
            localeUsed: "US" as const,
            interval: { lo: 0n, hi: 0n, loInclusive: true, hiInclusive: true },
          },
          appliedScale,
          scaleSource: appliedScale > 1n ? ("banner" as const) : ("none" as const),
          isSubtotal: false,
          isTotal: false,
          underlineKind: "none" as const,
          extractionConfidence: "EXACT" as const,
        },
      ],
    });
    const pdfMock: PdfExtractionResult = {
      fileName: "nuveen_cpace_2027.pdf",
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
          title: "Nuveen Green Capital C-PACE Assessment Bond Summary ($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["Metric", "FY2027"],
          rows: [
            mkRow(0, "Pool C-PACE Assessment Balance ($M)", "200.0", 200.0),
            mkRow(1, "As-Stabilized Property Value ($M)", "1000.0", 1000.0),
            mkRow(2, "Senior Mortgage Lender Consent (%)", "100.0%", 100.0, true, 1n),
            mkRow(3, "Cumulative Energy Savings ($M)", "310.0", 310.0),
            mkRow(4, "Weighted-Average Useful Life (WUL) (yrs)", "27.0", 27.0, false, 1n),
            mkRow(5, "C-PACE Assessment Term (yrs)", "25.0", 25.0, false, 1n),
            mkRow(6, "Total C-PACE ABS Notes ($M)", "184.0", 184.0),
          ],
        },
      ],
      narrativeClaims: [],
      allNumericCells: [],
      warnings: [],
    };
    const pdfRep = auditCpaceAssessmentBond(pdfMock);
    expect(pdfRep.sourceKind).toBe("PDF");
    expect(pdfRep.overallStatus).toBe("PASS");
    expect(pdfRep.metrics.paceLtvPct).toBeCloseTo(20.0, 1);
    expect(pdfRep.metrics.savingsToInvestmentRatio).toBeCloseTo(1.55, 2);
    expect(pdfRep.metrics.initialOcPct).toBeCloseTo(8.0, 1);
  });

  test("4. CLI `crossfoot cpace` end-to-end JSON + live-formula .xlsx + memo + fail-on-red", async () => {
    const tmp = mkdtempSync(join(tmpdir(), "cf-v203-cpace-"));
    try {
      const inPath = join(tmp, "cpace_deal.xlsx");
      const outXlsx = join(tmp, "cpace_out.xlsx");
      const outMemo = join(tmp, "cpace_out.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "CPACE_Trust",
            rows: [
              ["Petros C-PACE ABS 2027-1 ($ in millions)", "FY2027"],
              ["Pool C-PACE Assessment Balance ($M)", 180.0],
              ["As-Stabilized Property Value ($M)", 900.0],
              ["Senior Mortgage Lender Consent (%)", { value: 1.0, styleIdx: 4 }],
              ["Cumulative Energy Savings ($M)", 270.0],
              ["Weighted-Average Useful Life (WUL) (yrs)", 28.0],
              ["C-PACE Assessment Term (yrs)", 25.0],
              ["Total C-PACE ABS Notes ($M)", 165.6],
            ],
          },
        ]),
      );

      const proc = Bun.spawn(
        ["bun", "run", "packages/cli/src/index.ts", "cpace", inPath, "--out-xlsx", outXlsx, "--out-memo", outMemo, "--json", "--fail-on-red"],
        { cwd: process.cwd(), stdout: "pipe", stderr: "pipe" },
      );
      const code = await proc.exited;
      const stdout = await new Response(proc.stdout).text();
      expect(code).toBe(0);
      const parsed = JSON.parse(stdout);
      expect(parsed.overallStatus).toBe("PASS");
      expect(parsed.metrics.initialOcPct).toBeCloseTo(8.0, 1);
      const wbOut = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "cpace_out.xlsx");
      expect(wbOut.sheets[0]!.name).toBe("_Crossfoot_CPACE_ABS");
      expect(readFileSync(outMemo, "utf-8")).toContain("C-PACE");
    } finally {
      rmSync(tmp, { recursive: true, force: true });
    }
  });

  test("5. All 10 new v20.3.0 OASIS OpenFormula COM.MICROSOFT.* Text & Conversion handlers (2,130 canonical functions) + single-pass + array broadcast + #NUM! parity", () => {
    const ctx = {
      currentSheet: "Sheet1",
      getCellValue: (_sheet: string, col: number, row: number) => {
        if (col === 1 && row === 1) return { status: "OK" as const, value: "cpace-2026" };
        if (col === 1 && row === 2) return { status: "OK" as const, value: "green-2026" };
        if (col === 2 && row === 1) return { status: "OK" as const, value: Number.POSITIVE_INFINITY };
        return { status: "OK" as const, value: 0 };
      },
    };
    expect(evaluateFormula('=COM.MICROSOFT.FIND("PACE","C-PACE-ABS")', ctx)).toEqual({ status: "OK", value: 3 });
    expect(evaluateFormula('=COM.MICROSOFT.SEARCH("pace","C-PACE-ABS")', ctx)).toEqual({ status: "OK", value: 3 });
    expect(evaluateFormula('=COM.MICROSOFT.SUBSTITUTE("CPACE-2026-A","2026","2027")', ctx)).toEqual({ status: "OK", value: "CPACE-2027-A" });
    expect(evaluateFormula('=COM.MICROSOFT.REPLACE("CPACE-2026",7,4,"2028")', ctx)).toEqual({ status: "OK", value: "CPACE-2028" });
    expect(evaluateFormula('=COM.MICROSOFT.REPT("PACE",3)', ctx)).toEqual({ status: "OK", value: "PACEPACEPACE" });
    expect(evaluateFormula('=COM.MICROSOFT.CONCATENATE("C-PACE","-","2130")', ctx)).toEqual({ status: "OK", value: "C-PACE-2130" });
    expect(evaluateFormula('=COM.MICROSOFT.VALUE("$12,345.67")', ctx)).toEqual({ status: "OK", value: 12345.67 });
    expect(evaluateFormula("=COM.MICROSOFT.FIXED(12345.678,2,FALSE)", ctx)).toEqual({ status: "OK", value: "12,345.68" });
    expect(evaluateFormula('=COM.MICROSOFT.T("CPACE")', ctx)).toEqual({ status: "OK", value: "CPACE" });
    expect(evaluateFormula("=COM.MICROSOFT.T(123)", ctx)).toEqual({ status: "OK", value: "" });
    expect(evaluateFormula("=COM.MICROSOFT.N(TRUE)", ctx)).toEqual({ status: "OK", value: 1 });
    expect(evaluateFormula('=COM.MICROSOFT.N("text")', ctx)).toEqual({ status: "OK", value: 0 });

    // Non-finite -> #NUM! & strict boolean/empty_arg rejection
    expect(evaluateFormula("=COM.MICROSOFT.VALUE(B1)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=COM.MICROSOFT.FIXED(B1,2)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula('=COM.MICROSOFT.REPT("A",TRUE)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=COM.MICROSOFT.REPLACE("abc",1,-0.5,"x")', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // Array broadcast over A1:A2!
    const arrSub = evaluateFormula('=ARRAYFORMULA(COM.MICROSOFT.SUBSTITUTE(A1:A2,"2026","2027"))', ctx);
    expect(arrSub.status).toBe("OK");
    expect(arrSub.matrix).toEqual([["cpace-2027"], ["green-2027"]]);
    expect("matrixErrors" in arrSub).toBe(false);
  });
});
