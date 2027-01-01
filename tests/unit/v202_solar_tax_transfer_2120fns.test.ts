import { describe, expect, test } from "bun:test";
import { mkdtempSync, rmSync, writeFileSync, readFileSync } from "node:fs";
import { join } from "node:path";
import { tmpdir } from "node:os";
import {
  CROSSFOOT_VERSION,
  auditSolarTaxCreditTransfer,
  formatSolarTaxCreditTransferMarkdown,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportSolarTaxCreditTransferAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v20.2.0 — 77th Super-Engine (Solar PV + IRA §6418 Direct Tax-Credit Transferability) + 2,120 Canonical Functions", () => {
  test("1. Clean utility-scale 320 MWdc / 250 MWac Solar + IRA §6418 Transfer & TCTBL Bridge model passes all 18 deterministic checks (Grade A+)", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    // Physics: 320 MWdc / 250 MWac = 1.28x DC/AC; P50 NCF 27.5% -> 320 * 8.76 * 0.275 = 770.88 GWh; deg 0.45%/yr
    // CapEx: EPC $320M ($1.00/Wdc), Total Project CapEx $360M
    // §48E ITC: Base 30% + Energy Community 10% + Domestic Content 0% = 40% Effective ITC
    // Eligible Tax Basis $368M (FMV Step-Up 15.0% over $320M EPC) -> Gross ITC $147.2M
    // §6418 Transfer: 93.0¢/$ -> Gross Proceeds $136.896M; Fees & Ins 2.5% ($3.68M) -> Net Proceeds $133.216M
    // TCTBL Bridge Loan $112M (84.07% advance); Senior Term Debt $160M; Sponsor Equity $88M -> Sources = $360M = Total CapEx
    // Operations: PPA $48/MWh * 770.88 GWh = $37.00224M rev; O&M $6.0M -> CFADS $31.00224M; Debt Service $21.0M -> P50 DSCR 1.48x, P90 DSCR 1.28x, LLCR 1.55x
    // Recapture Ins 100%
    const bytes = buildCleanXlsxBytes([
      {
        name: "Solar_6418_Model",
        rows: [
          ["SunCrest 320 MWdc Solar + IRA §6418 Tax-Credit Transfer Model ($ in millions)", "FY2027"],
          ["DC Nameplate Capacity (MWdc)", 320],
          ["AC Nameplate Capacity (MWac)", 250],
          ["DC/AC Inverter Loading Ratio", { formula: "=B2/B3", value: 1.28 }],
          ["P50 Net Capacity Factor (%)", { value: 0.275, styleIdx: 4 }],
          ["Annual P50 Generation (GWh)", { formula: "=B2*8.76*B5", value: 770.88 }],
          ["Annual PV Degradation (%)", { value: 0.0045, styleIdx: 4 }],
          ["EPC Contract Cost ($M)", 320],
          ["Total Project CapEx ($M)", 360],
          ["EPC CapEx per Wdc ($/Wdc)", { formula: "=B8/B2", value: 1.0 }],
          ["Base §48E ITC Rate (%)", { value: 0.30, styleIdx: 4 }],
          ["Energy Community Adder (%)", { value: 0.10, styleIdx: 4 }],
          ["Domestic Content Adder (%)", { value: 0.0, styleIdx: 4 }],
          ["Effective §48E ITC Rate (%)", { formula: "=B11+B12+B13", value: 0.40, styleIdx: 4 }],
          ["Eligible Tax Basis ($M)", 368],
          ["IRS FMV Step-Up (%)", { formula: "=(B15-B8)/B8", value: 0.15, styleIdx: 4 }],
          ["Gross §48E Tax Credit ($M)", { formula: "=B15*B14", value: 147.2 }],
          ["§6418 Transfer Purchase Price (¢/$)", 93.0],
          ["Broker & Recapture Insurance Fees (%)", { value: 0.025, styleIdx: 4 }],
          ["Broker & Recapture Insurance Fees ($M)", { formula: "=B17*B19", value: 3.68 }],
          ["Net §6418 Transfer Proceeds ($M)", { formula: "=B17*(B18/100)-B20", value: 133.216 }],
          ["Tax-Credit Bridge Loan ($M)", 112.0],
          ["Bridge Advance Rate (%)", { formula: "=B22/B21", value: 112.0 / 133.216, styleIdx: 4 }],
          ["Senior Project Term Debt ($M)", 160.0],
          ["Sponsor Equity ($M)", 88.0],
          ["Total Funding Sources ($M)", { formula: "=B22+B24+B25", value: 360.0 }],
          ["Solar PPA Strike ($/MWh)", 48.0],
          ["Annual Solar PPA Revenue ($M)", { formula: "=B6*B27/1000", value: 37.00224 }],
          ["Annual Solar O&M Expense ($M)", 6.0],
          ["Project CFADS ($M)", { formula: "=B28-B29", value: 31.00224 }],
          ["Annual Senior Debt Service ($M)", 21.0],
          ["P50 Project DSCR (x)", { formula: "=B30/B31", value: 31.00224 / 21.0 }],
          ["P90 Project DSCR (x)", 1.28],
          ["Loan-Life Coverage Ratio (LLCR)", 1.55],
          ["5-Year IRC §50 Recapture Insurance Coverage (%)", { value: 1.0, styleIdx: 4 }],
        ],
      },
      {
        name: "6418_Buyer_Schedule",
        rows: [
          ["Corporate §6418 Tax-Credit Buyer Schedule ($ in millions)", "", "", "", ""],
          ["Corporate Buyer", "Rating", "Credit Allocation ($M)", "Transfer Price (¢/$)", "Share (%)"],
          ["Microsoft Corp", "AAA", 58.88, 93.5, { value: 0.40, styleIdx: 4 }],
          ["JPMorgan Chase & Co", "A+", 51.52, 93.0, { value: 0.35, styleIdx: 4 }],
          ["Merck & Co Inc", "A+", 36.80, 92.2, { value: 0.25, styleIdx: 4 }],
          ["Total §6418 Buyers", "", { formula: "=SUM(C3:C5)", value: 147.2 }, "", { formula: "=SUM(E3:E5)", value: 1.0, styleIdx: 4 }],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "suncrest_solar_6418.xlsx");
    const rep = auditSolarTaxCreditTransfer(wb);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.watchCount).toBe(0);
    expect(rep.passCount).toBeGreaterThanOrEqual(16);
    expect(rep.metrics.solarGrade).toBe("A+");
    expect(rep.metrics.dcAcRatio).toBeCloseTo(1.28, 3);
    expect(rep.metrics.annualP50GenGwh).toBeCloseTo(770.88, 2);
    expect(rep.metrics.effectiveItcRatePct).toBeCloseTo(40.0, 2);
    expect(rep.metrics.fmvStepUpPct).toBeCloseTo(15.0, 2);
    expect(rep.metrics.grossTaxCredit).toBeCloseTo(147.2e6, -3);
    expect(rep.metrics.netTransferProceeds).toBeCloseTo(133.216e6, -3);
    expect(rep.metrics.bridgeAdvanceRatePct).toBeCloseTo(84.07, 1);
    expect(rep.metrics.igBuyerSharePct).toBeCloseTo(100.0, 1);
    expect(rep.metrics.maxBuyerSharePct).toBeCloseTo(40.0, 1);
    expect(rep.buyers.length).toBe(3);

    const md = formatSolarTaxCreditTransferMarkdown(rep);
    expect(md).toContain("IRA §6418");
    expect(md).toContain("Microsoft Corp");

    // 2-tab live-formula XLSX export round-trip!
    const xlsxOut = exportSolarTaxCreditTransferAuditXlsx(rep, { clientName: "SunCrest Solar SPV" });
    const parsedOut = await parseXlsxBytes(xlsxOut, "out.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Solar_6418", "_Crossfoot_6418_Buyers"]);
    const s1 = parsedOut.sheets[0]!;
    expect(s1.cells.get("B10")?.evaluatedValue).toBe(rep.checks.length);
    expect(s1.cells.get("B11")?.evaluatedValue).toBe(rep.passCount);
    expect(s1.cells.get("B14")?.evaluatedValue).toBe("PASS");
  });

  test("2. Distressed Solar §6418 model triggers FAIL on inflated FMV step-up, >50% ITC stack, deep transfer discount, over-advanced TCTBL bridge, sub-1.0x P90 DSCR, low §50 insurance & concentrated non-IG buyer", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Distressed_Solar_6418",
        rows: [
          ["RedMesa Solar + §6418 Transfer Stress Model ($ in millions)", "FY2027"],
          ["DC Nameplate Capacity (MWdc)", 200],
          ["AC Nameplate Capacity (MWac)", 110], // DC/AC = 1.82x -> clipping FAIL
          ["P50 Net Capacity Factor (%)", 11.5], // < 13% -> FAIL
          ["Annual P50 Generation (GWh)", 450], // inflated vs 201.48 GWh -> FAIL
          ["Annual PV Degradation (%)", 1.1], // > 0.85% -> FAIL
          ["EPC Contract Cost ($M)", 400], // $2.00/Wdc -> FAIL
          ["Total Project CapEx ($M)", 460],
          ["Base §48E ITC Rate (%)", 30],
          ["Energy Community Adder (%)", 15],
          ["Domestic Content Adder (%)", 15],
          ["Effective §48E ITC Rate (%)", 60], // > 50% statutory cap -> FAIL
          ["Eligible Tax Basis ($M)", 560], // +40% FMV step-up over $400M EPC -> IRS FAIL!
          ["Gross §48E Tax Credit ($M)", 336],
          ["§6418 Transfer Purchase Price (¢/$)", 76.0], // < 80¢/$ -> FAIL
          ["Broker & Recapture Insurance Fees (%)", 9.0], // > 7.5% -> FAIL
          ["Net §6418 Transfer Proceeds ($M)", 225.12],
          ["Tax-Credit Bridge Loan ($M)", 224.0], // 99.5% advance -> FAIL!
          ["Senior Project Term Debt ($M)", 150.0],
          ["Sponsor Equity ($M)", 50.0], // Sources 424 != Uses 460 -> FAIL!
          ["Solar PPA Strike ($/MWh)", 35.0],
          ["Annual Solar PPA Revenue ($M)", 15.75],
          ["Annual Solar O&M Expense ($M)", 5.5],
          ["Project CFADS ($M)", 10.25],
          ["Annual Senior Debt Service ($M)", 10.5], // P50 DSCR 0.98x -> FAIL!
          ["P90 Project DSCR (x)", 0.86], // < 1.00x -> FAIL!
          ["Loan-Life Coverage Ratio (LLCR)", 1.05], // < 1.15x -> FAIL!
          ["5-Year IRC §50 Recapture Insurance Coverage (%)", 50.0], // < 80% -> FAIL!
          ["Corporate Buyer", "Rating", "Credit Allocation ($M)", "Share (%)"],
          ["Subprime Holdings LLC", "CCC+", 285.6, 85.0],
          ["Regional Co", "BB-", 50.4, 15.0],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(bytes, "redmesa_solar_6418.xlsx");
    const rep = auditSolarTaxCreditTransfer(wb);
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.metrics.solarGrade).toBe("F");
    const failedIds = new Set(rep.checks.filter((c) => c.status === "FAIL").map((c) => c.id));
    expect(failedIds.has("SOLX-01A")).toBe(true);
    expect(failedIds.has("SOLX-01B")).toBe(true);
    expect(failedIds.has("SOLX-01C")).toBe(true);
    expect(failedIds.has("SOLX-01D")).toBe(true);
    expect(failedIds.has("SOLX-02A")).toBe(true);
    expect(failedIds.has("SOLX-02B")).toBe(true);
    expect(failedIds.has("SOLX-03A")).toBe(true);
    expect(failedIds.has("SOLX-03B")).toBe(true);
    expect(failedIds.has("SOLX-03C")).toBe(true);
    expect(failedIds.has("SOLX-04B")).toBe(true);
    expect(failedIds.has("SOLX-04C")).toBe(true);
    expect(failedIds.has("SOLX-05B")).toBe(true);
    expect(failedIds.has("SOLX-05C")).toBe(true);
  });

  test("3. Fail-closed formula error gate (SOLX-ERR) + non-solar workbook rejection + PDF extraction parity", async () => {
    const errBytes = buildCleanXlsxBytes([
      {
        name: "Solar_6418_Err",
        rows: [
          ["Solar §6418 Broken Model ($ in millions)", "FY2027"],
          ["DC Nameplate Capacity (MWdc)", 250],
          ["AC Nameplate Capacity (MWac)", 200],
          ["Net §6418 Transfer Proceeds ($M)", { formula: "=1/0", value: 0 }],
        ],
      },
    ]);
    const errWb = await parseXlsxBytes(errBytes, "err_solar.xlsx");
    const errRep = auditSolarTaxCreditTransfer(errWb);
    expect(errRep.overallStatus).toBe("FAIL");
    expect(errRep.checks.some((c) => c.id === "SOLX-ERR" && c.status === "FAIL")).toBe(true);

    // Unrelated retail model must return INCOMPLETE (0 false-positive solar checks)
    const retailBytes = buildCleanXlsxBytes([
      {
        name: "Income_Statement",
        rows: [
          ["RetailCo Consolidated P&L ($ in millions)", "FY2027"],
          ["Revenue", 950],
          ["COGS", 520],
          ["EBITDA", 180],
        ],
      },
    ]);
    const retailWb = await parseXlsxBytes(retailBytes, "retail.xlsx");
    const retailRep = auditSolarTaxCreditTransfer(retailWb);
    expect(retailRep.overallStatus).toBe("INCOMPLETE");
    expect(retailRep.checks.length).toBe(0);

    // PDF extraction parity with $M banner scale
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
      fileName: "solar_6418_deck.pdf",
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
          title: "DesertSun Solar PV & IRA §6418 Tax-Credit Transfer Summary ($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["Metric", "FY2027"],
          rows: [
            mkRow(0, "DC Nameplate Capacity (MWdc)", "260", 260, false, 1n),
            mkRow(1, "AC Nameplate Capacity (MWac)", "200", 200, false, 1n),
            mkRow(2, "P50 Net Capacity Factor (%)", "26.5%", 26.5, true, 1n),
            mkRow(3, "Annual P50 Generation (GWh)", "603.56", 603.56, false, 1n),
            mkRow(4, "EPC Contract Cost ($M)", "260.0", 260.0),
            mkRow(5, "Eligible Tax Basis ($M)", "299.0", 299.0),
            mkRow(6, "Effective §48E ITC Rate (%)", "40.0%", 40.0, true, 1n),
            mkRow(7, "Gross §48E Tax Credit ($M)", "119.6", 119.6),
            mkRow(8, "§6418 Transfer Purchase Price (¢/$)", "92.5", 92.5, false, 1n),
            mkRow(9, "Broker & Recapture Insurance Fees (%)", "2.5%", 2.5, true, 1n),
            mkRow(10, "Net §6418 Transfer Proceeds ($M)", "107.64", 107.64),
            mkRow(11, "Tax-Credit Bridge Loan ($M)", "90.0", 90.0),
            mkRow(12, "5-Year IRC §50 Recapture Insurance Coverage (%)", "100.0%", 100.0, true, 1n),
          ],
        },
      ],
      narrativeClaims: [],
      allNumericCells: [],
      warnings: [],
    };
    const pdfRep = auditSolarTaxCreditTransfer(pdfMock);
    expect(pdfRep.sourceKind).toBe("PDF");
    expect(pdfRep.overallStatus).toBe("PASS");
    expect(pdfRep.metrics.grossTaxCredit).toBeCloseTo(119.6e6, -3);
    expect(pdfRep.metrics.netTransferProceeds).toBeCloseTo(107.64e6, -3);
  });

  test("4. CLI `crossfoot solartransfer` end-to-end JSON + live-formula .xlsx + memo + fail-on-red", async () => {
    const tmp = mkdtempSync(join(tmpdir(), "cf-v202-solar-"));
    try {
      const inPath = join(tmp, "solar_deal.xlsx");
      const outXlsx = join(tmp, "solar_out.xlsx");
      const outMemo = join(tmp, "solar_out.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "Solar_6418",
            rows: [
              ["MesaVerde Solar §6418 Transfer ($ in millions)", "FY2027"],
              ["DC Nameplate Capacity (MWdc)", 260],
              ["AC Nameplate Capacity (MWac)", 200],
              ["P50 Net Capacity Factor (%)", { value: 0.27, styleIdx: 4 }],
              ["Annual P50 Generation (GWh)", { formula: "=B2*8.76*B4", value: 614.952 }],
              ["EPC Contract Cost ($M)", 260],
              ["Total Project CapEx ($M)", 290],
              ["Base §48E ITC Rate (%)", { value: 0.30, styleIdx: 4 }],
              ["Energy Community Adder (%)", { value: 0.10, styleIdx: 4 }],
              ["Effective §48E ITC Rate (%)", { formula: "=B8+B9", value: 0.40, styleIdx: 4 }],
              ["Eligible Tax Basis ($M)", 299],
              ["Gross §48E Tax Credit ($M)", { formula: "=B11*B10", value: 119.6 }],
              ["§6418 Transfer Purchase Price (¢/$)", 93.0],
              ["Broker & Recapture Insurance Fees (%)", { value: 0.025, styleIdx: 4 }],
              ["Net §6418 Transfer Proceeds ($M)", { formula: "=B12*(B13/100)-B12*B14", value: 108.238 }],
              ["Tax-Credit Bridge Loan ($M)", 90],
              ["Senior Project Term Debt ($M)", 130],
              ["Sponsor Equity ($M)", 70],
              ["5-Year IRC §50 Recapture Insurance Coverage (%)", { value: 1.0, styleIdx: 4 }],
            ],
          },
        ]),
      );

      const proc = Bun.spawn(
        ["bun", "run", "packages/cli/src/index.ts", "solartransfer", inPath, "--out-xlsx", outXlsx, "--out-memo", outMemo, "--json", "--fail-on-red"],
        { cwd: process.cwd(), stdout: "pipe", stderr: "pipe" },
      );
      const code = await proc.exited;
      const stdout = await new Response(proc.stdout).text();
      expect(code).toBe(0);
      const parsed = JSON.parse(stdout);
      expect(parsed.overallStatus).toBe("PASS");
      expect(parsed.metrics.effectiveItcRatePct).toBeCloseTo(40.0, 2);
      const wbOut = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "solar_out.xlsx");
      expect(wbOut.sheets[0]!.name).toBe("_Crossfoot_Solar_6418");
      expect(readFileSync(outMemo, "utf-8")).toContain("Solar");
    } finally {
      rmSync(tmp, { recursive: true, force: true });
    }
  });

  test("5. All 10 new v20.2.0 OASIS OpenFormula COM.MICROSOFT.* Text handlers (2,120 canonical functions) + single-pass + array broadcast + non-finite #NUM! parity", () => {
    const ctx = {
      currentSheet: "Sheet1",
      getCellValue: (_sheet: string, col: number, row: number) => {
        if (col === 1 && row === 1) return { status: "OK" as const, value: "solar 6418" };
        if (col === 1 && row === 2) return { status: "OK" as const, value: "itc bridge" };
        if (col === 2 && row === 1) return { status: "OK" as const, value: Number.POSITIVE_INFINITY };
        return { status: "OK" as const, value: 0 };
      },
    };
    expect(evaluateFormula('=COM.MICROSOFT.UPPER("solar 6418 itc")', ctx)).toEqual({ status: "OK", value: "SOLAR 6418 ITC" });
    expect(evaluateFormula('=COM.MICROSOFT.LOWER("SOLAR 6418 ITC")', ctx)).toEqual({ status: "OK", value: "solar 6418 itc" });
    expect(evaluateFormula('=COM.MICROSOFT.PROPER("utility solar tax credit")', ctx)).toEqual({ status: "OK", value: "Utility Solar Tax Credit" });
    expect(evaluateFormula('=COM.MICROSOFT.CLEAN("Solar"&CHAR(10)&"6418")', ctx)).toEqual({ status: "OK", value: "Solar6418" });
    expect(evaluateFormula("=COM.MICROSOFT.CHAR(128)", ctx)).toEqual({ status: "OK", value: "€" });
    expect(evaluateFormula('=COM.MICROSOFT.CODE("€")', ctx)).toEqual({ status: "OK", value: 128 });
    expect(evaluateFormula('=COM.MICROSOFT.LEFT("Solar6418ITC",9)', ctx)).toEqual({ status: "OK", value: "Solar6418" });
    expect(evaluateFormula('=COM.MICROSOFT.LEFT("Solar6418")', ctx)).toEqual({ status: "OK", value: "S" });
    expect(evaluateFormula('=COM.MICROSOFT.RIGHT("Solar6418ITC",7)', ctx)).toEqual({ status: "OK", value: "6418ITC" });
    expect(evaluateFormula('=COM.MICROSOFT.MID("Solar6418ITC",6,4)', ctx)).toEqual({ status: "OK", value: "6418" });
    expect(evaluateFormula('=COM.MICROSOFT.EXACT("Solar6418","Solar6418")', ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula('=COM.MICROSOFT.EXACT("Solar6418","solar6418")', ctx)).toEqual({ status: "OK", value: false });

    // Strict non-finite -> #NUM! parity & boolean rejection on numeric args
    expect(evaluateFormula("=COM.MICROSOFT.UPPER(B1)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=COM.MICROSOFT.LEFT(B1,2)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula('=COM.MICROSOFT.LEFT("Solar",TRUE)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.CHAR(TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // Dynamic array broadcast over A1:A2!
    const arrUp = evaluateFormula("=ARRAYFORMULA(COM.MICROSOFT.UPPER(A1:A2))", ctx);
    expect(arrUp.status).toBe("OK");
    expect(arrUp.matrix).toEqual([["SOLAR 6418"], ["ITC BRIDGE"]]);
    const arrLeft = evaluateFormula("=ARRAYFORMULA(COM.MICROSOFT.LEFT(A1:A2,5))", ctx);
    expect(arrLeft.status).toBe("OK");
    expect(arrLeft.matrix).toEqual([["solar"], ["itc b"]]);
  });
});
