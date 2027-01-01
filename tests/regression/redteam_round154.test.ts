import { describe, expect, test } from "bun:test";
import {
  parseFinancialNumber,
  runShippingFleetDebtAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportShippingFleetDebtAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Red-Team Round 154 — Maritime Shipping Fleet Debt Super-Engine #42 & 1,770-Fn COM.MICROSOFT.* Hardening (RT154-01..RT154-13)", () => {
  test("RT154-01, RT154-02, RT154-10: Liquidity/Vessel ($M), kLDT, $k/day TCE/Breakeven, and NOK/SEK/DKK row-scale banners", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Fleet_Debt_Summary",
          rows: [
            ["Oslo Bulk Carriers — Fleet Compliance (NOK in millions)", "Q3 2026"],
            ["Number of Mortgaged Vessels", 4],
            ["Fleet Charter-Free Market Value (NOK M)", 2000],
            ["Total Ship Mortgage Debt (NOK M)", 1000],
            ["Fleet LTV (%)", 50.0],
            ["Total Fleet LDT (kLDT)", 120],
            ["Steel Scrap Price (NOK/LDT)", 500],
            ["Fleet Scrap Value (NOK M)", 60.0],
            ["Gross Voyage Revenue (NOK M)", 45.0],
            ["Voyage Expenses (NOK M)", 12.0],
            ["Fleet Operating Days", 1320],
            ["Fleet TCE (NOK k/day)", 25],
            ["Daily Cash Breakeven (NOK k/day)", 16.5],
            ["Unrestricted Liquidity (NOK M)", 10.0],
            ["Liquidity / Vessel (NOK M)", 2.5],
          ],
        },
      ]),
      "rt154_01_02_10.xlsx",
    );
    const rep = runShippingFleetDebtAudit({ xlsxModel: wb });
    expect(rep.metrics.currency).toBe("NOK");
    expect(rep.metrics.fleetMarketValue).toBe(2_000_000_000);
    expect(rep.metrics.totalShipDebt).toBe(1_000_000_000);
    expect(rep.metrics.fleetTotalLdt).toBe(120_000);
    expect(rep.metrics.tceDailyRate).toBe(25_000);
    expect(rep.metrics.dailyCashBreakeven).toBe(16_500);
    expect(rep.metrics.liquidityPerVessel).toBe(2_500_000);
    expect(rep.checks.find((c) => c.id === "SHIP-SCRAP-VALUE-PROOF")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.id === "SHIP-TCE-PROOF")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.id === "SHIP-MIN-LIQ-GATE")?.status).toBe("PASS");
    expect(rep.overallStatus).toBe("PASS");
  });

  test("RT154-03, RT154-05, RT154-12: Charter-Free beats Charter-Attached MV, 'Total VLCCs' / 'Total LNG Carriers' subtotals skipped, and unformatted vessel LTV=2 is 2% not 200%", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Fleet_Debt_Summary",
          rows: [
            ["Charter-Free Collateral Priority ($M)", "Q3 2026"],
            ["Charter-Attached Fleet Market Value ($M)", 300.0], // Must be IGNORED!
            ["Charter-Free Fleet Market Value ($M)", 200.0], // True bank collateral value!
            ["Total Ship Mortgage Debt ($M)", 155.0], // 77.5% LTV -> WARNING, 129.03% ACR -> WARNING!
          ],
        },
        {
          name: "Vessel_Schedule",
          rows: [
            ["Vessel Name", "Charter-Attached Value ($M)", "Charter-Free Market Value ($M)", "Allocated Debt ($M)", "LTV"],
            ["MV Atlas", 150.0, 100.0, 2.0, 2], // Unformatted LTV = 2 -> 2.0%, NOT 200%!
            ["Total VLCCs", 150.0, 100.0, 2.0, 2], // Subtotal -> MUST BE SKIPPED!
            ["MV Orion", 150.0, 100.0, 153.0, 153],
            ["Total LNG Carriers", 150.0, 100.0, 153.0, 153], // Subtotal -> MUST BE SKIPPED!
            ["Total Fleet", 300.0, 200.0, 155.0, ""],
          ],
        },
      ]),
      "rt154_03_05_12.xlsx",
    );
    const rep = runShippingFleetDebtAudit({ xlsxModel: wb });
    expect(rep.metrics.fleetMarketValue).toBe(200_000_000);
    expect(rep.vessels.map((v) => v.vesselName)).toEqual(["MV Atlas", "MV Orion"]);
    expect(rep.vessels[0]!.vesselLtvPct).toBeCloseTo(2.0, 2);
    expect(rep.checks.find((c) => c.id === "SHIP-VESSEL-LTV-2")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.id === "SHIP-VESSEL-FOOT-MV")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.id === "SHIP-LTV-GATE")?.status).toBe("WARNING");
    expect(rep.checks.find((c) => c.id === "SHIP-ACR-GATE")?.status).toBe("WARNING");
  });

  test("RT154-04: Bare ACR (%) in EETC_Aircraft_ABS or BDC workbook returns INCOMPLETE (zero false positives)", async () => {
    const eetcWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "EETC_Aircraft_ABS",
          rows: [
            ["Airline EETC Trust ($M)", "FY2026"],
            ["ACR (%)", 145.0],
            ["Adjusted EBITDA ($M)", 80.0],
            ["Scheduled Annual Debt Service ($M)", 50.0],
            ["Debt Service Coverage Ratio (x)", 1.6],
            ["Unrestricted Cash ($M)", 15.0],
          ],
        },
      ]),
      "eetc_acr.xlsx",
    );
    expect(runShippingFleetDebtAudit({ xlsxModel: eetcWb }).overallStatus).toBe("INCOMPLETE");
  });

  test("RT154-06 & RT154-07: COM.MICROSOFT.CHOOSEROWS/CHOOSECOLS enforce MAX_RANGE_CELLS cap & COM.MICROSOFT.WRAPROWS/WRAPCOLS handle 1x1 vs multi-cell range pad_with", () => {
    const ctx = {
      currentSheet: "Data",
      getCellValue: (_sh: string, col: number, row: number) => ({ status: "OK" as const, value: col + row }),
    };
    // RT154-06: 2000 rows × 100 cols = 200,000 cells > MAX_RANGE_CELLS (20,000) -> UNSUPPORTED!
    const hugeRes = evaluateFormula("=COM.MICROSOFT.CHOOSEROWS(Data!A1:CV100,SEQUENCE(2000,1,1,0))", ctx);
    expect(hugeRes.status).toBe("UNSUPPORTED");

    // RT154-07: 1×1 range pad_with succeeds; multi-cell range pad_with returns #VALUE! (never UNSUPPORTED!)
    const okPad = evaluateFormula("=SUM(COM.MICROSOFT.WRAPROWS(Data!C2:C5,3,Data!C2:C2))", ctx);
    expect(okPad.status).toBe("OK");
    expect(okPad.value).toBe((3 + 2) + (3 + 3) + (3 + 4) + (3 + 5) + 2 * (3 + 2));

    const badPad = evaluateFormula("=COM.MICROSOFT.WRAPROWS(Data!C2:C5,3,Data!C2:C3)", ctx);
    expect(badPad).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
  });

  test("RT154-08 & RT154-11: PDF vessel schedule ignores 'Scrap Price $/LDT' & 'Debt Service ($M)' columns, skips zero-dash %, and narrative claims reject '3 yrs' on % fields", () => {
    const bbox = { page: 1, x: 0, y: 0, w: 50, h: 10, pageWidth: 612, pageHeight: 792 };
    let cid = 0;
    const mkCell = (rawText: string, colHeader: string) => {
      const cleaned = rawText.replace(/\s*(?:yrs?|years?|days?|x|bps)\s*$/i, "").trim();
      const parsed = parseFinancialNumber(cleaned)!;
      return {
        id: `c${++cid}`,
        page: 1,
        rowIndex: 0,
        colIndex: 1,
        rowLabel: "",
        colHeader,
        rawText,
        parsed,
        bbox,
        appliedScale: 1n,
        scaleSource: "none" as const,
        isSubtotal: false,
        isTotal: false,
        underlineKind: "none" as const,
        extractionConfidence: "EXACT" as const,
      };
    };
    const mkRow = (rowIndex: number, label: string, cells: ReturnType<typeof mkCell>[], isTotal = false) => ({
      rowIndex,
      label,
      isSubtotal: false,
      isTotal,
      underlineKind: (isTotal ? "double" : "none") as "none" | "single" | "double",
      cells,
    });
    const pdfModel: PdfExtractionResult = {
      fileName: "vessel_pdf.pdf",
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
          title: "Vessel Collateral Schedule (USD in millions)",
          headers: ["Vessel", "Scrap Price $/LDT", "Debt Service ($M)", "Market Value ($M)", "Allocated Debt ($M)", "LTV (%)"],
          bannerScale: 1_000_000n,
          rows: [
            mkRow(0, "MV Nordic", [
              mkCell("500", "Scrap Price $/LDT"),
              mkCell("4.0", "Debt Service ($M)"),
              mkCell("80.0", "Market Value ($M)"),
              mkCell("40.0", "Allocated Debt ($M)"),
              mkCell("—", "LTV (%)"),
            ]),
            mkRow(1, "Total Fleet", [
              mkCell("—", "Scrap Price $/LDT"),
              mkCell("4.0", "Debt Service ($M)"),
              mkCell("80.0", "Market Value ($M)"),
              mkCell("40.0", "Allocated Debt ($M)"),
              mkCell("—", "LTV (%)"),
            ], true),
          ],
        },
      ],
      narrativeClaims: [
        {
          id: "N1",
          page: 1,
          label: "Charter Coverage",
          contextSnippet: "Charter Coverage 3 yrs",
          rawText: "3 yrs",
          parsed: parseFinancialNumber("3")!,
          bbox,
        },
      ],
    };
    const rep = runShippingFleetDebtAudit({ pdfModel });
    expect(rep.vessels.length).toBe(1);
    expect(rep.vessels[0]!.ldt).toBeUndefined();
    expect(rep.vessels[0]!.allocatedDebt).toBe(40_000_000);
    expect(rep.vessels[0]!.vesselLtvPct).toBeUndefined();
    expect(rep.metrics.charterCoveragePct).toBeUndefined();
    expect(rep.overallStatus).toBe("PASS");
  });

  test("RT154-09 & RT154-13: Negative Breakeven / Fleet LTV / Vessel LDT FAIL with score <= 55, and exported fractional LDT =SUM(...) has zero STALE_CACHE", async () => {
    const badWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Fleet_Debt_Summary",
          rows: [
            ["Bad Inputs Fleet ($M)", "Q3 2026"],
            ["Fleet Charter-Free Market Value ($M)", 100.0],
            ["Total Ship Mortgage Debt ($M)", 50.0],
            ["Fleet LTV (%)", -50.0],
            ["Fleet TCE Rate ($/day)", 20_000],
            ["Daily Cash Breakeven ($/day)", -15_000],
          ],
        },
        {
          name: "Vessel_Schedule",
          rows: [
            ["Vessel Name", "LDT", "Market Value ($M)", "Allocated Debt ($M)"],
            ["MV Ghost", -15_000, 100.0, 50.0],
            ["Total Fleet", -15_000, 100.0, 50.0],
          ],
        },
      ]),
      "rt154_09.xlsx",
    );
    const badRep = runShippingFleetDebtAudit({ xlsxModel: badWb });
    expect(badRep.overallStatus).toBe("FAIL");
    expect(badRep.metrics.shipDebtScore).toBeLessThanOrEqual(55);
    expect(badRep.checks.find((c) => c.id === "SHIP-LTV-NEG")?.status).toBe("FAIL");
    expect(badRep.checks.find((c) => c.id === "SHIP-BE-NONPOS")?.status).toBe("FAIL");
    expect(badRep.checks.find((c) => c.id === "SHIP-VESSEL-NONPOS-LDT-2")?.status).toBe("FAIL");

    // RT154-13: Fractional LDT rounds consistently in exported =SUM(D2:D3) -> OK (not STALE_CACHE!)
    const fracWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Fleet_Debt_Summary",
          rows: [
            ["Fractional LDT Fleet ($M)", "Q3 2026"],
            ["Fleet Charter-Free Market Value ($M)", 100.0],
            ["Total Ship Mortgage Debt ($M)", 50.0],
          ],
        },
        {
          name: "Vessel_Schedule",
          rows: [
            ["Vessel Name", "LDT", "Market Value ($M)", "Allocated Debt ($M)"],
            ["MV Alpha", 10_000.4, 50.0, 25.0],
            ["MV Beta", 10_000.4, 50.0, 25.0],
            ["Total Fleet", 20_000.8, 100.0, 50.0],
          ],
        },
      ]),
      "rt154_13.xlsx",
    );
    const fracRep = runShippingFleetDebtAudit({ xlsxModel: fracWb });
    const outWb = await parseXlsxBytes(exportShippingFleetDebtAuditXlsx(fracRep), "out_frac.xlsx");
    const d4 = outWb.sheets[1]!.cells.get("D4")!;
    expect(d4.formula).toBe("=SUM(D2:D3)");
    expect(d4.cachedValue).toBe(20_000);
    expect(d4.evaluatedValue).toBe(20_000);
    expect(d4.staleCheckStatus).toBe("OK");
  });
});
