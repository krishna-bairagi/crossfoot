import { describe, expect, test } from "bun:test";
import {
  parseFinancialNumber,
  runMediaIpSecuritizationAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportMediaIpSecuritizationAuditXlsx,
  parseCsvWorkbook,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";

describe("Red-Team Round 158 Regressions (Crossfoot v16.8.0 — Media IP WBS & 1,810 Canonical Functions)", () => {
  test("RT158-01, RT158-02 & RT158-05: PDF percentage scaling (<=2.5%), PDF catalog schedule header/colIndex alignment & PDF/XLSX unit scales", async () => {
    const mkPdfCell = (rawText: string, colIndex: number, scaleSource: "none" | "banner" | "suffix" | "row_override" = "none") => ({
      id: `c-${colIndex}-${rawText}`,
      page: 1,
      rowIndex: 0,
      colIndex,
      rowLabel: "",
      colHeader: "",
      rawText,
      parsed: parseFinancialNumber(rawText)!,
      bbox: { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 },
      appliedScale: 1n,
      scaleSource,
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      extractionConfidence: "EXACT" as const,
    });

    const pdfModel: PdfExtractionResult = {
      fileName: "music_wbs_presale.pdf",
      sha256Hex: "abc123",
      pageCount: 2,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      warnings: [],
      narrativeClaims: [],
      allNumericCells: [],
      tables: [
        {
          id: "t1",
          page: 1,
          title: "Music Catalog WBS Summary",
          bannerScale: 1_000_000n,
          bannerText: "($ in millions)",
          headers: ["FY2026"],
          rows: [
            { rowIndex: 0, label: "Annual Net Publisher Share ($M)", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkPdfCell("48", 0)] },
            { rowIndex: 1, label: "Annual Net Label Share ($M)", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkPdfCell("32", 0)] },
            { rowIndex: 2, label: "Total Annual Catalog Cash Flow ($M)", isSubtotal: false, isTotal: true, underlineKind: "single", cells: [mkPdfCell("80", 0)] },
            { rowIndex: 3, label: "Modeled Annual Catalog Decay Rate (%)", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkPdfCell("2.0%", 0)] },
            { rowIndex: 4, label: "Admin & Servicing Fee Rate (%)", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkPdfCell("2.5%", 0)] },
            { rowIndex: 5, label: "Annual Admin & Servicing Fee ($M)", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkPdfCell("2.0", 0)] },
            { rowIndex: 6, label: "Net Securitized Cash Flow / CFADS ($M)", isSubtotal: false, isTotal: true, underlineKind: "single", cells: [mkPdfCell("78.0", 0)] },
          ],
        },
        {
          id: "t2",
          page: 2,
          title: "Music Catalog Schedule",
          bannerScale: 1_000_000n,
          bannerText: "($ in millions)",
          headers: ["Annual NPS/NLS Cash Flow ($M)", "Valuation Multiple (x)", "Appraised Valuation ($M)"],
          rows: [
            {
              rowIndex: 0,
              label: "Classic Rock Vault",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [mkPdfCell("80", 0), mkPdfCell("16.0", 1), mkPdfCell("1280", 2)],
            },
          ],
        },
      ],
    };

    const rep = runMediaIpSecuritizationAudit({ pdfModel });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.netPublisherShare).toBeCloseTo(48_000_000, 0);
    expect(rep.metrics.annualDecayRatePct).toBeCloseTo(2.0, 2);
    expect(rep.metrics.adminServicingFeePct).toBeCloseTo(2.5, 2);
    expect(rep.metrics.annualAdminFee).toBeCloseTo(2_000_000, 0);
    expect(rep.catalogs.length).toBe(1);
    expect(rep.catalogs[0]!.annualCashFlow).toBeCloseTo(80_000_000, 0);
    expect(rep.catalogs[0]!.appraisedValuation).toBeCloseTo(1_280_000_000, 0);
  });

  test("RT158-03 & RT158-09: >250% LTV never shrunk 100x, bps divided by 100, inline $M/ISO prefixes & row-7 scale banners parsed", async () => {
    const csv = [
      "Music Catalog WBS Summary,FY2026",
      "Annual Net Publisher Share,$48M",
      "Annual Net Label Share,USD 32M",
      "Total Annual Catalog Cash Flow ($ in millions),80",
      "Securitization Advance Rate LTV (%),260%",
      "Modeled Annual Catalog Decay Rate (%),350 bps",
    ].join("\n");
    const wbCsv = await parseCsvWorkbook(csv, "mediaip_rt158.csv");
    const repCsv = runMediaIpSecuritizationAudit(wbCsv);
    expect(repCsv.metrics.netPublisherShare).toBeCloseTo(48_000_000, 0);
    expect(repCsv.metrics.netLabelShare).toBeCloseTo(32_000_000, 0);
    expect(repCsv.metrics.ipAdvanceRateLtvPct).toBeCloseTo(260, 1);
    expect(repCsv.metrics.annualDecayRatePct).toBeCloseTo(3.5, 2);
    expect(repCsv.checks.find((c) => c.id === "IP-ADVANCE-LTV-CAP")?.status).toBe("FAIL");

    // Row 7 scale banner ("($ in millions)" on row 7)
    const wbRow7 = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Music_WBS",
          rows: [
            ["Note 1"],
            ["Note 2"],
            ["Note 3"],
            ["Note 4"],
            ["Note 5"],
            ["Note 6"],
            ["($ in millions)"],
            ["Annual Net Publisher Share", 48],
            ["Annual Net Label Share", 32],
            ["Total Annual Catalog Cash Flow", 80],
          ],
        },
      ]),
      "row7_banner.xlsx",
    );
    const repRow7 = runMediaIpSecuritizationAudit(wbRow7);
    expect(repRow7.metrics.totalCatalogCashFlow).toBeCloseTo(80_000_000, 0);
  });

  test("RT158-04: Zero false positives on generic Master_Summary, Debt_Labs, Product_Catalog & Pharma_Royalty workbooks", async () => {
    const cases: Array<[string, string, (string | number)[][]]> = [
      [
        "master.xlsx",
        "Master_Summary",
        [
          ["Summary", "FY2026"],
          ["Valuation Multiple (x)", 10],
          ["Annual Debt Service ($M)", 50],
          ["Debt Service Coverage Ratio (x)", 1.5],
        ],
      ],
      [
        "debtlabs.xlsx",
        "Debt_Labs",
        [
          ["Debt Labs Summary", "FY2026"],
          ["Valuation Multiple (x)", 12],
          ["Net CFADS ($M)", 70],
          ["Annual Debt Service ($M)", 45],
        ],
      ],
      [
        "retail.xlsx",
        "Product_Catalog",
        [
          ["Retail Product Catalog", "FY2026"],
          ["Catalog Value ($M)", 120],
          ["Valuation Multiple (x)", 8],
          ["Annual Debt Service ($M)", 10],
        ],
      ],
      [
        "pharma.xlsx",
        "Pharma_Royalty",
        [
          ["IP Asset Name", "Royalty Cash Flow ($M)", "Valuation Multiple (x)", "Appraised Valuation ($M)"],
          ["FDA Phase III Oncology Drug", 50, 12, 600],
        ],
      ],
    ];
    for (const [fname, sheetName, rows] of cases) {
      const wb = await parseXlsxBytes(buildCleanXlsxBytes([{ name: sheetName, rows }]), fname);
      const rep = runMediaIpSecuritizationAudit(wb);
      expect(rep.overallStatus).toBe("INCOMPLETE");
    }
  });

  test("RT158-06, RT158-07 & RT158-08: Zero-valuation LTV fail, conservative DSCR worst-case, multi-sheet tableIdx isolation & duplicate catalog detection", async () => {
    // RT158-06: Val=0 with Debt=500 AND inflated reported DSCR=1.60x when true CFADS/DS = 40/50 = 0.80x
    const fraudWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Music_WBS",
          rows: [
            ["Music Catalog WBS ($M)", "FY2026"],
            ["Annual Net Publisher Share ($M)", 45],
            ["Appraised Catalog Valuation ($M)", 0],
            ["WBS Securitized Notes Balance ($M)", 500],
            ["Net Securitized Cash Flow / CFADS ($M)", 40],
            ["Annual WBS Debt Service ($M)", 50],
            ["WBS DSCR (x)", 1.6],
            ["Cash-Trap Trigger DSCR (x)", 1.25],
            ["Rapid-Amortization Trigger DSCR (x)", 1.15],
          ],
        },
      ]),
      "fraud_wbs.xlsx",
    );
    const fraudRep = runMediaIpSecuritizationAudit(fraudWb);
    expect(fraudRep.checks.find((c) => c.id === "IP-ADVANCE-LTV-CAP")?.status).toBe("FAIL");
    expect(fraudRep.checks.find((c) => c.id === "IP-WBS-DSCR-PROOF")?.status).toBe("FAIL");
    expect(fraudRep.checks.find((c) => c.id === "IP-CASH-TRAP-GATE")?.status).toBe("FAIL");
    expect(fraudRep.checks.find((c) => c.id === "IP-DSCR-FLOOR-COVENANT")?.status).toBe("FAIL");

    // RT158-07: Multi-sheet schedules get distinct tableIdx (no double-counting in reconciliation or .xlsx export)
    const multiSheetWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Music_WBS_Summary",
          rows: [
            ["Music Catalog WBS ($M)", "FY2026"],
            ["Annual Net Publisher Share ($M)", 80],
            ["Total Annual Catalog Cash Flow ($M)", 80],
            ["Appraised Catalog Valuation ($M)", 1280],
          ],
        },
        {
          name: "US_Music_Catalog_Schedule",
          rows: [
            ["Catalog Name", "Annual NPS/NLS Cash Flow ($M)", "Valuation Multiple (x)", "Appraised Valuation ($M)"],
            ["Primary Vault", 80, 16, 1280],
          ],
        },
        {
          name: "Backup_Music_Catalog_Schedule",
          rows: [
            ["Catalog Name", "Annual NPS/NLS Cash Flow ($M)", "Valuation Multiple (x)", "Appraised Valuation ($M)"],
            ["Backup Sensitivity Vault", 80, 16, 1280],
          ],
        },
      ]),
      "multisheet_wbs.xlsx",
    );
    const multiRep = runMediaIpSecuritizationAudit(multiSheetWb);
    expect(multiRep.metrics.scheduleTotalCashFlow).toBeCloseTo(80_000_000, 0);
    expect(multiRep.checks.find((c) => c.id === "IP-SCHED-HEADLINE-CF")?.status).toBe("PASS");
    expect(multiRep.catalogs[0]!.tableIdx).toBe(0);
    expect(multiRep.catalogs[1]!.tableIdx).toBe(1);
    const expParsed = await parseXlsxBytes(exportMediaIpSecuritizationAuditXlsx(multiRep), "multi_exp.xlsx");
    const catSh = expParsed.sheets.find((s) => s.name === "_Crossfoot_IP_Catalogs")!;
    expect(catSh.cells.get("C3")?.formula).toBe("=SUM(C2:C2)");
    expect(catSh.cells.get("C5")?.formula).toBe("=SUM(C4:C4)");

    // RT158-08: Duplicate catalog rows flagged FAIL
    const dupWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Music_WBS",
          rows: [
            ["Catalog Name", "Annual NPS/NLS Cash Flow ($M)", "Valuation Multiple (x)", "Appraised Valuation ($M)"],
            ["Classic Rock Vault", 48, 16.5, 792],
            ["Classic Rock Vault", 48, 16.5, 792],
          ],
        },
      ]),
      "dup_catalog.xlsx",
    );
    const dupRep = runMediaIpSecuritizationAudit(dupWb);
    expect(dupRep.overallStatus).toBe("FAIL");
    expect(dupRep.checks.some((c) => c.id.startsWith("IP-SCHED-DUP-CATALOG-") && c.status === "FAIL")).toBe(true);
  });

  test("RT158-10, RT158-11 & RT158-12: COM.MICROSOFT.FORMULATEXT multi-cell range guard, COM.MICROSOFT.SHEET cross-sheet span & COM.MICROSOFT.DAYS non-ISO date strings", () => {
    const formulas: Record<string, string> = {
      "Model!B1": "=1+1",
      "Model!B2": "=2+2",
    };
    const ctx: EvalContext = {
      currentSheet: "Model",
      getCellValue: () => ({ status: "OK", value: 0 }),
      getCellFormula: (sheet, col, row) => formulas[`${sheet}!${String.fromCharCode(64 + col)}${row}`],
      getSheetIndex: (name) => (name === "Data" ? 1 : name === "Model" ? 2 : undefined),
      getSheetCount: () => 2,
    };

    // RT158-10: Multi-cell range rejected outside ARRAYFORMULA, allowed inside ARRAYFORMULA
    expect(evaluateFormula("=COM.MICROSOFT.FORMULATEXT(Model!B1:B2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=FORMULATEXT_ADD(Model!B1:B2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=ARRAYFORMULA(COM.MICROSOFT.FORMULATEXT(Model!B1:B2))", ctx)).toEqual({
      status: "OK",
      value: "=1+1",
      matrix: [["=1+1"], ["=2+2"]],
    });

    // RT158-11: Cross-sheet end.sheet resolved in SHEET / COM.MICROSOFT.SHEET
    expect(evaluateFormula("=COM.MICROSOFT.SHEET(Model!A1:Data!B2)", ctx)).toEqual({ status: "OK", value: 1 });
    expect(evaluateFormula("=COM.MICROSOFT.SHEET(Model!A1:Ghost!B2)", ctx)).toEqual({ status: "ERROR", errorCode: "#REF!" });

    // RT158-12: Non-ISO Excel/Calc date text strings parsed cleanly in COM.MICROSOFT.DAYS
    expect(evaluateFormula('=COM.MICROSOFT.DAYS("15-Aug-2027","1-Feb-2026")', ctx)).toEqual({ status: "OK", value: 560 });
  });
});
