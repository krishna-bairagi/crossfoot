import { describe, expect, test } from "bun:test";
import {
  parseFinancialNumber,
  renderFundFinanceSubLineMarkdown,
  runFundFinanceSubLineAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot Round 151 Red-Team Permanent Regressions (RT151-01 .. RT151-17)", () => {
  test("RT151-11, RT151-12, RT151-13, RT151-14: v16.1.0 *_ADD formula hardening (FILTER_ADD fallback, WRAPROWS/EXPAND pad_with LAMBDA/matrix/error, has3dRef invoke, UNIQUE_ADD error-cell dedup)", () => {
    const ctx = {
      currentSheet: "Sheet1",
      getCellValue: (sh: string, col: number, row: number) => {
        if (sh.toLowerCase() === "sheet1" && col === 1 && row === 1) return { status: "ERROR" as const, errorCode: "#DIV/0!" };
        if (sh.toLowerCase() === "sheet1" && col === 1 && row === 2) return { status: "OK" as const, value: 10 };
        if (sh.toLowerCase() === "sheet1" && col === 1 && row === 3) return { status: "OK" as const, value: 20 };
        return { status: "OK" as const, value: null };
      },
    };

    // RT151-11: FILTER_ADD empty-match fallback propagates top-level errors cleanly!
    expect(evaluateFormula("=ISERROR(FILTER_ADD(A2:A3,A2:A3=999,1/0))", ctx)).toEqual({ status: "OK", value: true });

    // RT151-12: WRAPROWS_ADD / WRAPCOLS_ADD / EXPAND_ADD always evaluate pad_with, reject LAMBDA & multi-cell matrices, and propagate matrixErrors!
    expect(evaluateFormula("=WRAPROWS_ADD(A2:A3,3,LAMBDA(x,x))", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=WRAPCOLS_ADD(A2:A3,2,LAMBDA(x,x))", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=WRAPROWS_ADD(A2:A3,2,1/0)", ctx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });
    expect(evaluateFormula("=EXPAND_ADD(A2:A3,3,2,LAMBDA(x,x))", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=SUM(WRAPROWS_ADD(A2:A3,3,VSTACK(1,A1)))", ctx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });
    expect(evaluateFormula("=SUM(EXPAND_ADD(A2:A3,3,2,VSTACK(1,A1)))", ctx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });

    // RT151-13: has3dRef recurses into invoke AST nodes!
    expect(evaluateFormula("=HSTACK_ADD(LAMBDA(x,x)(S1:S2!A1:A2),1)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // RT151-14: UNIQUE_ADD deduplicates error cells cleanly (preserving matrixErrors) & EXPAND_ADD trailing empty 4th arg pads with 0!
    expect(evaluateFormula("=COUNTA_ADD(UNIQUE_ADD(A1:A3))", ctx)).toEqual({ status: "OK", value: 3 });
    expect(evaluateFormula("=ROWS(UNIQUE_ADD(A1:A3))", ctx)).toEqual({ status: "OK", value: 3 });
    expect(evaluateFormula("=INDEX(UNIQUE_ADD(A1:A3),1,1)", ctx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });
    expect(evaluateFormula("=SUM(EXPAND_ADD(A2:A3,3,2,))", ctx)).toEqual({ status: "OK", value: 30 });
  });

  test("RT151-01 & RT151-10: PDF LP Roster matches by cell.colHeader (no column-shift across text Credit Tier/Status), fixes ref template, scales decimal advance rates & guards narrativeClaims", () => {
    const mkCell = (colIndex: number, colHeader: string, rawText: string, rowIndex: number, rowLabel: string, bannerScale = 1_000_000n) => {
      const cleaned = rawText.replace(/\s*(?:x|yrs?|years?|days?|bps)\s*$/i, "").trim();
      const baseP = parseFinancialNumber(cleaned)!;
      const shouldScale = !baseP.isPercent && baseP.scaleMultiplier === 1n && bannerScale > 1n;
      const parsed = shouldScale ? { ...baseP, valueMicro: baseP.valueMicro * bannerScale, scaleMultiplier: bannerScale } : baseP;
      return {
        id: `c-${rowIndex}-${colIndex}`,
        page: 1,
        rowIndex,
        rowLabel,
        colIndex,
        colHeader,
        rawText,
        parsed,
        bbox: { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 },
        rowBbox: { page: 1, x: 0, y: 0, w: 100, h: 10, pageWidth: 612, pageHeight: 792 },
        appliedScale: shouldScale ? bannerScale : 1n,
        scaleSource: shouldScale ? ("banner" as const) : ("none" as const),
        isBold: false,
        isUnderlined: false,
        isSubtotal: false,
        isTotal: false,
        underlineKind: "none" as const,
        extractionConfidence: "EXACT" as const,
      };
    };
    const pdf: PdfExtractionResult = {
      fileName: "subline_roster.pdf",
      sha256Hex: "0".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      tables: [
        {
          id: "TBL-1",
          page: 1,
          title: "Fund IV Subscription Line LP Borrowing Base Roster ($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["LP Name", "Credit Tier", "Total Commitment", "Uncalled Commitment", "Advance Rate", "Borrowing Base"],
          rows: [
            {
              rowIndex: 0,
              label: "CalPERS",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mkCell(0, "Total Commitment", "100", 0, "CalPERS"),
                mkCell(1, "Uncalled Commitment", "50", 0, "CalPERS"),
                mkCell(2, "Advance Rate", "0.90", 0, "CalPERS"), // RT151-10: decimal 0.90 -> 90%!
                mkCell(3, "Borrowing Base", "45", 0, "CalPERS"),
              ],
            },
          ],
        },
      ],
      narrativeClaims: [
        {
          id: "nc1",
          page: 1,
          label: "Net Borrowing Base",
          contextSnippet: "15%",
          rawText: "15%", // RT151-10: % must be rejected for MONEY field!
          parsed: parseFinancialNumber("15%")!,
          bbox: { page: 1, x: 0, y: 0, w: 20, h: 10, pageWidth: 612, pageHeight: 792 },
        },
      ],
      allNumericCells: [],
      warnings: [],
    };
    const rep = runFundFinanceSubLineAudit({ pdfModel: pdf });
    expect(rep.lpRows.length).toBe(1);
    expect(rep.lpRows[0]!.totalCommitment).toBe(100_000_000);
    expect(rep.lpRows[0]!.uncalledCommitment).toBe(50_000_000);
    expect(rep.lpRows[0]!.advanceRatePct).toBeCloseTo(90, 2);
    expect(rep.lpRows[0]!.borrowingBaseContrib).toBe(45_000_000);
    expect(rep.lpRows[0]!.refs.borrowingBaseContrib?.address).toBe("TBL-1:R0"); // NO doubled "TTBL-1:R0"!
    expect(rep.metrics.netBorrowingBase).toBeUndefined(); // "15%" rejected!
    expect(rep.warnings.some((w) => /Credit Tier \/ Status/i.test(w))).toBe(true);
  });

  test("RT151-02 & RT151-09: Punctuation-safe FIELD_RULES (trailing (%), Called Capital ($M), bps -> % /100 & zero-dash does not leak into Covenant Limit col)", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "SubLine_Rules",
          rows: [
            ["Fund IV Sub-Line ($ in millions)", "Reported", "Covenant Limit"],
            ["Total Fund Commitments", 1000, ""],
            ["Called Capital ($M)", 200, ""], // RT151-02: money, NOT 200% calledCapitalPct!
            ["Uncalled Capital Commitments", 800, ""],
            ["Included LP (%)", 80, ""], // RT151-02: trailing (%) matches!
            ["Excluded LP (%)", 10, ""],
            ["Defaulting LP (%)", "-", "5%"], // RT151-09: zero-dash = 0%, MUST NOT leak rightward to 5%!
            ["Included LP Uncalled (%)", 80, ""], // RT151-02: % anti blocks money field!
          ],
        },
      ]),
      "subline_rules.xlsx",
    );
    const rep = runFundFinanceSubLineAudit({ xlsxModel: wb });
    expect(rep.metrics.cumulativeCalledCapital).toBe(200_000_000);
    expect(rep.metrics.calledCapitalPct).toBeCloseTo(20, 2);
    expect(rep.metrics.includedLpSharePct).toBeCloseTo(80, 2);
    expect(rep.metrics.excludedLpSharePct).toBeCloseTo(10, 2);
    expect(rep.metrics.defaultingLpSharePct).toBe(0);
    expect(rep.metrics.includedLpUncalled).toBeUndefined();
    expect(rep.checks.find((c) => c.id === "SUBLINE-DEFAULTING-LP-GATE")?.status).toBe("PASS");

    // RT151-09: "50 bps" = 0.50%, NOT 50%!
    const bpsWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "SubLine_Bps",
          rows: [
            ["Fund IV Sub-Line ($ in millions)", "FY2026"],
            ["Total Fund Commitments", 1000],
            ["Uncalled Capital Commitments", 800],
            ["Defaulting LP Rate", "50 bps"],
          ],
        },
      ]),
      "subline_bps.xlsx",
    );
    const bpsRep = runFundFinanceSubLineAudit({ xlsxModel: bpsWb });
    expect(bpsRep.metrics.defaultingLpSharePct).toBeCloseTo(0.5, 3);
    expect(bpsRep.checks.find((c) => c.id === "SUBLINE-DEFAULTING-LP-GATE")?.status).toBe("WARNING");
  });

  test("RT151-03, RT151-05, RT151-06, RT151-15: Defaulting/No Default status, LP bounds/single-LP cap, subtotals vs 'Total Retirement Plan' LP name, multi-table unique IDs & hasCritical", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "SubLine_Roster_RT",
          rows: [
            ["Fund V Sub-Line ($ in millions)", "FY2026"],
            ["Total Fund Commitments", 100],
            ["Uncalled Capital Commitments", 100],
            ["Gross Borrowing Base", 99],
            ["Max Single-LP Concentration (%)", 15], // Headline lies: LP Alpha is 60%!
            ["LP Investor", "Credit Tier", "Total Commitment ($M)", "Uncalled Commitment ($M)", "Advance Rate (%)", "Borrowing Base ($M)", "Status"],
            ["LP Alpha", "Included", 40, 60, 120, 72, "No Default"], // Over-uncalled, 120% adv, BB>uncalled, "No Default" is NOT forced zero!
            ["LP Beta", "Included", 30, 30, 90, 27, "Defaulting"], // RT151-03: "Defaulting" MUST be forced $0!
            ["Included LPs Subtotal", "", 70, 90, "", 99, ""], // RT151-06: skipped!
            ["Total Retirement Plan", "Excluded", 10, 10, 0, 0, "Active"], // RT151-06: LP name starting with "Total " MUST NOT stop parsing!
            ["Total LP Borrowing Base Roster", "", 80, 100, "", 99, ""],
          ],
        },
      ]),
      "subline_roster_rt.xlsx",
    );
    const rep = runFundFinanceSubLineAudit({ xlsxModel: wb });
    expect(rep.lpRows.map((r) => r.lpName)).toEqual(["LP Alpha", "LP Beta", "Total Retirement Plan"]);
    expect(rep.checks.find((c) => c.id === "SUBLINE-SINGLE-LP-PROOF")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "SUBLINE-SINGLE-LP-CAP")?.status).toBe("FAIL");
    expect(rep.checks.some((c) => c.id.startsWith("SUBLINE-SCHED-OVERUNC-") && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.id.startsWith("SUBLINE-SCHED-ADV-RANGE-") && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.id.startsWith("SUBLINE-SCHED-BB-EXCEEDS-UNC-") && c.status === "FAIL")).toBe(true);
    // LP Beta ("Defaulting") must FAIL its BB proof!
    expect(rep.checks.find((c) => c.id === "SUBLINE-SCHED-BB-8")?.status).toBe("FAIL");
    // Total Commitments footing & headline comm reconcile!
    expect(rep.checks.find((c) => c.id === "SUBLINE-ROSTER-HEADLINE-COMM")?.status).toBe("FAIL");
    expect(rep.metrics.subLineScore).toBeLessThanOrEqual(55);
  });

  test("RT151-04, RT151-07, RT151-08, RT151-16, RT151-17: Rejects Corporate ABL BBC, catches usage < drawn & negative NAV LTV/Defaulting LP, supports INR currency & renders Prepared By/Reviewer", async () => {
    // RT151-04: Corporate ABL Revolver BBC must return INCOMPLETE (zero false positives!)
    const ablWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "ABL_BBC",
          rows: [
            ["Senior Secured ABL Revolver — Borrowing Base Certificate ($M)", "FY2026"],
            ["Gross Borrowing Base", 250],
            ["Concentration Excess Haircut", 10],
            ["Net Borrowing Base", 240],
            ["Aggregate Facility Commitment", 200],
            ["Total Facility Usage", 150],
            ["Available Borrowing Capacity", 50],
            ["Borrowing Base Coverage Ratio (x)", 1.6],
          ],
        },
      ]),
      "abl_bbc.xlsx",
    );
    expect(runFundFinanceSubLineAudit({ xlsxModel: ablWb }).overallStatus).toBe("INCOMPLETE");

    // RT151-07 & RT151-08: Usage < Drawn without LCs fails, single LP tier bridge runs, negative Defaulting LP / NAV LTV fail!
    const badWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "SubLine_Bad",
          rows: [
            ["Mumbai Infra Fund (INR in millions)", "FY2026"],
            ["Total Fund Commitments", 1000],
            ["Uncalled Capital Commitments", 500],
            ["Included LP Uncalled", 400], // Single-tier bridge FAIL: 400 != 500!
            ["Net Borrowing Base", 200],
            ["Drawn Sub-Line Balance", 180],
            ["Total Facility Usage", 100], // FAIL: Usage (100) < Drawn (180)!
            ["Defaulting LP Rate (%)", -5], // FAIL: negative!
            ["Eligible Portfolio NAV", 500],
            ["NAV Facility LTV (%)", -10], // FAIL: negative!
          ],
        },
      ]),
      "subline_bad.xlsx",
    );
    const badRep = runFundFinanceSubLineAudit({ xlsxModel: badWb });
    expect(badRep.metrics.currency).toBe("INR"); // RT151-16: INR supported!
    expect(badRep.checks.find((c) => c.id === "SUBLINE-TIER-BRIDGE")?.status).toBe("FAIL");
    expect(badRep.checks.find((c) => c.id === "SUBLINE-USAGE-BRIDGE")?.status).toBe("FAIL");
    expect(badRep.checks.find((c) => c.id === "SUBLINE-DEF-LP-RANGE")?.status).toBe("FAIL");
    expect(badRep.checks.find((c) => c.id === "SUBLINE-NAV-LTV-NEG")?.status).toBe("FAIL");
    // Coverage conservatively uses max(100, 180) = 180 -> 200/180 = 1.11x (NOT 2.00x!)
    expect(badRep.metrics.borrowingBaseCoverageX).toBeCloseTo(200 / 180, 2);

    // RT151-17: Markdown renders Prepared By & Reviewer!
    const md = renderFundFinanceSubLineMarkdown(badRep, {
      clientName: "Mumbai Infra Fund",
      engagementPeriod: "FY2026",
      preparedBy: "KB",
      reviewer: "IC",
    });
    expect(md).toContain("- **Prepared By:** KB");
    expect(md).toContain("- **Reviewer:** IC");
  });
});
