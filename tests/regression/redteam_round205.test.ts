import { describe, expect, test } from "bun:test";
import {
  parseFinancialNumber,
  runTollRoadBridgeAuditFromPdf,
  runTollRoadBridgeAuditFromXlsx,
  type PdfExtractionResult,
  type PdfNumericCell,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";

describe("Red-Team Round 205 — Crossfoot v21.8.0 Toll-Road PPP (#93) & 2,280-Fn COM.MICROSOFT.* Parity Regression Lock", () => {
  test("RT205-06, RT205-07 & RT205-10: Array-context 3D #VALUE! & single-pass volatile forward for IMLOG/ROUNDBANK/GAMMA.LN, __UNION__ #VALUE! across all 10 COM fns, and overflowed numeric string '1e309' -> #NUM!", () => {
    const mkCtx = () => {
      const reads: Record<string, number> = {};
      const defs: Record<string, number> = {};
      const vals: Record<string, number | string | boolean | null> = {
        "Sheet1!A1": 100,
        "Sheet1!A2": 200,
        "Sheet1!H1": "125+0i",
        "Sheet1!N1": 22.5,
        "Sheet1!R1": 6.25,
      };
      const ctx: EvalContext = {
        currentSheet: "Sheet1",
        getSheetIndex: (sh) => (sh === "Sheet1" ? 1 : sh === "Sheet2" ? 2 : undefined),
        getCellValue: (sh, col, row) => {
          const key = `${sh}!${String.fromCharCode(64 + col)}${row}`;
          reads[key] = (reads[key] ?? 0) + 1;
          return { status: "OK", value: vals[key] ?? null };
        },
        resolveDefinedName: (name) => {
          const k = name.toUpperCase();
          defs[k] = (defs[k] ?? 0) + 1;
          if (k === "VOL_R") return "Sheet1!R1";
          if (k === "DEF_UNION") return "(Sheet1!A1,Sheet1!A2)";
          return undefined;
        },
      };
      return { ctx, reads, defs };
    };

    // RT205-06: Under _arrayContext, 3D refs return #VALUE! (not UNSUPPORTED) and volatile/dynamic scalars evaluate strictly ONCE
    const c1 = mkCtx();
    const arr1 = { ...c1.ctx, _arrayContext: true };
    expect(evaluateFormula("=COM.MICROSOFT.IMLOG(Sheet1:Sheet2!A1)", arr1)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.ROUNDBANK(Sheet1:Sheet2!A1)", arr1)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.GAMMA.LN(Sheet1:Sheet2!A1)", arr1)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    expect(evaluateFormula('=COM.MICROSOFT.IMLOG(INDIRECT("Sheet1!H1"))', arr1).status).toBe("OK");
    expect(c1.reads["Sheet1!H1"]).toBe(1);
    expect(evaluateFormula("=COM.MICROSOFT.ROUNDBANK(OFFSET(Sheet1!N1,0,0))", arr1)).toEqual({ status: "OK", value: 22 });
    expect(c1.reads["Sheet1!N1"]).toBe(1);
    expect(evaluateFormula("=COM.MICROSOFT.GAMMA.LN(VOL_R)", arr1).status).toBe("OK");
    expect(c1.defs["VOL_R"]).toBe(1);
    expect(c1.reads["Sheet1!R1"]).toBe(1);

    // RT205-07: Multi-area __UNION__ (direct & defined name) returns #VALUE! across ALL 10 v21.8.0 COM.MICROSOFT.* handlers
    const c2 = mkCtx();
    for (const f of [
      "=COM.MICROSOFT.IMLOG((Sheet1!A1,Sheet1!A2),5)",
      "=COM.MICROSOFT.IMLOG(DEF_UNION,5)",
      "=COM.MICROSOFT.ROUNDBANK((Sheet1!A1,Sheet1!A2),0)",
      "=COM.MICROSOFT.EFFECTIVE((Sheet1!A1,Sheet1!A2),4)",
      "=COM.MICROSOFT.G_DURATION((Sheet1!A1,Sheet1!A2),100,200)",
      "=COM.MICROSOFT.LOGNORMINV((Sheet1!A1,Sheet1!A2),1,0.5)",
      "=COM.MICROSOFT.GAMMA.LN((Sheet1!A1,Sheet1!A2))",
      "=COM.MICROSOFT.CHISQDIST((Sheet1!A1,Sheet1!A2),5,TRUE)",
      "=COM.MICROSOFT.CHISQINV((Sheet1!A1,Sheet1!A2),5)",
      "=COM.MICROSOFT.ERRORTYPE((Sheet1!A1,Sheet1!A2))",
      "=COM.MICROSOFT.FORMULA((Sheet1!A1,Sheet1!A2))",
    ]) {
      expect(evaluateFormula(f, c2.ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    }

    // RT205-10: Overflowed numeric string "1e309" returns #NUM! in ROUNDBANK, EFFECTIVE & CHISQDIST
    expect(evaluateFormula('=COM.MICROSOFT.ROUNDBANK("1e309",0)', c2.ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula('=COM.MICROSOFT.ROUNDBANK(2.5,"1e309")', c2.ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula('=COM.MICROSOFT.EFFECTIVE("1e309",4)', c2.ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula('=COM.MICROSOFT.EFFECTIVE(0.1,"1e309")', c2.ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula('=COM.MICROSOFT.CHISQDIST(5,5,"1e309")', c2.ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
  });

  test("RT205-01, RT205-02, RT205-03, RT205-11 & RT205-12: Structural parens not parsed as ratings, physical banner modifiers & exact-USD override, alreadyScaled traffic + (in millions)/(000s), trailing kr / kr. / -A$ (500)", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "TollRoad_Traffic",
          rows: [
            ["Toll Road Traffic (in M annual transactions) (in k daily AADT) — Traffic in M, Amounts in EUR exact", "FY 2026"],
            ["Corridor Lane-km", 220],
            ["Annual Average Daily Traffic (AADT) (000s)", 85],
            ["Annual Transactions (M)", "120M"],
            ["Real-Toll Revenue", "500,000,000"],
            ["Total Corridor Revenue (exact USD)", 500000000],
            ["Total OpEx", "150,000,000"],
            ["Project EBITDA", "350,000,000"],
            ["Granting Authority", "Share (%)"],
            ["TxDOT (Corridor A)", 40],
            ["Regional Authority (Phase B)", 30],
            ["Bridge SPV (Series A)", 30],
          ],
        },
      ]),
      "rt205_banners.xlsx",
    );
    const rep = runTollRoadBridgeAuditFromXlsx(wb);
    // RT205-02: Monetary revenue is NOT scaled by 1e6/1e3
    expect(rep.metrics.totalRevenue).toBeCloseTo(500_000_000, 0);
    // RT205-03: "120M" not double-scaled; "(000s)" scales 85 -> 85,000
    expect(rep.metrics.annualTransactions).toBeCloseTo(120_000_000, 0);
    expect(rep.metrics.aadtVehicles).toBeCloseTo(85_000, 0);
    // RT205-01: Structural parentheticals ("Corridor A", "Phase B", "Series A") remain unrated!
    expect(rep.authorities.every((a) => a.creditRating === undefined && a.isInvestmentGrade === undefined)).toBe(true);

    // RT205-03 & RT205-12: "(in millions)" traffic & "(exact USD)" inside a ($M) sheet!
    const wb2 = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "TollRoad_M",
          rows: [
            ["Highway Concession ($M)", "FY 2026"],
            ["Corridor Lane-km", 150],
            ["AADT (k)", "85k"],
            ["Annual Transactions (in millions)", 120],
            ["Total Corridor Revenue (exact USD)", 500000000],
            ["Total OpEx", 150],
            ["Project EBITDA", 350],
          ],
        },
      ]),
      "rt205_exact.xlsx",
    );
    const rep2 = runTollRoadBridgeAuditFromXlsx(wb2);
    expect(rep2.metrics.aadtVehicles).toBeCloseTo(85_000, 0);
    expect(rep2.metrics.annualTransactions).toBeCloseTo(120_000_000, 0);
    expect(rep2.metrics.totalRevenue).toBeCloseTo(500_000_000, 0);
    expect(rep2.metrics.totalOpex).toBeCloseTo(150_000_000, 0);

    // RT205-11: "500 kr", "kr. 500", "-A$ (500)" all parse cleanly!
    const wb3 = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Nordic_Toll",
          rows: [
            ["Swedish Toll Bridge Concession", "FY 2026"],
            ["Corridor Lane-km", 50],
            ["AADT", 20000],
            ["Real-Toll Revenue", "500 kr"],
            ["Total Corridor Revenue", "kr. 500"],
            ["Project EBITDA", "-A$ (500)"],
          ],
        },
      ]),
      "rt205_ccy.xlsx",
    );
    const rep3 = runTollRoadBridgeAuditFromXlsx(wb3);
    expect(rep3.metrics.realTollRevenue).toBe(500);
    expect(rep3.metrics.totalRevenue).toBe(500);
    expect(rep3.metrics.ebitda).toBe(-500);
  });

  test("RT205-04, RT205-05, RT205-08, RT205-09 & RT205-13: Unclosed schedule closes on KPI, domain gating rejects Rail Tunnel & Airport with notes, per-table decimal scaling, NJ/PA split, row hijack guards & smooth ETC leakage", async () => {
    // RT205-04 + RT205-09 + RT205-13
    const wbKpi = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "TollRoad_Summary",
          rows: [
            ["Interstate Toll Highway Concession (USD Millions)", "FY 2026"],
            ["Corridor Lane-km", 180],
            ["AADT", 90000],
            ["Annual Transactions (M)", 100],
            ["Average Toll / Vehicle", 5.0],
            ["ETC Collection Leakage Rate (%)", 0.25],
            ["Real-Toll Revenue", 550],
            ["Total Corridor Revenue", 550],
            ["Total OpEx", 110],
            ["Project EBITDA", 440],
            ["Service Area EBITDA Margin (%)", 25],
            ["EBITDA Margin (%)", 80],
            ["CFADS", 390],
            ["Senior Debt Repayment", 25],
            ["Min DSCR", 1.1],
            ["Granting Authority", "Credit Rating", "Share (%)"],
            ["NJ Turnpike Authority", "A+", 50],
            ["PA Turnpike Commission", "A+", 50],
            ["DSCR", 1.65],
            ["Senior Debt", 900],
            ["Total Project CapEx", 1500],
          ],
        },
      ]),
      "rt205_kpi.xlsx",
    );
    const repK = runTollRoadBridgeAuditFromXlsx(wbKpi);
    // RT205-04: DSCR, Senior Debt, Total Project CapEx parsed after unclosed schedule!
    expect(repK.authorities.length).toBe(2);
    expect(repK.metrics.dscr).toBeCloseTo(1.65, 2);
    expect(repK.metrics.seniorDebt).toBeCloseTo(900_000_000, 0);
    expect(repK.metrics.totalProjectCapex).toBeCloseTo(1_500_000_000, 0);
    // RT205-08: NJTA and PA Turnpike stay distinct groups (50% each, PASS!)
    expect(repK.metrics.maxAuthoritySharePct).toBeCloseTo(50, 1);
    expect(repK.checks.find((c) => c.id === "TRD-07")?.status).toBe("PASS");
    // RT205-09: "Average Toll / Vehicle" triggers TRD-02 mismatch (100M * 5 = 500M != 550M); Service Area EBITDA Margin & Min DSCR & Senior Debt Repayment do NOT hijack!
    expect(repK.checks.find((c) => c.id === "TRD-02")?.status).toBe("FAIL");
    expect(repK.metrics.ebitdaMarginPct).toBeCloseTo(80, 1);
    // RT205-13: 0.25 stays 0.25% (no 100x cliff at 0.25 vs 0.26!)
    expect(repK.metrics.etcLeakagePct).toBeCloseTo(0.25, 2);

    // RT205-05: Non-toll-road domain false positives return INCOMPLETE!
    const nonTollCases = [
      {
        name: "Commuter_Rail_Tunnel",
        rows: [
          ["Commuter Rail Tunnel PPP ($M)", "FY 2026"],
          ["Tunnel CapEx", 800],
          ["Total Project CapEx", 1200],
          ["Availability Payment", 150],
          ["Total Revenue", 150],
          ["Total OpEx", 40],
          ["EBITDA", 110],
          ["DSCR", 1.45],
          ["Concession Life (Years)", 30],
          ["Debt Tenor (Years)", 20],
        ],
      },
      {
        name: "Airport_With_Notes",
        rows: [
          ["Airport Hub PPP ($M)", "FY 2026"],
          ["Runway CapEx", 500],
          ["Total Revenue", 600],
          ["Total OpEx", 240],
          ["EBITDA", 360],
          ["DSCR", 1.6],
          ["Note 1: Adjacent toll road interchange"],
          ["Note 2: Connects to motorway network"],
          ["Note 3: Turnpike feeder access"],
        ],
      },
      {
        name: "Airport_Access",
        rows: [
          ["Airport Access Model ($M)", "FY 2026"],
          ["Total Lane-km", 12],
          ["AADT", 35000],
          ["Total Revenue", 400],
          ["Total OpEx", 160],
          ["EBITDA", 240],
          ["DSCR", 1.5],
        ],
      },
    ];
    for (const c of nonTollCases) {
      const wbN = await parseXlsxBytes(buildCleanXlsxBytes([c]), `${c.name}.xlsx`);
      const repN = runTollRoadBridgeAuditFromXlsx(wbN);
      expect(repN.overallStatus).toBe("INCOMPLETE");
      expect(repN.checks.length).toBe(0);
    }

    // RT205-08: Grand Total skipped, duplicate authority across sheets deduped, negative share fails TRD-07 & clamps IG <= 100%, per-table decimal scaling
    const wbSched = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "TollRoad_Summary",
          rows: [
            ["Highway Concession ($M)", "FY 2026"],
            ["Corridor Lane-km", 200],
            ["AADT", 100000],
            ["Total Corridor Revenue", 500],
            ["Total OpEx", 150],
            ["Project EBITDA", 350],
            ["Granting Authority", "Credit Rating", "Share (%)"],
            ["TxDOT", "AAA", 0.60],
            ["VDOT", "AAA", 0.45],
            ["Bad Grantor", "B", -0.05],
            ["Grand Total", "", 1.0],
          ],
        },
        {
          name: "Detail_Schedule",
          rows: [
            ["Granting Authority", "Credit Rating", "Share (%)"],
            ["TxDOT", "AAA", 0.60],
            ["VDOT", "AAA", 0.45],
          ],
        },
      ]),
      "rt205_sched.xlsx",
    );
    const repS = runTollRoadBridgeAuditFromXlsx(wbSched);
    expect(repS.authorities.length).toBe(3); // Grand Total skipped & Detail duplicates deduped!
    expect(repS.metrics.igAuthoritySharePct).toBeLessThanOrEqual(100);
    expect(repS.checks.find((c) => c.id === "TRD-07")?.status).toBe("FAIL");

    // RT205-11: PDF Page 1 EUR currency NOT overwritten by Page 2 "$M" schedule header!
    const mk = (page: number, rowIndex: number, colIndex: number, rowLabel: string, colHeader: string, rawText: string): PdfNumericCell => ({
      id: `p${page}-${rowIndex}-${colIndex}`,
      page,
      rowIndex,
      colIndex,
      rowLabel,
      colHeader,
      rawText,
      parsed: parseFinancialNumber(rawText)!,
      bbox: { page, x: colIndex * 80, y: rowIndex * 14, w: 60, h: 12, pageWidth: 612, pageHeight: 792 },
      appliedScale: 1n,
      scaleSource: "none",
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none",
      extractionConfidence: "EXACT",
    });
    const pdf: PdfExtractionResult = {
      fileName: "eur_tollroad.pdf",
      sha256Hex: "0".repeat(64),
      pageCount: 2,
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
          title: "Toll Road Corridor KPIs (EUR M)",
          bannerScale: 1n,
          headers: ["Metric", "FY 2026"],
          rows: [
            { rowIndex: 0, label: "Corridor Lane-km", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mk(1, 0, 1, "Corridor Lane-km", "FY 2026", "150")] },
            { rowIndex: 1, label: "AADT", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mk(1, 1, 1, "AADT", "FY 2026", "80,000")] },
            { rowIndex: 2, label: "Total Corridor Revenue", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mk(1, 2, 1, "Total Corridor Revenue", "FY 2026", "400")] },
            { rowIndex: 3, label: "Total OpEx", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mk(1, 3, 1, "Total OpEx", "FY 2026", "120")] },
            { rowIndex: 4, label: "Project EBITDA", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mk(1, 4, 1, "Project EBITDA", "FY 2026", "280")] },
          ],
        },
        {
          id: "t2",
          page: 2,
          title: "Granting Authorities",
          bannerScale: 1n,
          headers: ["Granting Authority", "Annual Revenue ($M)", "Share (%)"],
          rows: [
            {
              rowIndex: 0,
              label: "FDOT (Corridor A)",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [
                mk(2, 0, 1, "FDOT (Corridor A)", "Annual Revenue ($M)", "400"),
                mk(2, 0, 2, "FDOT (Corridor A)", "Share (%)", "100%"),
              ],
            },
          ],
        },
      ],
    };
    const repP = runTollRoadBridgeAuditFromPdf(pdf);
    expect(repP.currency).toBe("EUR");
    expect(repP.authorities[0]?.creditRating).toBeUndefined();
  });
});
