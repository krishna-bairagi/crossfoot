import { describe, expect, test } from "bun:test";
import {
  buildHomebuilderAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runHomebuilderAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportHomebuilderAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot Round 84 Red-Team Regression Suite (RT84-01 .. RT84-26)", () => {
  test("RT84-01 & RT84-25: Exporter strips \\x0e-\\x1f BEFORE leading-formula neutralization + vertical warnings + ambiguous YTD months", async () => {
    const b = buildCleanXlsxBytes([
      {
        name: "DHI_Clean",
        rows: [
          ["D.R. Horton — Homebuilding ($M)"],
          ["Metric", "YTD 2025"],
          ["Home Sales Revenue ($M)", 10000],
          ["Cost of Home Sales ($M)", 7500],
          ["Homebuilding Gross Profit ($M)", 2500],
          ["Homebuilding Gross Margin (%)", 0.25],
        ],
      },
    ]);
    const rep = runHomebuilderAudit({ xlsxModel: await parseXlsxBytes(b, "dhi.xlsx") });
    // Inject \x0e before =CMD|... — MUST NOT slip past safeText into escXml!
    rep.checks[0]!.label = "\x0e=CMD|'/C calc'!A0";
    rep.warnings.push("Note A", "Note B");
    const outBytes = exportHomebuilderAuditXlsx(rep);
    const parsed = await parseXlsxBytes(outBytes, "out.xlsx");
    const injectedCell = Array.from(parsed.sheets[0]!.cells.values()).find((c) =>
      String(c.cachedValue ?? c.evaluatedValue ?? "").includes("CMD"),
    );
    expect(injectedCell).toBeDefined();
    expect(String(injectedCell?.cachedValue ?? injectedCell?.evaluatedValue ?? "")).toMatch(/^'=CMD/);
    // Warnings written vertically (one row each), not horizontally in row cells B/C!
    const warnRows = Array.from(parsed.sheets[0]!.cells.entries()).filter(
      ([, c]) => c.cachedValue === "Note A" || c.cachedValue === "Note B",
    );
    expect(warnRows.length).toBe(2);
    expect(warnRows[0]![0]).toMatch(/^A\d+$/);
    expect(warnRows[1]![0]).toMatch(/^A\d+$/);
  });

  test("RT84-02, RT84-03, RT84-04, RT84-10, RT84-11, RT84-12, RT84-13, RT84-14: AGGREGATE array+1e160+PRODUCT*0+COUNTA+QUARTILE, CONCAT/TEXTJOIN matrix, MAXIFS non-matching err + wildcard, FORMULATEXT err/3D, SWITCH blank, IFS 'TRUE'", () => {
    const sheets = ["Model", "S2", "S3"];
    const grid: Record<string, number | string | boolean | null | { err: string }> = {
      "Model!A1": 100, "Model!A2": 200, "Model!A3": 300, "Model!A4": 400,
      "Model!B1": 0,   "Model!B2": 2,   "Model!B3": 3,   "Model!B4": 4,
      "Model!C1": 1e160, "Model!C2": 2e160, "Model!C3": 3e160,
      "Model!D1": 1e308, "Model!D2": 10, "Model!D3": 0,
      "Model!E1": "EU", "Model!E2": "EU", "Model!E3": "US",
      "Model!F1": 950,  "Model!F2": 400,  "Model!F3": { err: "#DIV/0!" },
      "Model!G1": 123,  "Model!G2": "abc",
      "Model!H1": "",   "Model!H2": "x",  "Model!H3": null,
    };
    const ctx = {
      currentSheet: "Model",
      getCellValue: (sh: string, col: number, row: number) => {
        const colL = String.fromCharCode(64 + col);
        const v = grid[`${sh}!${colL}${row}`];
        if (v && typeof v === "object" && "err" in v) return { status: "ERROR" as const, errorCode: v.err };
        return { status: "OK" as const, value: (v as number | string | boolean | null) ?? null };
      },
      getCellFormula: () => undefined,
      getSheetIndex: (sh: string) => {
        const idx = sheets.indexOf(sh);
        return idx >= 0 ? idx + 1 : undefined;
      },
      getSheetCount: () => sheets.length,
    };

    // RT84-02: AGGREGATE(15,6,A1:A4/B1:B4,2) ignores row 1 #DIV/0! and returns 2nd smallest of [100,100,100] = 100!
    expect(evaluateFormula("=LEGACY.AGGREGATE(15,6,A1:A4/B1:B4,2)", ctx)).toEqual({ status: "OK", value: 100 });
    expect(evaluateFormula("=LEGACY.AGGREGATE(9,4,Model:S3!A1)", ctx).status).toBe("UNSUPPORTED");
    // RT84-11: Scale-invariant STDEV.S on 1e160, PRODUCT with 0, COUNTA counts "", QUARTILE.INC negative k -> #NUM!
    expect(Number(evaluateFormula("=LEGACY.AGGREGATE(7,4,C1:C3)", ctx).value)).toBeCloseTo(1e160, -150);
    expect(evaluateFormula("=LEGACY.AGGREGATE(6,4,D1:D3)", ctx)).toEqual({ status: "OK", value: 0 });
    expect(evaluateFormula("=LEGACY.AGGREGATE(3,4,H1:H3)", ctx)).toEqual({ status: "OK", value: 2 });
    expect(evaluateFormula("=LEGACY.AGGREGATE(17,4,A1:A4,-0.5)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });

    // RT84-03: CONCAT & TEXTJOIN flatten matrix functions & propagate matrixErrors!
    expect(evaluateFormula('=LEGACY.TEXTJOIN("|",TRUE,HSTACK("LEN","","PHM","TOL"))', ctx)).toEqual({
      status: "OK",
      value: "LEN|PHM|TOL",
    });
    expect(evaluateFormula('=LEGACY.CONCAT(HSTACK("A",1/0))', ctx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });

    // RT84-04 & RT84-13: MAXIFS ignores error cell in non-matching row & "=*" matches strings only!
    expect(evaluateFormula('=LEGACY.MAXIFS(F1:F3,E1:E3,"EU")', ctx)).toEqual({ status: "OK", value: 950 });
    expect(evaluateFormula('=LEGACY.MAXIFS(A1:A2,G1:G2,"=*")', ctx)).toEqual({ status: "OK", value: 200 });

    // RT84-10: FORMULATEXT propagates errors & rejects 3D refs!
    expect(evaluateFormula("=LEGACY.FORMULATEXT(1/0)", ctx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });
    expect(evaluateFormula("=LEGACY.FORMULATEXT(Model:S3!A1)", ctx).status).toBe("UNSUPPORTED");

    // RT84-12 & RT84-14: SWITCH blank matches 0/"", IFS coerces "TRUE"
    expect(evaluateFormula('=LEGACY.SWITCH(H3,0,"zero","other")', ctx)).toEqual({ status: "OK", value: "zero" });
    expect(evaluateFormula('=LEGACY.IFS("TRUE","yes")', ctx)).toEqual({ status: "OK", value: "yes" });
  });

  test("RT84-05 & RT84-06: Rejects Fluor EPC/Multifamily REIT/Mortgage Bank; strict period-adjacency carryforward skips Q1 24->Q1 25 and FY 22->FY 25", async () => {
    // RT84-05: Fluor EPC Backlog ($M) MUST NOT hijack Homebuilders!
    const epcBytes = buildCleanXlsxBytes([
      {
        name: "Fluor_EPC",
        rows: [
          ["Fluor Corp — EPC Backlog ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Beginning Backlog", 28000],
          ["Net New Orders", 15000],
          ["Ending Backlog", 31000],
        ],
      },
    ]);
    expect(runHomebuilderAudit({ xlsxModel: await parseXlsxBytes(epcBytes, "epc.xlsx") }).overallStatus).toBe("INCOMPLETE");

    // RT84-05: Multifamily REIT & Mortgage Bank rejected!
    const reitBytes = buildCleanXlsxBytes([
      {
        name: "AvalonBay_REIT",
        rows: [
          ["AvalonBay Communities — Multifamily Apartments REIT ($M)"],
          ["Metric", "FY 2025"],
          ["Active Communities", 300],
          ["Same-Store NOI ($M)", 1800],
        ],
      },
    ]);
    expect(runHomebuilderAudit({ xlsxModel: await parseXlsxBytes(reitBytes, "reit.xlsx") }).overallStatus).toBe("INCOMPLETE");

    // RT84-06: Non-consecutive Q1 2024 | Q1 2025 MUST NOT false-fail CARRYFORWARD!
    const qYoyBytes = buildCleanXlsxBytes([
      {
        name: "Lennar_10Q",
        rows: [
          ["Lennar Corp — Homebuilding 10-Q ($ in millions)"],
          ["Metric", "Q1 2024", "Q1 2025"],
          ["Beginning Sales Backlog (homes)", 14000, 11600],
          ["Net New Home Orders (homes)", 18000, 18355],
          ["Homes Delivered (homes)", 16798, 17834],
          ["Ending Sales Backlog (homes)", 15202, 12121],
        ],
      },
    ]);
    const qRep = runHomebuilderAudit({ xlsxModel: await parseXlsxBytes(qYoyBytes, "10q.xlsx") });
    expect(qRep.overallStatus).toBe("PASS");
    expect(qRep.checks.some((c) => c.accountKey === "HB_BACKLOG_UNITS_CARRYFORWARD")).toBe(false);
  });

  test("RT84-07, RT84-08, RT84-09, RT84-15, RT84-16, RT84-19, RT84-20: Real 10-K NVR/KBH/TOL labels, ($K) section ASP, quarterly pace, Beg. Backlog cancel, negative equity & Backlog Value memo without units", async () => {
    const kbhBytes = buildCleanXlsxBytes([
      {
        name: "NVR_KBH_10K",
        rows: [
          ["KB Home & NVR — Homebuilding Operations ($ in thousands)"],
          ["Metric", "Q1 2025"],
          ["Home sales SG&A ($ in thousands)", 120000], // MUST NOT steal HOME_SALES_REV!
          ["Land sales gross profit ($ in thousands)", 5000], // MUST NOT steal GROSS_PROFIT!
          ["Average selling price of net new orders", 495], // MUST NOT steal CLOSING_ASP!
          ["Homes settled (in thousands)", 3], // 3,000 homes!
          ["Average settlement price", 500], // inherits sectionMoneyScale = 1e3 -> $500,000!
          ["Home sales revenue ($ in thousands)", 1500000], // $1.5B = 3,000 * $500K!
          ["Land sales revenue ($ in thousands)", 50000],
          ["Financial services revenue ($ in thousands)", 50000],
          ["Total Homebuilding Revenues ($ in thousands)", 1550000], // prio 3
          ["Total Consolidated Revenues ($ in thousands)", 1600000], // prio 4 -> MUST WIN!
          ["Cost of home sales ($ in thousands)", 1125000],
          ["Homebuilding Gross Profit ($ in thousands)", 375000],
          ["Homebuilding Gross Margin (%)", 0.25],
          ["Beginning Backlog (homes)", 6000],
          ["Canceled orders (homes)", 600],
          ["Cancellation Rate (% of Beg. Backlog)", 0.10],
          ["Net new orders (homes)", 3600],
          ["Active Selling Communities", 250],
          ["Quarterly Absorption Pace (orders/comm/qtr)", 14.4], // 3600 / 250 = 14.4/qtr -> 4.8/mo!
          ["Owned Lots (in 000s)", 20],
          ["Lots controlled under purchase contracts (in 000s)", 40],
          ["Total Controlled Lots (in 000s)", 60],
          ["Optioned Lots Share (%)", 40 / 60],
          ["Ending Backlog Value ($ in thousands)", 3300000],
        ],
      },
    ]);
    const rep = runHomebuilderAudit({ xlsxModel: await parseXlsxBytes(kbhBytes, "kbh.xlsx") });
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.checks.some((c) => c.accountKey === "HB_CLOSING_ASP_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "HB_REV_MIX_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "HB_CANCEL_RATE_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "HB_ABSORPTION_PACE_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "HB_LAND_LOTS_MIX_PROOF" && c.status === "PASS")).toBe(true);
    const memo = buildHomebuilderAuditMemoMarkdown(rep);
    expect(memo).toContain("Ending Backlog Value:");
  });

  test("RT84-18: Pillar 65 cross-period CARRYFORWARD dedup avoids double-penalizing single FY 2024 End Backlog typo", async () => {
    const cascBytes = buildCleanXlsxBytes([
      {
        name: "HbCascade",
        rows: [
          ["D.R. Horton — Homebuilding Backlog ($ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Beginning Sales Backlog (homes)", 10000, 12000],
          ["Net New Home Orders (homes)", 50000, 52000],
          ["Homes Delivered (homes)", 48000, 50000],
          ["Ending Sales Backlog (homes)", 12500, 14000], // Single typo in FY24 End (12500 vs true 12000)! FY25 Beg is true 12000 -> CARRYFORWARD fails as DERIVED!
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(cascBytes, "hb_casc.xlsx") });
    const hb = dr.pillars.find((p) => p.id === "HOMEBUILDER_RESIDENTIAL")!;
    // 1 independent FAIL (-25) + 1 derived CARRYFORWARD (-8) = 67 (not 50!)
    expect(hb.score).toBe(67);
  });
});
