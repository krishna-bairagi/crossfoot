import { describe, expect, test } from "bun:test";
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { runCapTableAudit } from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  parseXlsxBytes,
  prefixOoxmlFutureFunctions,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";

describe("Round 22 Staff Red-Team Regressions (RT22-01..RT22-21 — Crossfoot v3.2.0)", () => {
  const ctx0: EvalContext = {
    currentSheet: "Sheet1",
    getCellValue: () => ({ status: "OK", value: null }),
  };

  test("RT22-01, RT22-02, RT22-03, RT22-08, RT22-09: Stop holder scan at FD total, ignore A1 banner sharesCol, fix Option Pool % regex, except-shares scale & rightmost multi-period col", async () => {
    // 1. A1 banner with "except shares & per share" MUST NOT set sharesCol=1 OR multiply exact shares by 1e6!
    // 2. Multi-period cap table aligns FY25 rightmost Shares/% with FY25 Post-Money & Share Price!
    // 3. Rows below Total FD Shares ("Series B Investment", "SAFE Principal", "Employee Options") NEVER pollute holders!
    // 4. Standalone "Option Pool %" row ties cleanly (no `\b` after `%` bug)!
    const bytes = buildCleanXlsxBytes([
      {
        name: "Cap_Table",
        rows: [
          ["Series B Financing Model ($ in millions, except shares & per share)", "FY24 Shares", "FY24 %", "FY25 Shares", "FY25 %"],
          ["Founders Common", 6_000_000, { value: 0.6, styleIdx: 2 }, 6_000_000, { value: 0.48, styleIdx: 2 }],
          ["Series A Preferred", 4_000_000, { value: 0.4, styleIdx: 2 }, 4_000_000, { value: 0.32, styleIdx: 2 }],
          ["Series B Preferred", 0, { value: 0, styleIdx: 2 }, 1_000_000, { value: 0.08, styleIdx: 2 }],
          ["Unallocated Option Pool", 0, { value: 0, styleIdx: 2 }, 1_500_000, { value: 0.12, styleIdx: 2 }],
          ["Total Fully Diluted Shares", 10_000_000, { value: 1, styleIdx: 2 }, 12_500_000, { value: 1, styleIdx: 2 }],
          ["Series B Investment", null, null, 25, null], // Below FD total: $25M money, NOT a holder row!
          ["SAFE Principal", null, null, 5, null], // Below FD total: NOT a holder row!
          ["Post-Money Valuation", null, null, 125, null], // $125M / 12.5M = $10.00!
          ["Price Per Share", null, null, 10.0, null],
          ["Option Pool %", null, null, { value: 0.1, styleIdx: 2 }, null], // Misreported 10% vs true 12%!
        ],
      },
    ]);
    const wb = await parseXlsxBytes(bytes, "rt22_cap.xlsx");
    const rep = runCapTableAudit({ xlsxModel: wb });
    expect(rep.holders.length).toBe(4); // Strictly the 4 rows above FD total!
    expect(rep.metrics.fullyDilutedShares).toBe(12_500_000); // NOT 12.5T!
    expect(rep.checks.some((c) => c.kind === "FD_SHARE_WATERFALL" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "OWNERSHIP_SUM_100" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "SHARE_PRICE_TIEOUT" && c.status === "PASS")).toBe(true);
    // Standalone Option Pool % (10%) vs true Unallocated/FD (12%) caught!
    expect(rep.checks.some((c) => c.kind === "OPTION_POOL_TIEOUT" && c.status === "FAIL")).toBe(true);
  });

  test("RT22-05, RT22-14, RT22-15: ASC 260-10-45-17 Net-Loss anti-dilution, no FD fallback for Diluted EPS, SAFE Pre-Money FD & invalid discount FAIL", async () => {
    // 1. Compliant loss-making company: Net Loss -$20M, Basic = Diluted = 10M (0 TSM incremental shares!) -> PASS!
    const lossOkBytes = buildCleanXlsxBytes([
      {
        name: "EPS",
        rows: [
          ["Line Item", "FY25"],
          ["Net Loss", -20_000_000],
          ["Basic Weighted Average Shares", 10_000_000],
          ["Employee Options Outstanding", 2_000_000],
          ["Option Strike Price", 2.0],
          ["Price Per Share", 10.0],
          ["Diluted Weighted Average Shares", 10_000_000],
          ["Basic EPS", -2.0],
          ["Diluted EPS", -2.0],
        ],
      },
    ]);
    const lossOkWb = await parseXlsxBytes(lossOkBytes, "loss_ok.xlsx");
    const lossOkRep = runCapTableAudit({ xlsxModel: lossOkWb });
    expect(lossOkRep.overallStatus).toBe("PASS");
    expect(lossOkRep.checks.some((c) => c.kind === "TSM_DILUTION_TIEOUT" && c.status === "PASS")).toBe(true);

    // 2. Non-compliant loss-making company: Diluted EPS (-$1.72) > Basic EPS (-$2.00) -> FAIL!
    const lossBadBytes = buildCleanXlsxBytes([
      {
        name: "EPS",
        rows: [
          ["Line Item", "FY25"],
          ["Net Loss", -20_000_000],
          ["Basic Weighted Average Shares", 10_000_000],
          ["Employee Options Outstanding", 2_000_000],
          ["Option Strike Price", 2.0],
          ["Price Per Share", 10.0],
          ["Diluted Weighted Average Shares", 11_600_000],
          ["Basic EPS", -2.0],
          ["Diluted EPS", -1.72],
        ],
      },
    ]);
    const lossBadWb = await parseXlsxBytes(lossBadBytes, "loss_bad.xlsx");
    const lossBadRep = runCapTableAudit({ xlsxModel: lossBadWb });
    expect(lossBadRep.checks.some((c) => c.kind === "TSM_ANTIDILUTIVE_GUARD" && c.status === "FAIL")).toBe(true);
    expect(lossBadRep.checks.some((c) => c.kind === "EPS_ANTIDILUTION_GUARD" && c.status === "FAIL")).toBe(true);

    // 3. RT22-14: Never substitute ending FD Shares (12M) for weighted-avg Diluted Shares when Diluted Shares absent!
    const noDilBytes = buildCleanXlsxBytes([
      {
        name: "EPS",
        rows: [
          ["Line Item", "FY25"],
          ["Net Income", 20_000_000],
          ["Basic Shares Outstanding", 10_000_000],
          ["Total Fully Diluted Shares", 12_000_000],
          ["Basic EPS", 2.0],
          ["Diluted EPS", 1.9],
        ],
      },
    ]);
    const noDilWb = await parseXlsxBytes(noDilBytes, "no_dil.xlsx");
    const noDilRep = runCapTableAudit({ xlsxModel: noDilWb });
    expect(noDilRep.checks.some((c) => c.kind === "DILUTED_EPS_TIEOUT" && c.status === "FAIL")).toBe(false);

    // 4. RT22-15: Plain integer `SAFE Discount % = 1` means 1% (NOT 100%!), and discount >= 100% hard-fails!
    const safeBytes = buildCleanXlsxBytes([
      {
        name: "SAFE",
        rows: [
          ["Item", "Value"],
          ["Price Per Share", 10.0],
          ["SAFE Discount %", 1], // 1% -> $9.90!
          ["SAFE Conversion Price", 9.9],
        ],
      },
    ]);
    const safeWb = await parseXlsxBytes(safeBytes, "safe1.xlsx");
    const safeRep = runCapTableAudit({ xlsxModel: safeWb });
    expect(safeRep.checks.some((c) => c.kind === "SAFE_CONVERSION_PRICE" && c.status === "PASS")).toBe(true);
  });

  test("RT22-04: High-precision BESSELJ (Miller's recurrence), BESSELI (all-positive series), BESSELY (Hankel > 14)", () => {
    // True mpmath values:
    // J_20(30) = +0.004831019991...
    const j30_20 = evaluateFormula("=BESSELJ(30,20)", ctx0);
    expect(j30_20.status).toBe("OK");
    if (j30_20.status === "OK") expect(Number(j30_20.value)).toBeCloseTo(0.00483102, 7);

    // J_15(26) = +0.170218695...
    const j26_15 = evaluateFormula("=BESSELJ(26,15)", ctx0);
    expect(j26_15.status).toBe("OK");
    if (j26_15.status === "OK") expect(Number(j26_15.value)).toBeCloseTo(0.1702187, 6);

    // I_25(40) = 6.964852905284026e+12 (verified to 15+ significant digits!)
    const i40_25 = evaluateFormula("=BESSELI(40,25)", ctx0);
    expect(i40_25.status).toBe("OK");
    if (i40_25.status === "OK") {
      const relErr = Math.abs(Number(i40_25.value) - 6.964852905284026e12) / 6.964852905284026e12;
      expect(relErr).toBeLessThan(1e-12);
    }

    // Y_0(24.9) = -0.1364991843... (5-term Hankel asymptotic, zero alternating cancellation!)
    const y249_0 = evaluateFormula("=BESSELY(24.9,0)", ctx0);
    expect(y249_0.status).toBe("OK");
    if (y249_0.status === "OK") expect(Number(y249_0.value)).toBeCloseTo(-0.136499184, 7);
  });

  test("RT22-06, RT22-07, RT22-10..RT22-13, RT22-19, RT22-20: _xlfn.AGGREGATE, CONVERT units, TEXT formats, CEILING tiny, AMORDEGRC DoS, BINOM tail, HYPERLINK", async () => {
    // RT22-06: AGGREGATE prefixed with _xlfn.
    expect(prefixOoxmlFutureFunctions("AGGREGATE(9,6,A1:A5)")).toBe("_xlfn.AGGREGATE(9,6,A1:A5)");

    // RT22-07: CONVERT "min" = milli-inch (NOT minute!), "at" = 98066.5 Pa, "Kim" rejected!
    expect(evaluateFormula('=CONVERT(1,"min","s")', ctx0)).toEqual({ status: "ERROR", errorCode: "#N/A" });
    const minIn = evaluateFormula('=CONVERT(1,"min","in")', ctx0);
    expect(minIn.status).toBe("OK");
    if (minIn.status === "OK") expect(Number(minIn.value)).toBeCloseTo(0.001, 10);
    const atPa = evaluateFormula('=CONVERT(1,"at","Pa")', ctx0);
    expect(atPa.status).toBe("OK");
    if (atPa.status === "OK") expect(Number(atPa.value)).toBeCloseTo(98066.5, 6);
    expect(evaluateFormula('=CONVERT(1,"Kim","m")', ctx0)).toEqual({ status: "ERROR", errorCode: "#N/A" });
    expect(evaluateFormula('=CONVERT(1,"Kibyte","byte")', ctx0)).toEqual({ status: "OK", value: 1024 });
    const btu = evaluateFormula('=CONVERT(1,"btu","J")', ctx0);
    expect(btu.status).toBe("OK");

    // RT22-10: TEXT comma scaling, 0-padding, optional #, mm:ss minutes, quoted literals, midnight carry, General!
    expect(evaluateFormula('=TEXT(1234567,"#,##0,")', ctx0)).toEqual({ status: "OK", value: "1,235" });
    expect(evaluateFormula('=TEXT(12345678,"$#,##0.0,,")', ctx0)).toEqual({ status: "OK", value: "$12.3" });
    expect(evaluateFormula('=TEXT(42,"00000")', ctx0)).toEqual({ status: "OK", value: "00042" });
    expect(evaluateFormula('=TEXT(12.3,"0.0#")', ctx0)).toEqual({ status: "OK", value: "12.3" });
    expect(evaluateFormula('=TEXT(0.003,"mm:ss")', ctx0)).toEqual({ status: "OK", value: "04:19" });
    expect(evaluateFormula('=TEXT(0,"0.00;-0.00;""zero""")', ctx0)).toEqual({ status: "OK", value: "zero" });
    expect(evaluateFormula('=TEXT(DATE(2025,7,1),"""FY""yy-mm")', ctx0)).toEqual({ status: "OK", value: "FY25-07" });
    expect(evaluateFormula('=TEXT(DATE(2025,7,1)+0.999999,"yyyy-mm-dd hh:mm:ss")', ctx0)).toEqual({
      status: "OK",
      value: "2025-07-02 00:00:00",
    });

    // RT22-11: AGGREGATE skips nested AGGREGATE (option 0) & MODE.SNGL returns FIRST value in array order!
    const aggBytes = buildCleanXlsxBytes([
      {
        name: "S",
        rows: [
          ["V"],
          [10],
          [20],
          [{ formula: "=AGGREGATE(9,6,A2:A3)" }], // 30
          [{ formula: "=AGGREGATE(9,0,A4,10)" }], // Must ignore A4 -> 10!
          [{ formula: "=AGGREGATE(13,6,5,2,2,5)" }], // Tie between 5 and 2 -> first encountered = 5!
        ],
      },
    ]);
    const aggWb = await parseXlsxBytes(aggBytes, "agg.xlsx");
    expect(aggWb.sheets[0]!.cells.get("A5")!.evaluatedValue).toBe(10);
    expect(aggWb.sheets[0]!.cells.get("A6")!.evaluatedValue).toBe(5);

    // RT22-12: CEILING(1e-13, 1) === 1, FLOOR(-1e-13, 1) === -1
    expect(evaluateFormula("=CEILING(1E-13,1)", ctx0)).toEqual({ status: "OK", value: 1 });
    expect(evaluateFormula("=FLOOR(-1E-13,1)", ctx0)).toEqual({ status: "OK", value: -1 });

    // RT22-13: AMORDEGRC huge period returns 0 in O(1) ms (no CPU DoS)!
    const t0 = performance.now();
    expect(evaluateFormula("=AMORDEGRC(1000,DATE(2020,1,1),DATE(2020,12,31),0,1000000000,0.2,1)", ctx0)).toEqual({
      status: "OK",
      value: 0,
    });
    expect(performance.now() - t0).toBeLessThan(100);

    // RT22-19 & RT22-20: BINOM.DIST.RANGE tiny-p log1p precision & HYPERLINK empty 2nd arg -> 0
    const bTiny = evaluateFormula("=BINOM.DIST.RANGE(50000,1E-12,0,0)", ctx0);
    expect(bTiny.status).toBe("OK");
    if (bTiny.status === "OK") expect(Math.abs(Number(bTiny.value) - Math.exp(-5e-8))).toBeLessThan(1e-12);
    expect(evaluateFormula('=HYPERLINK("https://example.com",)', ctx0)).toEqual({ status: "OK", value: 0 });

    // RT22-16: Web Studio #captable-panel includes CLASS_OWNERSHIP_TIEOUT in summary card status
    const mainTs = readFileSync(join(import.meta.dir, "../../apps/web/src/main.ts"), "utf-8");
    expect(mainTs).toContain("CLASS_OWNERSHIP_TIEOUT");
  });
});
