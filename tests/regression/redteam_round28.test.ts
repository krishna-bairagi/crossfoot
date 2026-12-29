import { describe, expect, test } from "bun:test";
import { computeBlackScholesCallFairValue, runSbcAudit } from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportSbcAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";

function makeCtx(): EvalContext {
  return {
    currentSheet: "Sheet1",
    getCellValue: () => ({ status: "OK", value: null }),
  };
}

function evalNum(formula: string): number {
  const res = evaluateFormula(formula, makeCtx());
  if (res.status !== "OK" || typeof res.value !== "number") {
    throw new Error(`Expected number for ${formula}, got ${JSON.stringify(res)}`);
  }
  return res.value;
}

function evalErr(formula: string): string {
  const res = evaluateFormula(formula, makeCtx());
  if (res.status !== "ERROR") {
    throw new Error(`Expected ERROR for ${formula}, got ${JSON.stringify(res)}`);
  }
  return res.errorCode ?? "";
}

describe("Crossfoot Round 28 Red-Team Regression Suite (RT28-01 .. RT28-12)", () => {
  test("RT28-06, RT28-09, RT28-10: TO_PURE_NUMBER strict parsing, WEEKS pre-1900 Gregorian alignment & B/COLOR pre-trunc negative guards", () => {
    // RT28-06: Negative & accounting currency, EU decimal comma, reject bare "%" / 0x / 1,2,3!
    expect(evalNum('=TO_PURE_NUMBER("-$1,250.50")')).toBe(-1250.5);
    expect(evalNum('=TO_PURE_NUMBER("($1,250.50)")')).toBe(-1250.5);
    expect(evalNum('=TO_PURE_NUMBER("(1,250.50)")')).toBe(-1250.5);
    expect(evalNum('=TO_PURE_NUMBER("€1.234,56")')).toBeCloseTo(1234.56, 10);
    expect(evalErr('=TO_PURE_NUMBER("%")')).toBe("#VALUE!");
    expect(evalErr('=TO_PURE_NUMBER("0x10")')).toBe("#VALUE!");
    expect(evalErr('=TO_PURE_NUMBER("1,2,3")')).toBe("#VALUE!");

    // RT28-09: Pre-1900-03-01 Monday-aligned WEEKS(..., 1) matches Gregorian/Calc!
    expect(evalNum("=WEEKS(DATE(1900,1,1), DATE(1900,1,2), 1)")).toBe(0);
    expect(evalNum("=WEEKS(DATE(1900,1,7), DATE(1900,1,8), 1)")).toBe(1);
    expect(evalNum("=WEEKS(DATE(2025,1,5), DATE(2025,1,6), 1)")).toBe(1);

    // RT28-10: Negative fractional values in (-1, 0) return #NUM! in B() & COLOR()!
    expect(evalErr("=B(-0.5, 0.5, 0)")).toBe("#NUM!");
    expect(evalErr("=B(10, 0.5, -0.5, 0)")).toBe("#NUM!");
    expect(evalErr("=COLOR(-0.5, 0, 0)")).toBe("#NUM!");
    expect(evalErr("=COLOR(0, 0, 0, -0.5)")).toBe("#NUM!");
  });

  test("RT28-01..RT28-05, RT28-07, RT28-08, RT28-11, RT28-12: Hardened ASC 718 SBC Engine, Mixed Scales, Grant vs Period-End Price, Cross-Tab Warnings & Domain Guards", async () => {
    // RT28-01: `$ in thousands, shares in millions` keeps dollarScale=1K & shareScale=1M (NEVER inflates dollarScale to $M!)
    const mixScaleBytes = buildCleanXlsxBytes([
      {
        name: "SBC_MixedScale",
        rows: [
          ["ASC 718 Stock-Based Compensation ($ in thousands, shares in millions)", ""],
          ["Line Item", "FY2025"],
          ["Options Granted", 1], // 1M shares
          ["Grant-Date Fair Value per Option", 10], // $10/opt
          ["Total Grant-Date Fair Value", 10_000], // $10M in $K!
        ],
      },
    ]);
    expect(runSbcAudit({ xlsxModel: await parseXlsxBytes(mixScaleBytes, "mix.xlsx") }).overallStatus).toBe("PASS");

    // RT28-02 & RT28-05: Both Grant-Date Stock Price ($20) & Period-End Stock Price ($50) coexist cleanly + decimal 150% volatility (1.5) NOT crushed by Risk-Free Rate = 4!
    const fv150 = computeBlackScholesCallFairValue(20, 20, 5, 0.04, 1.5, 0)!;
    const dualPriceBytes = buildCleanXlsxBytes([
      {
        name: "SBC_DualPrice",
        rows: [
          ["ASC 718 Stock-Based Compensation (USD)", ""],
          ["Line Item", "FY2025"],
          ["Beginning Options Outstanding", 100_000],
          ["Options Granted", 10_000],
          ["Ending Options Outstanding", 110_000],
          ["Grant-Date Stock Price", 20],
          ["Period-End Stock Price", 50],
          ["Weighted-Average Exercise Price (WAEP)", 20],
          ["Expected Term", 5],
          ["Expected Volatility", 1.5], // 150% decimal volatility!
          ["Risk-Free Rate", 4], // 4% whole number!
          ["Grant-Date Fair Value per Option", Number(fv150.toFixed(4))],
          ["Aggregate Intrinsic Value", 3_300_000], // (50 - 20) * 110,000 = $3.3M!
        ],
      },
    ]);
    const dualRep = runSbcAudit({ xlsxModel: await parseXlsxBytes(dualPriceBytes, "dual.xlsx") });
    expect(dualRep.overallStatus).toBe("PASS");
    expect(dualRep.checks.some((c) => c.kind === "SBC_BS_FAIR_VALUE_PROOF" && c.status === "PASS")).toBe(true);
    expect(dualRep.checks.some((c) => c.kind === "SBC_WAEP_INTRINSIC_VALUE" && c.status === "PASS")).toBe(true);

    // RT28-03: Multi-sheet merge surfaces contradictory Ending Options Outstanding warning!
    const conflictBytes = buildCleanXlsxBytes([
      {
        name: "SheetA_SBC",
        rows: [
          ["ASC 718 Activity", ""],
          ["Line Item", "FY2025"],
          ["Beginning Options Outstanding", 100_000],
          ["Options Granted", 20_000],
          ["Ending Options Outstanding", 120_000],
        ],
      },
      {
        name: "SheetB_SBC",
        rows: [
          ["ASC 718 Summary", ""],
          ["Line Item", "FY2025"],
          ["Ending Options Outstanding", 999_999],
        ],
      },
    ]);
    const conflictRep = runSbcAudit({ xlsxModel: await parseXlsxBytes(conflictBytes, "conflict.xlsx") });
    expect(conflictRep.warnings.some((w) => /contradictory END_OUTSTANDING/i.test(w))).toBe(true);

    // RT28-04: Multi-year horizontal P&L schedule with cumulative SBC expense does NOT falsely fail single-grant straight-line check!
    const multiYrBytes = buildCleanXlsxBytes([
      {
        name: "SBC_MultiYr",
        rows: [
          ["ASC 718 Stock-Based Compensation (USD)", ""],
          ["Line Item", "FY2023", "FY2024", "FY2025"],
          ["Total Grant-Date Fair Value", 1_000_000, 1_000_000, 1_000_000],
          ["Vesting Years", 4, 4, 4],
          ["R&D SBC", 150_000, 300_000, 450_000],
          ["G&A SBC", 100_000, 200_000, 300_000],
          ["Total SBC Expense", 250_000, 500_000, 750_000],
          ["Other Non-Operating Income", 50_000, 70_000, 90_000], // RT28-08: Must NOT leak into SBC_OTHER_DEPT!
        ],
      },
    ]);
    expect(runSbcAudit({ xlsxModel: await parseXlsxBytes(multiYrBytes, "multi.xlsx") }).overallStatus).toBe("PASS");

    // RT28-07: Domain guards reject negative forfeiture rate, negative vesting years, negative remaining years & negative exercisable!
    const badDomainBytes = buildCleanXlsxBytes([
      {
        name: "SBC_Domain",
        rows: [
          ["ASC 718 Schedule (USD)", ""],
          ["Line Item", "FY2025"],
          ["Options Exercisable", -5_000],
          ["Forfeiture Rate", -0.25],
          ["Vesting Period", -4],
          ["Weighted-Avg Remaining Recognition Period", -2.5],
        ],
      },
    ]);
    const badDomRep = runSbcAudit({ xlsxModel: await parseXlsxBytes(badDomainBytes, "domain.xlsx") });
    expect(badDomRep.overallStatus).toBe("FAIL");
    expect(badDomRep.failCount).toBe(4);

    // RT28-11: Negative Recognized SBC Expense inside Unrecognized Rollforward does NOT trigger contradictory warning against positive departmental Total SBC!
    const unrecNegBytes = buildCleanXlsxBytes([
      {
        name: "SBC_UnrecNeg",
        rows: [
          ["ASC 718 Schedule (USD)", ""],
          ["Line Item", "FY2025"],
          ["SBC Expense Allocation", ""],
          ["R&D SBC", 300_000],
          ["G&A SBC", 200_000],
          ["Total SBC Expense", 500_000],
          ["Unrecognized Compensation Rollforward", ""],
          ["Beginning Unrecognized Compensation", 2_000_000],
          ["New Grants Fair Value", 1_000_000],
          ["Recognized SBC Expense", -500_000],
          ["Ending Unrecognized Compensation", 2_500_000],
        ],
      },
    ]);
    const unrecRep = runSbcAudit({ xlsxModel: await parseXlsxBytes(unrecNegBytes, "unrec.xlsx") });
    expect(unrecRep.overallStatus).toBe("PASS");
    expect(unrecRep.warnings.length).toBe(0);

    // RT28-12: Exported SBC Schedule preserves decimal precision on per-share prices & includes Vesting Years, Forfeiture Rate, Other Dept SBC & Remaining Years!
    const expBytes = exportSbcAuditXlsx(dualRep);
    const expWb = await parseXlsxBytes(expBytes, "sbc_exp.xlsx");
    const sched = expWb.sheets.find((s) => s.name === "_Crossfoot_SBC_Schedule")!;
    const hdrs = [...sched.cells.values()].filter((c) => c.row === 3).map((c) => String(c.cachedValue));
    expect(hdrs).toContain("Vesting Years");
    expect(hdrs).toContain("Forfeiture Rate");
    expect(hdrs).toContain("Other Dept SBC");
    expect(hdrs).toContain("Remaining Years");
  });
});
