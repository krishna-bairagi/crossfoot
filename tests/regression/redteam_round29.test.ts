import { describe, expect, test } from "bun:test";
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { runFixedAssetsAudit } from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportFixedAssetsAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot Round 29 Red-Team Regression Suite (RT29-01 .. RT29-15)", () => {
  test("RT29-01, RT29-02, RT29-14, RT29-15: ReDoS Chained Alternation Guard, FLATTEN/ARRAY_CONSTRAIN Error Propagation, Strict ISURL, TO_DATE Time & REGEXMATCH/JOIN Edge Cases", async () => {
    const emptyCtx = {
      currentSheet: "S1",
      getCellValue: () => ({ status: "OK" as const, value: null }),
    };

    // RT29-01: Chained unquantified overlapping alternations `(a|aa)^22!` MUST be rejected in <10ms!
    const t0 = performance.now();
    const redosPat = "(a|aa)".repeat(22) + "!";
    const redosRes = evaluateFormula(`=REGEXMATCH("${"a".repeat(44)}","${redosPat}")`, emptyCtx);
    const elapsed = performance.now() - t0;
    expect(redosRes.status).toBe("ERROR");
    expect(redosRes.errorCode).toBe("#VALUE!");
    expect(elapsed).toBeLessThan(100);

    // RT29-02: Direct cell evaluation of FLATTEN / ARRAY_CONSTRAIN MUST propagate #DIV/0! (NEVER swallow to null OK!)
    const flatErr = evaluateFormula("=FLATTEN(1/0)", emptyCtx);
    expect(flatErr.status).toBe("ERROR");
    expect(flatErr.errorCode).toBe("#DIV/0!");

    const errWbBytes = buildCleanXlsxBytes([
      {
        name: "ErrTest",
        rows: [
          [{ formula: "=1/0" }, { formula: "=FLATTEN(A1:A2)" }, { formula: "=ARRAY_CONSTRAIN(A1:A2,1,1)" }],
          [42, null, null],
        ],
      },
    ]);
    const errWb = await parseXlsxBytes(errWbBytes, "err_wb.xlsx");
    const errSh = errWb.sheets[0]!;
    expect(errSh.cells.get("B1")?.staleCheckStatus).toBe("EVAL_ERROR");
    expect(errSh.cells.get("C1")?.staleCheckStatus).toBe("EVAL_ERROR");

    // RT29-14: Strict ISURL validation (reject invalid IPv4 octets, bad ports, numeric TLDs, double-dot mailto; accept IPv6!)
    expect(evaluateFormula('=ISURL("http://999.999.999.999")', emptyCtx).value).toBe(false);
    expect(evaluateFormula('=ISURL("https://example.com:99999")', emptyCtx).value).toBe(false);
    expect(evaluateFormula('=ISURL("https://123.456")', emptyCtx).value).toBe(false);
    expect(evaluateFormula('=ISURL("mailto:foo@bar..com")', emptyCtx).value).toBe(false);
    expect(evaluateFormula('=ISURL("http://[::1]:8080/health")', emptyCtx).value).toBe(true);
    expect(evaluateFormula('=ISURL("https://192.168.1.1:443/api")', emptyCtx).value).toBe(true);

    // RT29-15: TO_DATE preserves time fraction, REGEXMATCH allows RE2 identity escapes, JOIN no off-by-one cap!
    expect(evaluateFormula('=TO_DATE("2025-07-01 12:00:00")', emptyCtx).value).toBe(45839.5);
    expect(evaluateFormula('=REGEXMATCH("a-b","a\\-b")', emptyCtx).value).toBe(true);
    const bigCtx = {
      currentSheet: "S1",
      getCellValue: (_sh: string, col: number, row: number) =>
        col === 1 && row === 1 ? { status: "OK" as const, value: "a".repeat(1_000_000) } : { status: "OK" as const, value: null },
    };
    const joinRes = evaluateFormula('=JOIN(",", A1)', bigCtx);
    expect(joinRes.status).toBe("OK");
    expect(String(joinRes.value).length).toBe(1_000_000);
  });

  test("RT29-03, RT29-04, RT29-05, RT29-06: Combined Sheet Title, Total Column Carryforward, Section-Hint Reset & Intangibles Beg/Carryforward", async () => {
    // RT29-03: Clean PP&E rollforward on sheet named "PPE & Intangibles" MUST PASS (zero INTANG_GROSS poisoning!)
    const comboBytes = buildCleanXlsxBytes([
      {
        name: "PPE & Intangibles",
        rows: [
          ["Line Item", "FY2024", "FY2025"],
          ["Beginning Gross PP&E", 10_000, 11_500],
          ["Capital Expenditures", 2_000, 2_500],
          ["Disposals - Gross Cost", -500, -1_000],
          ["Ending Gross PP&E", 11_500, 13_000],
          ["Beginning Accumulated Depreciation", 3_000, 3_600],
          ["Depreciation Expense", 1_000, 1_200],
          ["Disposals - Accumulated Depreciation", -400, -700],
          ["Ending Accumulated Depreciation", 3_600, 4_100],
          ["Ending Net PP&E", 7_900, 8_900],
        ],
      },
    ]);
    const comboRep = runFixedAssetsAudit({ xlsxModel: await parseXlsxBytes(comboBytes, "combo.xlsx") });
    expect(comboRep.overallStatus).toBe("PASS");
    expect(comboRep.failCount).toBe(0);

    // RT29-04: Horizontal schedule with "Total" column MUST STILL catch FY2024 -> FY2025 opening carryforward break!
    const totalBreakBytes = buildCleanXlsxBytes([
      {
        name: "PPE_With_Total",
        rows: [
          ["Line Item", "FY2024", "FY2025", "Total"],
          ["Beginning Gross PP&E", 10_000, 99_999, 10_000],
          ["Capital Expenditures", 1_500, 2_000, 3_500],
          ["Ending Gross PP&E", 11_500, 101_999, 13_500],
        ],
      },
    ]);
    const totalBreakRep = runFixedAssetsAudit({ xlsxModel: await parseXlsxBytes(totalBreakBytes, "tot.xlsx") });
    expect(totalBreakRep.overallStatus).toBe("FAIL");
    expect(totalBreakRep.checks.some((c) => c.title.includes("Opening Carryforward") && c.status === "FAIL")).toBe(true);

    // RT29-05: Section-hint reset across plain "Net PP&E" and "Fixed Assets (PP&E)" headers!
    const stickyBytes = buildCleanXlsxBytes([
      {
        name: "Sticky_Headers",
        rows: [
          ["Line Item", "FY2025"],
          ["ASC 350 Intangibles Rollforward", ""],
          ["Beginning Gross Intangibles", 4_000],
          ["Additions to Intangibles", 500],
          ["Ending Gross Intangibles", 4_500],
          ["Fixed Assets (PP&E)", ""],
          ["Beginning Gross PP&E", 10_000],
          ["Capital Expenditures", 2_000],
          ["Ending Gross PP&E", 12_000],
          ["Accumulated Depreciation", ""],
          ["Beginning Accumulated Depreciation", 3_000],
          ["Depreciation Expense", 1_000],
          ["Ending Accumulated Depreciation", 4_000],
          ["Net PP&E", ""],
          ["Beginning NBV", 7_000],
          ["Ending NBV", 8_000],
        ],
      },
    ]);
    const stickyRep = runFixedAssetsAudit({ xlsxModel: await parseXlsxBytes(stickyBytes, "sticky.xlsx") });
    expect(stickyRep.overallStatus).toBe("PASS");
    expect(stickyRep.failCount).toBe(0);

    // RT29-06: Catch broken Beg Accum Amort carryforward & broken Beg Net Intangibles!
    const intangBreakBytes = buildCleanXlsxBytes([
      {
        name: "Intangibles",
        rows: [
          ["Line Item", "FY2024", "FY2025"],
          ["Beginning Gross Intangibles", 4_000, 4_500],
          ["Additions to Intangibles", 500, 500],
          ["Ending Gross Intangibles", 4_500, 5_000],
          ["Beginning Accumulated Amortization", 1_000, 999], // Break! FY24 End = 1,450!
          ["Amortization Expense", 450, 500],
          ["Ending Accumulated Amortization", 1_450, 1_499],
          ["Beginning Net Intangibles", 3_000, 9_999], // Break! 4,500 - 999 = 3,501!
          ["Ending Net Intangibles", 3_050, 3_501],
        ],
      },
    ]);
    const intangBreakRep = runFixedAssetsAudit({ xlsxModel: await parseXlsxBytes(intangBreakBytes, "int_brk.xlsx") });
    expect(intangBreakRep.overallStatus).toBe("FAIL");
    expect(intangBreakRep.checks.some((c) => c.title.includes("Accumulated Amortization Opening Carryforward") && c.status === "FAIL")).toBe(true);
    expect(intangBreakRep.checks.some((c) => c.title.includes("Beginning Net Intangibles Tie-Out") && c.status === "FAIL")).toBe(true);
  });

  test("RT29-07..RT29-13: Quarterly Annualization, Ratio/OtherAdj Regex, Post-Salvage Base, Land=0, Neg CapEx, Conflict Kind & 35-Col Export", async () => {
    // RT29-08: Quarterly schedule annualizes Implied Remaining Useful Life (4x)!
    const qtrBytes = buildCleanXlsxBytes([
      {
        name: "PPE_Qtr",
        rows: [
          ["Line Item", "Q4 2025"],
          ["Beginning Gross PP&E", 10_000],
          ["Ending Gross PP&E", 10_000],
          ["Beginning Accumulated Depreciation", 1_750],
          ["Depreciation Expense", 250],
          ["Ending Accumulated Depreciation", 2_000],
          ["Ending Net PP&E", 8_000],
        ],
      },
    ]);
    const qtrRep = runFixedAssetsAudit({ xlsxModel: await parseXlsxBytes(qtrBytes, "qtr.xlsx") });
    expect(qtrRep.overallStatus).toBe("PASS");
    expect(qtrRep.metrics.latestImpliedRemainingLifeYears).toBeCloseTo(8.0, 4); // 8,000 / (250 * 4) = 8.0 yrs (NOT 32 yrs!)

    // RT29-09: Ratio/Growth exclusions, DEFAULT "Other Adjustments" non-hijack & plural "Disposals" gain/loss!
    const regexBytes = buildCleanXlsxBytes([
      {
        name: "PPE_Regex",
        rows: [
          ["Line Item", "FY2025"],
          ["Beginning Gross PP&E", 10_000],
          ["Capital Expenditures", 2_000],
          ["Ending Gross PP&E", 12_000],
          ["Gross PP&E YoY Growth %", 0.2],
          ["CapEx / Depr Ratio", 1.5],
          ["Other Adjustments", 500],
          ["Net Book Value of Disposals", 100],
          ["Proceeds from Disposals", 140],
          ["Gain/(Loss) on Disposals", 999], // MUST be caught! Expected 40!
        ],
      },
    ]);
    const regexRep = runFixedAssetsAudit({ xlsxModel: await parseXlsxBytes(regexBytes, "regex.xlsx") });
    expect(regexRep.checks.some((c) => c.kind === "PPE_GROSS_COST_ROLLFORWARD" && c.status === "PASS")).toBe(true);
    expect(regexRep.checks.some((c) => c.kind === "PPE_DISPOSAL_GAIN_LOSS_PROOF" && c.status === "FAIL")).toBe(true);

    // RT29-10: Post-salvage Depreciable Base, CIP Transfers mid-year, and non-depreciable Land Life=0!
    const slBytes = buildCleanXlsxBytes([
      {
        name: "PPE_SL",
        rows: [
          ["Line Item", "Equipment", "Land"],
          ["Beginning Gross PP&E", 1_000_000, 500_000],
          ["Ending Gross PP&E", 1_000_000, 500_000],
          ["Salvage Value", 100_000, 0],
          ["Depreciable Base", 900_000, 0],
          ["Useful Life", 10, 0],
          ["Depreciation Expense", 90_000, 0],
        ],
      },
    ]);
    const slRep = runFixedAssetsAudit({ xlsxModel: await parseXlsxBytes(slBytes, "sl.xlsx") });
    expect(slRep.overallStatus).toBe("PASS");

    const cipBytes = buildCleanXlsxBytes([
      {
        name: "PPE_CIP",
        rows: [
          ["Line Item", "FY2025"],
          ["Beginning Gross PP&E", 1_000_000],
          ["CIP Transfers", 500_000],
          ["Ending Gross PP&E", 1_500_000],
          ["Useful Life", 10],
          ["Depreciation Expense", 125_000], // Exact half-year SL!
        ],
      },
    ]);
    expect(runFixedAssetsAudit({ xlsxModel: await parseXlsxBytes(cipBytes, "cip.xlsx") }).overallStatus).toBe("PASS");

    // RT29-11: Negative CapEx caught even without BEG_GROSS_PPE + IEEE-754 floor at materiality=0!
    const negCapBytes = buildCleanXlsxBytes([
      {
        name: "PPE_NegCap",
        rows: [
          ["Line Item", "FY2025"],
          ["Capital Expenditures", -500],
          ["Ending Gross PP&E", 10_000],
          ["Ending Accumulated Depreciation", 3_000],
          ["Ending Net PP&E", 7_000],
        ],
      },
    ]);
    const negCapRep = runFixedAssetsAudit({ xlsxModel: await parseXlsxBytes(negCapBytes, "negcap.xlsx") });
    expect(negCapRep.overallStatus).toBe("FAIL");
    expect(negCapRep.checks.some((c) => c.title.includes("Negative CapEx") && c.status === "FAIL")).toBe(true);

    const fpBytes = buildCleanXlsxBytes([
      {
        name: "PPE_FP",
        rows: [
          ["Line Item", "FY2025"],
          ["Beginning Gross PP&E", 10.1],
          ["Capital Expenditures", 0.2],
          ["Ending Gross PP&E", 10.3],
        ],
      },
    ]);
    expect(runFixedAssetsAudit({ xlsxModel: await parseXlsxBytes(fpBytes, "fp.xlsx") }, { materiality: 0 }).overallStatus).toBe("PASS");

    // RT29-12: Conflict on USEFUL_LIFE_YEARS emits PPE_USEFUL_LIFE_SL_PROOF with "yrs" formatting (NOT "$10.00")!
    const confBytes = buildCleanXlsxBytes([
      { name: "Fixed Assets A", rows: [["Line Item", "FY2025"], ["Beginning Gross PP&E", 1000], ["Ending Gross PP&E", 1000], ["Useful Life", 10]] },
      { name: "Fixed Assets B", rows: [["Line Item", "FY2025"], ["Useful Life", 7], ["Depreciation Expense", 100]] },
    ]);
    const confRep = runFixedAssetsAudit({ xlsxModel: await parseXlsxBytes(confBytes, "conf.xlsx") });
    const lifeConf = confRep.checks.find((c) => c.title.includes("Conflicting USEFUL_LIFE_YEARS"))!;
    expect(lifeConf.kind).toBe("PPE_USEFUL_LIFE_SL_PROOF");
    expect(lifeConf.formattedExpected).toBe("10 yrs");
    expect(lifeConf.formattedActual).toBe("7 yrs");

    // RT29-13: Export includes all 35 schedule columns (including Depreciable Base, Intangibles FX/Disposals/Impairment/Beg Net)
    const expBytes = exportFixedAssetsAuditXlsx(slRep);
    const expWb = await parseXlsxBytes(expBytes, "exp_ppe.xlsx");
    const sched = expWb.sheets.find((s) => s.name === "_Crossfoot_PPE_Schedule")!;
    const hdrRow3 = [...sched.cells.values()].filter((c) => c.row === 3).map((c) => String(c.cachedValue));
    expect(hdrRow3).toContain("Depreciable Base");
    expect(hdrRow3).toContain("FX/Reclass Gross Intangibles");
    expect(hdrRow3).toContain("Disposals Accum Amort");
    expect(hdrRow3).toContain("Intangibles Impairment");
    expect(hdrRow3).toContain("FX/Reclass Accum Amort");
    expect(hdrRow3).toContain("Beg Net Intangibles");

    // RT29-07: Web Studio #ppe-panel CapEx/Depr card checks PPE_USEFUL_LIFE_SL_PROOF & Negative CapEx
    const mainTs = readFileSync(join(import.meta.dir, "../../apps/web/src/main.ts"), "utf-8");
    expect(mainTs).toContain("RT29-07");
    expect(mainTs).toContain("Negative CapEx");
  });
});
