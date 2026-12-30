import { describe, expect, test } from "bun:test";
import { readFileSync } from "node:fs";
import { join } from "node:path";
import {
  buildExtractiveAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runExtractiveAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportExtractiveAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot Round 52 Red-Team Regression Suite (RT52-01 .. RT52-20)", () => {
  test("RT52-01, RT52-02, RT52-08: Beginning/End of Year, canonical SMOG 'Standardized measure of discounted future net cash flows', and ExxonMobil/Chevron 10-K labels", async () => {
    const xomBytes = buildCleanXlsxBytes([
      {
        name: "ExxonMobil_10K_ASC932",
        rows: [
          ["ASC 932 Oil & Gas Disclosures (MMBoe)", "FY 2024", "FY 2025"],
          ["Proved developed and undeveloped reserves", "", ""],
          ["Proved Reserves at Beginning of Year", 1000, 1080],
          ["Revisions of prior estimates", 20, 30],
          ["Discoveries and extensions", 140, 160],
          ["Acquisitions of proved reserves", 40, 20],
          ["Dispositions of proved reserves", 20, 15],
          ["Production", 100, 110],
          ["Proved Reserves at End of Year", 1080, 1165],
          ["Standardized Measure ($ in millions)", "", ""],
          ["Future cash inflows", 60000, 66000],
          ["Future production and development costs", 28000, 30500],
          ["Future pre-tax net cash flows", 32000, 35500],
          ["Future income taxes", 6000, 6500],
          ["Future after-tax net cash flows", 26000, 29000],
          ["10% annual discount for estimated timing of cash flows", 10000, 11000],
          ["Standardized measure of discounted future net cash flows", 16000, 18000],
          ["Beginning standardized measure of discounted future net cash flows", 14500, 16000],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(xomBytes, "xom_10k.xlsx");
    const rep = runExtractiveAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.metrics.hasReserveRollforward).toBe(true);
    expect(rep.metrics.hasSmogPv10).toBe(true);
    expect(rep.metrics.latestEndProvedReserves).toBe(1165);
    // RT52-04: Section subheader "Standardized Measure ($ in millions)" scales SMOG to $18.00B!
    expect(rep.metrics.latestSmogAfterTax).toBe(18_000_000_000);
    expect(rep.checks.some((c) => c.accountKey === "EXT_PROVED_CARRYFORWARD" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "EXT_SMOG_CARRYFORWARD" && c.status === "PASS")).toBe(true);
  });

  test("RT52-03, RT52-09: Positive Ceiling Test Impairment proof + mandatory impairment watch, PV-10 bounds & signed ceiling tax benefit", async () => {
    const impBytes = buildCleanXlsxBytes([
      {
        name: "FullCost_Impairment",
        rows: [
          ["ASC 932 Full-Cost Ceiling Test ($M)", "FY 2025"],
          ["Standardized Measure", 3500],
          ["Pre-Tax PV-10", 999999], // RT52-09: absurd PV-10 vs SMOG & Future Taxes must FAIL!
          ["Future Income Taxes", 1000],
          ["Unevaluated Properties", 500],
          ["Ceiling Test Tax Benefit", 500], // +500 benefit => 3500 + 500 + 500 = 4500!
          ["Full-Cost Ceiling Limit", 4500],
          ["Net Capitalized Oil & Gas Properties", 5000],
          ["Ceiling Test Impairment", 500], // Positive presentation = $500M impairment (must PASS proof AND trigger AMBER impairment watch!)
        ],
      },
    ]);
    const wb = await parseXlsxBytes(impBytes, "imp.xlsx");
    const rep = runExtractiveAudit({ xlsxModel: wb });
    expect(rep.checks.find((c) => c.accountKey === "EXT_CEILING_LIMIT_PROOF")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.accountKey === "EXT_CEILING_IMPAIRMENT_PROOF")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.accountKey === "EXT_CEILING_COMPRESSION_WATCH")?.status).toBe("WARNING");
    expect(rep.checks.find((c) => c.accountKey === "EXT_CEILING_COMPRESSION_WATCH")?.title).toContain("Impairment Triggered");
    expect(rep.checks.find((c) => c.accountKey === "EXT_PV10_BOUNDS_PROOF")?.status).toBe("FAIL");
    // RT52-19: Ceiling cushion appears in Markdown memo!
    const memo = buildExtractiveAuditMemoMarkdown(rep);
    expect(memo).toContain("Full-Cost Ceiling Cushion/(Impairment)");
  });

  test("RT52-04, RT52-05, RT52-14, RT52-17: Natural Gas Bcfe + $/Mcfe DD&A conversion, 'in millions of BOE, $ in thousands' scale isolation, ZAR gold 000s oz & materiality=0", async () => {
    const gasBytes = buildCleanXlsxBytes([
      {
        name: "Gas_Bcfe",
        rows: [
          ["ASC 932 Natural Gas Reserves (Bcfe, $M)", "FY 2025"],
          ["Beginning Proved Reserves", 5000],
          ["Extensions and Discoveries", 800],
          ["Production", 500],
          ["Ending Proved Reserves", 5300],
          ["Depletable Cost Pool", 11600], // $11.6B / (5800 Bcfe * 1e6 Mcfe/Bcfe) = $2.00/Mcfe!
          ["DD&A Rate ($/Mcfe)", 2.0],
          ["DD&A Expense", 1000], // 500 Bcfe * 1e6 * $2.00/Mcfe = $1.0B = 1000 $M!
        ],
      },
    ]);
    const gasRep = runExtractiveAudit({ xlsxModel: await parseXlsxBytes(gasBytes, "gas.xlsx") });
    expect(gasRep.volumeUnit).toBe("Bcfe");
    expect(gasRep.overallStatus).toBe("PASS");
    expect(gasRep.checks.find((c) => c.accountKey === "EXT_DDA_RATE_PROOF")?.status).toBe("PASS");
    expect(gasRep.checks.find((c) => c.accountKey === "EXT_DDA_EXPENSE_PROOF")?.status).toBe("PASS");

    // RT52-05: 10x error on $/cf small rate ($0.02 vs true $0.002/cf) MUST FAIL!
    const badRateBytes = buildCleanXlsxBytes([
      {
        name: "Gas_BadRate",
        rows: [
          ["ASC 932 Natural Gas Reserves (Bcfe, $M)", "FY 2025"],
          ["Production", 500],
          ["Ending Proved Reserves", 5000],
          ["Depletable Cost Pool", 11000], // $11B / (5500e9 cf) = $0.002/cf
          ["DD&A Rate ($/cf)", 0.02], // 10x wrong!
        ],
      },
    ]);
    const badRateRep = runExtractiveAudit({ xlsxModel: await parseXlsxBytes(badRateBytes, "bad_rate.xlsx") });
    expect(badRateRep.checks.find((c) => c.accountKey === "EXT_DDA_RATE_PROOF")?.status).toBe("FAIL");

    // RT52-04: "in millions of BOE, $ in thousands" must NOT scale money by 1e6!
    const boeKBytes = buildCleanXlsxBytes([
      {
        name: "Boe_DollarsK",
        rows: [
          ["ASC 932 Proved Reserves (in millions of BOE), $ in thousands", "FY 2025"],
          ["Future Cash Inflows", 1000000],
          ["Future Production Costs", 300000],
          ["Future Pre-Tax Net Cash Flows", 700000],
          ["Future Income Taxes", 100000],
          ["Future After-Tax Net Cash Flows", 600000],
          ["10% Annual Discount", 100000],
          ["Standardized Measure", 500000], // $500M, NOT $500B!
        ],
      },
    ]);
    const boeKRep = runExtractiveAudit({ xlsxModel: await parseXlsxBytes(boeKBytes, "boe_k.xlsx") });
    expect(boeKRep.volumeUnit).toBe("MMBoe");
    expect(boeKRep.metrics.latestSmogAfterTax).toBe(500_000_000);

    // RT52-17 & RT52-14: ZAR Gold (000s oz / Moz) & materiality=0 catches 0.009 Moz (~$24M) break!
    const zarBytes = buildCleanXlsxBytes([
      {
        name: "Gold_ZAR",
        rows: [
          ["IFRS 6 Gold Reserves (000s oz, ZAR millions)", "FY 2025"],
          ["Beginning Proved Reserves", 1000],
          ["Production", 100],
          ["Ending Proved Reserves", 900],
        ],
      },
    ]);
    const zarRep = runExtractiveAudit({ xlsxModel: await parseXlsxBytes(zarBytes, "zar.xlsx") });
    expect(zarRep.currency).toBe("ZAR");
    expect(zarRep.volumeUnit).toBe("koz");
    expect(zarRep.overallStatus).toBe("PASS");

    const mozBytes = buildCleanXlsxBytes([
      {
        name: "Gold_Moz",
        rows: [
          ["IFRS 6 Gold Reserves (Moz, $M)", "FY 2025"],
          ["Beginning Proved Reserves", 10.0],
          ["Production", 1.0],
          ["Ending Proved Reserves", 9.009], // 9,000 oz error!
        ],
      },
    ]);
    const mozRep = runExtractiveAudit({ xlsxModel: await parseXlsxBytes(mozBytes, "moz.xlsx") }, { materiality: 0 });
    expect(mozRep.checks.find((c) => c.accountKey === "EXT_PROVED_RESERVE_RF")?.status).toBe("FAIL");
  });

  test("RT52-06: Quarterly R/P Reserve Life is annualized (4x) & ISO quarterly dates run consecutive carryforward proofs", async () => {
    const qBytes = buildCleanXlsxBytes([
      {
        name: "Quarterly_EP",
        rows: [
          ["ASC 932 Oil & Gas Reserves (MMBoe)", "2024-03-31", "2024-06-30"],
          ["Beginning Proved Reserves", 385, 365], // Intentional CF break: prior end 360 != 365!
          ["Production", 25, 25], // Annualized = 100/yr => R/P = 3.4 yrs < 7.0 AMBER!
          ["Ending Proved Reserves", 360, 340],
        ],
      },
    ]);
    const rep = runExtractiveAudit({ xlsxModel: await parseXlsxBytes(qBytes, "q_ep.xlsx") });
    expect(rep.checks.find((c) => c.accountKey === "EXT_PROVED_CARRYFORWARD")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.accountKey === "EXT_SHORT_RESERVE_LIFE_WATCH")?.status).toBe("WARNING");
    expect(rep.metrics.latestReserveLifeYears).toBeCloseTo(3.4, 2);
  });

  test("RT52-10, RT52-11, RT52-15: Reject GAAP-violating End Proved DD&A denom when Prod>0, support Full-Cost Pool+FutureDev, negative domain guards, Beg PDP non-stealing & tight hasErr", async () => {
    const badDdaBytes = buildCleanXlsxBytes([
      {
        name: "Bad_UOP_Denom",
        rows: [
          ["ASC 932 E&P (MMBoe, $M)", "FY 2025"],
          ["Beginning Proved Developed Reserves", 650], // RT52-11: must NOT steal Ending PDP!
          ["Ending Proved Developed Reserves", 700],
          ["Ending Proved Undeveloped Reserves", 300],
          ["Ending Proved Reserves", 1000],
          ["Production", 250],
          ["Depletable Cost Pool", 10000],
          ["DD&A Rate per BOE", 10.0], // Wrong GAAP denom (10000/1000=10 instead of 10000/1250=8)!
        ],
      },
    ]);
    const rep = runExtractiveAudit({ xlsxModel: await parseXlsxBytes(badDdaBytes, "bad_uop.xlsx") });
    expect(rep.checks.find((c) => c.accountKey === "EXT_PDP_PUD_SUM")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.accountKey === "EXT_DDA_RATE_PROOF")?.status).toBe("FAIL");

    // Full-Cost Pool + Future Dev Costs passes!
    const fcBytes = buildCleanXlsxBytes([
      {
        name: "FullCost_DDA",
        rows: [
          ["ASC 932 Full-Cost E&P (MMBoe, $M)", "FY 2025"],
          ["Ending Proved Reserves", 1000],
          ["Production", 250],
          ["Depletable Cost Pool", 10000],
          ["Future Development Costs", 2500],
          ["DD&A Rate per BOE", 10.0], // (10000 + 2500) / (1000 + 250) = $10.00/BOE!
        ],
      },
    ]);
    const fcRep = runExtractiveAudit({ xlsxModel: await parseXlsxBytes(fcBytes, "fc_dda.xlsx") });
    expect(fcRep.checks.find((c) => c.accountKey === "EXT_DDA_RATE_PROOF")?.status).toBe("PASS");

    // Negative domain guards & RT52-15 tight hasErr (PDP=#DIV/0! does NOT hide bad Full-Cost DD&A rate!)
    const negBytes = buildCleanXlsxBytes([
      {
        name: "Neg_Domain",
        rows: [
          ["ASC 932 Stress (MMBoe, $M)", "FY 2025"],
          ["Ending Proved Reserves", 1000],
          ["Proved Developed Reserves", { formula: "1/0", value: "#DIV/0!" }],
          ["Production", 100],
          ["Depletable Cost Pool", 11000],
          ["DD&A Rate per BOE", 99.0], // Must STILL FAIL even with PDP = #DIV/0!!
          ["Unevaluated Properties", -500], // Invalid negative!
          ["Future Cash Inflows", -5000], // Invalid negative!
        ],
      },
    ]);
    const negRep = runExtractiveAudit({ xlsxModel: await parseXlsxBytes(negBytes, "neg.xlsx") });
    expect(negRep.checks.find((c) => c.accountKey === "EXT_DDA_RATE_PROOF")?.status).toBe("FAIL");
    expect(negRep.checks.find((c) => c.accountKey === "UNEVAL_PROPS_DOMAIN")?.status).toBe("FAIL");
    expect(negRep.checks.find((c) => c.accountKey === "FUT_INFLOWS_DOMAIN")?.status).toBe("FAIL");
  });

  test("RT52-12, RT52-13, RT52-18: Deal-Room END_PROVED->DDA_RATE cascade dedup, no false Moz dedup, 33-col XLSX export & Web Studio card error keys", async () => {
    // Single END_PROVED typo fans into PDP+PUD, DDA_RATE, and Carryforward -> only 1 distinct root-cause FAIL (score = 76)!
    const typoBytes = buildCleanXlsxBytes([
      {
        name: "Cascade_EP",
        rows: [
          ["ASC 932 E&P (MMBoe, $M)", "FY 2024", "FY 2025"],
          ["Beginning Proved Reserves", 1000, 1080],
          ["Extensions and Discoveries", 180, 180],
          ["Production", 100, 100],
          ["Ending Proved Reserves", 1090, 1160], // Single-cell typo: 1090 vs true 1080!
          ["Proved Developed Reserves", 700, 760],
          ["Proved Undeveloped Reserves", 380, 400],
          ["Depletable Cost Pool", 11800, 12600],
          ["DD&A Rate per BOE", 10.0, 10.0], // True 11800/(1080+100)=10.00!
          ["DD&A Expense", 1000, 1000],
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(typoBytes, "cascade.xlsx") });
    const extPillar = dr.pillars.find((p) => p.id === "EXTRACTIVE_ASC932")!;
    expect(extPillar.score).toBe(76); // Deduped from 3 cascade breaks to 1 root cause!

    // Unrelated 0.04 Moz gold break is NOT falsely deduped!
    const mozDrBytes = buildCleanXlsxBytes([
      {
        name: "Gold_Moz_DR",
        rows: [
          ["IFRS 6 Gold (Moz, $M)", "FY 2025"],
          ["Beginning Proved Reserves", 10.0],
          ["Production", 1.0],
          ["Ending Proved Reserves", 9.04], // RF exp = 9.00
          ["Proved Developed Reserves", 6.0],
          ["Proved Undeveloped Reserves", 2.96], // PDP+PUD = 8.96 (0.04 Moz off true 9.00!)
        ],
      },
    ]);
    const drMoz = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(mozDrBytes, "moz_dr.xlsx") });
    const mozPillar = drMoz.pillars.find((p) => p.id === "EXTRACTIVE_ASC932")!;
    expect(mozPillar.score).toBe(52); // Both breaks counted (2 * 24 = 48 -> score 52)!

    // RT52-18: Exporter includes Beg SMOG, Ceiling Tax Effect, Ceiling Impairment (33 cols) & preserves 4-dec small DD&A rate!
    const rep = runExtractiveAudit({ xlsxModel: await parseXlsxBytes(typoBytes, "exp.xlsx") });
    const outXlsx = await parseXlsxBytes(exportExtractiveAuditXlsx(rep), "out.xlsx");
    const sched = outXlsx.sheets.find((s) => s.name === "_Crossfoot_Ext_Sched")!;
    expect(sched.colCount).toBe(33);

    // RT52-13 & RT52-19: Web Studio source checks
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(mainTs).toContain(`"PRODUCTION_ERR", "END_PROVED_ERR", "PROVED_DEV_ERR"`);
    expect(mainTs).toContain("m.latestCeilingCurrency");
    expect(mainTs).toContain("{ materiality: matDollars }");
  });

  test("RT52-07 & RT52-16: LEGACY.SKEW/KURT flatten VSTACK/HSTACK matrices & propagate matrixErrors; NORM.S.DIST.LT/LEGACY.STANDARDIZE/FISHERINV reject Infinity", () => {
    const emptyCtx = { currentSheet: "S1", getCellValue: () => ({ status: "OK" as const, value: null }) };
    // RT52-07: VSTACK flattening & error propagation
    const skewMat = evaluateFormula("=LEGACY.SKEW(VSTACK(10,20,30,80))", emptyCtx);
    const skewDirect = evaluateFormula("=LEGACY.SKEW(10,20,30,80)", emptyCtx);
    expect(skewMat.status).toBe("OK");
    expect(skewDirect.status).toBe("OK");
    expect(Number(skewMat.value)).toBeCloseTo(Number(skewDirect.value), 12);

    const kurtMat = evaluateFormula("=LEGACY.KURT(VSTACK(10,20,30,80))", emptyCtx);
    const kurtDirect = evaluateFormula("=LEGACY.KURT(10,20,30,80)", emptyCtx);
    expect(kurtMat.status).toBe("OK");
    expect(Number(kurtMat.value)).toBeCloseTo(Number(kurtDirect.value), 12);

    const skewErr = evaluateFormula("=LEGACY.SKEW(VSTACK(10,20,NA(),80),30,50)", emptyCtx);
    expect(skewErr.status).toBe("ERROR");
    expect(skewErr.errorCode).toBe("#N/A");

    // RT52-16: Infinity rejection on new canonical aliases
    expect(evaluateFormula("=LEGACY.STANDARDIZE(85,100,1e309)", emptyCtx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=NORM.S.DIST.LT(1e309)", emptyCtx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=LEGACY.FISHERINV(1e309)", emptyCtx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
  });
});
