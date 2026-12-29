import { describe, expect, test } from "bun:test";
import {
  runExecutiveDiligenceSuite,
  runProvisionAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportProvisionAuditXlsx,
  parseCsvWorkbook,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot Round 36 Red-Team Regression Suite (RT36-01 .. RT36-14)", () => {
  test("RT36-01: Non-Current Portion of ARO matches ARO_NONCURRENT before ARO_CURRENT & catches Balance Sheet split breaks", async () => {
    const brokenSplitBytes = buildCleanXlsxBytes([
      {
        name: "ARO_Split",
        rows: [
          ["Asset Retirement Obligations (USD in millions)", "FY 2025"],
          ["Beginning ARO Balance", 200],
          ["Accretion Expense", 12],
          ["Ending ARO Balance", 212],
          ["Current Portion of ARO", 12],
          ["Non-Current Portion of ARO", 190], // 12 + 190 = 202 != 212 -> MUST FAIL!
        ],
      },
    ]);
    const wb = await parseXlsxBytes(brokenSplitBytes, "aro_split.xlsx");
    const rep = runProvisionAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(
      rep.checks.some((c) => c.title.includes("ARO Current / Non-Current Split Break") && c.status === "FAIL"),
    ).toBe(true);
    expect(rep.schedule[0]!.aroCurrent).toBeCloseTo(12e6, 2);
    expect(rep.schedule[0]!.aroNonCurrent).toBeCloseTo(190e6, 2);
  });

  test("RT36-02: Negative Legal/LossRange/Unaccrued/ARO/Warranty guards, endLeg > rangeHi Unaccrued Exposure = $0 & negative Restructuring Charges Cookie-Jar watch", async () => {
    const badBytes = buildCleanXlsxBytes([
      {
        name: "Prov_Signs",
        rows: [
          ["ASC 410 / 420 / 450 / 460 Provisions Schedule (USD in millions)", "FY 2025"],
          ["Asset Retirement Obligations (ARO)", ""],
          ["Beginning ARO Balance", 100],
          ["Ending ARO Balance", -5], // negative ARO liability -> FAIL!
          ["Restructuring Reserves (ASC 420)", ""],
          ["Beginning Restructuring Reserve", 40],
          ["Restructuring Charges", -15], // negative restructuring charge -> Cookie-Jar WARNING!
          ["Ending Restructuring Reserve", 25],
          ["Product Warranties (ASC 460)", ""],
          ["Beginning Warranty Reserve", 20],
          ["Ending Warranty Reserve", -3], // negative warranty reserve -> FAIL!
          ["Legal & Loss Contingencies (ASC 450)", ""],
          ["Accrued Legal Reserve", 120],
          ["Loss Range Low", 50],
          ["Loss Range High", 100], // endLeg (120) > rangeHi (100) -> expected unaccrued = 0!
          ["Unaccrued Reasonably Possible Exposure", 10], // 10 != 0 -> MUST FAIL!
        ],
      },
    ]);
    const wb = await parseXlsxBytes(badBytes, "prov_signs.xlsx");
    const rep = runProvisionAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.some((c) => c.title.includes("Negative Ending ARO") && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.title.includes("Negative Ending Product Warranty Reserve") && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.title.includes("Unaccrued Reasonably Possible Exposure Break") && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.title.includes('Cookie-Jar') && c.detail.includes("negative net charge") && c.status === "WARNING")).toBe(true);

    // Also verify negative Loss Range Low/High & negative Unaccrued Exposure FAIL!
    const negLegalBytes = buildCleanXlsxBytes([
      {
        name: "Neg_Legal",
        rows: [
          ["Legal Contingencies (USD in millions)", "FY 2025"],
          ["Accrued Legal Reserve", -10],
          ["Loss Range Low", -5],
          ["Loss Range High", 20],
          ["Unaccrued Reasonably Possible Exposure", -2],
        ],
      },
    ]);
    const negRep = runProvisionAudit({ xlsxModel: await parseXlsxBytes(negLegalBytes, "neg_legal.xlsx") });
    expect(negRep.overallStatus).toBe("FAIL");
    expect(negRep.checks.some((c) => c.title.includes("Negative Ending Legal / Loss Contingency Reserve") && c.status === "FAIL")).toBe(true);
    expect(negRep.checks.some((c) => c.title.includes("Negative ASC 450 Loss Range") && c.status === "FAIL")).toBe(true);
    expect(negRep.checks.some((c) => c.title.includes("Negative Unaccrued Reasonably Possible Exposure") && c.status === "FAIL")).toBe(true);
  });

  test("RT36-03: Uniform row-level rate normalization handles 0.4%/0.5% and mixed-magnitude unformatted percentages cleanly", async () => {
    const rateBytes = buildCleanXlsxBytes([
      {
        name: "Warranty_Rates",
        rows: [
          ["Product Warranties (USD in millions)", "FY 2024", "FY 2025"],
          ["Product Revenue", 1000, 1000],
          // Unformatted numbers with row max >= 1.0 -> BOTH cells divide by 100 (0.4% and 1.2%)!
          ["Warranty Accrual Rate", 0.4, 1.2],
          ["Beginning Warranty Reserve", 10, 10],
          ["New Warranties Issued", 4, 12],
          ["Warranty Claims Paid", -4, -10],
          ["Ending Warranty Reserve", 10, 12],
        ],
      },
    ]);
    const rep = runProvisionAudit({ xlsxModel: await parseXlsxBytes(rateBytes, "rates.xlsx") });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.schedule[0]!.warrantyAccrualRatePct).toBeCloseTo(0.004, 6);
    expect(rep.schedule[1]!.warrantyAccrualRatePct).toBeCloseTo(0.012, 6);

    // Trailing '%' label without parens (e.g. "Warranty Accrual Rate %") with 0.4 -> 0.4% (0.004)!
    const trailingPctBytes = buildCleanXlsxBytes([
      {
        name: "Warranty_Trailing_Pct",
        rows: [
          ["Product Warranties (USD in millions)", "FY 2025"],
          ["Product Revenue", 1000],
          ["Warranty Accrual Rate %", 0.4],
          ["Beginning Warranty Reserve", 10],
          ["New Warranties Issued", 4],
          ["Warranty Claims Paid", -4],
          ["Ending Warranty Reserve", 10],
        ],
      },
    ]);
    const rep2 = runProvisionAudit({ xlsxModel: await parseXlsxBytes(trailingPctBytes, "rates2.xlsx") });
    expect(rep2.overallStatus).toBe("PASS");
    expect(rep2.schedule[0]!.warrantyAccrualRatePct).toBeCloseTo(0.004, 6);
  });

  test("RT36-04 & RT36-05: ARRAYFORMULA blank-cell coercion, 2-arg radix broadcast, OCT2BIN_ADD & OCT2HEX_ADD", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "ArrRadix",
          rows: [
            ["101010", 42],
            [null, 15],
          ],
        },
      ]),
      "arr_radix.xlsx",
    );
    const sh = wb.sheets[0]!;
    const evalF = (f: string) =>
      evaluateFormula(f, {
        currentSheet: "ArrRadix",
        getCellValue: (_sh, col, row) => {
          const c = sh.cells.get(`${String.fromCharCode(64 + col)}${row}`);
          const v = c?.evaluatedValue ?? c?.cachedValue ?? null;
          return { status: "OK" as const, value: typeof v === "string" || typeof v === "number" ? v : null };
        },
      });

    // RT36-04: Blank cell A2 coerces to 0 inside ARRAYFORMULA(BIN2DEC_ADD(A1:A2)) instead of #NUM!
    const binArr = evalF("=ARRAYFORMULA(BIN2DEC_ADD(A1:A2))");
    expect(binArr.status).toBe("OK");
    expect(binArr.matrix).toEqual([[42], [0]]);

    // RT36-04: 2-arg radix broadcast with places = 8!
    const decArr = evalF("=ARRAYFORMULA(DEC2BIN_ADD(B1:B2, 8))");
    expect(decArr.status).toBe("OK");
    expect(decArr.matrix).toEqual([["00101010"], ["00001111"]]);

    // RT36-05: Complete 12/12 ODF radix Add-In parity including OCT2BIN_ADD & OCT2HEX_ADD!
    expect(evalF('=OCT2BIN_ADD("77", 8)').value).toBe("00111111");
    expect(evalF('=OCT2BIN_ADD("7777777777")').value).toBe("1111111111");
    expect(evalF('=OCT2HEX_ADD("777", 4)').value).toBe("01FF");
    expect(evalF('=OCT2HEX_ADD("7777777777")').value).toBe("FFFFFFFFFF");
  });

  test("RT36-07 & RT36-08: ARO Revisions included in mid-period accretion band & descriptive sub-headers preserve sectionHint", async () => {
    const revBytes = buildCleanXlsxBytes([
      {
        name: "ARO_Rev_SubHdr",
        rows: [
          ["ASC 410 / 420 Provisions (USD in millions)", "FY 2025"],
          ["Asset Retirement Obligations (ARO)", ""],
          ["Offshore Decommissioning Sites:", ""], // descriptive sub-header MUST NOT clear ARO sectionHint!
          ["Beginning Balance", 100],
          ["Revisions in Estimated Cash Flows", 200], // midBal = 100 + 0.5*200 = 200 -> 6% * 200 = 12!
          ["Accretion Expense", 12],
          ["Ending Balance", 312],
          ["Credit-Adjusted Risk-Free Rate", { value: 0.06, styleIdx: 2 }],
        ],
      },
    ]);
    const rep = runProvisionAudit({ xlsxModel: await parseXlsxBytes(revBytes, "aro_rev.xlsx") });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.checks.some((c) => c.title.includes("ARO Accretion Expense") && c.status === "PASS")).toBe(true);
  });

  test("RT36-09: Deal-Room cascades ARO Split & Unaccrued Exposure breaks into WARNING when root Ending balance failed", async () => {
    const cascadeBytes = buildCleanXlsxBytes([
      {
        name: "Prov_Cascade",
        rows: [
          ["ASC 410 / 450 Provisions (USD in millions)", "FY 2025"],
          ["Asset Retirement Obligations (ARO)", ""],
          ["Beginning ARO Balance", 200],
          ["Accretion Expense", 12],
          ["Ending ARO Balance", 250], // True expected = 212 -> Rollforward FAIL!
          ["Current Portion of ARO", 12],
          ["Non-Current Portion of ARO", 200], // 12 + 200 = 212 (matches TRUE expected 212, breaks vs reported 250 -> CASCADED!)
          ["Legal & Loss Contingencies (ASC 450)", ""],
          ["Beginning Legal Reserve", 50],
          ["Litigation Provisions", 10],
          ["Ending Legal Reserve", 80], // True expected = 60 -> Rollforward FAIL!
          ["Loss Range Low", 45],
          ["Loss Range High", 100],
          ["Unaccrued Reasonably Possible Exposure", 40], // 100 - 60 = 40 (matches TRUE expected 60, breaks vs reported 80 -> CASCADED!)
        ],
      },
    ]);
    const wb = await parseXlsxBytes(cascadeBytes, "prov_cascade.xlsx");
    const dr = runExecutiveDiligenceSuite({ xlsxModel: wb });
    const aroRfFinding = dr.redFlags.find((f) => f.title.includes("ARO Rollforward Break"));
    const aroSplitFinding = dr.redFlags.find((f) => f.title.includes("ARO Current / Non-Current Split Break"));
    const unaccruedFinding = dr.redFlags.find((f) => f.title.includes("Unaccrued Reasonably Possible Exposure Break"));
    const provPillar = dr.pillars.find((p) => p.id === "PROVISIONS_ASC410");
    expect(aroRfFinding).toBeDefined();
    expect(aroRfFinding!.priority).toBe("CRITICAL");
    expect(aroSplitFinding).toBeDefined();
    expect(aroSplitFinding!.priority).toBe("HIGH");
    expect(unaccruedFinding).toBeDefined();
    expect(unaccruedFinding!.priority).toBe("HIGH");
    // Only the 2 root rollforward breaks penalize provScore (100 - 2*24 = 52), NOT double-penalized for the 2 cascaded derived breaks!
    expect(provPillar!.score).toBe(52);
  });

  test("RT36-10: Facility Closure & Lease Exit Charges sum additively, and conflicting Ending/Accrued Legal Reserve rows warn", async () => {
    const multiLineBytes = buildCleanXlsxBytes([
      {
        name: "Prov_Additive_Conflict",
        rows: [
          ["ASC 420 / 450 Provisions (USD in millions)", "FY 2025"],
          ["Restructuring Reserves (ASC 420)", ""],
          ["Beginning Restructuring Reserve", 20],
          ["Severance Charges", 10],
          ["Facility Closure Costs", 5],
          ["Lease Exit Charges", 3],
          ["Cash Payments", -8],
          ["Ending Restructuring Reserve", 30], // 20 + (10 + 5 + 3) - 8 = 30 -> PASS!
          ["Legal & Loss Contingencies (ASC 450)", ""],
          ["Ending Legal Reserve", 60],
          ["Accrued Legal Reserve", 95], // Conflicting balance row -> WARNING!
        ],
      },
    ]);
    const rep = runProvisionAudit({ xlsxModel: await parseXlsxBytes(multiLineBytes, "multi_line.xlsx") });
    expect(rep.checks.some((c) => c.title.includes("Restructuring Reserve Rollforward") && c.status === "PASS")).toBe(true);
    expect(rep.schedule[0]!.restructCharges).toBeCloseTo(18e6, 2);
    expect(rep.checks.some((c) => c.title.includes("Conflicting Balance Lines") && c.status === "WARNING")).toBe(true);
  });

  test("RT36-11 & RT36-12: Non-provision sheets (e.g. Cash Flow mentioning ARO in title) do NOT false-activate, and duplicate period columns emit a warning", async () => {
    const nonProvBytes = buildCleanXlsxBytes([
      {
        name: "CashFlow_Note",
        rows: [
          ["Consolidated Cash Flow Statement (Excl. ARO)", "FY 2025"],
          ["Beginning Balance", 500],
          ["Cash Payments", -100],
          ["Ending Balance", 400],
        ],
      },
    ]);
    const nonRep = runProvisionAudit({ xlsxModel: await parseXlsxBytes(nonProvBytes, "cf_note.xlsx") });
    expect(nonRep.overallStatus).toBe("INCOMPLETE");

    const dupPerBytes = buildCleanXlsxBytes([
      {
        name: "Dup_Periods",
        rows: [
          ["ASC 410 ARO Schedule (USD in millions)", "FY 2025", "FY 2025"],
          ["Beginning ARO Balance", 100, 100],
          ["Accretion Expense", 6, 6],
          ["Ending ARO Balance", 106, 106],
        ],
      },
    ]);
    const dupRep = runProvisionAudit({ xlsxModel: await parseXlsxBytes(dupPerBytes, "dup_per.xlsx") });
    expect(dupRep.warnings.some((w) => w.includes("Duplicate temporal period header"))).toBe(true);
  });

  test("RT36-13 & RT36-14: TSV files with single-cell title banner parse tabs properly, and exportProvisionAuditXlsx writes all 37 period columns", async () => {
    const tsvText = [
      "ASC 410 ARO Provisions Schedule (USD in millions)",
      "Line Item\tFY 2025",
      "Beginning ARO Balance\t100",
      "Accretion Expense\t6",
      "Ending ARO Balance\t106",
    ].join("\n");
    const tsvWb = await parseCsvWorkbook(tsvText, "aro_schedule.tsv");
    const tsvRep = runProvisionAudit({ xlsxModel: tsvWb });
    expect(tsvRep.overallStatus).toBe("PASS");
    expect(tsvRep.schedule[0]!.endAro).toBeCloseTo(106e6, 2);

    // RT36-14: Exporter _Crossfoot_Provisions_Sched contains all 37 columns (Period + 36 snapshot fields)
    const expBytes = exportProvisionAuditXlsx(tsvRep, { clientName: "Audit Co" });
    const expWb = await parseXlsxBytes(expBytes, "exp_37.xlsx");
    const sched = expWb.sheets.find((s) => s.name === "_Crossfoot_Provisions_Sched");
    expect(sched).toBeDefined();
    let headerCols = 0;
    for (const c of sched!.cells.values()) {
      if (c.row === 3 && c.col > headerCols) headerCols = c.col;
    }
    expect(headerCols).toBe(37);
  });
});
