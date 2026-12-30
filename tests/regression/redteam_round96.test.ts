import { describe, expect, test } from "bun:test";
import {
  runExecutiveDiligenceSuite,
  runSpecialtyDistributionAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportSpecialtyDistributionAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Round 96 Red-Team Regression Suite (RT96-01 .. RT96-15)", () => {
  test("RT96-01, RT96-02, RT96-04, RT96-05: Real Excel % numFmt cells, thin 1.8% margin, 280% FCF conversion, bare ($) ADS/Sales-per-Branch & EU Rexel locale", async () => {
    // RT96-01: Excel % formatted cells (styleIdx: 4 -> 0.00%) must NOT be deflated 100x!
    const pctFmtWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Fastenal_PctFmt",
          rows: [
            ["Fastenal Company — Industrial Distribution ($ in millions)"],
            ["Metric", "FY 2025"],
            ["Net Sales", 7560],
            ["Selling Days", 252],
            ["Average Daily Sales ($)", 30000000], // RT96-04: bare ($) -> scale 1 (NOT $30T!)
            ["Cost of Goods Sold", 4158],
            ["Gross Profit", 3402],
            ["Gross Margin (%)", { value: 0.45, styleIdx: 4 }], // real Excel % format!
            ["Operating Expenses", 1890],
            ["SG&A % of Sales", { value: 0.25, styleIdx: 4 }],
            ["Operating Income (EBIT)", 1512],
            ["Beginning Branches", 1600],
            ["Ending Branches", 1600],
            ["Sales per Branch ($)", 4725000], // RT96-04: bare ($) -> scale 1!
          ],
        },
      ]),
      "pctfmt.xlsx",
    );
    const pctRep = runSpecialtyDistributionAudit({ xlsxModel: pctFmtWb });
    expect(pctRep.overallStatus).toBe("PASS");
    expect(pctRep.schedule[0]!.grossMarginPct).toBeCloseTo(45.0, 2);
    expect(pctRep.schedule[0]!.averageDailySales).toBeCloseTo(30e6, 0);
    expect(pctRep.schedule[0]!.salesPerBranch).toBeCloseTo(4725000, 0);

    // RT96-02: Thin 1.8% margin & 280% FCF conversion unformatted cells
    const thinWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Avnet_Thin",
          rows: [
            ["Avnet Inc. — Electronics Distribution ($ in millions)"],
            ["Metric", "FY 2025"],
            ["Net Sales", 20000],
            ["Selling Days", 250],
            ["Average Daily Sales ($M)", 80],
            ["Cost of Goods Sold", 19640],
            ["Gross Profit", 360],
            ["Gross Margin (%)", 1.8], // MUST stay 1.8%, NOT 180%!
            ["Adjusted EBITDA", 700],
            ["Operating Cash Flow", 2100],
            ["CapEx", 140],
            ["Free Cash Flow", 1960],
            ["FCF Conversion (%)", 2.80], // 1960/700 = 280%!
          ],
        },
      ]),
      "thin.xlsx",
    );
    const thinRep = runSpecialtyDistributionAudit({ xlsxModel: thinWb });
    expect(thinRep.checks.find((c) => c.kind === "DIST_GROSS_MARGIN_PROOF")?.status).toBe("PASS");
    expect(thinRep.checks.find((c) => c.kind === "DIST_FCF_CONVERSION_PROOF")?.status).toBe("PASS");
    expect(thinRep.checks.some((c) => c.accountKey === "DIST_GM_DOMAIN")).toBe(false);

    // RT96-05: Continental EU Rexel sheet ("1.900", "25,125%", "19200,0")
    const euWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Rexel_EUR",
          rows: [
            ["Rexel S.A. — Electrical Distribution (€ in millions)"],
            ["Metric", "FY 2025"],
            ["Net Sales", "19200,0"],
            ["Selling Days", 250],
            ["Average Daily Sales (€M)", "76,80"],
            ["Cost of Goods Sold", "14376,0"],
            ["Gross Profit", "4824,0"],
            ["Gross Margin (%)", "25,125%"], // 4824 / 19200 = 25.125% (NOT 25125%!)
            ["Beginning Branches", "1.900"], // 1900 (NOT 1.9!)
            ["Branches Opened", 50],
            ["Branches Closed", 20],
            ["Ending Branches", "1.930"],
          ],
        },
      ]),
      "rexel.xlsx",
    );
    const euRep = runSpecialtyDistributionAudit({ xlsxModel: euWb });
    expect(euRep.checks.find((c) => c.kind === "DIST_GROSS_MARGIN_PROOF")?.status).toBe("PASS");
    expect(euRep.checks.find((c) => c.kind === "DIST_BRANCH_ROLLFORWARD_PROOF")?.status).toBe("PASS");
    expect(euRep.schedule[0]!.begBranches).toBe(1900);
    expect(euRep.schedule[0]!.grossMarginPct).toBeCloseTo(25.125, 3);
  });

  test("RT96-06, RT96-07, RT96-09, RT96-10, RT96-12, RT96-13: Issuer terms, GAAP net-of-LIFO/allowance, additive OpEx, anti-hijack, currency mismatch, materiality=0 & 48-col export", async () => {
    // RT96-06: Fastenal "Daily sales", Ferguson "Sales per trading day", net-of-LIFO/allowance, "Depreciation in cost of sales" exclusion, Total OpEx precedence & no Sysco subsector hijack
    const fastWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Fastenal_10K",
          rows: [
            ["Fastenal Company (FAST) — Industrial Distribution ($ in millions)"],
            ["Row", "Metric", "FY 2024", "FY 2025 PF"], // RT96-12: col-1 integer row index + FY 2025 PF!
            [1, "Net sales", 7500, 8000],
            [2, "Business days", 250, 250],
            [3, "Daily sales ($M)", 30.0, 32.0],
            [4, "Depreciation in cost of sales", 100, 110], // MUST NOT steal COGS!
            [5, "Cost of sales", 4125, 4320],
            [6, "Gross profit", 3375, 3680],
            [7, "Warehouse and delivery expenses", 700, 740],
            [8, "Selling, general and administrative", 1175, 1260],
            [9, "Total operating expenses", 1875, 2000], // Priority 4 beats additive sub-lines!
            [10, "Adjusted operating profit", 1500, 1680],
            [11, "Accounts receivable, net of allowance for credit losses", 924.66, 986.30],
            [12, "Inventories, net of LIFO reserve", 1017.12, 1065.21],
            [13, "Accounts payable", 452.05, 473.42],
            [14, "Net working capital", 1489.73, 1578.09],
            [15, "DSO", 45.0, 45.0],
            [16, "DIO", 90.0, 90.0],
            [17, "DPO", 40.0, 40.0],
            [18, "Cash conversion cycle", 95.0, 95.0],
          ],
        },
      ]),
      "fast10k.xlsx",
    );
    const fastRep = runSpecialtyDistributionAudit({ xlsxModel: fastWb });
    expect(fastRep.overallStatus).toBe("PASS");
    expect(fastRep.metrics.subsector).toBe("INDUSTRIAL_MRO");
    expect(fastRep.metrics.latestPeriod).toBe("FY 2025 PF");
    expect(fastRep.schedule[1]!.averageDailySales).toBeCloseTo(32e6, 0);

    // RT96-07: Generic Retail Apparel with Stores + eComm rejected; Beacon Roofing (BECN) mentioning "ADR" accepted!
    const retailWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Retail_Apparel",
          rows: [
            ["Retail Apparel Co ($M)"],
            ["Metric", "FY 2025"],
            ["Net Sales", 2000],
            ["eCommerce Sales", 600],
            ["eCommerce Mix (%)", 0.30],
            ["Beginning Stores", 200],
            ["Ending Stores", 210],
          ],
        },
      ]),
      "retail.xlsx",
    );
    expect(runSpecialtyDistributionAudit({ xlsxModel: retailWb }).overallStatus).toBe("NOT_DETECTED");

    const becnWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Beacon_Roofing",
          rows: [
            ["Beacon Roofing Supply (BECN) — Building Products ($M, ADR Note 1)"],
            ["Metric", "FY 2025"],
            ["Net Sales", 9000],
            ["Beginning Branches", 500],
            ["Branches Opened", 20],
            ["Branches Closed", 5],
            ["Ending Branches", 515],
          ],
        },
      ]),
      "becn.xlsx",
    );
    expect(runSpecialtyDistributionAudit({ xlsxModel: becnWb }).overallStatus).toBe("PASS");

    // RT96-09: Currency mismatch caught + materiality=0 catches 300% small-dollar error!
    const ccyWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Bunzl_GBP",
          rows: [
            ["Bunzl plc — Wholesale Distribution (£ in millions)"],
            ["Metric", "FY 2025"],
            ["Net Sales", "£10,000"],
            ["Selling Days", 250],
            ["Average Daily Sales ($M)", "$40"], // Currency mismatch USD vs GBP!
          ],
        },
      ]),
      "ccy.xlsx",
    );
    const ccyRep = runSpecialtyDistributionAudit({ xlsxModel: ccyWb });
    expect(ccyRep.checks.some((c) => c.accountKey.startsWith("DIST_CURRENCY_MISMATCH") && c.status === "FAIL")).toBe(true);

    const exactWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Exact_Dist",
          rows: [
            ["Fastenal Wholesale Distribution (actuals)"],
            ["Metric", "FY 2025"],
            ["Net Sales", 75],
            ["Selling Days", 250],
            ["Average Daily Sales ($)", 1.20], // Exp 0.30 != 1.20 (300% error!)
          ],
        },
      ]),
      "exact.xlsx",
    );
    const exactRep = runSpecialtyDistributionAudit({ xlsxModel: exactWb }, { materiality: 0 });
    expect(exactRep.checks.find((c) => c.kind === "DIST_DAILY_SALES_PROOF")?.status).toBe("FAIL");

    // RT96-10 & RT96-13: Domain check units (days/count/pct/x), NWC% bloat watch unit="pct", negative GM fires watch, negative EBITDA suppresses FCF watch, clean 48-col export
    const domWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Domain_Test",
          rows: [
            ["Fastenal Wholesale Distribution ($ in millions)"],
            ["Metric", "FY 2025"],
            ["Net Sales", 1000],
            ["Selling Days", 400], // Invalid (>366) -> unit "days"
            ["Cost of Goods Sold", 1050],
            ["Gross Profit", -50],
            ["Gross Margin (%)", -5.0], // Negative GM -> MUST fire DIST_GM_COMPRESSION_WATCH!
            ["Adjusted EBITDA", -100], // Negative EBITDA -> MUST suppress DIST_FCF_CONVERSION_WATCH!
            ["FCF Conversion (%)", -50],
            ["Net Working Capital", 320],
            ["NWC % of Sales (%)", 32.0], // > 25% -> DIST_CCC_BLOAT_WATCH with unit="pct"!
            ["Ending Branches", -5], // Negative -> unit="count"
          ],
        },
      ]),
      "dom.xlsx",
    );
    const domRep = runSpecialtyDistributionAudit({ xlsxModel: domWb });
    expect(domRep.checks.find((c) => c.accountKey === "DIST_SELLING_DAYS_DOMAIN")?.unit).toBe("days");
    expect(domRep.checks.find((c) => c.accountKey === "DIST_BRANCH_DOMAIN")?.unit).toBe("count");
    expect(domRep.checks.find((c) => c.kind === "DIST_CCC_BLOAT_WATCH")?.unit).toBe("pct");
    expect(domRep.checks.some((c) => c.kind === "DIST_GM_COMPRESSION_WATCH")).toBe(true);
    expect(domRep.checks.some((c) => c.kind === "DIST_FCF_CONVERSION_WATCH")).toBe(false);

    const expWb = await parseXlsxBytes(exportSpecialtyDistributionAuditXlsx(domRep), "dom_exp.xlsx");
    const auditSh = expWb.sheets[0]!;
    const nwcRow = [...auditSh.cells.values()].find((c) => String(c.cachedValue).includes("Working Capital / CCC Bloat"));
    expect(nwcRow).toBeDefined();
    expect(String(auditSh.cells.get(`F${nwcRow!.row}`)?.cachedValue)).toBe("32.00%");
    const brRow = [...auditSh.cells.values()].find((c) => String(c.cachedValue).includes("Negative Branch Count"));
    expect(String(auditSh.cells.get(`F${brRow!.row}`)?.cachedValue)).toBe("-5"); // No literal leading "'" or "$"!
  });

  test("RT96-08: Pillar 77 Deal-Room single-typo cascade dedup (Net Sales, COGS, Inventory & Cross-Period Branch Carryforward)", async () => {
    // Single Net Sales typo (8192 -> 9000) must cascade-dedup downstream ADS/Mix/GP/GM/OpEx%/EBITDA%/SalesPerBranch/NWC%/DSO to 1 distinct fail!
    const nsTypoWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Fastenal_Typo",
          rows: [
            ["Fastenal Company — Industrial Distribution ($ in millions)"],
            ["Metric", "FY 2024", "FY 2025"],
            ["Net Sales", 7560, 9000], // SINGLE TYPO (true = 8192)
            ["Selling Days", 252, 256],
            ["Average Daily Sales ($M)", 30, 32],
            ["Private Label Sales", 2268, 2621.44],
            ["Private Label Mix (%)", 0.30, 0.32],
            ["Cost of Goods Sold", 4158, 4423.68],
            ["Gross Profit", 3402, 3768.32],
            ["Gross Margin (%)", 0.45, 0.46],
            ["Operating Expenses", 1890, 1966.08],
            ["SG&A % of Sales (%)", 0.25, 0.24],
            ["Operating Income (EBIT)", 1512, 1802.24],
            ["Depreciation & Amortization", 188, 204.8],
            ["Adjusted EBITDA", 1700, 2007.04],
            ["Adjusted EBITDA Margin (%)", 1700 / 7560, 2007.04 / 8192],
            ["Beginning Branches", 1580, 1600],
            ["Branches Opened", 40, 50],
            ["Branches Closed", 20, 10],
            ["Ending Branches", 1600, 1640],
            ["Sales per Branch ($M)", 7560 / 1590, 8192 / 1620],
          ],
        },
      ]),
      "nstypo.xlsx",
    );
    const dr = runExecutiveDiligenceSuite({ xlsxModel: nsTypoWb });
    const p77 = dr.pillars.find((p) => p.id === "SPECIALTY_DISTRIBUTION_WHOLESALE")!;
    expect(p77.status).toBe("FAIL");
    expect(p77.score).toBe(75); // 100 - 1*25 = 75 (NOT 0!)

    // Cross-period FY24 Ending Branches typo -> FY25 Branch Carryforward cascade deduped!
    const brTypoWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Branch_Typo",
          rows: [
            ["Fastenal Company — Industrial Distribution ($ in millions)"],
            ["Metric", "FY 2024", "FY 2025"],
            ["Net Sales", 7560, 8192],
            ["Selling Days", 252, 256],
            ["Average Daily Sales ($M)", 30, 32],
            ["Beginning Branches", 1580, 1600],
            ["Branches Opened", 40, 50],
            ["Branches Closed", 20, 10],
            ["Ending Branches", 1625, 1640], // FY24 single typo (true = 1600)!
          ],
        },
      ]),
      "brtypo.xlsx",
    );
    const dr2 = runExecutiveDiligenceSuite({ xlsxModel: brTypoWb });
    const p77b = dr2.pillars.find((p) => p.id === "SPECIALTY_DISTRIBUTION_WHOLESALE")!;
    expect(p77b.score).toBe(75); // 1 distinct fail (NOT 50!)
  });

  test("RT96-11: LEGACY.SEQUENCE overflow #NUM!, LEGACY.FILTER error-row immunity + trailing empty 3rd arg = 0, LEGACY.SORT error-cell preservation & LEGACY.VALUETOTEXT range spill", () => {
    const ctx = {
      currentSheet: "Model",
      getCellValue: (_s: string, col: number, row: number) => {
        if (col === 1 && row === 1) return { status: "OK" as const, value: 10 };
        if (col === 1 && row === 2) return { status: "ERROR" as const, errorCode: "#N/A" as const };
        if (col === 1 && row === 3) return { status: "OK" as const, value: 30 };
        if (col === 2 && row === 1) return { status: "OK" as const, value: true };
        if (col === 2 && row === 2) return { status: "OK" as const, value: false };
        if (col === 2 && row === 3) return { status: "OK" as const, value: true };
        return { status: "OK" as const, value: null };
      },
    };

    // SEQUENCE overflow -> #NUM!
    expect(evaluateFormula("=LEGACY.SEQUENCE(1,3,1E308,1E308)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });

    // FILTER skips error in excluded row (row 2)
    const fKeep = evaluateFormula("=LEGACY.FILTER(A1:A3,B1:B3)", ctx);
    expect(fKeep.status).toBe("OK");
    expect(fKeep.matrix).toEqual([[10], [30]]);

    // FILTER trailing empty 3rd arg -> 0
    const fEmpty3 = evaluateFormula("=LEGACY.FILTER(A1:A1,B2:B2,)", ctx);
    expect(fEmpty3.status).toBe("OK");
    expect(fEmpty3.value).toBe(0);
    expect(fEmpty3.matrix).toEqual([[0]]);

    // VALUETOTEXT range spill (incl. rendering error cell as "#N/A")
    const vt = evaluateFormula("=LEGACY.VALUETOTEXT(A1:A3,0)", ctx);
    expect(vt.status).toBe("OK");
    expect(vt.matrix).toEqual([["10"], ["#N/A"], ["30"]]);

    // SORT preserves error cell cleanly instead of aborting
    const srt = evaluateFormula("=LEGACY.SORT(A1:A3)", ctx);
    expect(srt.status).toBe("OK");
    expect(srt.matrixErrors?.["2,0"]).toBe("#N/A");
  });
});
