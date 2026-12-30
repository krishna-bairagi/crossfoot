import { describe, expect, test } from "bun:test";
import { readFileSync } from "node:fs";
import { join } from "node:path";
import {
  runExecutiveDiligenceSuite,
  runRestaurantQsrAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportRestaurantQsrAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

async function mkWb(sheetName: string, rows: Array<Array<string | number | null>>, fileName = "rt86.xlsx") {
  const bytes = buildCleanXlsxBytes([{ name: sheetName, rows }]);
  return parseXlsxBytes(bytes, fileName);
}

describe("Round 86 Red-Team Regression Suite (RT86-01 .. RT86-13)", () => {
  test("RT86-01 & RT86-02: Chipotle split Occupancy/Other Op, Domino's multi-line Franchise+SupplyChain+AdFund, Yum! bare Company sales, SBUX revenue-table stores & MCD franchised occupancy isolation", async () => {
    // 1. Chipotle FY24 split Occupancy + Other operating costs
    const cmg = runRestaurantQsrAudit({
      xlsxModel: await mkWb("CMG_10K", [
        ["Chipotle Mexican Grill — Consolidated Operations ($ in millions)", "FY 2024"],
        ["Company-Operated Sales ($M)", 11314],
        ["Food, beverage and packaging ($M)", 3371],
        ["Labor ($M)", 2806],
        ["Occupancy ($M)", 554],
        ["Other operating costs ($M)", 1652],
        ["Restaurant-Level Operating Profit ($M)", 2931],
        ["Restaurant-Level Operating Margin (%)", 2931 / 11314],
      ]),
    });
    expect(cmg.overallStatus).toBe("PASS");
    expect(cmg.checks.some((c) => c.accountKey === "QSR_RESTAURANT_PROFIT_PROOF" && c.status === "PASS")).toBe(true);

    // 2. Domino's FY24 additive U.S. + International Franchise + Supply Chain + Ad Fund
    const dpz = runRestaurantQsrAudit({
      xlsxModel: await mkWb("DPZ_10K", [
        ["Domino's Pizza — Consolidated Revenues ($ in millions)", "FY 2024"],
        ["U.S. Company-owned stores ($M)", 380],
        ["U.S. franchise royalties and fees ($M)", 620],
        ["International franchise royalties and fees ($M)", 315],
        ["Supply chain revenues ($M)", 2750],
        ["Advertising fund revenues ($M)", 440],
        ["Consolidated Revenue ($M)", 4505],
      ]),
    });
    expect(dpz.overallStatus).toBe("PASS");
    expect(dpz.checks.some((c) => c.accountKey === "QSR_CONSOL_REV_MIX_PROOF" && c.status === "PASS")).toBe(true);

    // 3. Yum! Brands bare "Company sales", "Franchise and property revenues", "Franchise contributions for advertising"
    const yum = runRestaurantQsrAudit({
      xlsxModel: await mkWb("YUM_10K", [
        ["Yum! Brands — Consolidated Statements of Income ($ in millions)", "FY 2024"],
        ["Company sales", 1900],
        ["Franchise and property revenues", 3200],
        ["Franchise contributions for advertising", 1700],
        ["Total revenues", 6800],
        ["Food and paper cost", 600],
        ["Restaurant labor cost", 550],
        ["Occupancy and other operating costs", 450],
        ["Restaurant-level operating profit", 300],
        ["Restaurant-level operating margin (%)", 300 / 1900],
      ]),
    });
    expect(yum.overallStatus).toBe("PASS");
    expect(yum.checks.some((c) => c.accountKey === "QSR_CONSOL_REV_MIX_PROOF" && c.status === "PASS")).toBe(true);
    expect(yum.checks.some((c) => c.accountKey === "QSR_RESTAURANT_PROFIT_PROOF" && c.status === "PASS")).toBe(true);

    // 4. Starbucks revenue-table "Company-operated stores", "Licensed stores", "Channel Development (Grocery & CPG)", "Total net revenues"
    const sbux = runRestaurantQsrAudit({
      xlsxModel: await mkWb("SBUX_10K", [
        ["Starbucks Corporation — Consolidated Statements of Earnings ($ in millions)", "FY 2024"],
        ["Company-operated stores", 29500],
        ["Licensed stores", 4500],
        ["Channel Development (Grocery & CPG)", 2000],
        ["Total net revenues", 36000],
      ]),
    });
    expect(sbux.overallStatus).toBe("PASS");
    expect(sbux.schedule[0]?.companyUnits).toBeUndefined();
    expect(sbux.schedule[0]?.companySales).toBe(29500e6);
    expect(sbux.checks.some((c) => c.accountKey === "QSR_CONSOL_REV_MIX_PROOF" && c.status === "PASS")).toBe(true);

    // 5. McDonald's "Franchised restaurants - occupancy expenses" must NOT steal company-operated occupancy; TXRH Restaurant-Level EBITDA isolation
    const mcd = runRestaurantQsrAudit({
      xlsxModel: await mkWb("MCD_Occ", [
        ["McDonald's Corporation ($ in millions)", "FY 2024"],
        ["Company-Operated Sales ($M)", 10000],
        ["Franchisee Sales ($M)", 114500],
        ["Franchise Royalties and Fees ($M)", 14885],
        ["Effective Franchise Take Rate (%)", 13.0],
        ["Food and Paper Cost ($M)", 3000],
        ["Restaurant Labor Cost ($M)", 2900],
        ["Franchised restaurants - occupancy expenses ($M)", 2500],
        ["Occupancy and other operating expenses ($M)", 2100],
        ["Restaurant-Level Operating Profit ($M)", 2000],
        ["Restaurant-Level EBITDA ($M)", 2400],
        ["Adjusted EBITDA ($M)", 13500],
        ["Net Debt ($M)", 33500],
        ["Net Leverage (x)", 33500 / 13500],
      ]),
    });
    expect(mcd.overallStatus).toBe("PASS");
    expect(mcd.checks.some((c) => c.accountKey === "QSR_RESTAURANT_PROFIT_PROOF" && c.status === "PASS")).toBe(true);
    expect(mcd.checks.some((c) => c.accountKey === "QSR_NET_LEVERAGE_PROOF" && c.status === "PASS")).toBe(true);
  });

  test("RT86-03: Rejects Sysco Foodservice Distributor while rescuing real QSRs mentioning Digital GMV or Sales per sq ft", async () => {
    const sysco = runRestaurantQsrAudit({
      xlsxModel: await mkWb("Sysco_Dist", [
        ["Sysco Corporation — Foodservice Distribution ($ in millions)", "FY 2024"],
        ["Total Revenues ($M)", 78800],
        ["Food and Beverage Product Cost ($M)", 64000],
        ["Warehouse Labor Expense ($M)", 6000],
      ]),
    });
    expect(sysco.checks.length).toBe(0);

    const dpzGmv = runRestaurantQsrAudit({
      xlsxModel: await mkWb("DPZ_Digital", [
        ["Domino's Pizza — Digital & Franchise Supplement ($ in millions)", "FY 2024"],
        ["Company-Operated Sales ($M)", 380],
        ["Franchisee Sales ($M)", 18620],
        ["Systemwide Sales ($M)", 19000],
        ["Digital GMV ($M)", 15000],
        ["Sales per sq. ft. ($)", 950],
      ]),
    });
    expect(dpzGmv.overallStatus).toBe("PASS");
    expect(dpzGmv.checks.some((c) => c.accountKey === "QSR_SYSTEMWIDE_SALES_PROOF" && c.status === "PASS")).toBe(true);
  });

  test("RT86-04: 100%-company-operated Avg Units AUV (CMG), 53-week FY annualization, and bare (K) AUV scale", async () => {
    const cmgAuv = runRestaurantQsrAudit({
      xlsxModel: await mkWb("CMG_AUV", [
        ["Chipotle Mexican Grill — Unit & AUV Schedule ($ in millions)", "FY 2023", "FY 2024 (53 weeks)"],
        ["Beginning Systemwide Units (units)", 3187, 3437],
        ["New Restaurant Openings (units)", 271, 304],
        ["Restaurant Closures (units)", 21, 15],
        ["Ending Systemwide Units (units)", 3437, 3726],
        ["Company-Operated Sales ($M)", 9872, 11531.5], // 53-week sales -> 52/53 = 11,313.9M / avg 3,581.5 = $3,159K!
        ["Average Unit Volume (K)", 2980.7, 3159.0],
      ]),
    });
    expect(cmgAuv.overallStatus).toBe("PASS");
    expect(cmgAuv.schedule.length).toBe(2);
    expect(cmgAuv.checks.filter((c) => c.accountKey === "QSR_AUV_PROOF").every((c) => c.status === "PASS")).toBe(true);
  });

  test("RT86-05, RT86-06 & RT86-07: EUR string %/leverage not 1000x inflated, mixed-currency watch guard, FCF-of-NI exclusion, Comp Mix, negative openings & EBITDA<=0 leverage domain guards, TXRH 68% prime tier", async () => {
    // RT86-05: AmRest EUR strings "0.285" and "3.250"
    const amrest = runRestaurantQsrAudit({
      xlsxModel: await mkWb("AmRest_EUR", [
        ["AmRest Holdings — QSR Group (EUR in millions)", "FY 2024"],
        ["Company-Operated Sales (€M)", "2.000"],
        ["Food and paper cost (€M)", "570"],
        ["Food and paper cost (%)", "0.285"],
        ["Restaurant labor cost (€M)", "560"],
        ["Restaurant labor cost (%)", "0.280"],
        ["Occupancy and other operating costs (€M)", "470"],
        ["Restaurant-Level Operating Profit (€M)", "400"],
        ["Restaurant-Level Operating Margin (%)", "0.200"],
        ["Adjusted EBITDA (€M)", "400"],
        ["Total Debt (€M)", "1.500"],
        ["Cash and Cash Equivalents (€M)", "200"],
        ["Net Debt (€M)", "1.300"],
        ["Net Leverage (x)", "3.250"],
      ]),
    });
    expect(amrest.overallStatus).toBe("PASS");
    expect(amrest.schedule[0]?.foodPaperPct).toBeCloseTo(0.285, 4);
    expect(amrest.schedule[0]?.netLeverageX).toBeCloseTo(3.25, 3);

    // RT86-06: Mixed currency must NOT emit bogus QSR_WATCH_LOW_REST_MARGIN; FCF Conversion (% of Net Income) ignored; Comp Mix supported
    const mixed = runRestaurantQsrAudit({
      xlsxModel: await mkWb("MixedCcy_QSR", [
        ["Texas Roadhouse — Casual Dining ($ in millions)", "FY 2024"],
        ["Company-Operated Sales ($M)", 10000],
        ["Restaurant-Level Operating Profit (€M)", 1000],
        ["Restaurant Margin (%)", 0.22],
        ["Food and Paper Cost ($M)", 3400], // 34%
        ["Restaurant Labor Cost ($M)", 3280], // 32.8% -> Prime = 66.8% <= 68% Steakhouse tier (no false watch!)
        ["Comparable Guest Traffic (%)", 0.02],
        ["Comparable Average Ticket (%)", 0.03],
        ["Comparable Mix (%)", 0.01],
        ["Same-Store Sales Growth (%)", 0.06],
        ["Operating Cash Flow ($M)", 1500],
        ["Capital Expenditures ($M)", 500],
        ["Free Cash Flow ($M)", 1000],
        ["Adjusted EBITDA ($M)", 1800],
        ["FCF Conversion (% of Net Income)", 0.91], // Must NOT fail against FCF/EBITDA!
      ]),
    });
    expect(mixed.checks.some((c) => c.accountKey === "QSR_CURRENCY_MISMATCH")).toBe(true);
    expect(mixed.checks.some((c) => c.accountKey === "QSR_WATCH_LOW_REST_MARGIN")).toBe(false);
    expect(mixed.checks.some((c) => c.accountKey === "QSR_WATCH_HIGH_PRIME_COST")).toBe(false);
    expect(mixed.checks.some((c) => c.accountKey === "QSR_COMP_SALES_DECOMP_PROOF" && c.status === "PASS")).toBe(true);
    expect(mixed.checks.some((c) => c.accountKey === "QSR_FCF_CONVERSION_PROOF")).toBe(false);

    // RT86-07: Negative openings & positive leverage on negative EBITDA -> FAIL domain guards
    const badDom = runRestaurantQsrAudit({
      xlsxModel: await mkWb("BadDomain_QSR", [
        ["McDonald's Corporation ($M)", "FY 2024"],
        ["Beginning Systemwide Units (units)", 1000],
        ["New Restaurant Openings (units)", -50],
        ["Restaurant Closures (units)", 10],
        ["Ending Systemwide Units (units)", 1040],
        ["Adjusted EBITDA ($M)", -50],
        ["Net Debt ($M)", 2500],
        ["Net Leverage (x)", 5.2],
      ]),
    });
    expect(badDom.checks.some((c) => c.accountKey === "QSR_OPENINGS_DOMAIN_ERR" && c.status === "FAIL")).toBe(true);
    expect(badDom.checks.some((c) => c.accountKey === "QSR_NET_LEVERAGE_DOMAIN_ERR" && c.status === "FAIL")).toBe(true);
  });

  test("RT86-08: Deal-Room Pillar 67 deduplicates COMPANY_SALES typo across 6 downstream checks & 100%-company totalRevenue", async () => {
    const wb = await mkWb("MCD_Typo", [
      ["McDonald's Corporation ($ in millions)", "FY 2024"],
      ["Company-Operated Sales ($M)", 10500], // Single typo (true = 10,000)
      ["Franchisee Sales ($M)", 114500],
      ["Systemwide Sales ($M)", 124500],
      ["Franchise Royalties and Fees ($M)", 14885],
      ["Advertising Fund & Other Revenue ($M)", 615],
      ["Consolidated Revenue ($M)", 25500],
      ["Food and Paper Cost ($M)", 3000],
      ["Food and Paper Cost (%)", 0.30],
      ["Restaurant Labor Cost ($M)", 2900],
      ["Restaurant Labor Cost (%)", 0.29],
      ["Occupancy and Other Operating Costs ($M)", 2100],
      ["Occupancy and Other Cost (%)", 0.21],
      ["Restaurant-Level Operating Profit ($M)", 2000],
      ["Restaurant-Level Operating Margin (%)", 0.20],
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: wb });
    const p67 = dr.pillars.find((p) => p.id === "RESTAURANT_QSR_FRANCHISE");
    expect(p67).toBeDefined();
    expect(p67!.status).toBe("FAIL");
    const qsrFlags = dr.redFlags.filter((f) => f.pillar === "RESTAURANT_QSR_FRANCHISE");
    const crit = qsrFlags.filter((f) => f.priority === "CRITICAL");
    const high = qsrFlags.filter((f) => f.priority === "HIGH");
    // Only 1 CRITICAL root cause (Systemwide Sales), all 6 downstream breaks demoted to HIGH!
    expect(crit.length).toBe(1);
    expect(high.length).toBeGreaterThanOrEqual(6);
    expect(p67!.score).toBeGreaterThan(0);
  });

  test("RT86-09, RT86-10, RT86-11, RT86-12: Formula overflow #NUM!, VSTACK holidays + error prop + 2.6M days, ARRAYFORMULA broadcast, ISDATE & XMATCH -2 blank", () => {
    const grid: Record<string, number | string | null | { err: string }> = {
      "1,1": 45672, "1,2": 45679, "1,3": 45686,
      "2,1": null, "2,2": { err: "#N/A" }, "2,3": null,
      "3,1": 0.5, "3,2": 0.75, "3,3": 1.0,
    };
    const ctx = {
      currentSheet: "Model",
      getCellValue: (_s: string, col: number, row: number) => {
        const v = grid[`${col},${row}`];
        if (v && typeof v === "object" && "err" in v) return { status: "ERROR" as const, errorCode: v.err };
        return { status: "OK" as const, value: (v as number | string | null) ?? null };
      },
    };

    // RT86-09: Overflow returns #NUM!, never Infinity
    expect(evaluateFormula("=LEGACY.CEILING.PRECISE(1.5E+308,1.2E+308)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=LEGACY.FLOOR.PRECISE(-1.5E+308,1.2E+308)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=LEGACY.ISO.CEILING(1.5E+308,1.2E+308)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=LEGACY.CEILING.PRECISE(1E+308,1E-10)", ctx)).toEqual({ status: "OK", value: 1e308 });

    // RT86-10: VSTACK holidays + error propagation + 2,600,000 days under "0000000"
    expect(evaluateFormula("=LEGACY.NETWORKDAYS.INTL(DATE(2025,1,6),DATE(2025,1,12),7,VSTACK(DATE(2025,1,7),DATE(2025,1,8)))", ctx)).toEqual({ status: "OK", value: 3 });
    expect(evaluateFormula("=LEGACY.NETWORKDAYS.INTL(DATE(2025,1,6),DATE(2025,1,12),7,VSTACK(DATE(2025,1,7),1/0))", ctx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });
    expect(evaluateFormula("=LEGACY.WORKDAY.INTL(DATE(2025,1,6),3,7,VSTACK(DATE(2025,1,7),DATE(2025,1,8)))", ctx)).toEqual({ status: "OK", value: 45670 });
    expect(evaluateFormula('=LEGACY.WORKDAY.INTL(DATE(1900,1,1),2600000,"0000000")', ctx)).toEqual({ status: "OK", value: 2600001 });

    // RT86-11: ARRAYFORMULA broadcast + ISDATE(LEGACY.WORKDAY.INTL(...))
    const afWk = evaluateFormula("=ARRAYFORMULA(LEGACY.ISO.WEEKNUM(A1:A3))", ctx);
    expect(afWk.status).toBe("OK");
    expect(afWk.matrix).toEqual([[3], [4], [5]]);
    const afErf = evaluateFormula("=ARRAYFORMULA(LEGACY.ERF.PRECISE(C1:C3))", ctx);
    expect(afErf.status).toBe("OK");
    expect(afErf.matrix?.length).toBe(3);
    const afCeil = evaluateFormula("=ARRAYFORMULA(LEGACY.CEILING.MATH(C1:C3,0.4))", ctx);
    expect(afCeil.status).toBe("OK");
    expect(afCeil.matrix?.length).toBe(3);
    expect(evaluateFormula("=ISDATE(LEGACY.WORKDAY.INTL(DATE(2025,1,6),5,7))", ctx)).toEqual({ status: "OK", value: true });

    // RT86-12: XMATCH blank lookup with search_mode=-2 respects descending end (idx 3)
    expect(evaluateFormula("=LEGACY.XMATCH(B1,B1:B3,0,-2)", ctx)).toEqual({ status: "OK", value: 3 });
  });

  test("RT86-13: Web Studio 74-Pillar Deal-Room tooltip & 46-col QSR Schedule export", async () => {
    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
    expect(html).toMatch(/\b(?:7[4-9]|[89]\d|\d{3,})-Pillar Institutional IC Deal-Room/);
    const rep = runRestaurantQsrAudit({
      xlsxModel: await mkWb("WEN_Export", [
        ["Wendy's Company ($M)", "FY 2024"],
        ["Beginning Systemwide Units (units)", 7000],
        ["New Restaurant Openings (units)", 250],
        ["Restaurant Closures (units)", 100],
        ["Unit Transfers / Acquisitions (units)", 10],
        ["Ending Systemwide Units (units)", 7160],
        ["Company-Operated Sales ($M)", 900],
        ["Pre-Opening Costs ($M)", 12],
        ["Corporate G&A Expense ($M)", 240],
        ["Consolidated Revenue ($M)", 2200],
        ["G&A % of Revenue (%)", 240 / 2200],
      ]),
    });
    const parsedOut = await parseXlsxBytes(exportRestaurantQsrAuditXlsx(rep), "wen_qsr.xlsx");
    expect(parsedOut.sheets[1]!.colCount).toBe(46);
  });
});
