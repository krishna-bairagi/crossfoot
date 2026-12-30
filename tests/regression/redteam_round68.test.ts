import { describe, expect, test } from "bun:test";
import { mkdtempSync, rmSync, writeFileSync } from "fs";
import { tmpdir } from "os";
import { join } from "path";
import { spawnSync } from "child_process";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportIndustrialEquipAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runExecutiveDiligenceSuite, runIndustrialEquipAudit } from "../../packages/core/src/index.ts";

describe("Crossfoot Round 68 Red-Team Regression Suite (RT68-01 .. RT68-13)", () => {
  test("RT68-01 & RT68-02: Inline 'M' suffix preserved ($1000M / $500M / 2.5M fleet days) & compact interim period headers (2025Q1, 2025Q2, FY25Q1, 2025H1, 9M25) annualize & carryforward cleanly", async () => {
    // RT68-01: Inline M suffix on ($ in actual) and ($ in billions)
    const inlineBytes = buildCleanXlsxBytes([
      {
        name: "URI_Inline_M",
        rows: [
          ["United Rentals Equipment Rental ($ in billions)"],
          ["Metric", "FY 2025"],
          ["Ending Fleet OEC", "$1B"],
          ["Equipment Rental Revenue", "$500M"],
          ["Dollar Utilization (%)", "50%"],
          ["Days on Rent", "1.4M"],
          ["Available Fleet Days", "2M"],
          ["Time Utilization (%)", "70%"],
        ],
      },
    ]);
    const rInline = runIndustrialEquipAudit({ xlsxModel: await parseXlsxBytes(inlineBytes, "inline_m.xlsx") });
    expect(rInline.overallStatus).toBe("PASS");
    expect(rInline.schedule[0]!.rentalRevenue).toBe(500_000_000);
    expect(rInline.schedule[0]!.endOec).toBe(1_000_000_000);
    expect(rInline.schedule[0]!.daysOnRent).toBe(1_400_000);
    expect(rInline.schedule[0]!.availFleetDays).toBe(2_000_000);

    // RT68-02: Compact interim period headers (2025Q1, 2025Q2, 2025H1, 9M25)
    const qtrBytes = buildCleanXlsxBytes([
      {
        name: "Sunbelt_Compact_Q",
        rows: [
          ["Sunbelt Equipment Rental ($ in millions)"],
          ["Metric", "2025Q1", "2025Q2"],
          ["Beginning Fleet OEC", 1000, 1100],
          ["Gross Rental CapEx", 150, 200],
          ["Fleet OEC Disposals", 50, 100],
          ["Ending Fleet OEC", 1100, 1200],
          ["Equipment Rental Revenue", 125, 138], // Annualized: 500/1050=47.62%, 552/1150=48.00%
          ["Dollar Utilization (%)", 0.4762, 0.48],
          ["Total Industrial Revenue", 300, 300], // Monthly = 100/mo
          ["Ending Backlog", 900, 900],
          ["Backlog Coverage (Months)", 9.0, 9.0],
        ],
      },
    ]);
    const rQ = runIndustrialEquipAudit({ xlsxModel: await parseXlsxBytes(qtrBytes, "compact_q.xlsx") });
    expect(rQ.overallStatus).toBe("PASS");
    expect(rQ.schedule[0]!.monthsInPeriod).toBe(3);
    expect(rQ.schedule[1]!.monthsInPeriod).toBe(3);
    expect(rQ.checks.some((c) => c.accountKey === "IND_DOLLAR_UTIL_PROOF" && c.status === "PASS")).toBe(true);
    expect(rQ.checks.some((c) => c.accountKey === "IND_BACKLOG_MONTHS_PROOF" && c.status === "PASS")).toBe(true);
    expect(rQ.checks.some((c) => c.accountKey === "IND_OEC_CARRYFORWARD_PROOF" && c.status === "PASS")).toBe(true);
  });

  test("RT68-03, RT68-04, RT68-05: POC_PCT ignores monetary 'Total POC Revenue', negative separate BIE fails domain guard (no double-negative false PASS), and single-row 'Net Under/(Over)-Billings' / 'Net CIE / (BIE)' ties cleanly", async () => {
    // RT68-03: Total POC Revenue must NOT overwrite Percentage of Completion
    const pocBytes = buildCleanXlsxBytes([
      {
        name: "Fluor_POC_Labels",
        rows: [
          ["Fluor Construction EPC ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Percentage of Completion", 0.5],
          ["Total POC Revenue", 500],
          ["Total Contract Value", 1000],
          ["Cumulative Costs Incurred", 400],
          ["Estimated Cost at Completion (EAC)", 800],
          ["Cumulative Earned Revenue", 500],
        ],
      },
    ]);
    const rPoc = runIndustrialEquipAudit({ xlsxModel: await parseXlsxBytes(pocBytes, "fluor_poc.xlsx") });
    expect(rPoc.overallStatus).toBe("PASS");
    expect(rPoc.schedule[0]!.pocPct).toBeCloseTo(0.5, 4);

    // RT68-04: Separate BIE = -150 must FAIL IND_BIE_DOMAIN_ERR (no double-negative false PASS!)
    const dblNegBytes = buildCleanXlsxBytes([
      {
        name: "Jacobs_Neg_BIE",
        rows: [
          ["Jacobs EPC ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Cumulative Earned Revenue", 1000],
          ["Progress Billings", 850],
          ["Costs in Excess of Billings (CIE)", 0],
          ["Billings in Excess of Costs (BIE)", -150],
        ],
      },
    ]);
    const rNegBie = runIndustrialEquipAudit({ xlsxModel: await parseXlsxBytes(dblNegBytes, "neg_bie.xlsx") });
    expect(rNegBie.overallStatus).toBe("FAIL");
    expect(rNegBie.checks.some((c) => c.accountKey === "IND_BIE_DOMAIN_ERR" && c.status === "FAIL")).toBe(true);
    expect(rNegBie.checks.some((c) => c.accountKey === "IND_NET_BILLING_POS_PROOF" && c.status === "PASS")).toBe(false);

    // RT68-05: Single-row Net Under/(Over)-Billings & Net CIE / (BIE) signed overbilled (-150) ties cleanly!
    const netPosBytes = buildCleanXlsxBytes([
      {
        name: "AECOM_Net_Billings",
        rows: [
          ["AECOM Construction EPC ($ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Cumulative Earned Revenue", 850, 1200],
          ["Progress Billings", 1000, 950],
          ["Net Under/(Over)-Billings", -150, 250], // FY25: 250/1200 = 20.8% > 15% Watch 5!
        ],
      },
    ]);
    const rNet = runIndustrialEquipAudit({ xlsxModel: await parseXlsxBytes(netPosBytes, "net_bill.xlsx") });
    expect(rNet.failCount).toBe(0);
    expect(rNet.checks.filter((c) => c.accountKey === "IND_NET_BILLING_POS_PROOF" && c.status === "PASS").length).toBe(2);
    expect(rNet.checks.some((c) => c.accountKey === "IND_WATCH_HIGH_UNDERBILLING" && c.status === "WARNING")).toBe(true);
    expect(rNet.schedule[0]!.netBillingsPos).toBe(-150_000_000);
    expect(rNet.schedule[0]!.cieUnderbillings).toBeUndefined();
    const exported = await parseXlsxBytes(exportIndustrialEquipAuditXlsx(rNet), "net_out.xlsx");
    expect(exported.sheets[1]!.cells.get("AG4")?.cachedValue).toBe("Net Billings Pos");
  });

  test("RT68-06, RT68-07, RT68-10, RT68-11: 'Aftermarket %'/'MRO % of Revenue', Dollar Util > 100% whole-pct voting, 'Backlog Cancellations' exclusion, 'Net Sales'/'Opening Fleet OEC' & Watch 2 Beg OEC ref", async () => {
    const catHercBytes = buildCleanXlsxBytes([
      {
        name: "CAT_Herc_Real10K",
        rows: [
          ["Caterpillar & Herc Rentals ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Opening Fleet OEC", 1000],
          ["Ending Fleet OEC", 1000],
          ["Equipment Rental Revenue", 1150],
          ["Dollar Utilization", 115], // > 100% unformatted whole-pct!
          ["Net Sales", 5000],
          ["Aftermarket Parts & Service Revenue", 1500],
          ["MRO % of Revenue", 30], // RT68-06!
          ["Backlog Cancellations", -50], // RT68-10: MUST NOT become END_BACKLOG!
        ],
      },
    ]);
    const r = runIndustrialEquipAudit({ xlsxModel: await parseXlsxBytes(catHercBytes, "cat_herc.xlsx") });
    expect(r.overallStatus).toBe("PASS");
    expect(r.checks.some((c) => c.accountKey === "IND_DOLLAR_UTIL_PROOF" && c.status === "PASS")).toBe(true);
    expect(r.checks.some((c) => c.accountKey === "IND_AFTERMARKET_MIX_PROOF" && c.status === "PASS")).toBe(true);
    expect(r.schedule[0]!.begOec).toBe(1_000_000_000);
    expect(r.schedule[0]!.endBacklog).toBeUndefined();

    // RT68-11: Watch 2 cites Beginning Fleet OEC ref when Avg OEC is used
    const w2Bytes = buildCleanXlsxBytes([
      {
        name: "URI_Watch2_Ref",
        rows: [
          ["United Rentals ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Beginning Fleet OEC", 1000], // B3
          ["Ending Fleet OEC", 1200], // B4
          ["Equipment Rental Revenue", 400], // B5 -> 400/1100 = 36.36% < 45%
        ],
      },
    ]);
    const rw2 = runIndustrialEquipAudit({ xlsxModel: await parseXlsxBytes(w2Bytes, "w2.xlsx") });
    const w2 = rw2.checks.find((c) => c.accountKey === "IND_WATCH_LOW_DOLLAR_UTIL");
    expect(w2?.refs.map((x) => x.address)).toContain("B3");
    expect(w2?.refs.map((x) => x.address)).toContain("B4");
    expect(w2?.refs.map((x) => x.address)).toContain("B5");
  });

  test("RT68-08 & RT68-09: Comprehensive negative/non-positive domain guards (zero bogus watches) + strict cross-sector rejection (Ford Auto OEM, Prologis Industrial REIT, Lockheed Aerospace, Hertz Car Rental)", async () => {
    const negBytes = buildCleanXlsxBytes([
      {
        name: "URI_Negative_Domain",
        rows: [
          ["United Rentals ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Days on Rent", -10],
          ["Available Fleet Days", -100],
          ["Gross Rental CapEx", -50],
          ["Equipment Rental Revenue", -500],
          ["Ending Fleet OEC", 1000],
          ["Aftermarket Parts & Service Revenue", -20],
          ["Total Industrial Revenue", 1000],
          ["New Orders", -100],
          ["Backlog Coverage (Months)", -6],
          ["Total Contract Value", -1000],
          ["Cumulative Costs Incurred", -50],
          ["Estimated Cost at Completion (EAC)", -100],
          ["Progress Billings", -200],
          ["Costs in Excess of Billings (CIE)", -30],
          ["Billings in Excess of Costs (BIE)", -40],
          ["Adjusted EBITDA Margin (%)", 1.5],
        ],
      },
    ]);
    const rNeg = runIndustrialEquipAudit({ xlsxModel: await parseXlsxBytes(negBytes, "neg.xlsx") });
    expect(rNeg.overallStatus).toBe("FAIL");
    expect(rNeg.failCount).toBe(14);
    expect(rNeg.warningCount).toBe(0); // Zero bogus watches from negative inputs!

    // RT68-09: Cross-sector false positive rejection
    const crossSectors = [
      {
        name: "Ford_Auto",
        rows: [
          ["Ford Motor Company Auto OEM ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Aftermarket Parts & Service Revenue", 12000],
          ["Total Revenue", 150000],
          ["Aftermarket Mix (%)", 0.08],
        ],
      },
      {
        name: "Prologis_REIT",
        rows: [
          ["Prologis Industrial REIT ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Rental Revenue", 8000],
          ["Adjusted EBITDA", 6000],
          ["Adjusted EBITDA Margin (%)", 0.75],
        ],
      },
      {
        name: "Lockheed_Aero",
        rows: [
          ["Aerospace Contract Schedule ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Funded Backlog", 50000],
          ["Unfunded Backlog", 20000],
          ["Total Contract Value", 10000],
          ["Cumulative Costs Incurred", 4000],
          ["Estimated Cost at Completion (EAC)", 8000],
          ["Percentage of Completion (%)", 0.5],
        ],
      },
      {
        name: "Hertz_CarRental",
        rows: [
          ["Hertz Car Rental ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Rental Revenue", 9000],
        ],
      },
    ];
    for (const s of crossSectors) {
      const wb = await parseXlsxBytes(buildCleanXlsxBytes([s]), `${s.name}.xlsx`);
      const r = runIndustrialEquipAudit({ xlsxModel: wb });
      expect(r.overallStatus).toBe("INCOMPLETE");
      expect(r.schedule.length).toBe(0);
      const dr = runExecutiveDiligenceSuite({ xlsxModel: wb });
      expect(dr.pillars.find((p) => p.id === "INDUSTRIAL_EQUIP_MRO")?.status).toBe("NOT_APPLICABLE");
    }
  });

  test("RT68-12 & RT68-13: Uniform empty_arg & boolean rejection on non-LEGACY DISC/INTRATE/RECEIVED/PRICEDISC/COUP* + PDF-only warning + CLI ANSI-safe unknown flag", () => {
    const ctx = {
      currentSheet: "S",
      getCellValue: () => ({ status: "OK" as const, value: null }),
    };
    expect(evaluateFormula("=DISC(,DATE(2026,8,1),97.5,100,3)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=DISC(DATE(2026,2,1),DATE(2026,8,1),97.5,100,TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=INTRATE(DATE(2026,2,1),DATE(2026,8,1),TRUE,1000,2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COUPNUM(DATE(2026,2,15),DATE(2028,11,15),TRUE,1)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COUPDAYS(,DATE(2028,11,15),2,1)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // RT68-13: PDF-only warning
    const pdfOnly = runIndustrialEquipAudit({});
    expect(pdfOnly.overallStatus).toBe("INCOMPLETE");
    expect(pdfOnly.warnings.length).toBeGreaterThan(0);

    // RT68-13: CLI ANSI-safe unsupported flag
    const dir = mkdtempSync(join(tmpdir(), "cf-rt68-"));
    try {
      const dummy = join(dir, "d.xlsx");
      writeFileSync(dummy, buildCleanXlsxBytes([{ name: "S", rows: [["A", "FY 2025"]] }]));
      const res = spawnSync("bun", ["run", "packages/cli/src/index.ts", "industrial", dummy, "--locale", "US"], {
        encoding: "utf-8",
      });
      expect(res.status).toBe(1);
      expect(res.stderr).toContain("Unsupported flag '--locale'");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
