import { describe, expect, test } from "bun:test";
import {
  buildAutoEvOemAuditMemoMarkdown,
  runAutoEvOemAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";
import { buildCleanXlsxBytes, evaluateFormula, exportAutoEvOemAuditXlsx, parseXlsxBytes } from "../../packages/xlsx/src/index.ts";

describe("Crossfoot Round 61 Red-Team Regression Suite (RT61-01 .. RT61-26)", () => {
  test("RT61-01 & RT61-02: Reverse-chronological SEC 10-K columns PASS carryforward; non-contiguous FY22->FY24 & 9M->9M do NOT false-fail", async () => {
    // 1. Reverse-chronological SEC 10-K: FY 2025 | FY 2024
    const revBytes = buildCleanXlsxBytes([
      {
        name: "Auto_10K",
        rows: [
          ["Meridian EV Motors (Vehicles in thousands)"],
          ["Metric", "FY 2025", "FY 2024"],
          ["Beginning Vehicle Inventory", 100, 80],
          ["Vehicles Produced", 2120, 1820],
          ["Vehicles Delivered", 2100, 1800],
          ["Ending Vehicle Inventory", 120, 100],
        ],
      },
    ]);
    const revWb = await parseXlsxBytes(revBytes, "rev10k.xlsx");
    const revRep = runAutoEvOemAudit({ xlsxModel: revWb });
    expect(revRep.overallStatus).toBe("PASS");
    const carry = revRep.checks.find((c) => c.accountKey === "AUTO_INV_CARRY_PROOF");
    expect(carry).toBeDefined();
    expect(carry?.status).toBe("PASS");
    expect(carry?.priorPeriod).toBe("FY 2024");
    expect(carry?.period).toBe("FY 2025");

    // 2. Non-contiguous FY 2022 | FY 2024 AND 9M 2024 | 9M 2025 -> NO false carryforward check
    const gapBytes = buildCleanXlsxBytes([
      {
        name: "Gap_Auto",
        rows: [
          ["Meridian EV Motors (Vehicles in thousands)"],
          ["Metric", "FY 2022", "FY 2024", "9M 2024", "9M 2025"],
          ["Beginning Vehicle Inventory", 50, 180, 100, 120],
          ["Vehicles Produced", 1050, 2020, 1500, 1600],
          ["Vehicles Delivered", 1000, 2000, 1480, 1580],
          ["Ending Vehicle Inventory", 100, 200, 120, 140],
        ],
      },
    ]);
    const gapWb = await parseXlsxBytes(gapBytes, "gap.xlsx");
    const gapRep = runAutoEvOemAudit({ xlsxModel: gapWb });
    expect(gapRep.overallStatus).toBe("PASS");
    expect(gapRep.checks.filter((c) => c.accountKey === "AUTO_INV_CARRY_PROOF").length).toBe(0);
  });

  test("RT61-03, RT61-04, RT61-05, RT61-06 & RT61-12: Unit scales, section reset, matcher collision isolation, dead regex fixes, annual capacity & non-auto rejection", async () => {
    // 1. Row-level "(in thousands)", section header scale isolation/reset, ex-credits, Total Auto Sales Revenue, Warranty Expense per Vehicle, (vehicles/year)
    const oemBytes = buildCleanXlsxBytes([
      {
        name: "EV_OEM",
        rows: [
          ["Apex EV Corp ($ in millions)"],
          ["Metric", "Q1 2025"],
          ["Automotive Revenue Summary (millions)"],
          ["Automotive Sales ex-Credits", 40000],
          ["ZEV Regulatory Credits", 2000],
          ["Total Automotive Sales Revenue", 42000],
          ["Automotive Cost of Revenues - Leasing", 1000],
          ["Automotive Cost of Revenues", 34000],
          ["Automotive Gross Margin ex-ZEV Regulatory Credits", 0.15],
          ["Operational Metrics"],
          ["Vehicles Delivered (in thousands)", 1000],
          ["Vehicle ASP ($/vehicle)", 40000],
          ["Vehicles Produced (in thousands)", 1000],
          ["Assembly Plant Capacity (vehicles/year, in thousands)", 4000],
          ["Plant Utilization Rate", 1.0],
          ["Ending Vehicle Inventory (in thousands)", 100],
          ["Ending Vehicle Inventory ($ in millions)", 3500],
          ["Ending Vehicle Inventory Days Supply", 9.125],
          ["Average Battery Pack Size (kWh)", 75],
          ["Installed Battery Pack Capacity (GWh)", 120],
          ["Battery Pack Cost per kWh ($/kWh)", 100],
          ["Total Battery Pack Cost ($ in millions)", 7500],
          ["Battery Pack Cost per Vehicle ($/veh)", 7500],
          ["Total Battery Deployed (MWh)", 75000],
          ["Warranty Provision", 1200],
          ["Warranty Expense per Vehicle ($/veh)", 1200],
        ],
      },
    ]);
    const oemWb = await parseXlsxBytes(oemBytes, "oem_matchers.xlsx");
    const oemRep = runAutoEvOemAudit({ xlsxModel: oemWb });
    expect(oemRep.failCount).toBe(0);
    expect(oemRep.checks.find((c) => c.accountKey === "AUTO_VEHICLE_REV_PROOF")?.status).toBe("PASS");
    expect(oemRep.checks.find((c) => c.accountKey === "AUTO_TOTAL_REV_PROOF")?.status).toBe("PASS");
    expect(oemRep.checks.find((c) => c.accountKey === "AUTO_GM_EX_CREDITS_PROOF")?.status).toBe("PASS");
    expect(oemRep.checks.find((c) => c.accountKey === "AUTO_PLANT_UTIL_PROOF")?.status).toBe("PASS");
    expect(oemRep.checks.find((c) => c.accountKey === "AUTO_BATTERY_PACK_PROOF")?.status).toBe("PASS");
    expect(oemRep.checks.find((c) => c.accountKey === "AUTO_GWH_DEPLOYED_PROOF")?.status).toBe("PASS");
    expect(oemRep.checks.find((c) => c.accountKey === "AUTO_DAYS_SUPPLY_PROOF")?.status).toBe("PASS");
    expect(oemRep.checks.find((c) => c.accountKey === "AUTO_WARRANTY_PER_VEH_PROOF")?.status).toBe("PASS");

    // 2. Non-automotive industrial, appliance & solar grid storage sheets MUST return INCOMPLETE
    for (const [sheetName, rows] of [
      [
        "Industrial",
        [
          ["Acme Industrial Manufacturing ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Units Produced", 1000],
          ["Installed Plant Capacity", 1250],
          ["Plant Utilization Rate", 0.8],
          ["Days of Supply", 45],
        ],
      ],
      [
        "Appliances",
        [
          ["Whirlpool Appliances ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Days of Supply", 75],
          ["Warranty Provision", 250],
        ],
      ],
      [
        "SolarGrid",
        [
          ["SolarGrid Storage Co ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Electricity Rate ($/kWh)", 0.14],
          ["Installed Battery Pack Capacity (GWh)", 120],
        ],
      ],
    ] as Array<[string, (string | number)[][]]>) {
      const nb = buildCleanXlsxBytes([{ name: sheetName, rows }]);
      const nw = await parseXlsxBytes(nb, `${sheetName}.xlsx`);
      expect(runAutoEvOemAudit({ xlsxModel: nw }).overallStatus).toBe("INCOMPLETE");
    }
  });

  test("RT61-07, RT61-08, RT61-09, RT61-10, RT61-11 & RT61-26: Synthesized Total Rev, ICE/Hybrid GWh guard, domain guards, whole-pct & signed warranty release", async () => {
    // 1. Omitted TOTAL_AUTO_REV synthesizes Auto Sales + ZEV Credits; negative GP fires credit dependency watch
    const noTotBytes = buildCleanXlsxBytes([
      {
        name: "NoTotRev",
        rows: [
          ["Meridian EV Motors ($ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Automotive Sales Revenue", 20000, 4500],
          ["ZEV Regulatory Credits", 2000, 500],
          ["Automotive Cost of Revenues", 18000, 5200],
          ["Total Automotive Gross Margin", 4000 / 22000, -200 / 5000],
        ],
      },
    ]);
    const noTotWb = await parseXlsxBytes(noTotBytes, "notot.xlsx");
    const noTotRep = runAutoEvOemAudit({ xlsxModel: noTotWb });
    expect(noTotRep.failCount).toBe(0);
    expect(noTotRep.checks.filter((c) => c.accountKey === "AUTO_GM_TOTAL_PROOF" && c.status === "PASS").length).toBe(2);
    const creditWatches = noTotRep.checks.filter((c) => c.accountKey === "AUTO_CREDIT_DEPENDENCY_WATCH");
    expect(creditWatches.length).toBe(2);
    expect(creditWatches.find((c) => c.period === "FY 2024")?.actual).toBeCloseTo(0.5, 4);

    // 2. ICE/Hybrid OEM (Toyota) without BEV Deliveries does NOT multiply 10M ICE vehicles by 75 kWh
    const iceBytes = buildCleanXlsxBytes([
      {
        name: "Toyota_ICE",
        rows: [
          ["Toyota Motor Corp (Vehicles in thousands)"],
          ["Metric", "FY 2025"],
          ["Vehicles Delivered", 10000],
          ["Average Battery Pack Size (kWh)", 75],
          ["Total Battery Deployed (GWh)", 15],
        ],
      },
    ]);
    const iceWb = await parseXlsxBytes(iceBytes, "ice.xlsx");
    const iceRep = runAutoEvOemAudit({ xlsxModel: iceWb });
    expect(iceRep.checks.filter((c) => c.accountKey === "AUTO_GWH_DEPLOYED_PROOF").length).toBe(0);

    // 3. Cross-row domain violations + negative warranty release does NOT fire spike watch
    const domBytes = buildCleanXlsxBytes([
      {
        name: "DomViol",
        rows: [
          ["Auto OEM ($ in millions, Vehicles in thousands)"],
          ["Metric", "FY 2025"],
          ["Vehicles Delivered", 1000],
          ["BEV Deliveries", 1500],
          ["Financed Vehicles", 1200],
          ["Total Automotive Revenue", 1000],
          ["ZEV Regulatory Credits", 1500],
          ["Automotive Cost of Revenues", 800],
          ["Warranty Provision", -3000],
        ],
      },
    ]);
    const domWb = await parseXlsxBytes(domBytes, "dom.xlsx");
    const domRep = runAutoEvOemAudit({ xlsxModel: domWb });
    expect(domRep.checks.some((c) => c.accountKey === "BEV_DELIVERIES_ERR" && c.status === "FAIL")).toBe(true);
    expect(domRep.checks.some((c) => c.accountKey === "FINANCED_VEHICLES_ERR" && c.status === "FAIL")).toBe(true);
    expect(domRep.checks.some((c) => c.accountKey === "ZEV_CREDITS_REV_ERR" && c.status === "FAIL")).toBe(true);
    expect(domRep.checks.some((c) => c.accountKey === "AUTO_WARRANTY_SPIKE_WATCH")).toBe(false);

    // 4. Whole-pct sub-1% (`0.5` -> `0.50%`) + standalone negative `-1.5` -> `-1.50%`
    const pctBytes = buildCleanXlsxBytes([
      {
        name: "PctNorm",
        rows: [
          ["Auto OEM ($ in millions, Vehicles in thousands)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Total Automotive Revenue", 1000, 1000],
          ["Automotive Cost of Revenues", 1015, 815],
          ["Total Automotive Gross Margin", -1.5, 18.5],
          ["Vehicles Delivered", 1000, 1000],
          ["BEV Deliveries", 5, 5],
          ["BEV Mix", 0.5, 0.5],
        ],
      },
    ]);
    const pctWb = await parseXlsxBytes(pctBytes, "pct.xlsx");
    const pctRep = runAutoEvOemAudit({ xlsxModel: pctWb });
    expect(pctRep.failCount).toBe(0);
    expect(pctRep.checks.filter((c) => c.accountKey === "AUTO_GM_TOTAL_PROOF" && c.status === "PASS").length).toBe(2);
    expect(pctRep.checks.filter((c) => c.accountKey === "AUTO_BEV_MIX_PROOF" && c.status === "PASS").length).toBe(2);
  });

  test("RT61-13: Deal-Room Pillar 42 cascade dedup respects materiality=0 and checks both trErr & vrErr candidates for GM", async () => {
    const casBytes = buildCleanXlsxBytes([
      {
        name: "Auto_Cascade",
        rows: [
          ["Meridian EV Motors ($ in millions, Vehicles in thousands)"],
          ["Metric", "FY 2025"],
          ["Vehicles Delivered", 2000],
          ["Vehicle ASP ($/vehicle)", 40000],
          ["Automotive Sales Revenue", 79000], // root break #1 (-1,000M vs 80,000M)
          ["ZEV Regulatory Credits", 2000],
          ["Automotive Leasing Revenue", 1000],
          ["Total Automotive Revenue", 82700], // independent break #2 (-300M vs 83,000M, +700M vs 82,000M)
          ["Automotive Cost of Revenues", 66000],
          ["Total Automotive Gross Margin", (83000 - 66000) / 83000], // matches true vrErr-corrected rev (83,000M)!
        ],
      },
    ]);
    const casWb = await parseXlsxBytes(casBytes, "cascade.xlsx");
    const deal = runExecutiveDiligenceSuite({ xlsxModel: casWb }, { materiality: 0 });
    const autoFlags = deal.redFlags.filter((f) => f.pillar === "AUTO_EV_OEM_ECON" && f.severity === "RED");
    const vehRevFlag = autoFlags.find((f) => f.title.includes("Vehicle Deliveries × ASP"));
    const totRevFlag = autoFlags.find((f) => f.title.includes("Total Automotive Revenue Bridge"));
    const gmFlag = autoFlags.find((f) => f.title.includes("Automotive Gross Margin Proof"));
    expect(vehRevFlag?.priority).toBe("CRITICAL");
    expect(totRevFlag?.priority).toBe("CRITICAL"); // NOT falsely demoted under materiality: 0!
    expect(gmFlag?.priority).toBe("HIGH"); // Properly demoted as cascading from true 83,000M revenue!
  });

  test("RT61-14, RT61-15, RT61-16, RT61-19, RT61-20 & RT61-24: CN¥/Unicode-minus/60d parsing, UNIT_PRICE currency warning, negative ZEV credits, memo bullets & exporter formula-injection neutralization", async () => {
    const cnyBytes = buildCleanXlsxBytes([
      {
        name: "=EV_CNY",
        rows: [
          ["BYD Mobility (CN¥ in millions, Vehicles in thousands)"],
          ["Metric", "2024 YTD", "H2 2025"],
          ["Vehicles Delivered", 1000, 1000],
          ["Vehicle ASP", "CN¥150,000", "CN¥150,000"],
          ["Automotive Sales Revenue", 150000, 150000],
          ["ZEV Regulatory Credits", -500, 1000],
          ["Total Automotive Revenue", 149500, 151000],
          ["Automotive Cost of Revenues", "−120,000", "−120,000"],
          ["Total Automotive Gross Margin", 29500 / 149500, 31000 / 151000],
          ["Ending Vehicle Inventory", 164.38, 164.38],
          ["Vehicle Days Supply", "60d", "30d"],
          ["Battery Pack Cost per kWh ($/kWh)", 100, 100],
          ["Average Battery Pack Size (kWh)", 75, 75],
          ["Battery Pack Cost per Vehicle", 7500, 7500],
          ["Vehicles Produced", 1000, 1000],
          ["Assembly Plant Capacity", 1250, 1250],
          ["Plant Utilization Rate", 0.8, 0.8],
        ],
      },
    ]);
    const cnyWb = await parseXlsxBytes(cnyBytes, "byd_cny.xlsx");
    const rep = runAutoEvOemAudit({ xlsxModel: cnyWb });
    expect(rep.currency).toBe("CNY");
    expect(rep.failCount).toBe(0);
    expect(rep.warnings.some((w) => w.includes("negative regulatory credits"))).toBe(true);
    expect(rep.warnings.some((w) => w.includes("specifies currency USD vs sheet currency CNY"))).toBe(true);
    expect(rep.warnings.some((w) => w.includes("ambiguous bare YTD"))).toBe(true);

    const md = buildAutoEvOemAuditMemoMarkdown(rep, { clientName: "BYD" });
    expect(md).toContain("**Latest Period:**");
    expect(md).toContain("**Total Auto Revenue:**");
    expect(md).toContain("**Assembly Plant Utilization:**");

    const exported = exportAutoEvOemAuditXlsx(rep, {
      clientName: "=1+1",
      engagementPeriod: "+cmd",
      preparedBy: "@SUM(1,2)",
      reviewer: "-1+1",
    });
    const expWb = await parseXlsxBytes(exported, "exp_auto.xlsx");
    const auditSheet = expWb.sheets.find((s) => s.name === "_Crossfoot_Auto_Audit")!;
    expect(auditSheet.cells.get("B2")?.cachedValue).toBe("'=1+1");
    expect(auditSheet.cells.get("B3")?.cachedValue).toBe("'+cmd");
    expect(auditSheet.cells.get("B4")?.cachedValue).toBe("'@SUM(1,2)");
    expect(auditSheet.cells.get("B5")?.cachedValue).toBe("'-1+1");
  });

  test("RT61-21 & RT61-22: ERF/ERFC boolean rejection parity & COMPLEX Excel scientific formatting", async () => {
    const emptyCtx = { currentSheet: "S", getCellValue: () => ({ status: "OK" as const, value: null }) };
    expect(evaluateFormula("=ERF(TRUE)", emptyCtx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=ERFC(TRUE)", emptyCtx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=ERF.PRECISE(FALSE)", emptyCtx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=ERFC.PRECISE(FALSE)", emptyCtx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COMPLEX(1E-10, 0)", emptyCtx)).toEqual({ status: "OK", value: "1E-10" });
    expect(evaluateFormula("=COMPLEX(1E20, 0)", emptyCtx)).toEqual({ status: "OK", value: "1E+20" });
    expect(evaluateFormula('=COMPLEX(0, 1E-10, "j")', emptyCtx)).toEqual({ status: "OK", value: "1E-10j" });
  });
});
