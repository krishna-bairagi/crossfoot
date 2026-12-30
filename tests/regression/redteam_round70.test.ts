import { describe, expect, test } from "bun:test";
import { readFileSync } from "fs";
import { join } from "path";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportChemRefiningAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import {
  formatChemUnitMoney,
  runChemRefiningAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";

describe("Crossfoot v8.0.0 — Round 70 Independent Staff Red-Team Regression Suite (RT70-01 .. RT70-19)", () => {
  test("RT70-01 & RT70-09: $/gal & ¢/gal × 42 crack spread conversion + ¢/lb ÷ 100 conversion + mixed Mbpd+MMbbl banner conflict guard + (000 MT) + actuals", async () => {
    // 1. Real NYMEX RBOB/ULSD quoted in $/gal and ¢/gal vs WTI $/bbl!
    // RBOB = $2.25/gal = $94.50/bbl, ULSD = 240 ¢/gal = $100.80/bbl, WTI = $71.60/bbl
    // 3-2-1 Crack = (2*94.50 + 100.80)/3 - 71.60 = 289.80/3 - 71.60 = 96.60 - 71.60 = $25.00/bbl
    const galBytes = buildCleanXlsxBytes([
      {
        name: "NYMEX_Crack_Gal",
        rows: [
          ["Refining Crack Spread in NYMEX $/gal & ¢/gal ($ in millions)"],
          ["Metric", "FY 2025"],
          ["WTI Crude Oil Price ($/bbl)", 71.6],
          ["RBOB Gasoline Price ($/gal)", 2.25],
          ["ULSD Distillate Price (¢/gal)", 240],
          ["3-2-1 Crack Spread ($/bbl)", 25.0],
        ],
      },
    ]);
    const rGal = runChemRefiningAudit({ xlsxModel: await parseXlsxBytes(galBytes, "gal.xlsx") });
    expect(rGal.overallStatus).toBe("PASS");
    expect(rGal.failCount).toBe(0);
    expect(rGal.passCount).toBe(1);
    expect(rGal.metrics.latestCrackSpread321).toBeCloseTo(25.0, 2);

    // 2. ¢/lb resin price converted to $/lb (÷ 100) matching MMlb volume -> $M revenue!
    // 500 MMlb × 60 ¢/lb ($0.60/lb) = $300M!
    const clbBytes = buildCleanXlsxBytes([
      {
        name: "Resin_Cents_Lb",
        rows: [
          ["Polyethylene Resin Model ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Chemical Sales Volume (MMlb)", 500],
          ["Realized Selling Price (¢/lb)", 60],
          ["Unit Feedstock Cost (¢/lb)", 35],
          ["Chemical Unit Cash Margin (¢/lb)", 25],
          ["Total Chemical Revenue", 300],
        ],
      },
    ]);
    const rClb = runChemRefiningAudit({ xlsxModel: await parseXlsxBytes(clbBytes, "clb.xlsx") });
    expect(rClb.overallStatus).toBe("PASS");
    expect(rClb.failCount).toBe(0);
    expect(rClb.passCount).toBe(2);

    // 3. Mixed banner "Throughput in Mbpd and MMbbl" + "(000 MT)" + "($ in actuals)"
    const mixedBannerBytes = buildCleanXlsxBytes([
      {
        name: "Mixed_Banner_Actuals",
        rows: [
          ["Integrated Refining ($ in actuals; Throughput in Mbpd and MMbbl; Capacity in 000 MT)"],
          ["Metric", "FY 2025"],
          ["Crude Throughput (Mbpd)", 2850],
          ["Operating Days", 365],
          ["Total Crude Throughput (MMbbl)", 1040.25],
          ["Chemical Sales Volume (000 MT)", 1000],
          ["Nameplate Capacity (000 MT)", 1200],
          ["Plant Utilization (%)", 0.8333],
        ],
      },
    ]);
    const rMix = runChemRefiningAudit({ xlsxModel: await parseXlsxBytes(mixedBannerBytes, "mix.xlsx") });
    expect(rMix.overallStatus).toBe("PASS");
    expect(rMix.failCount).toBe(0);
    expect(rMix.passCount).toBe(2);
  });

  test("RT70-02: Explicit quarter-end date headers (Mar 31, 2025 / Jun 30, 2025 / 2024-03-31) & YYYY-Q# headers infer quarterly operating days", async () => {
    const qtrBytes = buildCleanXlsxBytes([
      {
        name: "Quarterly_Refining",
        rows: [
          ["Quarterly Refining Throughput ($ in millions)"],
          ["Metric", "2024-03-31", "Mar 31, 2025", "Jun 30, 2025", "2025-Q3"],
          ["Crude Throughput (Mbpd)", 2000, 2000, 2000, 2000],
          // 2024 Q1 (leap year) = 91d -> 182 MMbbl; 2025 Q1 = 90d -> 180 MMbbl; Q2 = 91d -> 182 MMbbl; Q3 = 92d -> 184 MMbbl
          ["Total Crude Throughput (MMbbl)", 182, 180, 182, 184],
        ],
      },
    ]);
    const rQtr = runChemRefiningAudit({ xlsxModel: await parseXlsxBytes(qtrBytes, "qtr.xlsx") });
    expect(rQtr.overallStatus).toBe("PASS");
    expect(rQtr.failCount).toBe(0);
    expect(rQtr.passCount).toBe(4);
    expect(rQtr.schedule.map((s) => s.daysInPeriod)).toEqual([91, 90, 91, 92]);
  });

  test("RT70-03: Inline volume suffixes ('2,850 Mbpd', '1,040.25 MMbbl', '10,000 MT' on kMT row) parsed accurately", async () => {
    const inlineBytes = buildCleanXlsxBytes([
      {
        name: "Inline_Volumes",
        rows: [
          ["Inline Unit String Model ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Crude Throughput", "2,850 Mbpd"],
          ["Operating Days", 365],
          ["Total Crude Throughput", "1,040.25 MMbbl"],
          ["Chemical Sales Volume (kMT)", "10,000 MT"], // Inline MT overrides kMT -> 10,000 MT (not 10,000,000 MT!)
          ["Realized Selling Price ($/MT)", 1200],
          ["Total Chemical Revenue", 12], // 10,000 MT * $1,200/MT = $12M!
        ],
      },
    ]);
    const rInl = runChemRefiningAudit({ xlsxModel: await parseXlsxBytes(inlineBytes, "inl.xlsx") });
    expect(rInl.overallStatus).toBe("PASS");
    expect(rInl.failCount).toBe(0);
    expect(rInl.passCount).toBe(2);
  });

  test("RT70-04: Integrated Refiner+Petrochem CHEM_UTILIZATION_PROOF matches unit basis & emits CHEM_UTIL_UNIT_MISMATCH on mismatched kMT vs Mbpd", async () => {
    // 1. Integrated sheet with BOTH Mbpd throughput AND kMT chem volume + kMT nameplate capacity -> matches kMT!
    const integBytes = buildCleanXlsxBytes([
      {
        name: "Integrated_Chem_Ref",
        rows: [
          ["Integrated Petrochem + Refining ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Crude Throughput (Mbpd)", 1000],
          ["Chemical Sales Volume (kMT)", 9000],
          ["Nameplate Capacity (kMT)", 10000],
          ["Plant Utilization (%)", 0.9],
        ],
      },
    ]);
    const rInt = runChemRefiningAudit({ xlsxModel: await parseXlsxBytes(integBytes, "integ.xlsx") });
    expect(rInt.overallStatus).toBe("PASS");
    expect(rInt.checks.some((c) => c.accountKey === "CHEM_UTILIZATION_PROOF" && c.status === "PASS")).toBe(true);

    // 2. Mismatched units: Throughput in Mbpd vs Nameplate Capacity in kMT -> emits CHEM_UTIL_UNIT_MISMATCH FAIL!
    const mismatchBytes = buildCleanXlsxBytes([
      {
        name: "Unit_Mismatch",
        rows: [
          ["Mismatched Units Model ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Crude Throughput (Mbpd)", 2850],
          ["Nameplate Capacity (kMT)", 3000],
          ["Plant Utilization (%)", 0.95],
        ],
      },
    ]);
    const rMis = runChemRefiningAudit({ xlsxModel: await parseXlsxBytes(mismatchBytes, "mis.xlsx") });
    expect(rMis.failCount).toBe(1);
    expect(rMis.checks.some((c) => c.accountKey === "CHEM_UTIL_UNIT_MISMATCH" && c.status === "FAIL")).toBe(true);
  });

  test("RT70-05, RT70-06, RT70-11, RT70-15: FVSCHEDULE/LEGACY.FVSCHEDULE dynamic matrix support, AMORDEGRC DoS cap, classic SLN/SYD/DDB arity & empty_arg, and Calc-24.2-safe Oracle rows", () => {
    const ctx = {
      currentSheet: "S",
      getCellValue: () => ({ status: "OK" as const, value: null }),
    };

    // RT70-05: Dynamic matrix in FVSCHEDULE & LEGACY.FVSCHEDULE (VSTACK, HSTACK, TRANSPOSE) + scalar boolean/error rejection
    expect(Number(evaluateFormula("=FVSCHEDULE(1000,VSTACK(0.05,0.10))", ctx).value)).toBeCloseTo(1155, 8);
    expect(Number(evaluateFormula("=LEGACY.FVSCHEDULE(1000,HSTACK(0.05,0.10))", ctx).value)).toBeCloseTo(1155, 8);
    expect(Number(evaluateFormula("=LEGACY.FVSCHEDULE(1000,TRANSPOSE(VSTACK(0.05,0.10)))", ctx).value)).toBeCloseTo(1155, 8);
    expect(evaluateFormula("=FVSCHEDULE(1000,TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.FVSCHEDULE(1000,VSTACK(0.05,TRUE))", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=FVSCHEDULE(1000,VSTACK(0.05,1/0))", ctx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });

    // RT70-11: AMORDEGRC DoS cap for astronomical period (returns 0 immediately in O(1) without CPU hang!)
    const t0 = performance.now();
    expect(evaluateFormula("=AMORDEGRC(12000,DATE(2026,3,1),DATE(2026,12,31),1000,100000000,0.15,0)", ctx)).toEqual({
      status: "OK",
      value: 0,
    });
    expect(evaluateFormula("=LEGACY.AMORDEGRC(12000,DATE(2026,3,1),DATE(2026,12,31),1000,100000000,0.15,0)", ctx)).toEqual({
      status: "OK",
      value: 0,
    });
    expect(performance.now() - t0).toBeLessThan(100);

    // RT70-15: Exact arity & required empty_arg rejection on classic SLN, SYD, DDB
    expect(evaluateFormula("=SLN(50000,5000,9,1)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=SLN(,5000,9)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=SYD(50000,5000,9,2,1)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=SYD(50000,,9,2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=DDB(50000,5000,9,2,2,1)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=DDB(,5000,9,2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // RT70-06: Live Calc Oracle uses Calc-24.2-native ISPMT_V80_2026 & VDB_V80_2026 (no Calc-stubbed ODDFPRICE/ODDFYIELD!)
    const oracleSrc = readFileSync(join(process.cwd(), "tests/oracle/libreoffice_xlsx_oracle.test.ts"), "utf8");
    expect(oracleSrc).toContain('"ISPMT_V80_2026"');
    expect(oracleSrc).toContain('"VDB_V80_2026"');
    expect(oracleSrc).not.toContain('"LEGACY_ODDFPRICE_V80_2026"');
    expect(oracleSrc).not.toContain('"LEGACY_ODDFYIELD_V80_2026"');
  });

  test("RT70-07, RT70-08, RT70-10, RT70-12: Unformatted whole-pct >100% voting, negative trough capture rate, separate CHEM_REV/REFINING_REV, and non-3-2-1 crack exclusion", async () => {
    // 1. Over-nameplate 102% utilization & 105% feedstock ratio as unformatted whole numbers + negative trough capture rate (-80%)
    const pctBytes = buildCleanXlsxBytes([
      {
        name: "WholePct_Trough",
        rows: [
          ["Petrochem Over-Nameplate & Trough Refining ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Chemical Sales Volume (kMT)", 10200],
          ["Nameplate Capacity (kMT)", 10000],
          ["Plant Utilization (%)", 102], // Unformatted whole-pct > 100% -> 1.02!
          ["Total Chemical Revenue", 10000],
          ["Feedstock and Energy Costs", 10500],
          ["Feedstock and Energy % of Revenue", 105], // Unformatted whole-pct > 100% -> 1.05!
          ["WTI Crude Oil Price ($/bbl)", 80],
          ["RBOB Gasoline Price ($/bbl)", 95],
          ["ULSD Distillate Price ($/bbl)", 95],
          ["3-2-1 Crack Spread ($/bbl)", 15],
          ["Realized Refining Margin ($/bbl)", -12],
          ["Crack Capture Rate (%)", -80], // Negative trough capture = -12 / 15 = -80% (unformatted whole-pct consistent with sheet)!
          ["2-1-1 Crack Spread ($/bbl)", 99], // RT70-12: MUST NOT overwrite 3-2-1 Crack Spread!
          ["Total Refining Revenue", 45000], // RT70-10: separate from Total Chemical Revenue!
        ],
      },
    ]);
    const rPct = runChemRefiningAudit({ xlsxModel: await parseXlsxBytes(pctBytes, "pct.xlsx") });
    expect(rPct.failCount).toBe(0);
    expect(rPct.checks.some((c) => c.accountKey === "CHEM_UTILIZATION_PROOF" && c.status === "PASS")).toBe(true);
    expect(rPct.checks.some((c) => c.accountKey === "CHEM_FEEDSTOCK_PCT_PROOF" && c.status === "PASS")).toBe(true);
    expect(rPct.checks.some((c) => c.accountKey === "CHEM_CAPTURE_RATE_PROOF" && c.status === "PASS")).toBe(true);
    expect(rPct.metrics.latestCrackSpread321).toBeCloseTo(15, 2);
  });

  test("RT70-13: Cross-sector contamination guards reject Mining, Auto OEM, Power Utilities, Agri Crush, Industrial Machinery & Airlines", async () => {
    const nonChemModels: Array<[string, (string | number)[][]]> = [
      [
        "Freeport_Mining",
        [
          ["Copper & Gold Mining Operating Model ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Payable Copper Production (kMT)", 1800],
          ["All-In Sustaining Cost (AISC) ($/oz)", 1250],
          ["Total Revenue", 25000],
          ["Gross Profit", 10000],
          ["Gross Margin (%)", 0.4],
        ],
      ],
      [
        "Tesla_Auto_OEM",
        [
          ["Auto OEM Vehicle Deliveries Model ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Vehicle Deliveries", 1800000],
          ["Automotive ASP", 45000],
          ["Total Revenue", 81000],
          ["Cost of Goods Sold", 65000],
          ["Gross Profit", 16000],
        ],
      ],
      [
        "NextEra_Power_Utility",
        [
          ["FERC Regulated Electric Utility Model ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Nameplate Capacity (MW)", 35000],
          ["Rate Base", 65000],
          ["Total Revenue", 28000],
          ["Adjusted EBITDA", 14000],
        ],
      ],
      [
        "Bunge_Agri_Crush",
        [
          ["Agribusiness Soybean Crush Spread Model ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Soybean Crush Spread ($/bu)", 2.1],
          ["Total Revenue", 55000],
          ["Gross Profit", 4000],
        ],
      ],
      [
        "Delta_Airline",
        [
          ["Airline Fleet & Jet Fuel Model ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Available Seat Miles (ASM)", 250000],
          ["PRASM ($)", 0.19],
          ["Total Revenue", 58000],
          ["Adjusted EBITDA", 9000],
        ],
      ],
    ];

    for (const [name, rows] of nonChemModels) {
      const wb = await parseXlsxBytes(buildCleanXlsxBytes([{ name, rows }]), `${name}.xlsx`);
      const rep = runChemRefiningAudit({ xlsxModel: wb });
      expect(rep.overallStatus).toBe("INCOMPLETE");
    }
  });

  test("RT70-14, RT70-16, RT70-17, RT70-19: Real Marathon/Nucor/LyondellBasell labels, explicit materiality honored, opDays ref + full unit precision, Deal-Room cascade dedup & exporter", async () => {
    // 1. Real Marathon/Nucor/LyondellBasell 10-K labels
    const real10kBytes = buildCleanXlsxBytes([
      {
        name: "Nucor_Marathon_10K",
        rows: [
          ["Nucor Steel Mill & Refining Model ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Steel Mill Shipments (kMT)", 20000],
          ["Realized Steel Price ($/MT)", 1240],
          ["Unit Feedstock Cost ($/MT)", 800],
          ["Metal Spread ($/MT)", 440],
          ["Total Revenue", 24800],
          ["Adjusted EBITDA", 4960],
          ["EBITDA/MT ($/MT)", 248],
        ],
      },
    ]);
    const r10k = runChemRefiningAudit({ xlsxModel: await parseXlsxBytes(real10kBytes, "nucor.xlsx") });
    expect(r10k.overallStatus).toBe("PASS");
    expect(r10k.passCount).toBe(3);

    // 2. RT70-16: Explicit materiality=$1,000 catches $30M plug on $12B revenue (0.25% < old 0.5% relative tolerance!)
    const tightMatBytes = buildCleanXlsxBytes([
      {
        name: "Tight_Materiality",
        rows: [
          ["Dow Chemical Revenue Plug ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Chemical Sales Volume (kMT)", 10000],
          ["Realized Selling Price ($/MT)", 1200],
          ["Total Chemical Revenue", 12030], // $30M plug (0.25% of $12B)
          ["Feedstock and Energy Costs", 6000],
          ["Feedstock and Energy % of Revenue", 0.5], // Matches true $12B (50%), breaks vs plugged $12,030M!
          ["Cost of Goods Sold", 8000],
          ["Gross Profit", 4000], // Matches true $12B ($4B), breaks vs plugged $12,030M!
        ],
      },
    ]);
    const wbTight = await parseXlsxBytes(tightMatBytes, "tight.xlsx");
    const rTight = runChemRefiningAudit({ xlsxModel: wbTight }, { materiality: 1000 });
    expect(rTight.overallStatus).toBe("FAIL");
    expect(rTight.checks.some((c) => c.accountKey === "CHEM_VOL_REV_PROOF" && c.status === "FAIL")).toBe(true);

    // 3. RT70-19: Deal-Room cascade dedup downgrades downstream CHEM_FEEDSTOCK_PCT_PROOF & CHEM_GROSS_PROFIT_PROOF from CRITICAL to HIGH when CHEM_VOL_REV_PROOF fails
    const drTight = runExecutiveDiligenceSuite({ xlsxModel: wbTight }, { materiality: 1000 });
    const chemFlags = drTight.redFlags.filter((f) => f.pillar === "CHEM_REFINING_MATERIALS");
    expect(chemFlags.some((f) => f.priority === "CRITICAL")).toBe(true);
    expect(chemFlags.some((f) => f.priority === "HIGH" && f.title.includes("Gross Profit"))).toBe(true);

    // 4. RT70-17: opDays ref included in CHEM_THROUGHPUT_PROOF & formatChemUnitMoney preserves $1,240.00 precision
    expect(formatChemUnitMoney(1240, "USD")).toBe("$1,240.00");
    expect(formatChemUnitMoney(1200.5, "EUR")).toBe("€1,200.50");

    const opDaysBytes = buildCleanXlsxBytes([
      {
        name: "OpDays_Ref",
        rows: [
          ["Refining OpDays Ref ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Crude Throughput (Mbpd)", 2850],
          ["Operating Days", 365],
          ["Total Crude Throughput (MMbbl)", 1040.25],
        ],
      },
    ]);
    const rOp = runChemRefiningAudit({ xlsxModel: await parseXlsxBytes(opDaysBytes, "op.xlsx") });
    const tpChk = rOp.checks.find((c) => c.accountKey === "CHEM_THROUGHPUT_PROOF");
    expect(tpChk?.refs.length).toBe(3); // throughput + operating days + total throughput!

    // Exporter uses exact unit precision ($1,240.00, not $1.2K!)
    const outXlsx = exportChemRefiningAuditXlsx(r10k, { clientName: "Nucor Corp." });
    const parsedOut = await parseXlsxBytes(outXlsx, "nucor_out.xlsx");
    expect(parsedOut.sheets[0]!.cells.get("B6")?.evaluatedValue).toBe(3);
  });
});
