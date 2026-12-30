import { describe, expect, test } from "bun:test";
import {
  buildShippingLogisticsAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runShippingLogisticsAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  exportShippingLogisticsAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot Round 63 Red-Team Regression Suite (RT63-01 .. RT63-18)", () => {
  test("RT63-01, RT63-02, RT63-03 & RT63-06: $/1,000 RTM & $/thousand RTM divisor, BUNKER_SHARE >100%, (TEUs in 000s) volume/money isolation & explicit $0.06 on (cents/RTM)", async () => {
    // 1. $/1,000 RTM and $/thousand RTM -> divide by 1,000 (not multiply!)
    const bRtm = buildCleanXlsxBytes([
      {
        name: "Rail_1000RTM",
        rows: [
          ["Union Pacific Railroad ($ in millions, RTMs in billions)"],
          ["Metric", "FY 2025"],
          ["Revenue Ton-Miles (RTMs)", 400],
          ["Rail Yield per RTM ($/1,000 RTM)", 60],
          ["Railroad Freight Revenue", 24000],
        ],
      },
    ]);
    const rRtm = runShippingLogisticsAudit({ xlsxModel: await parseXlsxBytes(bRtm, "rtm1000.xlsx") });
    expect(rRtm.overallStatus).toBe("PASS");
    expect(rRtm.checks.find((c) => c.accountKey === "LOG_RAIL_RTM_REV_PROOF")?.status).toBe("PASS");

    // 2. Explicit "$0.06" on "(cents/RTM)" does NOT divide by 100 and emits a warning
    const bCents = buildCleanXlsxBytes([
      {
        name: "Rail_CentsOverride",
        rows: [
          ["CSX Railroad ($ in millions, RTMs in billions)"],
          ["Metric", "FY 2025"],
          ["Revenue Ton-Miles (RTMs)", 400],
          ["Rail Yield per RTM (cents/RTM)", "$0.06"],
          ["Railroad Freight Revenue", 24000],
        ],
      },
    ]);
    const rCents = runShippingLogisticsAudit({ xlsxModel: await parseXlsxBytes(bCents, "cents.xlsx") });
    expect(rCents.failCount).toBe(0);
    expect(rCents.warnings.some((w) => w.includes("conflicting with cents/RTM"))).toBe(true);

    // 3. BUNKER_SHARE > 100% (1.2 = 120% distressed charter) stays 120% (not 1.20%!)
    const bBunk = buildCleanXlsxBytes([
      {
        name: "Distressed_Tanker",
        rows: [
          ["Frontline Tanker ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Voyage Revenue", 100],
          ["Bunker Fuel Expenses", 120],
          ["Bunker Fuel % of Voyage Revenue", 1.2],
        ],
      },
    ]);
    const rBunk = runShippingLogisticsAudit({ xlsxModel: await parseXlsxBytes(bBunk, "bunk.xlsx") });
    expect(rBunk.failCount).toBe(0);
    expect(rBunk.checks.find((c) => c.accountKey === "LOG_BUNKER_SHARE_PROOF")?.status).toBe("PASS");

    // 4. (TEUs in 000s, USD in millions) & (TEUs in 000s) without money scale -> exact 1,000x TEU & no money spoof!
    const bZim = buildCleanXlsxBytes([
      {
        name: "ZIM_000s",
        rows: [
          ["ZIM Integrated Shipping (TEUs in 000s, USD in millions)"],
          ["Metric", "FY 2025"],
          ["TEU Volume", 3000],
          ["Average Freight Rate per TEU ($/TEU)", 2000],
          ["Container Freight Revenue", 6000],
        ],
      },
    ]);
    const rZim = runShippingLogisticsAudit({ xlsxModel: await parseXlsxBytes(bZim, "zim.xlsx") });
    expect(rZim.overallStatus).toBe("PASS");
    expect(rZim.checks.find((c) => c.accountKey === "LOG_TEU_FREIGHT_REV_PROOF")?.status).toBe("PASS");
  });

  test("RT63-04, RT63-05, RT63-07, RT63-08, RT63-09 & RT63-11: Operating>Available Days domain fail, Bunker % of Container Rev, ADV daily exclusion, Maersk FFE & labels, Voyage Expenses - Bunker sub-line & sub-header scale preservation", async () => {
    // 1. Operating Days > Available Days emits OPERATING_DAYS_ERR FAIL
    const bOp = buildCleanXlsxBytes([
      {
        name: "DaysViol",
        rows: [
          ["Nordic Shipping ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Vessel Ownership Days", 10000],
          ["Drydock and Off-Hire Days", 1000],
          ["Available Vessel Days", 9000],
          ["Operating Vessel Days", 12000],
        ],
      },
    ]);
    const rOp = runShippingLogisticsAudit({ xlsxModel: await parseXlsxBytes(bOp, "opdays.xlsx") });
    expect(rOp.checks.some((c) => c.accountKey === "OPERATING_DAYS_ERR" && c.status === "FAIL")).toBe(true);
    expect(rOp.schedule[0]?.fleetUtilizationPct).toBeUndefined();

    // 2. Hybrid Maersk FFE + Container Bunker % + Voyage Expenses - Bunker sub-line + Fleet Schedule ($ in thousands) + sub-header "Vessel Operating Metrics" + Total Fleet TCE ($/day)
    const bMaersk = buildCleanXlsxBytes([
      {
        name: "Maersk_FFE",
        rows: [
          ["Maersk Ocean Line (DKK in millions, FFEs in thousands)"],
          ["Metric", "FY 2025"],
          ["Total Container Volume (FFE)", 12000],
          ["Revenue per 40-ft Container (FFE)", 2500],
          ["Container Freight Revenue", 30000],
          ["Voyage Revenue", 5000],
          ["Voyage Expenses - Bunker", 1000],
          ["Voyage Expenses", 2000],
          ["Operating Vessel Days", 60000],
          ["Total Fleet Time Charter Equivalent ($/day)", 50000], // crossCcy USD vs DKK -> halted with warning!
          ["Bunker Fuel Expenses", 6000],
          ["Bunker Fuel % of Container Revenue", 0.2],
          ["Fleet Schedule (DKK in thousands)"],
          ["Vessel Operating Metrics"],
          ["Vessel Ownership Days", 65000],
          ["Vessel Operating Expenses", 520000],
          ["Vessel OPEX per Day", 8000],
        ],
      },
    ]);
    const rMaersk = runShippingLogisticsAudit({ xlsxModel: await parseXlsxBytes(bMaersk, "maersk.xlsx") });
    expect(rMaersk.failCount).toBe(0);
    expect(rMaersk.metrics.containerUnit).toBe("FFE");
    expect(rMaersk.checks.find((c) => c.accountKey === "LOG_TEU_FREIGHT_REV_PROOF")?.detail).toContain("FFE");
    expect(rMaersk.checks.find((c) => c.accountKey === "LOG_BUNKER_SHARE_PROOF")?.status).toBe("PASS");
    expect(rMaersk.checks.find((c) => c.accountKey === "LOG_VESSEL_OPEX_DAY_PROOF")?.status).toBe("PASS");
    expect(buildShippingLogisticsAuditMemoMarkdown(rMaersk)).toContain("/FFE");
    expect(rMaersk.warnings.some((w) => w.includes("cross-currency proof halted"))).toBe(true);

    // 3. Daily ADV parcel volume MUST NOT match annual PARCEL_VOLUME
    const bAdv = buildCleanXlsxBytes([
      {
        name: "UPS_ADV",
        rows: [
          ["UPS Parcel Express ($ in millions, packages in millions)"],
          ["Metric", "FY 2025"],
          ["Average Daily Package Volume (ADV)", 22.4],
          ["Parcel Revenue per Package", 14],
          ["Parcel Freight Revenue", 79000],
        ],
      },
    ]);
    const rAdv = runShippingLogisticsAudit({ xlsxModel: await parseXlsxBytes(bAdv, "adv.xlsx") });
    expect(rAdv.checks.some((c) => c.accountKey === "LOG_PARCEL_ADV_REV_PROOF")).toBe(false);
  });

  test("RT63-10, RT63-15, RT63-16 & RT63-18: Non-logistics Delta Air Lines/e-commerce/generic rejection, pure ocean OR watch suppression, 4-decimal sub-dollar yield & ton-to-CWT conversion", async () => {
    // 1. Delta Air Lines, ShopFast E-Commerce & Generic Ops MUST return INCOMPLETE
    for (const [name, rows] of [
      [
        "Delta",
        [
          ["Delta Air Lines ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Freight Revenue", 800],
          ["Operating Expenses", 700],
          ["Operating Ratio", 0.875],
        ],
      ],
      [
        "ShopFast",
        [
          ["ShopFast Co ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Total Revenue", 1000],
          ["Packages Delivered", 50],
          ["Operating Expenses", 900],
        ],
      ],
      [
        "GenericOps",
        [
          ["Generic Ops ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Total Revenue", 1000],
          ["Operating Expenses", 900],
          ["Operating Ratio", 0.9],
        ],
      ],
    ] as Array<[string, (string | number)[][]]>) {
      const nb = buildCleanXlsxBytes([{ name, rows }]);
      expect(runShippingLogisticsAudit({ xlsxModel: await parseXlsxBytes(nb, `${name}.xlsx`) }).overallStatus).toBe("INCOMPLETE");
    }

    // 2. Pure ocean carrier with no Operating Ratio row does NOT fire LOG_OR_DETERIORATION_WATCH
    const bOcean = buildCleanXlsxBytes([
      {
        name: "PureOcean",
        rows: [
          ["Star Bulk Shipping ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Voyage Revenue", 1000],
          ["Voyage Expenses", 200],
          ["Operating Vessel Days", 20000],
          ["Time Charter Equivalent ($/day)", 40000],
          ["Total Operating Expenses", 900],
        ],
      },
    ]);
    const rOcean = runShippingLogisticsAudit({ xlsxModel: await parseXlsxBytes(bOcean, "ocean.xlsx") });
    expect(rOcean.checks.some((c) => c.accountKey === "LOG_OR_DETERIORATION_WATCH")).toBe(false);

    // 3. 4-decimal sub-dollar rail yield ($0.0645/RTM) + ton-to-CWT (1 short ton = 20 CWT)
    const bYield = buildCleanXlsxBytes([
      {
        name: "Yield_Ton",
        rows: [
          ["Old Dominion LTL & Rail ($ in millions, RTMs in billions)"],
          ["Metric", "FY 2025"],
          ["Revenue Ton-Miles (RTMs)", 400],
          ["Rail Yield per RTM (cents/RTM)", 6.45],
          ["Railroad Freight Revenue", 25800],
        ],
      },
      {
        name: "LTL_Tons",
        rows: [
          ["XPO LTL Freight ($ in millions)"],
          ["Metric", "FY 2025"],
          ["LTL Total Tonnage (in thousands of tons)", 5000], // 5M tons = 100M CWT!
          ["LTL Revenue per CWT ($/CWT)", 30],
          ["Total Freight Revenue", 3000], // 100M CWT * $30 = $3,000M!
        ],
      },
    ]);
    const rYield = runShippingLogisticsAudit({ xlsxModel: await parseXlsxBytes(bYield, "yt.xlsx") });
    expect(rYield.overallStatus).toBe("PASS");
    expect(rYield.checks.find((c) => c.accountKey === "LOG_RAIL_RTM_REV_PROOF")?.detail).toContain("$0.0645/RTM");
    expect(rYield.checks.find((c) => c.accountKey === "LOG_LTL_CWT_REV_PROOF")?.status).toBe("PASS");
    const expXlsx = exportShippingLogisticsAuditXlsx(rYield);
    const expWb = await parseXlsxBytes(expXlsx, "exp_log.xlsx");
    const sched = expWb.sheets.find((s) => s.name === "_Crossfoot_Logistics_Sched")!;
    expect(sched.cells.get("T5")?.numFmt).toContain("0.0000");
  });

  test("RT63-12, RT63-13 & RT63-14: Deal-Room Pillar 44 cascades 1-orErr.actual, enforces exact revRef match, tightens pctTightTol & formats non-USD TCE currency", async () => {
    // 1. Reported OR=0.95 (wrong vs 0.60), OM=0.05 (consistent with reported 0.95) -> OM demotes to HIGH!
    const bOr = buildCleanXlsxBytes([
      {
        name: "OR_Casc",
        rows: [
          ["Nordic Shipping & Rail (EUR in millions)"],
          ["Metric", "FY 2025"],
          ["Voyage Revenue", 500],
          ["Voyage Expenses", 100],
          ["Operating Vessel Days", 10000],
          ["Time Charter Equivalent", 40000],
          ["Total Freight Revenue", 1000],
          ["Total Operating Expenses", 600],
          ["Freight Operating Ratio", 0.95], // root break
          ["Freight Operating Margin", 0.05], // consistent with reported OR 0.95 -> cascades!
        ],
      },
    ]);
    const dealOr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(bOr, "or.xlsx") });
    const logPillar = dealOr.pillars.find((p) => p.id === "SHIPPING_LOGISTICS")!;
    expect(logPillar.headline).toContain("€40.0K/d");
    expect(logPillar.headline).not.toContain("$40");
    const omFlag = dealOr.redFlags.find((f) => f.pillar === "SHIPPING_LOGISTICS" && f.title.includes("Operating Margin"));
    expect(omFlag?.priority).toBe("HIGH");

    // 2. Unrelated revenue cell (Container Rev=1000 broken vs 2000, Total Freight Rev=3000 DIFFERENT cell!) does NOT falsely demote Operating Ratio!
    const bRef = buildCleanXlsxBytes([
      {
        name: "Ref_Iso",
        rows: [
          ["Hybrid Logistics ($ in millions, TEUs in thousands)"],
          ["Metric", "FY 2025"],
          ["TEU Volume", 1000],
          ["Average Freight Rate per TEU ($/TEU)", 2000],
          ["Container Freight Revenue", 1000], // broken vs 2000
          ["Total Freight Revenue", 3000], // different cell!
          ["Total Operating Expenses", 1800],
          ["Freight Operating Ratio", 0.9], // broken vs 0.60, coincidentally 1800/2000=0.90 -> MUST stay CRITICAL!
        ],
      },
    ]);
    const dealRef = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(bRef, "ref.xlsx") });
    const orFlag = dealRef.redFlags.find((f) => f.pillar === "SHIPPING_LOGISTICS" && f.title.includes("Operating Ratio Proof"));
    expect(orFlag?.priority).toBe("CRITICAL");
  });
});
