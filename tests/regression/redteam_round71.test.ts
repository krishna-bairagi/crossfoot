import { describe, expect, test } from "bun:test";
import { readFileSync } from "fs";
import { join } from "path";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportMarketplaceGigAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import {
  runExecutiveDiligenceSuite,
  runMarketplaceGigAudit,
} from "../../packages/core/src/index.ts";

describe("Crossfoot v8.1.0 — Round 71 Independent Staff Red-Team Regression Suite (RT71-01 .. RT71-14)", () => {
  test("RT71-01 & RT71-02: Real Etsy (GMS), Instacart (GTV), DoorDash (GOV per Order), Airbnb (ADR + Nights & Experiences Booked) & MercadoLibre (GMV + TPV) 10-K models PASS", async () => {
    // 1. Etsy GMS
    const etsyBytes = buildCleanXlsxBytes([
      {
        name: "Etsy_10K",
        rows: [
          ["Etsy Marketplace ($ in millions, Active Buyers in millions)"],
          ["Metric", "FY 2025"],
          ["Gross Merchandise Sales (GMS)", 12590],
          ["Active Buyers", 95.5],
          ["Net Revenue", 2808],
          ["Take Rate (%)", 0.223],
        ],
      },
    ]);
    const rEtsy = runMarketplaceGigAudit({ xlsxModel: await parseXlsxBytes(etsyBytes, "etsy.xlsx") });
    expect(rEtsy.overallStatus).toBe("PASS");
    expect(rEtsy.passCount).toBe(1);

    // 2. Instacart GTV + DoorDash GOV per Order
    const icBytes = buildCleanXlsxBytes([
      {
        name: "Instacart_10K",
        rows: [
          ["Instacart Grocery Marketplace ($ in millions, Orders in millions)"],
          ["Metric", "FY 2025"],
          ["Total Orders", 295],
          ["Average Basket Size ($)", 113.39],
          ["Gross Transaction Value (GTV)", 33450],
          ["Net Revenue", 3378],
          ["Net Take Rate (%)", 0.101],
        ],
      },
    ]);
    const rIc = runMarketplaceGigAudit({ xlsxModel: await parseXlsxBytes(icBytes, "ic.xlsx") });
    expect(rIc.overallStatus).toBe("PASS");
    expect(rIc.passCount).toBe(2);

    // 3. Airbnb with ADR (NOT falsely rejected as hotel!)
    const abnbBytes = buildCleanXlsxBytes([
      {
        name: "Airbnb_10K",
        rows: [
          ["Airbnb Bookings ($ in millions, Nights and Experiences Booked in millions)"],
          ["Metric", "FY 2025"],
          ["Nights and Experiences Booked", 491],
          ["ADR ($)", 166],
          ["Gross Booking Value (GBV)", 81506],
          ["Net Revenue", 11100],
          ["Net Take Rate (%)", 0.1362],
        ],
      },
    ]);
    const rAbnb = runMarketplaceGigAudit({ xlsxModel: await parseXlsxBytes(abnbBytes, "abnb.xlsx") });
    expect(rAbnb.overallStatus).toBe("PASS");
    expect(rAbnb.passCount).toBe(2);

    // 4. MercadoLibre with BOTH GMV & TPV (NOT falsely rejected as pure payments!)
    const meliBytes = buildCleanXlsxBytes([
      {
        name: "MercadoLibre_10K",
        rows: [
          ["MercadoLibre Commerce ($ in millions)"],
          ["Metric", "FY 2025"],
          ["GMV", 51400],
          ["Total Payment Volume (TPV)", 196700],
          ["Net Revenue", 20777],
          ["Net Take Rate (%)", 0.4042],
        ],
      },
    ]);
    const rMeli = runMarketplaceGigAudit({ xlsxModel: await parseXlsxBytes(meliBytes, "meli.xlsx") });
    expect(rMeli.overallStatus).toBe("PASS");
    expect(rMeli.passCount).toBe(1);
  });

  test("RT71-03 & RT71-04: Uber 'Trips per MAPC per Month' (3x/12x fixed) + simultaneous monthly/annual frequency + DoorDash Contribution Margin (% of Net Revenue) vs (% of GMV)", async () => {
    const uberFreqBytes = buildCleanXlsxBytes([
      {
        name: "Uber_Freq",
        rows: [
          ["Uber Mobility & Delivery ($ in millions, Trips in millions, MAPCs in millions)"],
          ["Metric", "Q4 2024", "FY 2025"],
          ["Completed Trips", 3068, 11273],
          ["Ending MAPCs", 171, 171],
          ["Trips per MAPC per Month", 5.98, 5.49], // Q4: 3068/171/3 = 5.98; FY: 11273/171/12 = 5.49
          ["Annualized Order Frequency", 71.77, 65.92], // Q4: 3068/171*4 = 71.77; FY: 11273/171 = 65.92
        ],
      },
    ]);
    const rFreq = runMarketplaceGigAudit({ xlsxModel: await parseXlsxBytes(uberFreqBytes, "uber_freq.xlsx") });
    expect(rFreq.overallStatus).toBe("PASS");
    expect(rFreq.passCount).toBe(4); // BOTH monthly AND annualized verified in BOTH periods!

    // RT71-04: DoorDash Contribution Margin (%) = 48.5% of Net Revenue alongside Contribution Profit (% of GMV) = 6.5%!
    const dashBytes = buildCleanXlsxBytes([
      {
        name: "DoorDash_Contrib",
        rows: [
          ["DoorDash Marketplace ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Marketplace GOV", 80000],
          ["Net Revenue", 10722],
          ["Contribution Profit", 5200],
          ["Contribution Margin (%)", 0.485], // % of Net Revenue!
          ["Contribution Profit (% of GOV)", 0.065], // % of GOV!
        ],
      },
    ]);
    const rDash = runMarketplaceGigAudit({ xlsxModel: await parseXlsxBytes(dashBytes, "dash.xlsx") });
    expect(rDash.overallStatus).toBe("PASS");
    expect(rDash.passCount).toBe(2);
    expect(rDash.checks.some((c) => c.accountKey === "MKT_CONTRIB_REV_PCT_PROOF" && c.status === "PASS")).toBe(true);
    expect(rDash.checks.some((c) => c.accountKey === "MKT_CONTRIB_GMV_PCT_PROOF" && c.status === "PASS")).toBe(true);
  });

  test("RT71-05: Scale traps — ($B), ($000s), 'Deliveries in thousands', 'Orders (in millions)', and currency-free '(in thousands, except per-order)'", async () => {
    // 1. Gross Bookings ($B) & ($000s) override ($ in millions) banner
    const bScaleBytes = buildCleanXlsxBytes([
      {
        name: "Mixed_Billions_Banner",
        rows: [
          ["Marketplace Model ($ in millions), Orders (in millions), MAPCs (in millions)"],
          ["Metric", "FY 2025"],
          ["Completed Orders", 2800],
          ["Average Order Value ($)", 36],
          ["Gross Bookings ($B)", 100.8], // $100.8B!
          ["Net Revenue", 17136], // $17.136B
          ["Net Take Rate (%)", 0.17],
        ],
      },
    ]);
    const rB = runMarketplaceGigAudit({ xlsxModel: await parseXlsxBytes(bScaleBytes, "bscale.xlsx") });
    expect(rB.overallStatus).toBe("PASS");
    expect(rB.passCount).toBe(2);

    // 2. "Deliveries in thousands" does NOT pollute money scale + currency-free "(in thousands, except per-order)" scales both money & orders
    const delivBytes = buildCleanXlsxBytes([
      {
        name: "Delivery_Neutral_Scale",
        rows: [
          ["Food Delivery Platform (in thousands, except per-order)"],
          ["Metric", "FY 2025"],
          ["Total Deliveries", 2000], // 2M deliveries
          ["Average Order Value ($)", 35],
          ["GMV", 70000], // $70M
          ["Contribution Profit", 4200], // $4.2M
          ["Contribution Profit per Order", 2.1], // $2.10/order
        ],
      },
    ]);
    const rDeliv = runMarketplaceGigAudit({ xlsxModel: await parseXlsxBytes(delivBytes, "deliv.xlsx") });
    expect(rDeliv.overallStatus).toBe("PASS");
    expect(rDeliv.passCount).toBe(2);
  });

  test("RT71-06: Strict cross-sector contamination rejection (Mobile Gaming, B2B SaaS spelled out, Parcel/Freight Logistics, Retail Store Count, Auto OEM)", async () => {
    const nonMktModels: Array<[string, (string | number)[][]]> = [
      [
        "Roblox_Gaming",
        [
          ["Mobile Gaming Platform ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Gross Bookings", 4200],
          ["DAU (millions)", 85],
          ["ARPDAU ($)", 12.5],
        ],
      ],
      [
        "SaaS_Spelled_Out",
        [
          ["Enterprise Cloud Software — Annual Recurring Revenue ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Gross Bookings", 500],
          ["Beginning Active Customers", 1000],
          ["New Active Customers", 250],
          ["Churned Active Customers", 50],
          ["Ending Active Customers", 1200],
        ],
      ],
      [
        "UPS_Parcel_Freight",
        [
          ["Parcel Express & Freight Logistics ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Total Deliveries", 5000],
          ["Net Revenue", 90000],
          ["Variable Fulfillment Costs", 60000],
          ["Contribution Profit", 30000],
        ],
      ],
      [
        "Target_Retail_Stores",
        [
          ["Omnichannel Retail ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Store Count", 1950],
          ["Comparable Sales Growth (%)", 0.03],
          ["Completed Orders", 1000],
          ["Average Order Value ($)", 50],
          ["GMV", 50000],
        ],
      ],
      [
        "Rivian_Auto_OEM",
        [
          ["EV Automotive OEM ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Vehicle Deliveries", 50000],
          ["Total Revenue", 4500],
          ["Variable Direct Costs", 4200],
          ["Contribution Profit", 300],
        ],
      ],
    ];

    for (const [name, rows] of nonMktModels) {
      const wb = await parseXlsxBytes(buildCleanXlsxBytes([{ name, rows }]), `${name}.xlsx`);
      expect(runMarketplaceGigAudit({ xlsxModel: wb }).overallStatus).toBe("INCOMPLETE");
    }
  });

  test("RT71-07, RT71-08, RT71-09, RT71-10: Label steal guards, parenthesized (% of GMV), whole-pct (1.0, 1.5] fix, negative Beg/New MAPCs domain guards, Weak Contrib actual, & '20.0x'/'$2.50/order' parsing", async () => {
    // 1. Cancelled Orders / Reactivated MAPCs / Gross Rev excluding Incentives / parenthesized (% of GMV) / text "20.0x" & "$2.50/order"
    const labelBytes = buildCleanXlsxBytes([
      {
        name: "Label_Guards_And_Text",
        rows: [
          ["Marketplace Label Guards ($ in millions, Orders in millions, MAPCs in millions)"],
          ["Metric", "FY 2025"],
          ["Cancelled Orders", 50], // MUST NOT steal ORDERS!
          ["Completed Orders", 2000],
          ["Average Order Value ($)", "$35.00/order"], // RT71-10 text suffix!
          ["Mobility Gross Bookings", 40000], // Segment prio 1 < Total prio 3!
          ["Total Gross Bookings (GMV)", 70000],
          ["Gross Marketplace Revenue", 14000],
          ["Merchant Incentives", 2100],
          ["Gross Revenue excluding Incentives", 11900], // Maps to NET_REV, NOT GROSS_REV!
          ["Net Revenue (% of GMV)", 0.17], // Parenthesized (% of GMV)!
          ["Reactivated MAPCs", 10], // MUST NOT steal END_CONSUMERS!
          ["Ending Active Consumers", 100],
          ["Order Frequency", "20.0x"], // RT71-10 "20.0x"!
          ["Variable Fulfillment Costs", 6900],
          ["Contribution Profit", 5000],
          ["Contribution Profit per Order", "$2.50/order"], // RT71-10 "$2.50/order"!
          ["Sales & Marketing Expense", 2800],
          ["Sales & Marketing (% of GMV)", 0.04],
          ["Adjusted EBITDA", 2100],
          ["Adjusted EBITDA (% of GMV)", 0.03],
          ["Adjusted EBITDA Margin (% of Gross Revenue)", 0.15], // MUST NOT hijack EBITDA_REV_PCT!
        ],
      },
    ]);
    const rLbl = runMarketplaceGigAudit({ xlsxModel: await parseXlsxBytes(labelBytes, "lbl.xlsx") });
    expect(rLbl.overallStatus).toBe("PASS");
    expect(rLbl.failCount).toBe(0);
    expect(rLbl.passCount).toBe(8);

    // 2. RT71-08: Unformatted whole-pct 1.2 (%) in dead zone (1.0, 1.5]
    const deadZoneBytes = buildCleanXlsxBytes([
      {
        name: "WholePct_DeadZone",
        rows: [
          ["Thin Margin Marketplace ($ in millions)"],
          ["Metric", "FY 2025"],
          ["GMV", 100000],
          ["Contribution Profit", 1200],
          ["Contribution Margin (% of GMV)", 1.2], // 1.2% unformatted whole-pct!
          ["Adjusted EBITDA", -400],
          ["Adjusted EBITDA (% of GMV)", -0.4], // -0.4% consistent with sheet whole-pct vote!
        ],
      },
    ]);
    const rDz = runMarketplaceGigAudit({ xlsxModel: await parseXlsxBytes(deadZoneBytes, "dz.xlsx") });
    expect(rDz.failCount).toBe(0);
    expect(rDz.checks.some((c) => c.accountKey === "MKT_CONTRIB_GMV_PCT_PROOF" && c.status === "PASS")).toBe(true);
    expect(rDz.checks.some((c) => c.accountKey === "MKT_EBITDA_GMV_PCT_PROOF" && c.status === "PASS")).toBe(true);

    // 3. RT71-09: Negative Beginning/New MAPCs FAIL domain guards & Weak Contrib reports offending CPO (-$0.50/order) when CM% >= 2%
    const domBytes = buildCleanXlsxBytes([
      {
        name: "Domain_And_Watch",
        rows: [
          ["Marketplace Domain Guards ($ in millions, Orders in millions, MAPCs in millions)"],
          ["Metric", "FY 2025"],
          ["Beginning MAPCs", -100],
          ["New MAPCs", -20],
          ["Churned MAPCs", 10],
          ["Ending MAPCs", 50],
          ["GMV", 10000],
          ["Contribution Profit per Order", -0.5],
          ["Contribution Margin (% of GMV)", 0.03], // >= 2%, so CPO (-$0.50) triggered watch!
        ],
      },
    ]);
    const rDom = runMarketplaceGigAudit({ xlsxModel: await parseXlsxBytes(domBytes, "dom.xlsx") });
    expect(rDom.checks.some((c) => c.accountKey === "MKT_BEG_MAPC_DOMAIN_ERR" && c.status === "FAIL")).toBe(true);
    expect(rDom.checks.some((c) => c.accountKey === "MKT_NEW_MAPC_DOMAIN_ERR" && c.status === "FAIL")).toBe(true);
    const weakWatch = rDom.checks.find((c) => c.accountKey === "MKT_WATCH_WEAK_CONTRIB");
    expect(weakWatch?.unit).toBe("UNIT_MONEY");
    expect(weakWatch?.actual).toBe(-0.5);
  });

  test("RT71-11, RT71-12, RT71-13, RT71-14: Deal-Room exact prior-period carryforward dedup, PMT tiny-rate limit, NPV single-cell text & matrix rate, 59-Pillar tooltip & 28-col export", async () => {
    // RT71-11: Q1 2025 rollforward FAIL MUST NOT downgrade independent FY 2025 carryforward FAIL!
    const crossSeriesBytes = buildCleanXlsxBytes([
      {
        name: "CrossSeries_Carry",
        rows: [
          ["Marketplace Carryforward ($ in millions, MAPCs in millions)"],
          ["Metric", "FY 2024", "Q1 2025", "FY 2025"],
          ["Beginning MAPCs", 100, 120, 130], // FY 2025 Beg=130 != FY 2024 End=120 -> independent CRITICAL carryforward break!
          ["New MAPCs", 30, 10, 40],
          ["Churned MAPCs", 10, 5, 20],
          ["Ending MAPCs", 120, 999, 150], // Q1 2025 rollforward FAILS (125 != 999), FY 2024 & FY 2025 PASS!
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(crossSeriesBytes, "cs.xlsx") });
    const mktFlags = dr.redFlags.filter((f) => f.pillar === "MARKETPLACE_GIG_ECON");
    const carryFlag = mktFlags.find((f) => f.title.includes("Carryforward"));
    expect(carryFlag?.priority).toBe("CRITICAL");

    // RT71-12 & RT71-13: PMT / LEGACY.PMT tiny-rate limit + NPV single-cell text ref skip + multi-element matrix rate error
    const cellCtx = {
      currentSheet: "S",
      getCellValue: (_s: string, col: number, row: number) =>
        col === 1 && row === 1 ? { status: "OK" as const, value: "txt" } : { status: "OK" as const, value: null },
    };
    expect(Number(evaluateFormula("=PMT(1e-16,10,1000)", cellCtx).value)).toBeCloseTo(-100, 8);
    expect(Number(evaluateFormula("=LEGACY.PMT(1e-16,10,1000)", cellCtx).value)).toBeCloseTo(-100, 8);
    expect(Number(evaluateFormula("=NPV(0.1,A1,200)", cellCtx).value)).toBeCloseTo(200 / 1.1, 8);
    expect(Number(evaluateFormula("=LEGACY.NPV(0.1,A1,200)", cellCtx).value)).toBeCloseTo(200 / 1.1, 8);
    expect(evaluateFormula("=LEGACY.NPV(VSTACK(0.1,0.2),100,200)", cellCtx)).toEqual({
      status: "ERROR",
      errorCode: "#VALUE!",
    });

    // RT71-14: index.html tooltip says >=59-Pillar & exporter includes EBITDA % Net Rev + Contrib Margin % Net Rev (28 cols)
    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
    expect(html).toMatch(/(?:59|[6-9]\d)-Pillar Institutional IC Deal-Room/);
    expect(html).not.toContain("58-Pillar Institutional IC Deal-Room");

    const expRep = runMarketplaceGigAudit({
      xlsxModel: await parseXlsxBytes(
        buildCleanXlsxBytes([
          {
            name: "Exp_28Col",
            rows: [
              ["Marketplace Export ($ in millions)"],
              ["Metric", "FY 2025"],
              ["GMV", 50000],
              ["Net Revenue", 10000],
              ["Contribution Profit", 5000],
              ["Contribution Margin (%)", 0.5],
              ["Adjusted EBITDA", 2000],
              ["Adjusted EBITDA Margin (%)", 0.2],
            ],
          },
        ]),
        "exp28.xlsx",
      ),
    });
    const outXlsx = exportMarketplaceGigAuditXlsx(expRep, { clientName: "Etsy Inc." });
    const parsedOut = await parseXlsxBytes(outXlsx, "exp28_out.xlsx");
    const sched = parsedOut.sheets.find((s) => s.name === "_Crossfoot_Mkt_Sched")!;
    expect(sched.cells.get("AA4")?.cachedValue).toBe("EBITDA % Net Rev");
    expect(sched.cells.get("AA5")?.cachedValue).toBeCloseTo(0.2, 6);
  });
});
