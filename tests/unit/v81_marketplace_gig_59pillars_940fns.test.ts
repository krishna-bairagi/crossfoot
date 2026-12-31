import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "fs";
import { tmpdir } from "os";
import { join } from "path";
import { spawnSync } from "child_process";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportMarketplaceGigAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import {
  buildMarketplaceGigAuditMemoMarkdown,
  CROSSFOOT_VERSION,
  runExecutiveDiligenceSuite,
  runMarketplaceGigAudit,
} from "../../packages/core/src/index.ts";

describe("Crossfoot v8.1.0 — Commercial Engine #59 E-Commerce Marketplaces, Ride-Sharing, Food Delivery & Gig Platforms + 59-Pillar Deal-Room + 940 Canonical Functions", () => {
  test("Institutional Ride-Share / Delivery (Uber / DoorDash) 2-period PASS: Orders×AOV=GMV, Gross/Net Take Rate, Incentives Waterfall, MAPCs Rollforward & Carryforward, Order Frequency, Contribution/Order, S&M/GMV & Adj EBITDA % GMV + Breaks + 5 AMBER Watches", async () => {
    const uberBytes = buildCleanXlsxBytes([
      {
        name: "Uber_DoorDash_Model",
        rows: [
          ["Uber / DoorDash Two-Sided Marketplace Model ($ in millions, Orders in millions, MAPCs in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Completed Orders", 2400, 2800], // 2.4B, 2.8B orders
          ["Average Order Value ($)", 35, 36], // $35, $36 AOV
          ["Gross Bookings (GMV)", 84000, 100800], // $84B, $100.8B
          ["Gross Marketplace Revenue", 16800, 21168], // 20%, 21% gross take rate
          ["Gross Take Rate (%)", 0.2, 0.21],
          ["Driver and Consumer Incentives", 3360, 4032], // 4% of GMV, 20% of Gross Rev
          ["Net Revenue", 13440, 17136], // 16%, 17% net take rate
          ["Net Take Rate (%)", 0.16, 0.17],
          ["Beginning MAPCs", 100, 120],
          ["New and Reactivated MAPCs", 40, 45],
          ["Churned MAPCs", 20, 25], // 20% & 20.8% churn (<25% watch!)
          ["Ending MAPCs", 120, 140],
          ["Order Frequency", 20.0, 20.0], // 2400/120=20x, 2800/140=20x
          ["Variable Fulfillment Costs", 7440, 8736],
          ["Contribution Profit", 6000, 8400], // 13440-7440=6000, 17136-8736=8400
          ["Contribution Profit per Order", 2.5, 3.0], // 6000/2400=$2.50, 8400/2800=$3.00
          ["Contribution Margin (% of GMV)", 0.0714, 0.0833], // 7.14%, 8.33%
          ["Sales & Marketing Expense", 3360, 4032], // 4% of GMV (<6% watch!)
          ["S&M % of GMV", 0.04, 0.04],
          ["Adjusted EBITDA", 2520, 4032], // 3% & 4% of GMV
          ["Adjusted EBITDA % of GMV", 0.03, 0.04],
          ["Adjusted EBITDA Margin (%)", 0.1875, 0.2353],
        ],
      },
    ]);
    const rUber = runMarketplaceGigAudit({ xlsxModel: await parseXlsxBytes(uberBytes, "uber.xlsx") });
    expect(rUber.overallStatus).toBe("PASS");
    expect(rUber.failCount).toBe(0);
    expect(rUber.warningCount).toBe(0);
    expect(rUber.passCount).toBe(25); // 12 proofs × 2 periods + 1 MAPCs carryforward = 25!
    expect(rUber.metrics.latestGmv).toBeCloseTo(100800e6, 0);
    expect(rUber.metrics.latestNetTakeRatePct).toBeCloseTo(0.17, 4);
    expect(rUber.metrics.latestContribPerOrder).toBeCloseTo(3.0, 2);

    // Export 2-tab live =COUNTIF .xlsx and verify reload
    const outXlsx = exportMarketplaceGigAuditXlsx(rUber, { clientName: "Uber Technologies" });
    const parsedOut = await parseXlsxBytes(outXlsx, "uber_out.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Mkt_Audit", "_Crossfoot_Mkt_Sched"]);
    expect(parsedOut.sheets[0]!.cells.get("B6")?.evaluatedValue).toBe(25);

    // Stressed marketplace: GMV break + all 5 independent AMBER Risk Watches!
    const stressBytes = buildCleanXlsxBytes([
      {
        name: "Stressed_Delivery",
        rows: [
          ["Stressed Food Delivery Platform ($ in millions, Orders in millions, MAPCs in millions)"],
          ["Metric", "FY 2025"],
          ["Completed Orders", 1000],
          ["Average Order Value ($)", 30],
          ["Gross Bookings (GMV)", 32000], // BREAK: expected 30,000!
          ["Gross Marketplace Revenue", 4800],
          ["Driver and Consumer Incentives", 2560], // 8% of GMV (>5% WATCH_HIGH_INCENTIVES!)
          ["Net Revenue", 2240], // 7% of GMV (<8% WATCH_LOW_TAKE_RATE!)
          ["Net Take Rate (%)", 0.07],
          ["Beginning MAPCs", 50],
          ["New MAPCs", 20],
          ["Churned MAPCs", 18], // 36% > 25% WATCH_HIGH_CHURN!
          ["Ending MAPCs", 52],
          ["Variable Fulfillment Costs", 2340],
          ["Contribution Profit", -100], // -$0.10/order & -0.31% GMV -> WATCH_WEAK_CONTRIB!
          ["Contribution Profit per Order", -0.1],
          ["Sales & Marketing Expense", 2560], // 8% > 6% WATCH_HIGH_CAC_GMV!
        ],
      },
    ]);
    const rStress = runMarketplaceGigAudit({ xlsxModel: await parseXlsxBytes(stressBytes, "stress_mkt.xlsx") });
    expect(rStress.overallStatus).toBe("FAIL");
    expect(rStress.checks.some((c) => c.accountKey === "MKT_GMV_ORDERS_AOV_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "MKT_WATCH_LOW_TAKE_RATE" && c.status === "WARNING")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "MKT_WATCH_HIGH_INCENTIVES" && c.status === "WARNING")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "MKT_WATCH_WEAK_CONTRIB" && c.status === "WARNING")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "MKT_WATCH_HIGH_CAC_GMV" && c.status === "WARNING")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "MKT_WATCH_HIGH_CHURN" && c.status === "WARNING")).toBe(true);
  });

  test("59-Pillar IC Deal-Room Exact 100% Weights (41×2% + 18×1% = 100%) + Non-Marketplace (SaaS/Payments/Retail) Rejection", async () => {
    const abnbBytes = buildCleanXlsxBytes([
      {
        name: "Airbnb_EUR",
        rows: [
          ["Airbnb Marketplace Bookings (€ in millions, Nights in millions)"],
          ["Metric", "FY 2025"],
          ["Nights and Experiences Booked", 450],
          ["Average Booking Value (€)", 160],
          ["Gross Booking Value (GBV)", 72000],
          ["Net Revenue", 10800],
          ["Net Take Rate (%)", 0.15],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(abnbBytes, "airbnb.xlsx");
    const dr = runExecutiveDiligenceSuite({ xlsxModel: wb });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(59);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const mktPillar = dr.pillars.find((p) => p.id === "MARKETPLACE_GIG_ECON");
    expect(mktPillar?.status).toBe("PASS");
    expect(mktPillar?.weight).toBe(1);
    const autoPillar = dr.pillars.find((p) => p.id === "AUTO_EV_OEM_ECON");
    expect(autoPillar?.weight).toBe(1);

    // Empty Deal-Room also sums to 100% exact across all pillars
    const emptyDr = runExecutiveDiligenceSuite({});
    expect(emptyDr.pillars.length).toBeGreaterThanOrEqual(59);
    expect(emptyDr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);

    // Non-marketplace Payments TPV & B2B SaaS ARR MUST be rejected!
    const payBytes = buildCleanXlsxBytes([
      {
        name: "Stripe_Payments",
        rows: [
          ["Merchant Acquiring Payments ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Total Payment Volume (TPV)", 1000000],
          ["Interchange Fees", 12000],
          ["Net Revenue", 25000],
        ],
      },
    ]);
    expect(runMarketplaceGigAudit({ xlsxModel: await parseXlsxBytes(payBytes, "pay.xlsx") }).overallStatus).toBe("INCOMPLETE");
  });

  test("940 Canonical Functions: 10 new v8.1.0 LEGACY.* Core TVM handlers + ARRAYFORMULA broadcast + strict empty_arg/boolean + 940/940 unique Oracle rows", () => {
    const ctx = {
      currentSheet: "S",
      getCellValue: () => ({ status: "OK" as const, value: null }),
    };
    expect(Number(evaluateFormula("=LEGACY.NPV(0.09,400,500,600,700)", ctx).value)).toBeCloseTo(
      400 / 1.09 + 500 / 1.09 ** 2 + 600 / 1.09 ** 3 + 700 / 1.09 ** 4,
      8,
    );
    expect(Number(evaluateFormula("=LEGACY.NPV(0.10,VSTACK(110,121))", ctx).value)).toBeCloseTo(200, 8);
    expect(Number(evaluateFormula("=LEGACY.IRR(VSTACK(-1000,600,600))", ctx).value)).toBeCloseTo(0.130662386, 6);
    expect(Number(evaluateFormula("=LEGACY.MIRR(VSTACK(-1000,600,600),0.08,0.12)", ctx).value)).toBeCloseTo(0.12782977, 6);
    expect(Number(evaluateFormula("=LEGACY.PMT(0.065/12,360,300000)", ctx).value)).toBeCloseTo(-1896.20407, 4);
    expect(Number(evaluateFormula("=LEGACY.PPMT(0.065/12,12,360,300000)", ctx).value)).toBeCloseTo(-287.808149, 4);
    expect(Number(evaluateFormula("=LEGACY.IPMT(0.065/12,12,360,300000)", ctx).value)).toBeCloseTo(-1608.395922, 4);
    expect(Number(evaluateFormula("=LEGACY.PV(0.07,10,-2500,0,0)", ctx).value)).toBeCloseTo(17558.95385, 4);
    expect(Number(evaluateFormula("=LEGACY.FV(0.07,10,-2500,-10000,0)", ctx).value)).toBeCloseTo(54212.63345, 4);
    expect(Number(evaluateFormula("=LEGACY.NPER(0.06/12,-1500,60000)", ctx).value)).toBeCloseTo(44.740189, 4);
    expect(Number(evaluateFormula("=LEGACY.RATE(48,-1500,60000)", ctx).value)).toBeCloseTo(0.00770147, 6);

    // Strict empty_arg, boolean guards & ARRAYFORMULA broadcast!
    expect(evaluateFormula("=LEGACY.PMT(,360,300000)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.PMT(0.05,TRUE,1000)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.PV(0.05,10,TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.FV(0.05,10,-100,TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.NPER(0.05,-100,TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.RATE(12,-100,TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.IPMT(0.05,1,12,TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.PPMT(0.05,1,12,TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.NPV(TRUE,100,200)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.MIRR(VSTACK(-100,60,60),TRUE,0.1)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(Number(evaluateFormula("=INDEX(ARRAYFORMULA(LEGACY.PV(0.10,VSTACK(1,2),-110)),1,1)", ctx).value)).toBeCloseTo(100, 6);

    // Verify 940/940 strictly unique Live Calc Oracle rows!!
    const oracleSrc = readFileSync(join(process.cwd(), "tests/oracle/libreoffice_xlsx_oracle.test.ts"), "utf8");
    const rowRe = /^\s*\["([A-Z0-9_]+)",\s*\{\s*formula:\s*(?:"([^"]+)"|'([^']+)')\s*\}\],/gm;
    const seenLabels = new Set<string>();
    const seenFormulas = new Set<string>();
    const dupLabels: string[] = [];
    const dupFormulas: string[] = [];
    let m: RegExpExecArray | null;
    while ((m = rowRe.exec(oracleSrc)) !== null) {
      const lbl = m[1]!;
      const f = m[2] ?? m[3]!;
      if (seenLabels.has(lbl)) dupLabels.push(lbl);
      if (seenFormulas.has(f)) dupFormulas.push(f);
      seenLabels.add(lbl);
      seenFormulas.add(f);
    }
    expect(seenLabels.size).toBeGreaterThanOrEqual(940);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot marketplace` end-to-end + Web Studio v8.1.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v81-"));
    try {
      const inPath = join(dir, "doordash.xlsx");
      const outXlsx = join(dir, "doordash_audit.xlsx");
      const outMemo = join(dir, "doordash_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "DoorDash_GMV",
            rows: [
              ["DoorDash Marketplace ($ in millions, Orders in millions)"],
              ["Metric", "FY 2025"],
              ["Completed Orders", 2500],
              ["Average Order Value ($)", 32],
              ["Gross Order Value (GOV)", 80000],
              ["Net Revenue", 11200],
              ["Net Take Rate (%)", 0.14],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "marketplace",
          inPath,
          "--client",
          "DoorDash Inc.",
          "--out-xlsx",
          outXlsx,
          "--out-memo",
          outMemo,
          "--json",
          "--fail-on-red",
        ],
        { encoding: "utf-8" },
      );
      expect(res.status).toBe(0);
      const parsed = JSON.parse(res.stdout);
      expect(parsed.overallStatus).toBe("PASS");
      expect(parsed.passCount).toBe(2);
      expect(readFileSync(outMemo, "utf8")).toContain("Crossfoot Institutional Marketplace, Ride-Sharing & Gig Platform Audit Memo");
      expect(readFileSync(outMemo, "utf8")).toContain("DoorDash Inc.");
      expect(buildMarketplaceGigAuditMemoMarkdown(parsed, { clientName: "DoorDash Inc." })).toContain("DoorDash Inc.");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }

    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(CROSSFOOT_VERSION).toMatch(/^(?:[89]|[1-9]\d+)\.\d+\./);
    expect(html).toContain('id="open-marketplace-btn"');
    expect(html).toContain('id="marketplace-panel"');
    expect(html).toMatch(/\b(?:\d{2,3})\s+Pillars/);
    expect(html).not.toMatch(/\sstyle=/i);
    expect(mainTs).not.toMatch(/\.innerHTML\b|\.outerHTML\b/);
  });
});
