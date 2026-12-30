import { describe, expect, test } from "bun:test";
import {
  buildCloudCyberAiAuditMemoMarkdown,
  runCloudCyberAiAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportCloudCyberAiAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot Round 76 Red-Team Regression Suite (RT76-01 .. RT76-17)", () => {
  test("RT76-01, RT76-02 & RT76-04: $/1M tokens parsing & scaling, Q1 FY25 & 2025-H1/H2 carryforward, and (in $ thousands)/(in millions of tokens) scale clauses", async () => {
    // RT76-01: "$2.50 / 1M tokens" string cell AND numeric $/1M tokens!
    const tokBytes = buildCleanXlsxBytes([
      {
        name: "AIInference",
        rows: [
          ["CoreWeave AI Inference Platform (in $ thousands)"],
          ["Metric", "Q1 FY25", "Q2 FY25"],
          ["AI Tokens Consumed (in millions of tokens)", 500, 800],
          ["Price per 1M Tokens ($/1M tokens)", "$2.50 / 1M tokens", 3.0],
          ["AI Inference Revenue ($K)", 1.25, 2.40], // 500M * ($2.50/1M) = $1,250 = $1.25K; 800M * ($3/1M) = $2,400 = $2.40K!
        ],
      },
    ]);
    const tokRep = runCloudCyberAiAudit({ xlsxModel: await parseXlsxBytes(tokBytes, "tok.xlsx") });
    expect(tokRep.overallStatus).toBe("PASS");
    expect(tokRep.passCount).toBe(2);

    // RT76-02: 2025-H1 -> 2025-H2 -> 2026-H1 RPO carryforward catches break!
    const hBytes = buildCleanXlsxBytes([
      {
        name: "SnowHalf",
        rows: [
          ["Snowflake Cloud ($ in millions)"],
          ["Metric", "2025-H1", "2025-H2", "2026-H1"],
          ["Beginning RPO ($M)", 3000, 3500, 4000],
          ["New RPO Bookings ($M)", 2000, 2500, 2500],
          ["Total Revenue ($M)", 1500, 2000, 2000],
          ["Ending RPO ($M)", 3500, 9999, 4500], // 2025-H2 rollforward FAIL & 2025-H2 -> 2026-H1 carryforward FAIL!
        ],
      },
    ]);
    const hRep = runCloudCyberAiAudit({ xlsxModel: await parseXlsxBytes(hBytes, "half.xlsx") });
    expect(hRep.checks.some((c) => c.accountKey === "CLD_RPO_CARRYFORWARD_PROOF" && c.status === "FAIL")).toBe(true);
    expect(hRep.checks.some((c) => c.accountKey === "CLD_RPO_CARRYFORWARD_PROOF" && c.status === "PASS")).toBe(true);
  });

  test("RT76-03 & RT76-08: 10-K label collisions eliminated (cRPO Growth, Cloud Hosting Rev, QoQ Growth, Non-GAAP GM vs GAAP GP, $100K+ ARR, FCF/share) + Product/Sub&Support/GPU Cloud labels + SaaS rejection vs CrowdStrike ASC 606", async () => {
    const tenKBytes = buildCleanXlsxBytes([
      {
        name: "CrowdStrike10K",
        rows: [
          ["CrowdStrike Holdings Inc. — ASC 606 Deferred Revenue Rollforward ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Product Revenue ($M)", 800],
          ["Subscription and Support Revenue ($M)", 2200],
          ["Total Revenue ($M)", 3000],
          ["Total Revenue Growth (%)", 0.30],
          ["QoQ Revenue Growth (%)", 0.06],
          ["Ending RPO ($M)", 5000],
          ["Current RPO ($M)", 3000],
          ["cRPO % of Total RPO", 0.60],
          ["cRPO YoY Growth (%)", 0.28],
          ["Total Customers (actuals)", 20000],
          ["Total Customers ($100K+ ARR)", 500],
          ["Customers with 4+ Products (actuals)", 12000],
          ["Multi-Module Adoption (%)", 0.60],
          ["Multi-Module Customer Growth (%)", 0.18],
          ["Cloud Hosting Revenue ($M)", 50],
          ["Cloud Hosting Expense Growth (%)", 0.12],
          ["Cost of Revenue ($M)", 840],
          ["GAAP Gross Profit ($M)", 2160],
          ["GAAP Gross Margin (%)", 0.72],
          ["Non-GAAP Gross Margin (%)", 0.77],
          ["Free Cash Flow ($M)", 900],
          ["Free Cash Flow per Share ($)", 3.75],
          ["FCF Margin (%)", 0.30],
          ["Rule of 40 Score (%)", 0.60],
        ],
      },
    ]);
    const tenKRep = runCloudCyberAiAudit({ xlsxModel: await parseXlsxBytes(tenKBytes, "crwd10k.xlsx") });
    expect(tenKRep.overallStatus).toBe("PASS");
    expect(tenKRep.failCount).toBe(0);
    expect(tenKRep.warningCount).toBe(0);

    // RT76-08: Generic B2B SaaS ARR sheet with Rule of 40 MUST NOT trigger CLOUD_CYBER_AI!
    const genericSaasBytes = buildCleanXlsxBytes([
      {
        name: "B2BSaaS",
        rows: [
          ["B2B SaaS ARR & NDR Cohort Schedule ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Total Revenue ($M)", 100],
          ["Revenue Growth (%)", 0.30],
          ["Free Cash Flow ($M)", 15],
          ["FCF Margin (%)", 0.15],
          ["Rule of 40 Score (%)", 0.45],
        ],
      },
    ]);
    expect(runCloudCyberAiAudit({ xlsxModel: await parseXlsxBytes(genericSaasBytes, "saas.xlsx") }).overallStatus).toBe("INCOMPLETE");
  });

  test("RT76-05, RT76-10, RT76-11, RT76-12, RT76-13, RT76-14 & RT76-15: Cross-currency RPO/ratios, hyper-growth decimal voting, glued 2500bps & trailing x, OpMargin Rule of 40 watch, Hosting > COGS, per-metric currency & 4-dec export", async () => {
    // RT76-05: Cross-currency RPO carryforward & mismatched Rule of 40 FCF currency flagged!
    const ccyBytes = buildCleanXlsxBytes([
      {
        name: "CrossCcyCloud",
        rows: [
          ["Snowflake Cloud ($ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Total Revenue ($M)", "$1,000M", "$1,200M"],
          ["Revenue Growth (%)", "2000bps", "2500bps"],
          ["Beginning RPO", "$1,000M", "$1,200M"],
          ["Ending RPO", "€1,200M", "$1,500M"],
          ["Free Cash Flow", "€250M", "€300M"],
          ["Rule of 40 Score (%)", 0.45, 0.50],
        ],
      },
    ]);
    const ccyRep = runCloudCyberAiAudit({ xlsxModel: await parseXlsxBytes(ccyBytes, "ccy.xlsx") });
    expect(ccyRep.checks.some((c) => c.accountKey === "CLD_CURRENCY_MISMATCH" && c.label.includes("RPO Carryforward"))).toBe(true);
    expect(ccyRep.checks.some((c) => c.accountKey === "CLD_CURRENCY_MISMATCH" && c.label.includes("Rule of 40"))).toBe(true);
    expect(ccyRep.checks.some((c) => c.accountKey === "CLD_RULE_OF_40_PROOF" && c.status === "PASS")).toBe(false);

    // RT76-10: Hyper-growth AI startup with decimal Rev Growth = 2.00 (200%) & GM = 0.68 stays decimal!
    const hyperBytes = buildCleanXlsxBytes([
      {
        name: "HyperAI",
        rows: [
          ["CoreWeave AI Inference Platform ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Total Revenue ($M)", 500],
          ["Revenue Growth (%)", 2.0],
          ["Cost of Revenue ($M)", 160],
          ["Gross Profit ($M)", 340],
          ["Gross Margin (%)", 0.68],
          ["Free Cash Flow ($M)", -250],
          ["FCF Margin (%)", -0.50],
          ["Rule of 40 Score (%)", 1.50],
        ],
      },
    ]);
    const hyperRep = runCloudCyberAiAudit({ xlsxModel: await parseXlsxBytes(hyperBytes, "hyper.xlsx") });
    expect(hyperRep.overallStatus).toBe("PASS");
    expect(hyperRep.metrics.latestGrossMarginPct).toBeCloseTo(0.68, 4);
    expect(hyperRep.metrics.latestRuleOf40Pct).toBeCloseTo(1.50, 4);

    // RT76-12 & RT76-13: OpMargin fallback triggers CLD_WATCH_LOW_RULE_OF_40; Hosting > COGS triggers CLD_HOSTING_EXCEEDS_COGS_ERR!
    const hostBytes = buildCleanXlsxBytes([
      {
        name: "HostErr",
        rows: [
          ["Cloudflare Cloud Platform ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Total Revenue ($M)", 1000],
          ["Revenue Growth (%)", 0.15],
          ["Operating Margin (%)", 0.10], // Rule of 40 = 25% < 40% -> WATCH!
          ["Cloud Hosting Costs ($M)", 900],
          ["Cost of Revenue ($M)", 500], // FAIL: Hosting > Total CoR!
        ],
      },
    ]);
    const hostRep = runCloudCyberAiAudit({ xlsxModel: await parseXlsxBytes(hostBytes, "host.xlsx") });
    expect(hostRep.checks.some((c) => c.accountKey === "CLD_WATCH_LOW_RULE_OF_40" && c.status === "WARNING")).toBe(true);
    expect(hostRep.checks.some((c) => c.accountKey === "CLD_HOSTING_EXCEEDS_COGS_ERR" && c.status === "FAIL")).toBe(true);

    // RT76-14 & RT76-15: Per-metric currency for latestConsumptionRevenue & 4-dec styleIdx=9 in exporter!
    const multiCcyBytes = buildCleanXlsxBytes([
      {
        name: "MultiCcyAI",
        rows: [
          ["Snowflake Cloud ($ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Compute Credits Consumed (millions)", 400, ""],
          ["Price per Credit (€/credit)", 0.0025, ""],
          ["Consumption Revenue", "€1M", ""],
          ["Total Revenue", "$1,000M", "$1,200M"],
        ],
      },
    ]);
    const mcRep = runCloudCyberAiAudit({ xlsxModel: await parseXlsxBytes(multiCcyBytes, "mc.xlsx") });
    expect(mcRep.metrics.latestConsumptionRevenueCurrency).toBe("EUR");
    expect(buildCloudCyberAiAuditMemoMarkdown(mcRep)).toContain("Latest Consumption Revenue:** €1.00M");
    const exported = exportCloudCyberAiAuditXlsx(mcRep);
    const parsedExp = await parseXlsxBytes(exported, "exp.xlsx");
    const schedSheet = parsedExp.sheets.find((s) => s.name === "_Crossfoot_Cloud_Sched")!;
    const priceCell = schedSheet.cells.get("F5");
    expect(priceCell?.numFmt).toContain("0.0000");
  });

  test("RT76-06, RT76-07 & RT76-16: Circular ref propagation in ISBLANK/ISLOGICAL/ISNONTEXT/TYPE & ARRAYFORMULA(VSTACK), TYPE(VSTACK)=64 & 1x1 range, and edge cases", () => {
    const circCtx = {
      currentSheet: "S",
      getCellValue: (_s: string, col: number, row: number) => {
        if (col === 2 && row === 1) {
          return { status: "ERROR" as const, errorCode: "#REF!", reason: "Circular reference detected" };
        }
        return { status: "OK" as const, value: col === 1 && row === 1 ? "Hi" : null };
      },
    };
    expect(evaluateFormula("=LEGACY.ISBLANK(B1)", circCtx).status).toBe("ERROR");
    expect(evaluateFormula("=LEGACY.ISLOGICAL(B1)", circCtx).status).toBe("ERROR");
    expect(evaluateFormula("=LEGACY.ISNONTEXT(B1)", circCtx).status).toBe("ERROR");
    expect(evaluateFormula("=LEGACY.TYPE(B1)", circCtx).status).toBe("ERROR");
    expect(evaluateFormula("=ARRAYFORMULA(LEGACY.ISERROR(VSTACK(1,B1)))", circCtx).status).toBe("ERROR");
    expect(evaluateFormula("=ARRAYFORMULA(LEGACY.ISERR(VSTACK(1,B1)))", circCtx).status).toBe("ERROR");
    expect(evaluateFormula("=ARRAYFORMULA(LEGACY.ISNA(VSTACK(1,B1)))", circCtx).status).toBe("ERROR");

    // RT76-07: TYPE(VSTACK(1,2)) === 64, TYPE(SEQUENCE(2)) === 64, TYPE(A1:A1) === 2 (string in A1)!
    expect(evaluateFormula("=LEGACY.TYPE(VSTACK(1,2))", circCtx)).toEqual({ status: "OK", value: 64 });
    expect(evaluateFormula("=TYPE(SEQUENCE(2))", circCtx)).toEqual({ status: "OK", value: 64 });
    expect(evaluateFormula("=LEGACY.TYPE(A1:A1)", circCtx)).toEqual({ status: "OK", value: 2 });

    // RT76-16 edge cases
    expect(evaluateFormula("=LEGACY.ISERR(NA())", circCtx)).toEqual({ status: "OK", value: false });
    expect(evaluateFormula("=LEGACY.ISERROR(NA())", circCtx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula('=LEGACY.ISBLANK("")', circCtx)).toEqual({ status: "OK", value: false });
    expect(evaluateFormula('=LEGACY.ISNONTEXT("")', circCtx)).toEqual({ status: "OK", value: false });
    expect(evaluateFormula("=LEGACY.TYPE(1/0)", circCtx)).toEqual({ status: "OK", value: 16 });
    expect(evaluateFormula("=LEGACY.CHAR(128)", circCtx)).toEqual({ status: "OK", value: "€" });
  });

  test("RT76-09: Deal-Room Pillar 57 cascades Total Revenue mix break -> Rule of 40 (FCF & OpInc) and formula-linked Gross Margin", async () => {
    const casBytes = buildCleanXlsxBytes([
      {
        name: "CloudCascade",
        rows: [
          ["Snowflake Cloud ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Consumption Revenue ($M)", 3000],
          ["Platform Subscription Revenue ($M)", 1000],
          ["Total Revenue ($M)", 4100], // Single $100M typo (exp 4000)!
          ["Revenue Growth (%)", 0.30],
          ["Cost of Revenue ($M)", 1000],
          ["Gross Profit ($M)", { formula: "=B5-B7" }], // Formula-linked 3100
          ["Gross Margin (%)", 0.75], // 3000/4000 = 75% (cascaded!)
          ["Free Cash Flow ($M)", 1000],
          ["Rule of 40 Score (%)", 0.55], // 30% + 1000/4000 = 55% (cascaded!)
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(casBytes, "cas.xlsx") });
    const cldPillar = dr.pillars.find((p) => p.id === "CLOUD_CYBER_AI");
    expect(cldPillar?.status).toBe("FAIL");
    // 1 independent fail (-25) + 2 derived fails (-16) = 59!
    expect(cldPillar?.score).toBe(59);
  });
});
