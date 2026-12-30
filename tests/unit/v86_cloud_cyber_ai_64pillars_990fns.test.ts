import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  CROSSFOOT_VERSION,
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

describe("Crossfoot v8.6.0 — Cloud, Cyber & Consumption-AI Engine (#64), 64-Pillar Deal-Room & 990 Canonical Functions", () => {
  test("PASS: Clean Snowflake/CrowdStrike/Datadog 2-period schedule ties all 13 proofs + 2-tab live COUNTIF .xlsx export", async () => {
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "SnowflakeCloud",
        rows: [
          ["Snowflake & Cloud AI Platform ($ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          // Consumption & Revenue Mix
          ["Compute Credits Consumed (millions)", 800, 1000],
          ["Price per Compute Credit ($/credit)", 3.0, 3.2],
          ["Consumption Revenue ($M)", 2400, 3200],
          ["Platform Subscription Revenue ($M)", 400, 500],
          ["Professional Services Revenue ($M)", 200, 300],
          ["Total Revenue ($M)", 3000, 4000],
          ["Revenue Growth (%)", 0.30, 0.333333333],
          // RPO & cRPO
          ["Beginning RPO ($M)", 3500, 4500],
          ["New RPO Bookings ($M)", 4000, 5500],
          ["Ending RPO ($M)", 4500, 6000],
          ["Current RPO ($M)", 2700, 3600],
          ["cRPO % of Total RPO", 0.60, 0.60],
          ["cRPO Coverage (x)", 0.90, 0.90],
          // Multi-Module Adoption
          ["Total Enterprise Customers (actuals)", 10000, 12000],
          ["Multi-Module Customers (actuals)", 5500, 7200],
          ["Multi-Module Adoption (%)", 0.55, 0.60],
          // Hosting/GPU COGS, Margins, FCF & Rule of 40
          ["Cloud Hosting / GPU Inference COGS ($M)", 540, 680],
          ["Hosting / GPU COGS (% of Revenue)", 0.18, 0.17],
          ["Cost of Revenue ($M)", 840, 1040],
          ["Gross Profit ($M)", 2160, 2960],
          ["Gross Margin (%)", 0.72, 0.74],
          ["Operating Cash Flow ($M)", 900, 1200],
          ["Capital Expenditures ($M)", 150, 200],
          ["Free Cash Flow ($M)", 750, 1000],
          ["FCF Margin (%)", 0.25, 0.25],
          ["Rule of 40 Score (%)", 0.55, 0.583333333],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(xlsxBytes, "snow_clean.xlsx");
    const rep = runCloudCyberAiAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBe(25);
    expect(rep.metrics.latestConsumptionRevenue).toBe(3200e6);
    expect(rep.metrics.latestPricePerCredit).toBe(3.2);
    expect(rep.metrics.latestEndRpo).toBe(6000e6);
    expect(rep.metrics.latestCrpoCoverage).toBeCloseTo(0.90, 4);
    expect(rep.metrics.latestMultiModulePct).toBeCloseTo(0.60, 4);
    expect(rep.metrics.latestHostingCogsPct).toBeCloseTo(0.17, 4);
    expect(rep.metrics.latestGrossMarginPct).toBeCloseTo(0.74, 4);
    expect(rep.metrics.latestFcfMarginPct).toBeCloseTo(0.25, 4);
    expect(rep.metrics.latestRuleOf40Pct).toBeCloseTo(0.58333, 4);

    // 2-tab live COUNTIF .xlsx export
    const outXlsx = exportCloudCyberAiAuditXlsx(rep, { clientName: "Snowflake Inc." });
    const parsedOut = await parseXlsxBytes(outXlsx, "cloud_audit.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Cloud_Audit", "_Crossfoot_Cloud_Sched"]);
    const passCell = Array.from(parsedOut.sheets[0]!.cells.values()).find((c) => c.formula?.includes('COUNTIF(') && c.formula.includes('"PASS"'));
    expect(passCell?.evaluatedValue).toBe(rep.passCount);
  });

  test("FAIL & 5 AMBER Watches: catches RPO rollforward break, sub-40 Rule of 40, GM < 65%, GPU COGS > 25%, cRPO < 0.75x & Multi-Module < 40%", async () => {
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "StressCloudAI",
        rows: [
          ["CoreWeave AI Inference Platform ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Total Revenue ($M)", 1000],
          ["Revenue Growth (%)", 0.20],
          ["Beginning RPO ($M)", 800],
          ["New RPO Bookings ($M)", 1100],
          ["Ending RPO ($M)", 1200], // FAIL: expected 800 + 1100 - 1000 = 900!
          ["Current RPO ($M)", 600],
          ["cRPO Coverage (x)", 0.60], // AMBER < 0.75x
          ["Total Customers (actuals)", 5000],
          ["Multi-Module Customers (actuals)", 1500],
          ["Multi-Module Adoption (%)", 0.30], // AMBER < 40%
          ["GPU Inference COGS ($M)", 320],
          ["GPU Inference COGS (% of Revenue)", 0.32], // AMBER > 25%
          ["Cost of Revenue ($M)", 420],
          ["Gross Profit ($M)", 580],
          ["Gross Margin (%)", 0.58], // AMBER < 65%
          ["Free Cash Flow ($M)", 100],
          ["FCF Margin (%)", 0.10],
          ["Rule of 40 Score (%)", 0.30], // AMBER < 40%
        ],
      },
    ]);
    const rep = runCloudCyberAiAudit({ xlsxModel: await parseXlsxBytes(xlsxBytes, "stress_cloud.xlsx") });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.some((c) => c.accountKey === "CLD_RPO_ROLLFORWARD_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "CLD_WATCH_LOW_RULE_OF_40" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "CLD_WATCH_LOW_GROSS_MARGIN" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "CLD_WATCH_HIGH_HOSTING_COGS" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "CLD_WATCH_THIN_CRPO_COVERAGE" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "CLD_WATCH_LOW_MULTI_MODULE" && c.status === "WARNING")).toBe(true);
  });

  test("64-Pillar IC Deal-Room: exact 100% weights (36×2% + 28×1% = 100%), CLOUD_CYBER_AI integrated & TELECOM rebalanced to 1%", async () => {
    const cldBytes = buildCleanXlsxBytes([
      {
        name: "CrowdStrike",
        rows: [
          ["CrowdStrike Cybersecurity Platform ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Total Customers (actuals)", 30000],
          ["Multi-Module Customers (actuals)", 19800],
          ["Multi-Module Adoption (%)", 0.66],
          ["Total Revenue ($M)", 4000],
          ["Revenue Growth (%)", 0.29],
          ["Free Cash Flow ($M)", 1200],
          ["FCF Margin (%)", 0.30],
          ["Rule of 40 Score (%)", 0.59],
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(cldBytes, "crwd.xlsx") });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(64);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const cldPillar = dr.pillars.find((p) => p.id === "CLOUD_CYBER_AI");
    expect(cldPillar?.status).toBe("PASS");
    expect(cldPillar?.weight).toBe(1);
    const telPillar = dr.pillars.find((p) => p.id === "TELECOM_SUBSCRIBER_ECONOMICS");
    expect(telPillar?.weight).toBe(1);

    const emptyDr = runExecutiveDiligenceSuite({});
    expect(emptyDr.pillars.length).toBeGreaterThanOrEqual(64);
    expect(emptyDr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
  });

  test("990 Canonical Functions: 10 new v8.6.0 LEGACY.* Character/Type/Info handlers + ARRAYFORMULA + strict empty_arg/boolean + 990/990 unique Oracle rows", () => {
    const ctx = { currentSheet: "S", getCellValue: () => ({ status: "OK" as const, value: null }) };
    expect(evaluateFormula("=LEGACY.CHAR(67)", ctx)).toEqual({ status: "OK", value: "C" });
    expect(evaluateFormula('=LEGACY.T("CloudAI")', ctx)).toEqual({ status: "OK", value: "CloudAI" });
    expect(evaluateFormula("=LEGACY.T(123)", ctx)).toEqual({ status: "OK", value: "" });
    expect(evaluateFormula("=LEGACY.N(TRUE)", ctx)).toEqual({ status: "OK", value: 1 });
    expect(evaluateFormula('=LEGACY.TYPE("Cyber")', ctx)).toEqual({ status: "OK", value: 2 });
    expect(evaluateFormula("=LEGACY.ISBLANK(Z999)", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=LEGACY.ISERR(1/0)", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=LEGACY.ISERR(NA())", ctx)).toEqual({ status: "OK", value: false });
    expect(evaluateFormula("=LEGACY.ISERROR(0/0)", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=LEGACY.ISLOGICAL(FALSE)", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=LEGACY.ISNA(NA())", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=LEGACY.ISNONTEXT(40)", ctx)).toEqual({ status: "OK", value: true });

    // Strict empty_arg, boolean guard on LEGACY.CHAR & ARRAYFORMULA broadcast!
    expect(evaluateFormula("=LEGACY.CHAR()", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.CHAR(TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.ISBLANK()", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.ISERROR()", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=INDEX(ARRAYFORMULA(LEGACY.CHAR(VSTACK(65,66))),2,1)", ctx)).toEqual({ status: "OK", value: "B" });
    expect(evaluateFormula('=INDEX(ARRAYFORMULA(LEGACY.TYPE(VSTACK(1,"AI"))),2,1)', ctx)).toEqual({ status: "OK", value: 2 });

    // Verify 990/990 strictly unique Live Calc Oracle rows!!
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
    expect(seenLabels.size).toBeGreaterThanOrEqual(990);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot cloud` end-to-end + Web Studio v8.6.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v86-"));
    try {
      const inPath = join(dir, "ddog.xlsx");
      const outXlsx = join(dir, "ddog_audit.xlsx");
      const outMemo = join(dir, "ddog_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "DatadogCloud",
            rows: [
              ["Datadog Observability Cloud ($ in millions)"],
              ["Metric", "FY 2025"],
              ["Total Revenue ($M)", 2700],
              ["Revenue Growth (%)", 0.26],
              ["Operating Cash Flow ($M)", 850],
              ["Capital Expenditures ($M)", 121],
              ["Free Cash Flow ($M)", 729],
              ["FCF Margin (%)", 0.27],
              ["Rule of 40 Score (%)", 0.53],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "cloud",
          inPath,
          "--client",
          "Datadog Inc.",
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
      expect(parsed.passCount).toBe(3);
      expect(readFileSync(outMemo, "utf8")).toContain("Crossfoot Institutional Cybersecurity, Cloud Infrastructure & Consumption AI Audit Memo");
      expect(readFileSync(outMemo, "utf8")).toContain("Datadog Inc.");
      expect(buildCloudCyberAiAuditMemoMarkdown(parsed, { clientName: "Datadog Inc." })).toContain("Datadog Inc.");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }

    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(CROSSFOOT_VERSION).toMatch(/^(?:8\.[2-9]|9|\d{2,})\./);
    expect(html).toContain('id="open-cloud-btn"');
    expect(html).toContain('id="cloud-panel"');
    expect(html).toMatch(/(?:6\d|[7-9]\d) Pillars/);
    expect(html).not.toMatch(/\sstyle=/i);
    expect(mainTs).not.toMatch(/\.innerHTML\b|\.outerHTML\b/);
  });
});
