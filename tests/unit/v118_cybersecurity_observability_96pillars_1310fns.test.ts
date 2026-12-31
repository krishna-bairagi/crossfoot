import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  renderCybersecurityObservabilityAuditMarkdown,
  runCybersecurityObservabilityAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportCybersecurityObservabilityAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v11.8.0 — Institutional Cybersecurity, Identity & Observability (#96), 96-Pillar Deal-Room & 1,310 CANONICAL FNS!", () => {
  test("PASS: Clean CrowdStrike / Datadog 2-period cybersecurity schedule ties all 16 proofs + 2-tab live COUNTIF 60-col .xlsx export", async () => {
    const rawBytes = buildCleanXlsxBytes([
      {
        name: "CrowdStrike_Cyber_2025",
        rows: [
          ["CrowdStrike Holdings — Falcon Endpoint & Cloud Security Platform ($ in millions)"],
          ["Line Item", "FY 2024", "FY 2025"],
          ["Subscription Revenue", 2900, 3750],
          ["Professional Services Revenue", 150, 200],
          ["Total Revenue", 3050, 3950],
          ["Subscription Revenue Mix %", "95.1%", "94.9%"],
          ["Total Revenue Growth %", "36.0%", "29.5%"],
          ["Beginning ARR", 2560, 3440],
          ["New Logo ARR", 520, 620],
          ["Expansion ARR", 480, 560],
          ["Churn & Contraction ARR", 120, 140],
          ["Net New ARR", 880, 1040],
          ["Ending ARR", 3440, 4480],
          ["ARR Growth %", "34.4%", "30.2%"],
          ["Net Revenue Retention (NRR) %", "114.1%", "112.2%"],
          ["Gross Revenue Retention (GRR) %", "95.3%", "95.9%"],
          ["Beginning Deferred Revenue", 2350, 3100],
          ["Ending Deferred Revenue", 3100, 3850],
          ["Change in Deferred Revenue", 750, 750],
          ["Calculated Billings", 3800, 4700],
          ["Current RPO (cRPO)", 2900, 3600],
          ["Non-Current RPO", 1700, 2400],
          ["Total RPO", 4600, 6000],
          ["Current RPO Share %", "63.0%", "60.0%"],
          ["Total Enterprise Customers", 28667, 32000],
          ["$100K+ ARR Customers", 4200, 5100],
          ["$1M+ ARR Customers", 480, 620],
          ["Average ARR per Customer ($)", 120000, 140000],
          ["Multi-Module Adoption %", "64.0%", "67.0%"],
          ["Cost of Revenue", 762.5, 948.0],
          ["Gross Profit", 2287.5, 3002.0],
          ["Gross Margin %", "75.0%", "76.0%"],
          ["R&D Expense", 732.0, 948.0],
          ["R&D % of Revenue", "24.0%", "24.0%"],
          ["S&M Expense", 1098.0, 1343.0],
          ["S&M % of Revenue", "36.0%", "34.0%"],
          ["SaaS Magic Number", 0.80, 0.77],
          ["Rule of 40 (FCF Margin)", "66.0%", "60.5%"],
          ["GAAP Operating Income", -2.0, 120.0],
          ["Stock-Based Compensation Expense", 549.0, 711.0],
          ["SBC % of Revenue", "18.0%", "18.0%"],
          ["Amortization of Acquired Intangibles", 113.0, 117.0],
          ["Non-GAAP Operating Income", 660.0, 948.0],
          ["Non-GAAP Operating Margin %", "21.6%", "24.0%"],
          ["Operating Cash Flow", 1165.0, 1480.0],
          ["Capital Expenditures", 250.0, 255.5],
          ["Free Cash Flow", 915.0, 1224.5],
          ["Free Cash Flow Margin %", "30.0%", "31.0%"],
          ["FCF ex-SBC Margin %", "12.0%", "13.0%"],
          ["Total Debt", 740.0, 750.0],
          ["Cash, Cash Equivalents & Marketable Securities", 3470.0, 4350.0],
          ["Net Debt", -2730.0, -3600.0],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(rawBytes, "crowdstrike_cyber_2025.xlsx");
    const rep = runCybersecurityObservabilityAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBeGreaterThanOrEqual(44);
    expect(rep.checks.some((c) => c.kind === "CYBER_RPO_SPLIT_PROOF" && c.unit === "MONEY" && c.status === "PASS")).toBe(true);
    expect(rep.metrics.subsector).toBe("ENDPOINT_CLOUD_IDENTITY");
    expect(rep.metrics.latestTotalRevenue).toBe(3950e6);
    expect(rep.metrics.latestEndArr).toBe(4480e6);
    expect(rep.metrics.latestCalculatedBillings).toBe(4700e6);
    expect(rep.metrics.latestCurrentRpo).toBe(3600e6);
    expect(rep.metrics.latestNrrPct).toBeCloseTo(112.2, 1);
    expect(rep.metrics.latestRuleOf40Pct).toBeCloseTo(60.5, 1);
    expect(rep.metrics.latestFcfExSbcMarginPct).toBeCloseTo(13.0, 1);

    const md = renderCybersecurityObservabilityAuditMarkdown(rep, { clientName: "CrowdStrike Holdings" });
    expect(md).toContain("CrowdStrike Holdings");
    expect(md).toContain("Calculated Billings");

    const xlsxOut = exportCybersecurityObservabilityAuditXlsx(rep, { clientName: "CrowdStrike Holdings" });
    const parsedOut = await parseXlsxBytes(xlsxOut, "cyber_out.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Cyber_Audit", "_Crossfoot_Cyber_Sched"]);
    const auditSheet = parsedOut.sheets[0]!;
    const formulas = [...auditSheet.cells.values()].map((c) => c.formula ?? "");
    expect(formulas.some((f) => f.includes("COUNTA("))).toBe(true);
    expect(formulas.some((f) => f.includes('COUNTIF(') && f.includes('"PASS"'))).toBe(true);
  });

  test("FAIL & 5 AMBER Watches: catches Billings break, NRR < 110%, Rule of 40 < 40%, SBC > 20%, Magic < 0.70x & FCF ex-SBC < 0%", async () => {
    const rawBytes = buildCleanXlsxBytes([
      {
        name: "SentinelOne_Stress",
        rows: [
          ["SentinelOne Inc. — Endpoint Security Stress ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Subscription Revenue", 800],
          ["Professional Services Revenue", 50],
          ["Total Revenue", 850],
          ["Total Revenue Growth %", "22.0%"],
          ["Beginning Deferred Revenue", 400],
          ["Ending Deferred Revenue", 500],
          ["Calculated Billings", 1050], // Break (+100 vs 850+100=950!)
          ["Net New ARR", 150],
          ["Net Revenue Retention (NRR) %", "104.0%"], // < 110% Endpoint watch
          ["S&M Expense", 300],
          ["SaaS Magic Number", 0.50], // < 0.70x watch
          ["Stock-Based Compensation Expense", 212.5],
          ["SBC % of Revenue", "25.0%"], // > 20% watch
          ["Free Cash Flow", 127.5],
          ["Free Cash Flow Margin %", "15.0%"],
          ["FCF ex-SBC Margin %", "-10.0%"], // < 0% watch
          ["Rule of 40", "37.0%"], // < 40% watch
        ],
      },
    ]);
    const wb = await parseXlsxBytes(rawBytes, "sentinelone_stress.xlsx");
    const rep = runCybersecurityObservabilityAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.some((c) => c.kind === "CYBER_BILLINGS_DEFERRED_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "CYBER_WATCH_NRR" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "CYBER_WATCH_RULE_OF_40" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "CYBER_WATCH_SBC_DILUTION" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "CYBER_WATCH_MAGIC_NUMBER" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "CYBER_WATCH_FCF_EX_SBC" && c.status === "WARNING")).toBe(true);
  });

  test("96-PILLAR IC DEAL-ROOM: exact 100% weights (4×2% + 92×1% = 100%), CYBERSECURITY_OBSERVABILITY integrated & MERGER_PPA rebalanced to 1%", async () => {
    const rawBytes = buildCleanXlsxBytes([
      {
        name: "Datadog_Obs",
        rows: [
          ["Datadog Inc. — Enterprise Observability & APM ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Observability Platform Revenue", 2680],
          ["Professional Services Revenue", 40],
          ["Total Revenue", 2720],
          ["Current RPO (cRPO)", 1400],
          ["Non-Current RPO", 600],
          ["Total RPO", 2000],
          ["Current RPO Share %", "70.0%"],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(rawBytes, "datadog.xlsx");
    const dr = runExecutiveDiligenceSuite({ xlsxModel: wb });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(96);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const cyberPillar = dr.pillars.find((p) => p.id === "CYBERSECURITY_OBSERVABILITY");
    expect(cyberPillar?.status).toBe("PASS");
    expect(cyberPillar?.weight).toBe(1);
    const mergerPillar = dr.pillars.find((p) => p.id === "MERGER_PPA");
    expect(mergerPillar?.weight).toBe(1);

    const emptyDr = runExecutiveDiligenceSuite({});
    expect(emptyDr.pillars.length).toBeGreaterThanOrEqual(96);
    expect(emptyDr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
  });

  test("1,310 CANONICAL FUNCTIONS: +10 new v11.8.0 ODF/Calc handlers + ARRAYFORMULA broadcast + 1,310/1,310 STRICTLY UNIQUE Live Calc Oracle rows!", () => {
    const ctx: EvalContext = {
      currentSheet: "S1",
      getCellValue: (_sh, c, r) => {
        const g: Record<string, number> = { "1,1": 23.1, "1,2": 27.2 };
        return { status: "OK", value: g[`${c},${r}`] ?? null };
      },
    };
    expect(evaluateFormula("=COLOR_ADD(64,192,48)", ctx).value).toBe(4243504);
    expect(evaluateFormula("=RAWSUBTRACT_ADD(1000,275.5,124.25)", ctx).value).toBe(600.25);
    expect(evaluateFormula("=ROUNDSIG_ADD(4826.74,3)", ctx).value).toBe(4830);
    expect(evaluateFormula("=UNICHAR_ADD(9733)", ctx).value).toBe("★");
    expect(evaluateFormula('=UNICODE_ADD("★")', ctx).value).toBe(9733);
    expect(Number(evaluateFormula("=PHI_ADD(0.75)", ctx).value)).toBeCloseTo(
      Math.exp(-0.5 * 0.75 * 0.75) / Math.sqrt(2 * Math.PI),
      10,
    );
    expect(evaluateFormula("=FLOOR.MATH_ADD(-23.4,4,1)", ctx).value).toBe(-20);
    expect(evaluateFormula("=CEILING.MATH_ADD(-23.4,4,1)", ctx).value).toBe(-24);
    expect(evaluateFormula("=ISO.CEILING_ADD(23.1,4)", ctx).value).toBe(24);
    expect(evaluateFormula("=ERRORTYPE(1/0)", ctx).value).toBe(532);
    expect(evaluateFormula("=ERRORTYPE(SQRT(-9))", ctx).value).toBe(503);

    // ARRAYFORMULA broadcast + strict empty_arg / boolean / lambda guards
    expect(evaluateFormula("=SUM(ARRAYFORMULA(ISO.CEILING_ADD(A1:A2,4)))", ctx).value).toBe(52);
    expect(evaluateFormula("=COLOR_ADD(64,TRUE,48)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=RAWSUBTRACT_ADD(10,)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=ROUNDSIG_ADD(123.4,TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=UNICHAR_ADD(TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=UNICODE_ADD(LAMBDA(x,x))", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=PHI_ADD(TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=FLOOR.MATH_ADD(,4)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=CEILING.MATH_ADD(-23.4,TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=ISO.CEILING_ADD(23.1,)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=ERRORTYPE()", ctx).errorCode).toBe("#VALUE!");

    // 1,310/1,310 STRICTLY UNIQUE Oracle rows
    const oracleSrc = readFileSync(join(process.cwd(), "tests/oracle/libreoffice_xlsx_oracle.test.ts"), "utf-8");
    const rowMatches = [...oracleSrc.matchAll(/\["([A-Z0-9_]+)",\s*\{\s*formula:\s*(?:'([^']*)'|"([^"]*)")\s*\}\]/g)];
    const seenLabels = new Set<string>();
    const seenFormulas = new Set<string>();
    const dupLabels: string[] = [];
    const dupFormulas: string[] = [];
    for (const m of rowMatches) {
      const lbl = m[1]!;
      const f = (m[2] ?? m[3] ?? "").trim();
      if (seenLabels.has(lbl)) dupLabels.push(lbl);
      if (seenFormulas.has(f)) dupFormulas.push(f);
      seenLabels.add(lbl);
      seenFormulas.add(f);
    }
    expect(seenLabels.size).toBeGreaterThanOrEqual(1310);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot cyber` end-to-end + Web Studio v11.8.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v118-cli-"));
    try {
      const inPath = join(dir, "panw_cyber.xlsx");
      const outXlsx = join(dir, "panw_out.xlsx");
      const outMemo = join(dir, "panw_out.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "PANW_Cyber",
            rows: [
              ["Palo Alto Networks — Next-Gen Security & SASE ($ in millions)"],
              ["Metric", "FY 2025"],
              ["Subscription Revenue", 6800],
              ["Product Revenue", 1700],
              ["Total Revenue", 8500],
              ["Subscription Revenue Mix %", "80.0%"],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "cyber",
          inPath,
          "--client",
          "Palo Alto Networks",
          "--out-xlsx",
          outXlsx,
          "--out-memo",
          outMemo,
          "--json",
          "--fail-on-red",
        ],
        { cwd: process.cwd(), encoding: "utf-8" },
      );
      expect(res.status).toBe(0);
      const parsed = JSON.parse(res.stdout);
      expect(parsed.overallStatus).toBe("PASS");
      expect(readFileSync(outMemo, "utf-8")).toContain("Palo Alto Networks");
      const outWb = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "panw_out.xlsx");
      expect(outWb.sheets.some((s) => s.name === "_Crossfoot_Cyber_Audit")).toBe(true);

      const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf-8");
      expect(html).toContain('id="open-cyber-btn"');
      expect(html).toContain('id="cyber-panel"');
      expect(html).toMatch(/9[6-9] Pillars|1[0-9]{2} Pillars/);
      expect(html).toMatch(/Crossfoot v11\.[8-9]\.0|Crossfoot v1[2-9]\./);
      expect(html).not.toMatch(/\sstyle=/i);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
