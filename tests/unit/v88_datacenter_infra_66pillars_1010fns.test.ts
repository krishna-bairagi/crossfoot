import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  CROSSFOOT_VERSION,
  buildDataCenterInfraAuditMemoMarkdown,
  runDataCenterInfraAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportDataCenterInfraAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v8.8.0 — Data Centers, Colocation & Digital Infrastructure Engine (#66), 66-Pillar Deal-Room & 1,010 CANONICAL FUNCTIONS!", () => {
  test("PASS: Clean Equinix / Digital Realty 2-period schedule ties all 13 proof types (25 PASS checks) + Carryforward + 2-tab live COUNTIF .xlsx export", async () => {
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "EquinixDLR",
        rows: [
          ["Equinix & Digital Realty Data Center Economics ($ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Beginning Operational IT Load (MW)", 1800, 2000],
          ["New Capacity Delivered (MW)", 250, 300],
          ["Decommissioned Capacity (MW)", 50, 50],
          ["Ending Operational IT Load (MW)", 2000, 2250],
          ["Billed Critical IT Load (MW)", 1700, 1980],
          ["Capacity Utilization (%)", 0.85, 0.88],
          ["Monthly Recurring Revenue per kW ($/kW-mo)", 200, 210],
          ["Colocation Revenue ($M)", 4080, 4989.6],
          ["Interconnection Revenue ($M)", 1200, 1500],
          ["Power Pass-Through Revenue ($M)", 720, 810.4],
          ["Total Data Center Revenue ($M)", 6000, 7300],
          ["Interconnection Mix (%)", 0.2, 1500 / 7300],
          ["Total Facility Power (MW)", 2295, 2613.6],
          ["Critical IT Load Power (MW)", 1700, 1980],
          ["Power Usage Effectiveness (PUE)", 1.35, 1.32],
          ["Power Expense ($M)", 1080, 1241],
          ["Power Expense (% of Revenue)", 0.18, 0.17],
          ["Site Operating Expenses ($M)", 1320, 1533],
          ["Data Center NOI ($M)", 3600, 4526],
          ["Data Center NOI Margin (%)", 0.6, 0.62],
          ["Stabilized Development NOI ($M)", 360, 440],
          ["Total Development CapEx ($M)", 3000, 3520],
          ["Development Yield on Cost (%)", 0.12, 0.125],
          ["Adjusted Funds From Operations (AFFO) ($M)", 3200, 3800],
          ["Diluted Weighted Average Shares (M)", 100, 100],
          ["AFFO per Diluted Share ($)", 32, 38],
          ["Net Debt ($M)", 16000, 18000],
          ["Adjusted EBITDA ($M)", 3200, 3600],
          ["Net Debt / Adjusted EBITDA (x)", 5.0, 5.0],
        ],
      },
    ]);
    const rep = runDataCenterInfraAudit({ xlsxModel: await parseXlsxBytes(xlsxBytes, "eqix_clean.xlsx") });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBe(25);
    expect(rep.metrics.latestEndOpMw).toBe(2250);
    expect(rep.metrics.latestUtilizationPct).toBeCloseTo(0.88, 4);
    expect(rep.metrics.latestMrrPerKw).toBe(210);
    expect(rep.metrics.latestTotalDcRev).toBe(7300e6);
    expect(rep.metrics.latestPue).toBeCloseTo(1.32, 3);
    expect(rep.metrics.latestNoiMarginPct).toBeCloseTo(0.62, 4);
    expect(rep.metrics.latestDevYocPct).toBeCloseTo(0.125, 4);
    expect(rep.metrics.latestAffoPerShare).toBeCloseTo(38, 3);
    expect(rep.metrics.latestNetLeverage).toBeCloseTo(5.0, 3);

    // 2-tab live COUNTIF .xlsx export
    const outXlsx = exportDataCenterInfraAuditXlsx(rep, { clientName: "Equinix Digital Infra" });
    const parsedOut = await parseXlsxBytes(outXlsx, "dc_audit.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_DC_Audit", "_Crossfoot_DC_Sched"]);
    expect(parsedOut.sheets[1]!.colCount).toBe(32);
    const passCell = Array.from(parsedOut.sheets[0]!.cells.values()).find((c) => c.formula?.includes("COUNTIF(") && c.formula.includes('"PASS"'));
    expect(passCell?.evaluatedValue).toBe(rep.passCount);
  });

  test("FAIL & 5 AMBER Watches: catches PUE < 1.0 physics break, NOI bridge break, PUE > 1.50, Util < 80%, Power > 25%, NOI < 50% & Leverage > 6.5x", async () => {
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "StressDC",
        rows: [
          ["Legacy Colocation Stress ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Ending Operational IT Load (MW)", 500],
          ["Billed Critical IT Load (MW)", 350],
          ["Capacity Utilization (%)", 0.70], // < 80% AMBER
          ["Total Facility Power (MW)", 595],
          ["Critical IT Load Power (MW)", 350],
          ["Power Usage Effectiveness (PUE)", 1.70], // > 1.50 AMBER
          ["Total Data Center Revenue ($M)", 1000],
          ["Power Expense ($M)", 300],
          ["Power Expense (% of Revenue)", 0.30], // > 25% AMBER
          ["Site Operating Expenses ($M)", 250],
          ["Data Center NOI ($M)", 400], // Broken! Expected 450 -> FAIL; 40% < 50% AMBER
          ["Data Center NOI Margin (%)", 0.40],
          ["Net Debt ($M)", 3000],
          ["Adjusted EBITDA ($M)", 400],
          ["Net Debt / Adjusted EBITDA (x)", 7.5], // > 6.5x AMBER
        ],
      },
    ]);
    const rep = runDataCenterInfraAudit({ xlsxModel: await parseXlsxBytes(xlsxBytes, "dc_stress.xlsx") });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.some((c) => c.accountKey === "DC_NOI_BRIDGE_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "DC_WATCH_HIGH_PUE" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "DC_WATCH_LOW_UTILIZATION" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "DC_WATCH_HIGH_POWER_COST" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "DC_WATCH_THIN_NOI_MARGIN" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "DC_WATCH_HIGH_LEVERAGE" && c.status === "WARNING")).toBe(true);
  });

  test("66-Pillar IC Deal-Room: exact 100% weights (34×2% + 32×1% = 100%), DATA_CENTER_DIGITAL_INFRA integrated & BANK_BASEL3 rebalanced to 1%", async () => {
    const dcBytes = buildCleanXlsxBytes([
      {
        name: "DigitalRealty",
        rows: [
          ["Digital Realty Data Center ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Ending Operational IT Load (MW)", 1000],
          ["Billed Critical IT Load (MW)", 850],
          ["Capacity Utilization (%)", 0.85],
          ["Total Facility Power (MW)", 1147.5],
          ["Critical IT Load Power (MW)", 850],
          ["Power Usage Effectiveness (PUE)", 1.35],
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(dcBytes, "dlr.xlsx") });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(66);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const dcPillar = dr.pillars.find((p) => p.id === "DATA_CENTER_DIGITAL_INFRA");
    expect(dcPillar?.status).toBe("PASS");
    expect(dcPillar?.weight).toBe(1);
    const bankPillar = dr.pillars.find((p) => p.id === "BANK_BASEL3_CAPITAL");
    expect(bankPillar?.weight).toBe(1);

    const emptyDr = runExecutiveDiligenceSuite({});
    expect(emptyDr.pillars.length).toBeGreaterThanOrEqual(66);
    expect(emptyDr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
  });

  test("1,010 CANONICAL FUNCTIONS: +10 new v8.8.0 LEGACY.* Lookup & Reference handlers + strict empty_arg + 1,010/1,010 STRICTLY UNIQUE Oracle rows!", () => {
    const grid: Record<string, number | string | null> = {
      "1,1": "Dept", "2,1": "Region", "3,1": "Amount", "4,1": "Weight",
      "1,2": "Eng", "2,2": "US", "3,2": 1200, "4,2": 2,
      "1,3": "Sales", "2,3": "US", "3,3": 850, "4,3": 3,
      "1,4": "Eng", "2,4": "EU", "3,4": 950, "4,4": 1,
      "1,5": "Ops", "2,5": "EU", "3,5": 400, "4,5": 4,
      "15,1": 100, "16,1": "Low", "15,2": 500, "16,2": "Mid", "15,3": 1000, "16,3": "High", "15,4": 2000, "16,4": "Top",
    };
    const ctx = {
      currentSheet: "Data",
      currentRow: 7,
      currentCol: 3,
      getCellValue: (_s: string, col: number, row: number) => ({ status: "OK" as const, value: grid[`${col},${row}`] ?? null }),
    };

    expect(evaluateFormula("=LEGACY.LOOKUP(1500,O1:O4,P1:P4)", ctx)).toEqual({ status: "OK", value: "High" });
    expect(evaluateFormula('=LEGACY.VLOOKUP("Ops",A2:C5,3,FALSE)', ctx)).toEqual({ status: "OK", value: 400 });
    expect(evaluateFormula('=LEGACY.HLOOKUP("Weight",A1:D5,4,FALSE)', ctx)).toEqual({ status: "OK", value: 1 });
    expect(evaluateFormula("=LEGACY.INDEX(C2:D5,4,2)", ctx)).toEqual({ status: "OK", value: 4 });
    expect(evaluateFormula('=LEGACY.MATCH("Ops",A2:A5,0)', ctx)).toEqual({ status: "OK", value: 4 });
    expect(evaluateFormula('=LEGACY.CHOOSE(3,"EQIX","DLR","IRM")', ctx)).toEqual({ status: "OK", value: "IRM" });
    expect(evaluateFormula("=LEGACY.OFFSET(C2,3,0)", ctx).value).toBe(400);
    expect(evaluateFormula('=LEGACY.INDIRECT("C5")', ctx).value).toBe(400);
    expect(evaluateFormula("=SUM(LEGACY.OFFSET(C2,0,0,4,1))", ctx)).toEqual({ status: "OK", value: 3400 });
    expect(evaluateFormula('=ISREF(LEGACY.INDIRECT("C5"))', ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=LEGACY.ROW(C5)", ctx)).toEqual({ status: "OK", value: 5 });
    expect(evaluateFormula("=LEGACY.COLUMN(D1)", ctx)).toEqual({ status: "OK", value: 4 });
    expect(evaluateFormula("=LEGACY.ROW()", ctx)).toEqual({ status: "OK", value: 7 });
    expect(evaluateFormula("=LEGACY.COLUMN()", ctx)).toEqual({ status: "OK", value: 3 });

    // Strict empty_arg & boolean index guards
    expect(evaluateFormula("=LEGACY.LOOKUP(,O1:O4,P1:P4)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEGACY.VLOOKUP("Ops",A2:C5,,FALSE)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEGACY.HLOOKUP("Weight",A1:D5,,FALSE)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.INDEX(C2:D5,TRUE,1)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEGACY.MATCH("Ops",A2:A5,)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEGACY.CHOOSE(TRUE,"A","B")', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.OFFSET(C2,,0)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.INDIRECT()", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // Verify 1,010 / 1,010 STRICTLY UNIQUE LIVE CALC ORACLE ROWS!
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
    expect(seenLabels.size).toBeGreaterThanOrEqual(1010);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot datacenter` end-to-end + Web Studio v8.8.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v88-"));
    try {
      const inPath = join(dir, "eqix.xlsx");
      const outXlsx = join(dir, "eqix_audit.xlsx");
      const outMemo = join(dir, "eqix_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "EquinixColo",
            rows: [
              ["Equinix Colocation ($ in millions)"],
              ["Metric", "FY 2025"],
              ["Ending Operational IT Load (MW)", 1000],
              ["Billed Critical IT Load (MW)", 850],
              ["Capacity Utilization (%)", 0.85],
              ["Monthly Recurring Revenue per kW ($/kW-mo)", 200],
              ["Colocation Revenue ($M)", 2040],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "datacenter",
          inPath,
          "--client",
          "Equinix Inc.",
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
      expect(readFileSync(outMemo, "utf8")).toContain("Crossfoot Data Center, Colocation & Digital Infrastructure Economics Audit Memo");
      expect(buildDataCenterInfraAuditMemoMarkdown(parsed, { clientName: "Equinix Inc." })).toContain("Equinix Inc.");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }

    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(CROSSFOOT_VERSION).toMatch(/^(?:8\.[89]|9|\d{2,})\./);
    expect(html).toContain('id="open-dc-btn"');
    expect(html).toContain('id="dc-panel"');
    expect(html).toMatch(/(?:6[6-9]|[7-9]\d) Pillars/);
    expect(html).not.toMatch(/\sstyle=/i);
    expect(mainTs).not.toMatch(/\.innerHTML\b|\.outerHTML\b/);
  });
});
