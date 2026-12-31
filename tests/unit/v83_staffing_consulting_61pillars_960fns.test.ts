import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  CROSSFOOT_VERSION,
  buildStaffingConsultingAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runStaffingConsultingAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportStaffingConsultingAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v8.3.0 — Commercial Engine #61 Professional Services, IT Consulting & Staffing + 61-Pillar Deal-Room + 960 Canonical Functions", () => {
  test("Accenture/FTI IT Consulting & Robert Half Staffing 2-Period PASS + Live =COUNTIF .xlsx Export", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Accenture_Consulting",
        rows: [
          ["Accenture Advisory & IT Consulting ($ in thousands)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Beginning Headcount", 10000, 10800],
          ["Gross Hires", 2400, 2600],
          ["Attrition / Departures", 1600, 1620],
          ["Ending Headcount", 10800, 11780],
          ["Attrition Rate (%)", 1600 / 10400, 1620 / 11290],
          ["Billable Headcount", 10000, 11000],
          ["Available Hours per FTE", 2000, 2000],
          ["Consultant Utilization (%)", 0.80, 0.82],
          ["Total Billable Hours (in thousands)", 16000, 18040],
          ["Standard List Bill Rate ($/hr)", 220, 225],
          ["Realized Bill Rate ($/hr)", 200, 207],
          ["Fee Realization Rate (%)", 200 / 220, 207 / 225],
          ["Hourly Pay Rate ($/hr)", 130, 134.55],
          ["Hourly Bill-to-Pay Spread ($/hr)", 70, 72.45],
          ["Bill-to-Pay Gross Margin (%)", 0.35, 0.35],
          ["Consulting Fee Revenue", 3200000, 3734280],
          ["Revenue per FTE ($ in thousands)", 3200000 / 10400, 3734280 / 11290],
          ["New Bookings", 3680000, 4481136],
          ["Book-to-Bill Ratio (x)", 1.15, 1.20],
          ["Ending Backlog", 4800000, 5601420],
          ["Backlog Coverage (Months)", 18.0, 18.0],
          ["Cost of Services", 2080000, 2427282],
          ["Gross Profit", 1120000, 1306998],
          ["Gross Margin (%)", 0.35, 0.35],
          ["Adjusted EBITDA", 640000, 784198.8],
          ["Adjusted EBITDA Margin (%)", 0.20, 0.21],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "accenture_consulting.xlsx");
    const rep = runStaffingConsultingAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBeGreaterThanOrEqual(25);
    expect(rep.checks.some((c) => c.accountKey === "PRO_BILLABLE_HOURS_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "PRO_BILLING_REV_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "PRO_REV_PER_FTE_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "PRO_HOURLY_SPREAD_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "PRO_BILL_PAY_MARGIN_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "PRO_HEADCOUNT_ROLLFORWARD_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "PRO_HEADCOUNT_CARRYFORWARD_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "PRO_ATTRITION_RATE_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "PRO_BOOK_TO_BILL_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "PRO_BACKLOG_COVERAGE_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "PRO_REALIZATION_RATE_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "PRO_GROSS_PROFIT_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "PRO_GROSS_MARGIN_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "PRO_EBITDA_MARGIN_PROOF" && c.status === "PASS")).toBe(true);

    // 2-tab live =COUNTIF .xlsx export round-trip
    const xlsxOut = exportStaffingConsultingAuditXlsx(rep, { clientName: "Accenture plc", reviewer: "KB" });
    const parsedOut = await parseXlsxBytes(xlsxOut, "pro_audit.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Pro_Audit", "_Crossfoot_Pro_Sched"]);
    const auditSheet = parsedOut.sheets[0]!;
    const countIfCell = [...auditSheet.cells.values()].find((c) => c.formula?.includes("=COUNTIF("));
    expect(countIfCell).toBeDefined();
    expect(Number(countIfCell?.evaluatedValue)).toBe(rep.passCount);
  });

  test("Breaks + All 5 Independent AMBER Watches (Low Util, High Attrition, Weak B2B, Low Realization, Thin Margin)", async () => {
    const stressBytes = buildCleanXlsxBytes([
      {
        name: "Stressed_Staffing",
        rows: [
          ["Stressed Staffing & Advisory ($ in thousands)"],
          ["Metric", "FY 2025"],
          ["Beginning Headcount", 1000],
          ["Gross Hires", 200],
          ["Attrition", 300],
          ["Ending Headcount", 950], // BREAK: should be 900
          ["Attrition Rate (%)", 0.30], // > 22% -> PRO_WATCH_HIGH_ATTRITION
          ["Billable Headcount", 900],
          ["Available Hours per FTE", 2000],
          ["Utilization (%)", 0.65], // < 72% -> PRO_WATCH_LOW_UTIL
          ["Total Billable Hours (in thousands)", 1170],
          ["Standard List Bill Rate ($/hr)", 200],
          ["Realized Bill Rate ($/hr)", 160],
          ["Fee Realization Rate (%)", 0.80], // < 85% -> PRO_WATCH_LOW_REALIZATION
          ["Consulting Revenue", 187200],
          ["New Bookings", 168480],
          ["Book-to-Bill Ratio (x)", 0.90], // < 1.00x -> PRO_WATCH_WEAK_BTB
          ["Cost of Services", 155376],
          ["Gross Profit", 31824],
          ["Gross Margin (%)", 0.17], // < 20% -> PRO_WATCH_THIN_MARGIN
          ["Adjusted EBITDA", 18720],
          ["Adjusted EBITDA Margin (%)", 0.10], // < 12%
        ],
      },
    ]);
    const rStress = runStaffingConsultingAudit({ xlsxModel: await parseXlsxBytes(stressBytes, "stress_pro.xlsx") });
    expect(rStress.overallStatus).toBe("FAIL");
    expect(rStress.checks.some((c) => c.accountKey === "PRO_HEADCOUNT_ROLLFORWARD_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "PRO_WATCH_LOW_UTIL" && c.status === "WARNING")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "PRO_WATCH_HIGH_ATTRITION" && c.status === "WARNING")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "PRO_WATCH_WEAK_BTB" && c.status === "WARNING")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "PRO_WATCH_LOW_REALIZATION" && c.status === "WARNING")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "PRO_WATCH_THIN_MARGIN" && c.status === "WARNING")).toBe(true);
  });

  test("61-Pillar IC Deal-Room Exact 100% Weights (39×2% + 22×1% = 100%) + Non-Consulting Rejection", async () => {
    const ftiBytes = buildCleanXlsxBytes([
      {
        name: "FTI_Consulting",
        rows: [
          ["FTI Consulting Advisory ($ in thousands)"],
          ["Metric", "FY 2025"],
          ["Billable Headcount", 5000],
          ["Available Hours per FTE", 2000],
          ["Consultant Utilization (%)", 0.78],
          ["Total Billable Hours (in thousands)", 7800],
          ["Realized Bill Rate ($/hr)", 400],
          ["Consulting Revenue", 3120000],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(ftiBytes, "fti.xlsx");
    const dr = runExecutiveDiligenceSuite({ xlsxModel: wb });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(61);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const proPillar = dr.pillars.find((p) => p.id === "STAFFING_CONSULTING_PRO");
    expect(proPillar?.status).toBe("PASS");
    expect(proPillar?.weight).toBe(1);
    const pharmaPillar = dr.pillars.find((p) => p.id === "PHARMA_PIPELINE_ECON");
    expect(pharmaPillar?.weight).toBe(1);

    const emptyDr = runExecutiveDiligenceSuite({});
    expect(emptyDr.pillars.length).toBeGreaterThanOrEqual(61);
    expect(emptyDr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);

    // Non-consulting (Pure SaaS ARR) MUST be rejected as INCOMPLETE!
    const saasBytes = buildCleanXlsxBytes([
      {
        name: "SaaS_ARR",
        rows: [
          ["SaaS Metrics ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Beginning ARR", 100],
          ["New ARR", 40],
          ["Churned ARR", 10],
          ["Ending ARR", 130],
        ],
      },
    ]);
    expect(runStaffingConsultingAudit({ xlsxModel: await parseXlsxBytes(saasBytes, "saas.xlsx") }).overallStatus).toBe("INCOMPLETE");
  });

  test("960 Canonical Functions: 10 new v8.3.0 LEGACY.* Date/Time handlers + ARRAYFORMULA + strict empty_arg/boolean + 960/960 unique Oracle rows", () => {
    const ctx = {
      currentSheet: "S",
      getCellValue: () => ({ status: "OK" as const, value: null }),
    };
    expect(evaluateFormula("=LEGACY.YEAR(DATE(2027,8,19))", ctx)).toEqual({ status: "OK", value: 2027 });
    expect(evaluateFormula("=LEGACY.MONTH(DATE(2027,8,19))", ctx)).toEqual({ status: "OK", value: 8 });
    expect(evaluateFormula("=LEGACY.DAY(DATE(2027,8,19))", ctx)).toEqual({ status: "OK", value: 19 });
    expect(evaluateFormula("=LEGACY.HOUR(TIME(16,42,35))", ctx)).toEqual({ status: "OK", value: 16 });
    expect(evaluateFormula("=LEGACY.MINUTE(TIME(16,42,35))", ctx)).toEqual({ status: "OK", value: 42 });
    expect(evaluateFormula("=LEGACY.SECOND(TIME(16,42,35))", ctx)).toEqual({ status: "OK", value: 35 });
    expect(evaluateFormula("=LEGACY.WEEKDAY(DATE(2027,8,19),2)", ctx)).toEqual({ status: "OK", value: 4 });
    expect(evaluateFormula("=LEGACY.WEEKNUM(DATE(2027,8,19),2)", ctx)).toEqual({ status: "OK", value: 34 });
    expect(evaluateFormula("=LEGACY.ISOWEEKNUM(DATE(2027,8,19))", ctx)).toEqual({ status: "OK", value: 33 });
    expect(Number(evaluateFormula('=LEGACY.TIMEVALUE("16:42:35")', ctx).value)).toBeCloseTo((16 * 3600 + 42 * 60 + 35) / 86400, 8);

    // Strict empty_arg, boolean guards & ARRAYFORMULA broadcast!
    expect(evaluateFormula("=LEGACY.YEAR()", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.YEAR(TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.MONTH(TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.DAY(TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.HOUR(TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.MINUTE(TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.SECOND(TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.WEEKDAY(TRUE,2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.WEEKNUM(DATE(2027,8,19),TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.ISOWEEKNUM(TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.TIMEVALUE(TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(Number(evaluateFormula("=INDEX(ARRAYFORMULA(LEGACY.YEAR(VSTACK(DATE(2026,1,1),DATE(2027,8,19)))),2,1)", ctx).value)).toBe(2027);

    // Verify 960/960 strictly unique Live Calc Oracle rows!!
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
    expect(seenLabels.size).toBeGreaterThanOrEqual(960);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot consulting` end-to-end + Web Studio v8.3.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v83-"));
    try {
      const inPath = join(dir, "roberthalf.xlsx");
      const outXlsx = join(dir, "roberthalf_audit.xlsx");
      const outMemo = join(dir, "roberthalf_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "RobertHalf_Staffing",
            rows: [
              ["Robert Half Contract Talent ($ in thousands)"],
              ["Metric", "FY 2025"],
              ["Realized Bill Rate ($/hr)", 100],
              ["Hourly Pay Rate ($/hr)", 62],
              ["Hourly Bill-to-Pay Spread ($/hr)", 38],
              ["Bill-to-Pay Gross Margin (%)", 0.38],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "consulting",
          inPath,
          "--client",
          "Robert Half Inc.",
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
      expect(readFileSync(outMemo, "utf8")).toContain("Crossfoot Institutional Professional Services, IT Consulting & Staffing Audit Memo");
      expect(readFileSync(outMemo, "utf8")).toContain("Robert Half Inc.");
      expect(buildStaffingConsultingAuditMemoMarkdown(parsed, { clientName: "Robert Half Inc." })).toContain("Robert Half Inc.");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }

    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(CROSSFOOT_VERSION).toMatch(/^(?:8\.[2-9]|9|\d{2,})\./);
    expect(html).toContain('id="open-consulting-btn"');
    expect(html).toContain('id="consulting-panel"');
    expect(html).toMatch(/\b(?:\d{2,3})\s+Pillars/);
    expect(html).not.toMatch(/\sstyle=/i);
    expect(mainTs).not.toMatch(/\.innerHTML\b|\.outerHTML\b/);
  });
});
