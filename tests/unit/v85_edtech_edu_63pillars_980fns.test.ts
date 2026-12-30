import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  CROSSFOOT_VERSION,
  buildEdtechEduAuditMemoMarkdown,
  runEdtechEduAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportEdtechEduAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v8.5.0 — EdTech & Higher Education Engine (#63), 63-Pillar Deal-Room & 980 Canonical Functions", () => {
  test("PASS: Clean EdTech + Higher-Ed schedule (Duolingo/Coursera + Adtalem/Stride KPIs) ties all 14 proofs + 2-tab live COUNTIF .xlsx export", async () => {
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "EduMetrics",
        rows: [
          ["Coursera & Global University Platform ($ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          // Learner Engagement & Subscriptions (unscaled counts & unit ARPU)
          ["Daily Active Users (actuals)", 1000000, 1200000],
          ["Monthly Active Users (actuals)", 4000000, 4000000],
          ["DAU/MAU Stickiness (%)", 0.25, 0.30],
          ["Paid Subscribers (actuals)", 400000, 500000],
          ["Paid Subscriber Conversion (%)", 0.10, 0.125],
          ["Annual ARPU ($/user)", 200, 220],
          ["Subscription Revenue ($M)", 80, 110],
          // Higher-Ed Enrollments & Persistence
          ["Beginning Enrollments (actuals)", 20000, 22000],
          ["New Student Starts (actuals)", 8000, 9000],
          ["Graduates (actuals)", 4000, 4500],
          ["Student Drops (actuals)", 2000, 2500],
          ["Ending Enrollments (actuals)", 22000, 24000],
          ["Student Retention Rate (%)", 0.90, 0.886363636],
          // Revenue Mix, Rev/Student, Content Rev Share & Title IV 90/10
          ["Enterprise Revenue ($M)", 60, 80],
          ["Degrees Revenue ($M)", 80, 98],
          ["Total Revenue ($M)", 220, 288],
          ["Revenue per Enrolled Student ($/student)", 10000, 12000],
          ["Instructor Payouts ($M)", 55, 72],
          ["Instructor Revenue Share (%)", 0.25, 0.25],
          ["Title IV Federal Aid Revenue ($M)", 132, 172.8],
          ["Title IV Share (%)", 0.60, 0.60],
          // P&L
          ["Cost of Revenue ($M)", 66, 86.4],
          ["Gross Profit ($M)", 154, 201.6],
          ["Gross Margin (%)", 0.70, 0.70],
          ["Sales and Marketing ($M)", 55, 69.12],
          ["S&M % of Revenue", 0.25, 0.24],
          ["Adjusted EBITDA ($M)", 44, 63.36],
          ["Adjusted EBITDA Margin (%)", 0.20, 0.22],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(xlsxBytes, "edu_clean.xlsx");
    const rep = runEdtechEduAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBeGreaterThanOrEqual(25);
    expect(rep.metrics.latestDauMauPct).toBeCloseTo(0.30, 4);
    expect(rep.metrics.latestPaidConversionPct).toBeCloseTo(0.125, 4);
    expect(rep.metrics.latestEnrollments).toBe(24000);
    expect(rep.metrics.latestRetentionPct).toBeCloseTo(0.88636, 4);
    expect(rep.metrics.latestRevPerStudent).toBeCloseTo(12000, 1);
    expect(rep.metrics.latestTitleIvPct).toBeCloseTo(0.60, 4);
    expect(rep.metrics.latestGrossMarginPct).toBeCloseTo(0.70, 4);
    expect(rep.metrics.latestEbitdaMarginPct).toBeCloseTo(0.22, 4);

    // 2-tab live COUNTIF .xlsx export roundtrip
    const outXlsx = exportEdtechEduAuditXlsx(rep, { clientName: "Global EdTech Corp" });
    const parsedOut = await parseXlsxBytes(outXlsx, "edu_audit.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Edu_Audit", "_Crossfoot_Edu_Sched"]);
    const auditSheet = parsedOut.sheets[0]!;
    const passFormulaCell = Array.from(auditSheet.cells.values()).find((c) => c.formula?.includes('COUNTIF(') && c.formula.includes('"PASS"'));
    expect(passFormulaCell?.evaluatedValue).toBe(rep.passCount);
  });

  test("FAIL & AMBER Watches: catches Enrollment Rollforward break, Title IV 90/10 watch (>85%), low stickiness (<20%), low retention (<75%), high S&M (>35%), thin margin", async () => {
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "ForProfitSchool",
        rows: [
          ["Campus For-Profit University ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Daily Active Users (actuals)", 150000],
          ["Monthly Active Users (actuals)", 1000000],
          ["DAU/MAU Stickiness (%)", 0.15], // AMBER < 20%
          ["Beginning Enrollments (actuals)", 10000],
          ["New Student Starts (actuals)", 3000],
          ["Graduates (actuals)", 1000],
          ["Student Drops (actuals)", 3000],
          ["Ending Enrollments (actuals)", 9500], // FAIL: expected 10000+3000-1000-3000 = 9000!
          ["Student Retention Rate (%)", 0.70], // AMBER < 75%
          ["Total Revenue ($M)", 100],
          ["Title IV Federal Aid Revenue ($M)", 87],
          ["Title IV Share (%)", 0.87], // AMBER > 85% (90/10 danger zone!)
          ["Sales and Marketing ($M)", 40],
          ["S&M % of Revenue", 0.40], // AMBER > 35%
          ["Cost of Revenue ($M)", 70],
          ["Gross Profit ($M)", 30],
          ["Gross Margin (%)", 0.30], // AMBER < 35% higher-ed floor
          ["Adjusted EBITDA ($M)", 8],
          ["Adjusted EBITDA Margin (%)", 0.08], // AMBER < 12%
        ],
      },
    ]);
    const wb = await parseXlsxBytes(xlsxBytes, "school_break.xlsx");
    const rep = runEdtechEduAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.some((c) => c.accountKey === "EDU_ENROLL_ROLLFORWARD_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "EDU_WATCH_LOW_STICKINESS" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "EDU_WATCH_LOW_RETENTION" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "EDU_WATCH_HIGH_TITLE_IV" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "EDU_WATCH_HIGH_SM_INTENSITY" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "EDU_WATCH_THIN_MARGIN" && c.status === "WARNING")).toBe(true);
  });

  test("63-Pillar IC Deal-Room: exact 100% weights (37×2% + 26×1% = 100%), EDTECH_HIGHER_ED integrated & RETAIL rebalanced to 1%", async () => {
    const eduBytes = buildCleanXlsxBytes([
      {
        name: "DuolingoKPIs",
        rows: [
          ["Duolingo EdTech KPIs ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Daily Active Users (actuals)", 40000000],
          ["Monthly Active Users (actuals)", 116000000],
          ["DAU/MAU Stickiness (%)", 40 / 116],
          ["Paid Subscribers (actuals)", 9500000],
          ["Paid Subscriber Conversion (%)", 9.5 / 116],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(eduBytes, "duol.xlsx");
    const dr = runExecutiveDiligenceSuite({ xlsxModel: wb });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(63);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const eduPillar = dr.pillars.find((p) => p.id === "EDTECH_HIGHER_ED");
    expect(eduPillar?.status).toBe("PASS");
    expect(eduPillar?.weight).toBe(1);
    const retPillar = dr.pillars.find((p) => p.id === "RETAIL_HOSPITALITY_UNIT_ECON");
    expect(retPillar?.weight).toBe(1);

    const emptyDr = runExecutiveDiligenceSuite({});
    expect(emptyDr.pillars.length).toBeGreaterThanOrEqual(63);
    expect(emptyDr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
  });

  test("980 Canonical Functions: 10 new v8.5.0 LEGACY.* Text/Coercion handlers + ARRAYFORMULA + strict empty_arg/boolean + 980/980 unique Oracle rows", () => {
    const ctx = { currentSheet: "S", getCellValue: () => ({ status: "OK" as const, value: null }) };
    expect(evaluateFormula('=LEGACY.UPPER("coursera")', ctx)).toEqual({ status: "OK", value: "COURSERA" });
    expect(evaluateFormula('=LEGACY.LOWER("DUOLINGO")', ctx)).toEqual({ status: "OK", value: "duolingo" });
    expect(evaluateFormula('=LEGACY.PROPER("higher education")', ctx)).toEqual({ status: "OK", value: "Higher Education" });
    expect(evaluateFormula('=LEGACY.REPT("ED",3)', ctx)).toEqual({ status: "OK", value: "EDEDED" });
    expect(evaluateFormula('=LEGACY.EXACT("EdTech","EdTech")', ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula('=LEGACY.EXACT("EdTech","edtech")', ctx)).toEqual({ status: "OK", value: false });
    expect(evaluateFormula('=LEGACY.VALUE("$12,345.50")', ctx)).toEqual({ status: "OK", value: 12345.5 });
    expect(evaluateFormula('=LEGACY.TEXT(0.875,"0.0%")', ctx)).toEqual({ status: "OK", value: "87.5%" });
    expect(evaluateFormula('=LEGACY.CONCATENATE("Edu","-","2027")', ctx)).toEqual({ status: "OK", value: "Edu-2027" });
    expect(evaluateFormula('=LEGACY.CLEAN("Ed"&CHAR(10)&"Tech")', ctx)).toEqual({ status: "OK", value: "EdTech" });
    expect(evaluateFormula('=LEGACY.CODE("E")', ctx)).toEqual({ status: "OK", value: 69 });

    // Strict empty_arg, boolean guards & ARRAYFORMULA broadcast!
    expect(evaluateFormula("=LEGACY.UPPER()", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEGACY.REPT("X",TRUE)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEGACY.TEXT(TRUE,"0.0%")', ctx)).toEqual({ status: "OK", value: "TRUE" });
    expect(evaluateFormula('=LEGACY.TEXT(,"0.0%")', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.VALUE(TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=INDEX(ARRAYFORMULA(LEGACY.UPPER(VSTACK("duol","cour"))),2,1)', ctx)).toEqual({ status: "OK", value: "COUR" });
    expect(evaluateFormula('=INDEX(ARRAYFORMULA(LEGACY.REPT(VSTACK("A","B"),2)),2,1)', ctx)).toEqual({ status: "OK", value: "BB" });

    // Verify 980/980 strictly unique Live Calc Oracle rows!!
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
    expect(seenLabels.size).toBeGreaterThanOrEqual(980);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot edtech` end-to-end + Web Studio v8.5.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v85-"));
    try {
      const inPath = join(dir, "stride.xlsx");
      const outXlsx = join(dir, "stride_audit.xlsx");
      const outMemo = join(dir, "stride_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "StrideK12",
            rows: [
              ["Stride Inc. K12 Enrollments ($ in millions)"],
              ["Metric", "FY 2025"],
              ["Beginning Enrollments (actuals)", 180000],
              ["New Student Starts (actuals)", 60000],
              ["Graduates (actuals)", 20000],
              ["Student Drops (actuals)", 15000],
              ["Ending Enrollments (actuals)", 205000],
              ["Total Revenue ($M)", 2050],
              ["Revenue per Enrolled Student ($/student)", 10000],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "edtech",
          inPath,
          "--client",
          "Stride Inc.",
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
      expect(readFileSync(outMemo, "utf8")).toContain("Crossfoot Institutional EdTech, Higher Education & Online Learning Audit Memo");
      expect(readFileSync(outMemo, "utf8")).toContain("Stride Inc.");
      expect(buildEdtechEduAuditMemoMarkdown(parsed, { clientName: "Stride Inc." })).toContain("Stride Inc.");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }

    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(CROSSFOOT_VERSION).toMatch(/^(?:8\.[2-9]|9|\d{2,})\./);
    expect(html).toContain('id="open-edtech-btn"');
    expect(html).toContain('id="edtech-panel"');
    expect(html).toMatch(/(?:6\d|[7-9]\d) Pillars/);
    expect(html).not.toMatch(/\sstyle=/i);
    expect(mainTs).not.toMatch(/\.innerHTML\b|\.outerHTML\b/);
  });
});
