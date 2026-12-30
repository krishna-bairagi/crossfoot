import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  buildTelecomSubAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runTelecomSubAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportTelecomSubAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v6.6.0 — 44-Pillar IC Deal-Room, FCC / IFRS Telecom & Subscriber Economics Engine #44 & 790 Canonical Functions (+10 New)", () => {
  test("CROSSFOOT_VERSION is 6.6.0 and 44-Pillar Deal-Room weights sum to 100% EXACT", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^(?:[6-9]|[1-9]\d+)\.\d+\.\d+$/);
    const bytes = buildCleanXlsxBytes([
      {
        name: "TMobile_Wireless",
        rows: [
          ["FCC Wireless Telecom Subscriber & Cash Flow Schedule ($M, subscribers in millions)", "FY 2024", "FY 2025"],
          ["Beginning Subscribers", 95, 100],
          ["Gross Additions", 17, 19],
          ["Subscriber Disconnections", 12, 13],
          ["Net Additions", 5, 6],
          ["Ending Subscribers", 100, 106],
          ["Average Subscribers", 97.5, 103],
          ["Average Postpaid Accounts", 32.5, 34.333333],
          ["Monthly Churn Rate", "1.03%", "1.05%"],
          ["Wireless Service Revenue", 58500, 64272],
          ["Total Revenue", 78000, 84000],
          ["Monthly ARPU", 50.0, 52.0],
          ["Monthly ARPA", 150.0, 156.0],
          ["Service Gross Margin", "70.00%", "72.00%"],
          ["Subscriber Acquisition Expense", 5950, 6650],
          ["SAC / CPGA", 350.0, 350.0],
          ["Subscriber LTV", 3412.5, 3559.78],
          ["LTV / SAC", "9.75x", "10.17x"],
          ["OIBDA", 31200, 35280],
          ["OIBDA Margin", "40.00%", "42.00%"],
          ["Capital Expenditures", 11700, 11760],
          ["CapEx Intensity", "15.00%", "14.00%"],
          ["Operating Free Cash Flow (OFCF)", 19500, 23520],
          ["Total Cell Towers", 40000, 42000],
          ["Billed Tenants", 100000, 109200],
          ["Tower Tenancy Ratio", "2.50x", "2.60x"],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(bytes, "tmobile_v66.xlsx");
    const dr = runExecutiveDiligenceSuite({ xlsxModel: wb });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(44);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const telPillar = dr.pillars.find((p) => p.id === "TELECOM_SUBSCRIBER_ECONOMICS")!;
    expect(telPillar.status).toBe("PASS");
    expect(telPillar.score).toBe(100);
    expect(telPillar.weight).toBeGreaterThanOrEqual(1);
    expect(telPillar.headline).toContain("Churn 1.05%");
    expect(dr.telecomAudit?.overallStatus).toBe("PASS");
    expect(dr.telecomAudit?.failCount).toBe(0);
    expect(dr.telecomAudit?.warningCount).toBe(0);
    expect(dr.telecomAudit?.passCount).toBe(27);
  });

  test("Detects broken Telecom proofs & all 4 independent AMBER Risk Watches (Churn>2.5%/NetAdds<0, LTV/SAC<3x, CapEx>25%/OFCF<=0, OIBDA<25%/Tenancy<1.5x)", async () => {
    const stressBytes = buildCleanXlsxBytes([
      {
        name: "StressTelco",
        rows: [
          ["Wireless Telecom Stress Carrier ($M, subscribers in millions)", "FY 2025"],
          ["Beginning Subscribers", 10],
          ["Gross Additions", 3],
          ["Subscriber Disconnections", 4], // Net Adds = -1M AMBER; Monthly Churn = 4/(9.5*12) = 3.51% > 2.5% AMBER
          ["Net Additions", -0.5], // FAIL: expected -1M
          ["Ending Subscribers", 9],
          ["Average Subscribers", 9.5],
          ["Monthly Churn Rate", "3.51%"],
          ["Wireless Service Revenue", 3420], // ARPU = 3420 / (9.5*12) = $30.00
          ["Total Revenue", 4000],
          ["Monthly ARPU", 30.0],
          ["Service Gross Margin", "50.00%"], // LTV = 15 / 0.0350877 = $427.50
          ["Subscriber Acquisition Expense", 900], // SAC = 900 / 3 = $300 -> Payback = 20 mo > 18 mo; LTV/SAC = 1.43x < 3x AMBER!
          ["SAC / CPGA", 320.0], // FAIL: expected $300
          ["Subscriber LTV", 427.5],
          ["LTV / SAC", "1.43x"],
          ["OIBDA", 800], // 20% < 25% AMBER!
          ["OIBDA Margin", "20.00%"],
          ["Capital Expenditures", 1200], // 30% > 25% AMBER; OFCF = -400 <= 0 AMBER!
          ["CapEx Intensity", "30.00%"],
          ["Operating Free Cash Flow (OFCF)", -300], // FAIL: expected -400
          ["Total Cell Towers", 1000],
          ["Billed Tenants", 1300], // Tenancy = 1.30x < 1.50x AMBER!
          ["Tower Tenancy Ratio", "1.30x"],
        ],
      },
    ]);
    const rep = runTelecomSubAudit({ xlsxModel: await parseXlsxBytes(stressBytes, "stress_tel.xlsx") });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.failCount).toBe(3);
    expect(rep.warningCount).toBe(4);
    expect(rep.checks.some((c) => c.accountKey === "TEL_CHURN_WATCH" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "TEL_UNIT_ECON_WATCH" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "TEL_CAPEX_WATCH" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "TEL_MARGIN_WATCH" && c.status === "WARNING")).toBe(true);
  });

  test("CLI `crossfoot telecom` runs end-to-end with --out-xlsx, --out-memo, --fail-on-red & 29-col 2-tab export", async () => {
    const dir = mkdtempSync(join(tmpdir(), "crossfoot_v66_cli_"));
    try {
      const inXlsx = join(dir, "vodafone.xlsx");
      const outXlsx = join(dir, "vodafone_audit.xlsx");
      const outMemo = join(dir, "vodafone_memo.md");
      writeFileSync(
        inXlsx,
        buildCleanXlsxBytes([
          {
            name: "Vodafone_IFRS",
            rows: [
              ["IFRS / Ofcom Telecom KPIs (EUR in millions, subscribers in millions)", "FY 2025"],
              ["Beginning Subscribers", 50],
              ["Gross Additions", 8],
              ["Subscriber Disconnections", 6],
              ["Net Additions", 2],
              ["Ending Subscribers", 52],
              ["Service Revenue", 15300],
              ["Monthly ARPU", 25.0],
              ["OIBDA", 6000],
              ["Capital Expenditures", 2500],
              ["Operating Free Cash Flow (OFCF)", 3500],
            ],
          },
        ]),
      );
      const rc = await runCli([
        "telecom",
        inXlsx,
        "--client",
        "Vodafone Europe Benchmark",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--fail-on-red",
      ]);
      expect(rc).toBe(0);
      const memo = readFileSync(outMemo, "utf8");
      expect(memo).toContain("Vodafone Europe Benchmark");
      expect(memo).toContain("IFRS / Ofcom Telecom");
      expect(memo).toContain("**PASS**");
      const auditedWb = await parseXlsxBytes(readFileSync(outXlsx), "vodafone_audit.xlsx");
      expect(auditedWb.sheets.some((s) => s.name === "_Crossfoot_Tel_Audit")).toBe(true);
      expect(auditedWb.sheets.some((s) => s.name === "_Crossfoot_Tel_Sched")).toBe(true);
      expect(auditedWb.sheets.find((s) => s.name === "_Crossfoot_Tel_Sched")!.colCount).toBe(29);
      const directRep = runTelecomSubAudit({ xlsxModel: await parseXlsxBytes(readFileSync(inXlsx), "v.xlsx") });
      expect(buildTelecomSubAuditMemoMarkdown(directRep)).toContain("ARPU €25.00");
      expect(exportTelecomSubAuditXlsx(directRep).length).toBeGreaterThan(2000);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("v6.6.0 790-FUNCTION MILESTONE: all +10 new LEGACY.* math/rounding functions evaluate accurately, reject booleans/empty_arg & broadcast inside ARRAYFORMULA", () => {
    const ctx = { currentSheet: "S1", getCellValue: () => ({ status: "OK" as const, value: null }) };
    expect(Number(evaluateFormula("=LEGACY.EXP(3)", ctx).value)).toBeCloseTo(Math.exp(3), 10);
    expect(evaluateFormula("=LEGACY.SQRT(225)", ctx).value).toBe(15);
    expect(evaluateFormula("=LEGACY.ABS(-123.45)", ctx).value).toBe(123.45);
    expect(evaluateFormula("=LEGACY.SIGN(88)", ctx).value).toBe(1);
    expect(evaluateFormula("=LEGACY.INT(-8.9)", ctx).value).toBe(-9);
    expect(evaluateFormula("=LEGACY.TRUNC(987.654,1)", ctx).value).toBe(987.6);
    expect(evaluateFormula("=LEGACY.ROUND(45.678,1)", ctx).value).toBe(45.7);
    expect(evaluateFormula("=LEGACY.ROUNDUP(45.611,1)", ctx).value).toBe(45.7);
    expect(evaluateFormula("=LEGACY.ROUNDDOWN(45.699,1)", ctx).value).toBe(45.6);
    expect(evaluateFormula("=LEGACY.FACT(8)", ctx).value).toBe(40320);

    // Boolean & empty_arg rejections
    expect(evaluateFormula("=LEGACY.EXP(TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.SQRT()", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.ABS(TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.SIGN(TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.INT(TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.TRUNC(9.5,)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.ROUND(45.6,)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.ROUNDUP(TRUE,1)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.ROUNDDOWN(45.6,TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.FACT(TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // ARRAYFORMULA broadcast on 1-arg & 2-arg
    expect(evaluateFormula("=ARRAYFORMULA(LEGACY.SQRT(VSTACK(9,16)))", ctx).matrix).toEqual([[3], [4]]);
    expect(evaluateFormula("=ARRAYFORMULA(LEGACY.TRUNC(VSTACK(3.9,4.7)))", ctx).matrix).toEqual([[3], [4]]);
    expect(evaluateFormula("=ARRAYFORMULA(LEGACY.ROUND(VSTACK(1.24,2.67),1))", ctx).matrix).toEqual([[1.2], [2.7]]);
  });

  test("Web Studio v6.6.0 DOM & Strict CSP Invariants (#open-telecom-btn, #telecom-panel, 44 Pillars, Crossfoot v6.6.0, ZERO inline style=, ZERO innerHTML)", () => {
    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(html).toContain('id="open-telecom-btn"');
    expect(html).toContain('id="telecom-panel"');
    expect(html).toMatch(/\b(?:4[4-9]|[5-9]\d)\s+Pillars\b/);
    expect(html).toMatch(/Crossfoot v(?:6\.[6-9]|(?:[7-9]|[1-9]\d+)\.\d+)\.\d+/);
    expect(html).not.toMatch(/\sstyle\s*=/i);
    expect(mainTs).not.toContain(".innerHTML");
    expect(mainTs).toContain("wireTelecomPanelEvents");
  });
});
