import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  buildFundNavAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runFundNavAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportFundNavAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v6.1.0 — ASC 946 / IFRS 10 PE & VC Fund NAV Waterfall, Carried Interest & ILPA Multiples Engine, 39-Pillar Deal-Room & 740 Canonical Functions (+10 New)", () => {
  test("CROSSFOOT_VERSION is 6.1.0 and 39-Pillar Deal-Room weights sum to 100% EXACT", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^(?:[6-9]|[1-9]\d+)\.\d+\.\d+$/);
    const bytes = buildCleanXlsxBytes([
      {
        name: "FundIV_PCAP",
        rows: [
          ["ASC 946 / ILPA Partner Capital Account & Multiples ($M)", "FY 2024", "FY 2025"],
          ["Beginning Net Asset Value", 400, 480],
          ["Capital Calls", 100, 80],
          ["Distributions", 60, 120],
          ["Net Investment Income", 10, 12],
          ["Net Realized Gain", 35, 70],
          ["Change in Unrealized Appreciation", 15, 25],
          ["Management Fees", 10, 10],
          ["Carried Interest", 10, 17],
          ["Ending Net Asset Value", 480, 520],
          ["LP Ending NAV", 460, 495],
          ["GP Ending NAV", 20, 25],
          ["Total Committed Capital", 500, 500],
          ["Management Fee Rate", { value: 0.02, styleIdx: 4 }, { value: 0.02, styleIdx: 4 }],
          ["Cumulative Paid-In Capital", 350, 430],
          ["Cumulative Distributions", 180, 300],
          ["Beginning Unfunded Commitment", 250, 150],
          ["Ending Unfunded Commitment", 150, 70],
          ["DPI", 180 / 350, 300 / 430],
          ["RVPI", 480 / 350, 520 / 430],
          ["TVPI", (180 + 480) / 350, (300 + 520) / 430],
          [],
          ["Distribution Waterfall", "", ""],
          ["Return of Capital", 40, 60],
          ["Preferred Return", 10, 20],
          ["GP Catch-Up", 2, 8],
          ["Waterfall Carried Interest", 2, 8],
          ["LP Residual Profit Split", 6, 24],
          ["Total Waterfall Distributions", 60, 120],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(bytes, "clean_fund_v61.xlsx");
    const dr = runExecutiveDiligenceSuite({ xlsxModel: wb });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(39);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const fundPillar = dr.pillars.find((p) => p.id === "FUND_NAV_ASC946")!;
    expect(fundPillar.status).toBe("PASS");
    expect(fundPillar.score).toBe(100);
    expect(fundPillar.weight).toBe(1);
    expect(fundPillar.headline).toContain("TVPI 1.91x");
    expect(dr.fundNavAudit?.overallStatus).toBe("PASS");
    expect(dr.fundNavAudit?.failCount).toBe(0);
    expect(dr.fundNavAudit?.warningCount).toBe(0);
    expect(dr.fundNavAudit?.passCount).toBeGreaterThanOrEqual(20);
  });

  test("Detects broken PCAP NAV Rollforward, LP+GP Split, Unfunded Commitment, ILPA Multiples, Waterfall Sum, Mgmt Fee & all 4 independent AMBER LP/GP Risk Watches", async () => {
    const stressBytes = buildCleanXlsxBytes([
      {
        name: "StressFund",
        rows: [
          ["ASC 946 Stress Fund ($M)", "FY 2025"],
          ["Beginning Net Asset Value", 200],
          ["Capital Calls", 50],
          ["Distributions", 20],
          ["Net Investment Income", -10],
          ["Change in Unrealized Appreciation", -40],
          ["Management Fees", 15], // 15/500 = 3.0% > 2.5% AMBER Fee Drag!
          ["Carried Interest", 5], // > 0 while TVPI < 1.0x -> AMBER GP Clawback Watch!
          ["Ending Net Asset Value", 170], // FAIL: 200+50-20-10-40-15-5 = 160
          ["LP Ending NAV", 150],
          ["GP Ending NAV", 10], // FAIL: 150+10=160 != 170
          ["Total Committed Capital", 500],
          ["Management Fee Rate", { value: 0.02, styleIdx: 4 }], // FAIL: 500*2%=10 != 15
          ["Cumulative Paid-In Capital", 250],
          ["Cumulative Distributions", 30],
          ["Ending Unfunded Commitment", 260], // FAIL: 500-250=250 != 260
          ["DPI", 0.20], // FAIL: 30/250 = 0.12
          ["RVPI", 0.68], // 170/250 = 0.68 PASS
          ["TVPI", 0.85], // FAIL: 0.20+0.68=0.88 != 0.85; AND < 1.0x -> AMBER Underwater Watch!
          ["Return of Capital", 10],
          ["Preferred Return", 5],
          ["Total Waterfall Distributions", 20], // FAIL: 10+5=15 != 20
        ],
      },
      {
        name: "PaperGainFund",
        rows: [
          ["ASC 946 Venture Fund ($M)", "FY 2025"],
          ["Cumulative Paid-In Capital", 100],
          ["Cumulative Distributions", 20],
          ["Ending Net Asset Value", 180],
          ["DPI", 0.20],
          ["RVPI", 1.80],
          ["TVPI", 2.00], // RVPI/TVPI = 90% > 75% when TVPI >= 1.5x -> AMBER Paper Gain Watch!
        ],
      },
    ]);
    const wb = await parseXlsxBytes(stressBytes, "stress_fund.xlsx");
    const rep = runFundNavAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.some((c) => c.accountKey === "FUND_PCAP_NAV_ROLLFORWARD" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "FUND_LP_GP_NAV_SPLIT" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "FUND_UNFUNDED_COMMITMENT_TIE" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "FUND_DPI_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "FUND_TVPI_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "FUND_WATERFALL_SUM_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "FUND_MGMT_FEE_RATE_PROOF" && c.status === "FAIL")).toBe(true);
    // All 4 independent AMBER watches fire!
    expect(rep.checks.some((c) => c.accountKey === "FUND_FEE_DRAG_WATCH" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "FUND_UNDERWATER_TVPI_WATCH" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "FUND_GP_CLAWBACK_WATCH" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "FUND_PAPER_GAIN_WATCH" && c.status === "WARNING")).toBe(true);

    const outXlsx = exportFundNavAuditXlsx(rep, { clientName: "Sequoia Benchmark" });
    const parsedOut = await parseXlsxBytes(outXlsx, "fund_out.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Fund_Audit", "_Crossfoot_Fund_Sched"]);
    expect(buildFundNavAuditMemoMarkdown(rep, { clientName: "Sequoia Benchmark" })).toContain("Sequoia Benchmark");
  });

  test("CLI `crossfoot fundnav` runs end-to-end with --out-xlsx, --out-memo, --fail-on-red", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v61-fund-"));
    try {
      const inPath = join(dir, "fund.xlsx");
      const outXlsx = join(dir, "fund_audit.xlsx");
      const outMemo = join(dir, "fund_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "ASC946",
            rows: [
              ["ASC 946 PE Fund ($M)", "FY 2025"],
              ["Beginning Net Asset Value", 300],
              ["Capital Calls", 50],
              ["Distributions", 40],
              ["Change in Unrealized Appreciation", 45],
              ["Management Fees", 5],
              ["Ending Net Asset Value", 350],
              ["Cumulative Paid-In Capital", 250],
              ["Cumulative Distributions", 150],
              ["DPI", 0.60],
              ["RVPI", 1.40],
              ["TVPI", 2.00],
            ],
          },
        ]),
      );
      const code = await runCli([
        "fundnav",
        inPath,
        "--client",
        "KKR Flagship",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--fail-on-red",
      ]);
      expect(code).toBe(0);
      const outWb = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "fund_audit.xlsx");
      expect(outWb.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Fund_Audit", "_Crossfoot_Fund_Sched"]);
      expect(readFileSync(outMemo, "utf-8")).toContain("KKR Flagship");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("v6.1.0 740-Function Milestone: all +10 new *.DIST.LT functions evaluate accurately, reject booleans & broadcast inside ARRAYFORMULA", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Fns740",
        rows: [
          ["Fn", "Result"],
          ["NORM_LT", { formula: "=NORM.DIST.LT(130,100,15)" }],
          ["LOGNORM_LT", { formula: "=LOGNORM.DIST.LT(10,2,0.5)" }],
          ["GAMMA_LT", { formula: "=GAMMA.DIST.LT(5,2,2)" }],
          ["BINOM_LT", { formula: "=BINOM.DIST.LT(4,10,0.4)" }],
          ["POISSON_LT", { formula: "=POISSON.DIST.LT(3,4)" }],
          ["EXPON_LT", { formula: "=EXPON.DIST.LT(3,0.5)" }],
          ["WEIBULL_LT", { formula: "=WEIBULL.DIST.LT(4,2,2)" }],
          ["BETA_LT", { formula: "=BETA.DIST.LT(0.25,2,3)" }],
          ["T_LT", { formula: "=T.DIST.LT(1.5,8)" }],
          ["NEGBINOM_LT", { formula: "=NEGBINOM.DIST.LT(2,4,0.5)" }],
          ["ARR_EXPON", { formula: "=SUM(ARRAYFORMULA(EXPON.DIST.LT(VSTACK(0,3),0.5)))" }],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(bytes, "fns740.xlsx");
    const sh = wb.sheets[0]!;
    expect(Number(sh.cells.get("B2")?.evaluatedValue)).toBeCloseTo(0.9772498680518208, 9);
    expect(Number(sh.cells.get("B3")?.evaluatedValue)).toBeCloseTo(0.7274670383157374, 9);
    expect(Number(sh.cells.get("B4")?.evaluatedValue)).toBeCloseTo(1 - 3.5 * Math.exp(-2.5), 9);
    expect(Number(sh.cells.get("B5")?.evaluatedValue)).toBeCloseTo(0.6331032576, 9);
    expect(Number(sh.cells.get("B6")?.evaluatedValue)).toBeCloseTo(Math.exp(-4) * (71 / 3), 9);
    expect(Number(sh.cells.get("B7")?.evaluatedValue)).toBeCloseTo(1 - Math.exp(-1.5), 9);
    expect(Number(sh.cells.get("B8")?.evaluatedValue)).toBeCloseTo(1 - Math.exp(-4), 9);
    expect(Number(sh.cells.get("B9")?.evaluatedValue)).toBeCloseTo(0.26171875, 9);
    expect(Number(sh.cells.get("B10")?.evaluatedValue)).toBeCloseTo(0.9139983540240443, 8);
    expect(Number(sh.cells.get("B11")?.evaluatedValue)).toBeCloseTo(0.34375, 9);
    expect(Number(sh.cells.get("B12")?.evaluatedValue)).toBeCloseTo(1 - Math.exp(-1.5), 9);

    const evalCtx = { currentSheet: "Fns740", getCellValue: () => ({ status: "OK" as const, value: null }) };
    for (const f of [
      "=NORM.DIST.LT(TRUE,100,15)",
      "=LOGNORM.DIST.LT(TRUE,2,0.5)",
      "=GAMMA.DIST.LT(TRUE,2,2)",
      "=BINOM.DIST.LT(TRUE,10,0.4)",
      "=POISSON.DIST.LT(TRUE,4)",
      "=EXPON.DIST.LT(TRUE,0.5)",
      "=WEIBULL.DIST.LT(TRUE,2,2)",
      "=BETA.DIST.LT(TRUE,2,3)",
      "=T.DIST.LT(TRUE,8)",
      "=NEGBINOM.DIST.LT(TRUE,4,0.5)",
    ]) {
      const res = evaluateFormula(f, evalCtx);
      expect(res.status).toBe("ERROR");
      if (res.status === "ERROR") expect(res.errorCode).toBe("#VALUE!");
    }
  });

  test("Web Studio v6.1.0 DOM & Strict CSP Invariants (#open-fundnav-btn, #fundnav-panel, 39 Pillars, Crossfoot v6.1.0, ZERO inline style=, ZERO innerHTML)", () => {
    const html = readFileSync(join(import.meta.dir, "../../apps/web/public/index.html"), "utf-8");
    const mainTs = readFileSync(join(import.meta.dir, "../../apps/web/src/main.ts"), "utf-8");
    expect(html).toContain('id="open-fundnav-btn"');
    expect(html).toContain('id="fundnav-panel"');
    expect(html).toContain('id="fundnav-export-xlsx-btn"');
    expect(html).toContain('id="fundnav-copy-md-btn"');
    expect(html).toMatch(/\b(?:39|[4-9]\d)\s+Pillars\b/);
    expect(html).toMatch(/Crossfoot v(?:[6-9]|[1-9]\d+)\.\d+\.\d+/);
    expect(html).not.toMatch(/\sstyle\s*=/i);
    expect(mainTs).not.toContain(".innerHTML");
  });
});
