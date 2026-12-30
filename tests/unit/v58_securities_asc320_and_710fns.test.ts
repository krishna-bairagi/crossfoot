import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  buildSecuritiesAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runSecuritiesAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportSecuritiesAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v5.8.0 — ASC 320 / ASC 321 / IFRS 9 Marketable Securities (HTM/AFS/Trading), SVB Underwater HTM Watch, 36-Pillar Deal-Room & 710 Canonical Functions (+10 New)", () => {
  test("Institutional ASC 320 AFS/HTM Fair Value Bridges, Portfolio Classification Sum, AOCI & CECL ACL Rollforwards, SVB Underwater HTM Watch, 36-Pillar Deal-Room & CLI", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^(?:[5-9]|[1-9]\d+)\.\d+\.\d+$/);

    // Clean 2-year Corporate Treasury / Bank Marketable Securities Portfolio (USD in millions)
    // FY 2024:
    //   AFS: Cost 500 + Gross Gain 12 - Gross Loss 20 - ACL 2 = AFS FV 490 (Net Unreal = -8, Overhang 4% <= 10%)
    //   HTM: Cost 400 - ACL 4 = Net CV 396; HTM FV = 400 + 5 - 15 = 390 (Underwater 2.5% <= 10%)
    //   Cash Equivalents = 100, Trading / Equity = 50 -> Total = 100 + 490 + 396 + 50 = 1036
    //   AOCI Rollforward: Beg -10 + Holding +4 + Reclass -2 = End -8
    //   ASC 326-30 ACL Rollforward: Beg 5 + Provision 2 - Write-Offs 1 = End 6
    // FY 2025:
    //   AFS: Cost 600 + Gross Gain 18 - Gross Loss 10 - ACL 2 = AFS FV 606 (Net Unreal = +8, Overhang 1.67% <= 10%)
    //   HTM: Cost 450 - ACL 5 = Net CV 445; HTM FV = 450 + 10 - 12 = 448 (Underwater 0.44% <= 10%)
    //   Cash Equivalents = 120, Trading / Equity = 60 -> Total = 120 + 606 + 445 + 60 = 1231
    //   AOCI Rollforward: Beg -8 + Holding +18 + Reclass -2 = End +8
    //   ASC 326-30 ACL Rollforward: Beg 6 + Provision 2 - Write-Offs 1 = End 7
    const cleanBytes = buildCleanXlsxBytes([
      {
        name: "ASC320_Marketable_Sec",
        rows: [
          ["ASC 320 / ASC 321 Marketable Debt & Equity Securities (USD in millions)", "FY 2024", "FY 2025"],
          ["Available-for-Sale (AFS) Debt Securities", null, null],
          ["Amortized Cost", 500, 600],
          ["Gross Unrealized Gains", 12, 18],
          ["Gross Unrealized Losses", 20, 10],
          ["Net Unrealized Gain/(Loss)", -8, 8],
          ["Allowance for Credit Losses", 2, 2],
          ["Fair Value", 490, 606],
          ["Held-to-Maturity (HTM) Debt Securities", null, null],
          ["Amortized Cost", 400, 450],
          ["Allowance for Credit Losses", 4, 5],
          ["HTM Net Carrying Amount", 396, 445],
          ["Gross Unrecognized Gains", 5, 10],
          ["Gross Unrecognized Losses", 15, 12],
          ["Fair Value", 390, 448],
          ["Cash Equivalents", 100, 120],
          ["Marketable Equity Securities", 50, 60],
          ["Total Marketable Securities", 1036, 1231],
          ["AOCI Unrealized Gain/(Loss) Rollforward", null, null],
          ["Beginning AOCI Unrealized Gain/(Loss)", -10, -8],
          ["Unrealized Holding Gains/(Losses)", 4, 18],
          ["Reclassification Adjustment for Realized Gains", -2, -2],
          ["Ending AOCI Unrealized Gain/(Loss)", -8, 8],
          ["Beginning Allowance for Credit Losses", 5, 6],
          ["Credit Loss Provision", 2, 2],
          ["Credit Loss Write-Offs", 1, 1],
          ["Ending Allowance for Credit Losses", 6, 7],
        ],
      },
    ]);

    const cleanModel = await parseXlsxBytes(cleanBytes, "sec320_clean.xlsx");
    const cleanRep = runSecuritiesAudit({ xlsxModel: cleanModel });
    expect(cleanRep.overallStatus).toBe("PASS");
    expect(cleanRep.failCount).toBe(0);
    expect(cleanRep.warningCount).toBe(0);
    expect(cleanRep.metrics.standardLabel).toBe("ASC 320 / ASC 321");
    expect(cleanRep.metrics.hasAfsSchedule).toBe(true);
    expect(cleanRep.metrics.hasHtmSchedule).toBe(true);
    expect(cleanRep.metrics.hasAociRollforward).toBe(true);
    expect(cleanRep.metrics.hasAclRollforward).toBe(true);
    expect(cleanRep.metrics.latestTotalPortfolio).toBe(1_231_000_000);
    expect(cleanRep.checks.length).toBeGreaterThanOrEqual(14);

    // 36-Pillar IC Deal-Room integration & EXACT 100% normalized weights!
    const dr = runExecutiveDiligenceSuite({ xlsxModel: cleanModel });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(36);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const s320Pillar = dr.pillars.find((p) => p.id === "SECURITIES_ASC320");
    expect(s320Pillar).toBeDefined();
    expect(s320Pillar!.status).toBe("PASS");
    expect(s320Pillar!.score).toBe(100);

    // 2-Tab XLSX Export with live =COUNTIF & Memo
    const expBytes = exportSecuritiesAuditXlsx(cleanRep, {
      clientName: "Pacific Coast Bancorp Treasury",
      engagementPeriod: "FY 2025",
      preparedBy: "KB",
      reviewer: "Chief Risk Officer",
    });
    const expModel = await parseXlsxBytes(expBytes, "exp_sec320.xlsx");
    expect(expModel.sheets.map((s) => s.name)).toContain("_Crossfoot_Sec320_Audit");
    expect(expModel.sheets.map((s) => s.name)).toContain("_Crossfoot_Sec320_Sched");
    expect(expModel.sheets[0]!.cells.get("B2")!.evaluatedValue).toBe(cleanRep.passCount);
    const memo = buildSecuritiesAuditMemoMarkdown(cleanRep, {
      clientName: "Pacific Coast Bancorp Treasury",
      engagementPeriod: "FY 2025",
      reviewer: "Chief Risk Officer",
    });
    expect(memo).toContain("ASC 320");
    expect(memo).toContain("Pacific Coast Bancorp Treasury");
    expect(memo).toContain("**Reviewer:** Chief Risk Officer");

    // SVB-Style Underwater HTM + Broken AFS FV + Forced Liquidation Loss + IFRS 9 EUR Schedule!
    const svbBytes = buildCleanXlsxBytes([
      {
        name: "IFRS9_SVB_Stress",
        rows: [
          ["IFRS 9 Debt Securities Portfolio (EUR in millions)", "FY 2025"],
          ["Available-for-Sale (FVOCI) Debt Securities", null],
          ["Amortized Cost", 200],
          ["Gross Unrealized Gains", 2],
          ["Gross Unrealized Losses", 32], // 16% > 10% AMBER AFS overhang watch!
          ["Allowance for Credit Losses", 14], // > 5% AMBER credit impairment watch!
          ["Fair Value", 170], // Exp: 200 + 2 - 32 - 14 = 156 != 170 -> RED FAIL!
          ["Held-to-Maturity (HTM) Debt Securities", null],
          ["Amortized Cost", 1000],
          ["Allowance for Credit Losses", 50],
          ["HTM Net Carrying Amount", 960], // Exp: 950 != 960 -> RED FAIL!
          ["Gross Unrecognized Gains", 5],
          ["Gross Unrecognized Losses", 175],
          ["Fair Value", 830], // 17% underwater > 10% -> SVB AMBER Watch!
          ["Total Marketable Securities", 1130], // 170 + 960 = 1130 PASS
          ["Net Realized Gain/(Loss) on Sale of Marketable Securities", -45], // 45/1130 = 3.98% > 2% AMBER forced liquidation watch!
        ],
      },
    ]);
    const svbModel = await parseXlsxBytes(svbBytes, "svb_stress.xlsx");
    const svbRep = runSecuritiesAudit({ xlsxModel: svbModel });
    expect(svbRep.overallStatus).toBe("FAIL");
    expect(svbRep.currency).toBe("EUR");
    expect(svbRep.metrics.standardLabel).toBe("IFRS 9 (FVOCI / Amortized Cost)");
    expect(svbRep.failCount).toBe(2);
    expect(svbRep.warningCount).toBe(4);
    expect(svbRep.checks.some((c) => c.accountKey === "HTM_UNDERWATER_LIQUIDITY_WATCH")).toBe(true);
    expect(svbRep.checks.some((c) => c.accountKey === "AFS_LOSS_OVERHANG_WATCH")).toBe(true);
    expect(svbRep.checks.some((c) => c.accountKey === "SEC320_CREDIT_IMPAIRMENT_WATCH")).toBe(true);
    expect(svbRep.checks.some((c) => c.accountKey === "SEC320_FORCED_LIQUIDATION_WATCH")).toBe(true);

    // CLI `crossfoot securities` E2E
    const dir = mkdtempSync(join(tmpdir(), "cf-v58-sec320-"));
    try {
      const cleanPath = join(dir, "clean.xlsx");
      const svbPath = join(dir, "svb.xlsx");
      const outXlsx = join(dir, "out.xlsx");
      const outMemo = join(dir, "out.md");
      writeFileSync(cleanPath, cleanBytes);
      writeFileSync(svbPath, svbBytes);
      const okCode = await runCli([
        "securities",
        cleanPath,
        "--currency",
        "USD",
        "--client",
        "Pacific Coast Bancorp Treasury",
        "--period",
        "FY 2025",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--fail-on-red",
      ]);
      expect(okCode).toBe(0);
      expect(readFileSync(outMemo, "utf8")).toContain("Pacific Coast Bancorp Treasury");
      const failCode = await runCli(["securities", svbPath, "--fail-on-red"]);
      expect(failCode).toBe(2);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("710 CANONICAL Institutional Excel, Sheets & ODF Functions (+10 New ODF LEGACY.* Regression & A-Stats Functions)", () => {
    const evalF = (f: string) =>
      evaluateFormula(f, {
        currentSheet: "Fin710",
        getCellValue: (_sheet, col, row) => {
          const vals: Record<string, number> = {
            "1,1": 1200,
            "1,2": 850,
            "1,3": 950,
            "1,4": 400,
            "2,1": 2,
            "2,2": 3,
            "2,3": 1,
            "2,4": 4,
          };
          return { status: "OK" as const, value: vals[`${col},${row}`] ?? null };
        },
      });

    expect(Number(evalF("=LEGACY.PEARSON(A1:A4,B1:B4)").value)).toBeCloseTo(-1000 / Math.sqrt(335000 * 5), 10);
    expect(Number(evalF("=LEGACY.CORREL(A1:A4,B1:B4)").value)).toBeCloseTo(-1000 / Math.sqrt(335000 * 5), 10);
    expect(Number(evalF("=LEGACY.RSQ(A1:A4,B1:B4)").value)).toBeCloseTo(40 / 67, 10);
    expect(Number(evalF("=LEGACY.SLOPE(A1:A4,B1:B4)").value)).toBeCloseTo(-200, 10);
    expect(Number(evalF("=LEGACY.INTERCEPT(A1:A4,B1:B4)").value)).toBeCloseTo(1350, 10);
    expect(Number(evalF("=LEGACY.STEYX(A1:A4,B1:B4)").value)).toBeCloseTo(Math.sqrt(67500), 10);
    expect(Number(evalF("=LEGACY.FORECAST(5,A1:A4,B1:B4)").value)).toBeCloseTo(350, 10);
    expect(Number(evalF("=LEGACY.STDEVA(10,20,30,TRUE)").value)).toBeCloseTo(Math.sqrt(470.75 / 3), 10);
    expect(Number(evalF("=LEGACY.VARA(10,20,30,TRUE)").value)).toBeCloseTo(470.75 / 3, 10);
    expect(Number(evalF("=LEGACY.STDEVPA(10,20,30,TRUE)").value)).toBeCloseTo(Math.sqrt(470.75 / 4), 10);

    // Boolean & arity guards
    expect(evalF("=LEGACY.FORECAST(TRUE,A1:A4,B1:B4)").errorCode).toBe("#VALUE!");
    expect(evalF("=LEGACY.SLOPE(A1:A4,B1:B4,1)").errorCode).toBe("#VALUE!");
  });

  test("Web Studio v5.8.0 DOM & Strict CSP Invariants (#open-securities-btn, #securities-panel, 36 Pillars, Crossfoot v5.8.0, ZERO inline style=, ZERO innerHTML)", () => {
    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(html).toContain('id="open-securities-btn"');
    expect(html).toContain('id="securities-panel"');
    expect(html).toContain('id="securities-summary-grid"');
    expect(html).toContain('id="securities-checks-tbody"');
    expect(html).toMatch(/\b(?:3[6-9]|[4-9]\d)\s+Pillars\b/);
    expect(html).toMatch(/Crossfoot v(?:[5-9]|[1-9]\d+)\.\d+\.\d+/);
    expect(html).not.toMatch(/\sstyle\s*=/i);
    expect(mainTs).not.toMatch(/\.innerHTML\s*=/);
  });
});
