import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  buildFairValueAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runFairValueAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportFairValueAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v5.0.0 — ASC 820 / IFRS 13 Fair Value Hierarchy, Level 3 Rollforward & Unobservable Inputs Engine, 28-Pillar Deal-Room & 626 Canonical Functions (+11 New)", () => {
  test("Institutional ASC 820 Fair Value Audit verifies Hierarchy (Assets/Liabilities/NAV/Netting), Level 3 Rollforward & Carryforward, Unobservable Input Bounds, 28-Pillar Deal-Room & CLI", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^(?:[5-9]|[1-9]\d+)\.\d+\.\d+$/);

    // 1. Clean 3-tab ASC 820 Fair Value Workbook
    const cleanBytes = buildCleanXlsxBytes([
      {
        name: "FV_Hierarchy_ASC820",
        rows: [
          ["ASC 820 Fair Value Measurement Hierarchy (USD in millions)", "", "", "", "", "", ""],
          ["Instrument", "Level 1", "Level 2", "Level 3", "NAV Practical Expedient", "Counterparty Netting", "Total Fair Value"],
          ["Financial Assets", "", "", "", "", "", ""],
          ["U.S. Treasury & Money Market Funds", 400, 0, 0, 0, 0, 400],
          ["Corporate & Municipal Debt Securities", 0, 350, 50, 0, 0, 400],
          ["Private Credit & Venture Equity", 0, 0, 120, 80, 0, 200],
          ["Interest Rate Swaps (Assets)", 0, 30, 0, 0, -10, 20],
          ["Total Financial Assets at Fair Value", 400, 380, 170, 80, -10, 1020], // L3 share = 170/1020 = 16.7% <= 25% -> PASS!
          ["Financial Liabilities", "", "", "", "", "", ""],
          ["Contingent Consideration Liability", 0, 0, 20, 0, 0, 20],
          ["Interest Rate Swaps (Liabilities)", 0, 180, 0, 0, -10, 170],
          ["Total Financial Liabilities at Fair Value", 0, 180, 20, 0, -10, 190], // L3 share = 20/190 = 10.5% <= 25% -> PASS!
        ],
      },
      {
        name: "Level3_Rollforward",
        rows: [
          ["ASC 820-10-50-2(c) Level 3 Recurring Fair Value Rollforward (USD in millions)", "FY 2024", "FY 2025"],
          ["Beginning Level 3 Balance", 120, 145],
          ["Realized Gains in Earnings", 6, 8],
          ["Unrealized Gains in Earnings", 9, 12],
          ["Total Realized and Unrealized Gains in Earnings", 15, 20],
          ["Gains Recognized in OCI", 3, -2],
          ["Purchases", 25, 30],
          ["Issuances", 5, 0],
          ["Sales", -15, -18],
          ["Settlements", -8, -5],
          ["Transfers Into Level 3", 10, 4],
          ["Transfers Out of Level 3", -10, -4],
          ["Ending Level 3 Balance", 145, 170],
          ["Change in Unrealized Gains Still Held at Reporting Date", 7, 10],
        ],
      },
      {
        name: "Unobservable_Inputs",
        rows: [
          ["ASC 820-10-50-2(bbb) Quantitative Unobservable Inputs", "Min", "Max", "Weighted Average"],
          ["Discount Rate (WACC)", 0.095, 0.145, 0.118],
          ["Exit EBITDA Multiple", 8.0, 12.5, 10.2],
          ["Expected Volatility", 0.25, 0.45, 0.34],
        ],
      },
    ]);

    const cleanModel = await parseXlsxBytes(cleanBytes, "fv_clean.xlsx");
    const cleanRep = runFairValueAudit({ xlsxModel: cleanModel });
    expect(cleanRep.overallStatus).toBe("PASS");
    expect(cleanRep.failCount).toBe(0);
    expect(cleanRep.warningCount).toBe(0);
    expect(cleanRep.metrics.hasHierarchyTable).toBe(true);
    expect(cleanRep.metrics.hasLevel3Rollforward).toBe(true);
    expect(cleanRep.metrics.hasUnobservableInputs).toBe(true);
    expect(cleanRep.metrics.latestTotalFairValue).toBeCloseTo(1020e6, 2);
    expect(cleanRep.metrics.latestLevel3).toBeCloseTo(170e6, 2);
    expect(cleanRep.checks.some((c) => c.kind === "FV_HIERARCHY_HORIZONTAL_PROOF" && c.status === "PASS")).toBe(true);
    expect(cleanRep.checks.some((c) => c.kind === "FV_HIERARCHY_VERTICAL_PROOF" && c.status === "PASS")).toBe(true);
    expect(cleanRep.checks.some((c) => c.kind === "FV_LEVEL3_ROLLFORWARD_PROOF" && c.status === "PASS")).toBe(true);
    expect(cleanRep.checks.some((c) => c.title.includes("Level 3 Opening Carryforward") && c.status === "PASS")).toBe(true);
    expect(cleanRep.checks.some((c) => c.kind === "FV_UNOBSERVABLE_INPUT_BOUNDS" && c.status === "PASS")).toBe(true);

    // 28-Pillar IC Deal-Room integration & EXACT 100% normalized weights!
    const dr = runExecutiveDiligenceSuite({ xlsxModel: cleanModel });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(28);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const fvPillar = dr.pillars.find((p) => p.id === "FAIRVALUE_ASC820");
    expect(fvPillar).toBeDefined();
    expect(fvPillar!.status).toBe("PASS");
    expect(fvPillar!.score).toBe(100);

    // 3-Tab XLSX Export with live =COUNTIF & Memo
    const expBytes = exportFairValueAuditXlsx(cleanRep, { clientName: "Citadel Asset Partners", engagementPeriod: "FY 2025" });
    const expModel = await parseXlsxBytes(expBytes, "exp_fv.xlsx");
    expect(expModel.sheets.map((s) => s.name)).toContain("_Crossfoot_FairValue_Audit");
    expect(expModel.sheets.map((s) => s.name)).toContain("_Crossfoot_FV_Hierarchy");
    expect(expModel.sheets.map((s) => s.name)).toContain("_Crossfoot_FV_Level3");
    expect(expModel.sheets[0]!.cells.get("B2")!.evaluatedValue).toBe(cleanRep.passCount);
    const memo = buildFairValueAuditMemoMarkdown(cleanRep, { clientName: "Citadel Asset Partners", engagementPeriod: "FY 2025" });
    expect(memo).toContain("ASC 820");
    expect(memo).toContain("Citadel Asset Partners");
    expect(memo).toContain("**Period:** FY 2025");

    // 2. Broken IFRS 13 Fair Value Workbook:
    //    Horizontal Break + Vertical Break + >25% L3 Concentration Watch + L3 Rollforward Break + Earnings Split Break + Input Range Inversion + Out-of-Range Weighted Avg!
    const brokenBytes = buildCleanXlsxBytes([
      {
        name: "IFRS13_Broken_FV",
        rows: [
          ["IFRS 13 Fair Value Hierarchy (EUR in millions)", "", "", "", ""],
          ["Instrument", "Level 1", "Level 2", "Level 3", "Total Fair Value"],
          ["Quoted Equities", 100, 0, 0, 100],
          ["Unquoted Private Equity", 0, 50, 300, 360], // Horizontal break (350 != 360)!
          ["Total Financial Assets", 100, 50, 300, 450], // Vertical Total break (460 != 450) + L3 share = 300/450 = 66.7% > 25% WATCH!
        ],
      },
      {
        name: "L3_Broken",
        rows: [
          ["IFRS 13 Level 3 Rollforward (EUR in millions)", "FY 2025"],
          ["Beginning Level 3 Balance", 250],
          ["Realized Gains in Earnings", 10],
          ["Unrealized Gains in Earnings", 15],
          ["Total Realized and Unrealized Gains in Earnings", 30], // Split break (25 != 30)!
          ["Purchases", 40],
          ["Sales", -20],
          ["Ending Level 3 Balance", 280], // Rollforward break (250 + 30 + 40 - 20 = 300 != 280)!
        ],
      },
      {
        name: "Bad_Inputs",
        rows: [
          ["IFRS 13 Unobservable Inputs", "Min", "Max", "Weighted Average"],
          ["Discount Rate", 0.15, 0.10, 0.12], // Min > Max inversion!
          ["Exit Multiple", 6.0, 10.0, 12.5], // Weighted avg 12.5 > Max 10.0!
        ],
      },
    ]);

    const brokenModel = await parseXlsxBytes(brokenBytes, "fv_broken.xlsx");
    const brokenRep = runFairValueAudit({ xlsxModel: brokenModel });
    expect(brokenRep.currency).toBe("EUR");
    expect(brokenRep.metrics.standardLabel).toBe("IFRS 13");
    expect(brokenRep.overallStatus).toBe("FAIL");
    expect(brokenRep.checks.some((c) => c.kind === "FV_HIERARCHY_HORIZONTAL_PROOF" && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.kind === "FV_HIERARCHY_VERTICAL_PROOF" && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.kind === "FV_LEVEL3_CONCENTRATION_WATCH" && c.status === "WARNING")).toBe(true);
    expect(brokenRep.checks.some((c) => c.title.includes("Level 3 Earnings Split Break") && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.title.includes("Level 3 Rollforward Break") && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.title.includes("Range Inversion") && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.title.includes("Weighted Average Out-of-Range") && c.status === "FAIL")).toBe(true);

    // 3. CLI `crossfoot fairvalue` E2E
    const dir = mkdtempSync(join(tmpdir(), "cf-v50-fv-"));
    try {
      const cleanPath = join(dir, "clean_fv.xlsx");
      const brokenPath = join(dir, "broken_fv.xlsx");
      const outXlsx = join(dir, "out_fv.xlsx");
      const outMemo = join(dir, "out_fv.md");
      writeFileSync(cleanPath, cleanBytes);
      writeFileSync(brokenPath, brokenBytes);

      const okCode = await runCli([
        "fairvalue",
        cleanPath,
        "--client",
        "Citadel Asset Partners",
        "--period",
        "FY 2025",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--fail-on-red",
      ]);
      expect(okCode).toBe(0);
      expect(readFileSync(outMemo, "utf8")).toContain("Citadel Asset Partners");
      const failCode = await runCli(["fairvalue", brokenPath, "--fail-on-red"]);
      expect(failCode).toBe(2);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("626 Canonical Institutional Excel, Sheets & ODF Functions (+11 New ODF Financial *_ADD Functions)", () => {
    const evalF = (f: string) =>
      evaluateFormula(f, {
        currentSheet: "Fin626",
        getCellValue: () => ({ status: "OK" as const, value: null }),
      });

    expect(Number(evalF("=ACCRINTM_ADD(DATE(2025,1,1),DATE(2025,7,1),0.06,5000,1)").value)).toBeCloseTo(148.76712328767124, 8);
    expect(Number(evalF("=AMORLINC_ADD(5000,DATE(2025,1,1),DATE(2025,12,31),500,1,0.2,1)").value)).toBeCloseTo(1000, 8);
    expect(Number(evalF("=AMORDEGRC_ADD(2400,DATE(2008,8,19),DATE(2008,12,31),300,3,0.15,1)").value)).toBeCloseTo(303, 8);
    expect(evalF("=COUPDAYBS_ADD(DATE(2025,7,15),DATE(2029,1,1),2,0)").value).toBe(14);
    expect(evalF("=COUPDAYS_ADD(DATE(2025,7,15),DATE(2029,1,1),2,0)").value).toBe(180);
    expect(evalF("=COUPDAYSNC_ADD(DATE(2025,7,15),DATE(2029,1,1),2,0)").value).toBe(166);
    expect(evalF("=COUPNCD_ADD(DATE(2025,7,15),DATE(2029,1,1),2,0)").value).toBe(46023);
    expect(evalF("=ISDATE(COUPNCD_ADD(DATE(2025,7,15),DATE(2029,1,1),2,0))").value).toBe(true);
    expect(evalF("=COUPNUM_ADD(DATE(2025,7,15),DATE(2029,1,1),2,0)").value).toBe(7);
    expect(evalF("=COUPPCD_ADD(DATE(2025,7,15),DATE(2029,1,1),2,0)").value).toBe(45839);
    expect(evalF("=ISDATE(COUPPCD_ADD(DATE(2025,7,15),DATE(2029,1,1),2,0))").value).toBe(true);
    expect(Number(evalF("=CUMIPMT_ADD(0.06/12,360,200000,13,24,0)").value)).toBeCloseTo(-11781.707028398207, 6);
    expect(Number(evalF("=CUMPRINC_ADD(0.06/12,360,200000,13,24,0)").value)).toBeCloseTo(-2607.505575267849, 6);
  });

  test("Web Studio v5.0.0 DOM & Strict CSP Invariants (#open-fairvalue-btn, #fairvalue-panel, 28 Pillars, Crossfoot v5.0.0, ZERO inline style=, ZERO innerHTML)", () => {
    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(html).toContain('id="open-fairvalue-btn"');
    expect(html).toContain('id="fairvalue-panel"');
    expect(html).toContain('id="fairvalue-summary-grid"');
    expect(html).toContain('id="fairvalue-checks-tbody"');
    expect(html).toMatch(/\b(?:2[89]|[3-9]\d)\s+Pillars\b/);
    expect(html).toMatch(/Crossfoot v(?:[5-9]|[1-9]\d+)\.\d+\.\d+/);
    expect(html).not.toMatch(/\sstyle\s*=/i);
    expect(mainTs).not.toMatch(/\.innerHTML\s*=/);
  });
});
