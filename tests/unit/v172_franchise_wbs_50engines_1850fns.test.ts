import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  renderFranchiseWbsMarkdown,
  runFranchiseWbsAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportFranchiseWbsAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

function buildCleanFranchiseWbsXlsx(): Uint8Array {
  // $2.4B QSR Franchise Whole-Business Securitization (WBS) Master Issuer SPV ($M)
  // 5,000 Total Units (4,800 Franchised = 96.0%) × $1.40M AUV = $7,000M Systemwide Sales
  // Effective Royalty Rate = 5.50% -> Franchise Royalty Revenue = $385M
  // Supply-Chain & Licensing Margin = $95M, Company-Owned Store EBITDA = $30M, Manager G&A = $60M -> SNCF = $450M
  // Total WBS Notes Par = $2,400M -> Senior WBS Leverage = 2400 / 450 = 5.33x (<= 6.50x)
  // Annual Interest = $120M, Scheduled Amortization = $24M -> Total Annual P&I DS = $144M
  // P&I DSCR = 450 / 144 = 3.125x (>= 1.75x Cash-Trap), IO DSCR = 450 / 120 = 3.75x
  // 3-Month Interest Reserve Account (IRA) Required = 0.25 × $120M = $30M; Funded = $30M
  // Remaining Years to ARD = 4.5 yrs; SSS Growth = +4.2%; Top Franchisee Concentration = 8.5%
  return buildCleanXlsxBytes([
    {
      name: "Franchise_WBS_Summary",
      rows: [
        ["Global QSR Master Issuer — Whole-Business Securitization (WBS) ($M)", "Q1 2026"],
        ["Total System Units", 5000],
        ["Franchised Units", 4800],
        ["Franchised Mix (%)", 96.0],
        ["Average Unit Volume (AUV) ($M)", 1.4],
        ["Systemwide Sales ($M)", 7000],
        ["Same-Store Sales Growth (%)", 4.2],
        ["Effective Franchise Royalty Rate (%)", 5.5],
        ["Franchise Royalty Revenue ($M)", 385],
        ["Supply-Chain & Ad-Fund Margin ($M)", 95],
        ["Company-Owned Store EBITDA ($M)", 30],
        ["Manager G&A Expenses ($M)", 60],
        ["Securitized Net Cash Flow (SNCF) ($M)", 450],
        ["Annual Senior WBS Interest Expense ($M)", 120],
        ["Scheduled Principal Amortization ($M)", 24],
        ["Total Annual P&I Debt Service ($M)", 144],
        ["P&I DSCR (x)", 3.125],
        ["IO DSCR (x)", 3.75],
        ["Total WBS Notes Par Outstanding ($M)", 2400],
        ["Senior WBS Leverage (Debt/SNCF) (x)", 5.333],
        ["Remaining Years to ARD", 4.5],
        ["Interest Reserve Account Required ($M)", 30],
        ["Interest Reserve Account Funded ($M)", 30],
        ["Top Franchisee Concentration (%)", 8.5],
      ],
    },
    {
      name: "WBS_Tranche_Schedule",
      rows: [
        ["Note Series", "Class", "Par Outstanding ($M)", "Coupon (%)", "Annual Interest ($M)", "Scheduled Amortization ($M)", "ARD Year"],
        ["Series 2021-1 Class A-1 VFN", "Class A-1 VFN", 200, 6.0, 12, 0, 2029],
        ["Series 2021-1 Class A-2-I", "Class A-2 Senior", 1000, 4.8, 48, 10, 2030],
        ["Series 2024-1 Class A-2-II", "Class A-2 Senior", 1200, 5.0, 60, 14, 2032],
      ],
    },
  ]);
}

describe("Crossfoot HISTORIC v17.2.0 — 50th Enterprise Super-Engine (Franchise Whole-Business Securitization WBS) + HISTORIC 1,850 Canonical Functions", () => {
  test("1. Clean Institutional $2.4B Franchise WBS Master Trust scores 100/100 (A+) PASS with 2-tab live-formula .xlsx export", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    const wb = await parseXlsxBytes(buildCleanFranchiseWbsXlsx(), "qsr_wbs.xlsx");
    const report = runFranchiseWbsAudit(wb);

    expect(report.overallStatus).toBe("PASS");
    expect(report.failCount).toBe(0);
    expect(report.warningCount).toBe(0);
    expect(report.passCount).toBeGreaterThanOrEqual(17);
    expect(report.metrics.wbsScore).toBe(100);
    expect(report.metrics.wbsGrade).toBe("A+");
    expect(report.metrics.systemwideSales).toBe(7_000_000_000);
    expect(report.metrics.securitizedNetCashFlow).toBe(450_000_000);
    expect(report.metrics.piDscr).toBeCloseTo(3.125, 4);
    expect(report.metrics.ioDscr).toBeCloseTo(3.75, 4);
    expect(report.metrics.seniorWbsLeverage).toBeCloseTo(5.3333, 3);
    expect(report.metrics.trancheCount).toBe(3);
    expect(report.metrics.scheduleTotalPar).toBe(2_400_000_000);
    expect(report.metrics.scheduleTotalInterest).toBe(120_000_000);

    const exported = exportFranchiseWbsAuditXlsx(report, { clientName: "Global QSR Funding LLC" });
    const parsedExp = await parseXlsxBytes(exported, "wbs_export.xlsx");
    const auditTab = parsedExp.sheets.find((s) => s.name === "_Crossfoot_WBS_Audit");
    const trancheTab = parsedExp.sheets.find((s) => s.name === "_Crossfoot_WBS_Tranches");
    expect(auditTab).toBeDefined();
    expect(trancheTab).toBeDefined();
    expect(auditTab!.cells.get("B10")?.evaluatedValue).toBe(report.checks.length);
    expect(auditTab!.cells.get("B11")?.evaluatedValue).toBe(report.passCount);
    expect(auditTab!.cells.get("B14")?.evaluatedValue).toBe("PASS");
    expect(trancheTab!.cells.get("C5")?.evaluatedValue).toBe(2_400_000_000);
    expect(trancheTab!.cells.get("E5")?.evaluatedValue).toBe(120_000_000);
    expect(trancheTab!.cells.get("G2")?.cachedValue).toBe(2029);

    const md = renderFranchiseWbsMarkdown(report, { clientName: "Global QSR Funding LLC" });
    expect(md).toContain("Global QSR Funding LLC");
    expect(md).toContain("100/100 (A+)");
    expect(md).toContain("Series 2021-1 Class A-1 VFN");
  });

  test("2. Detects Manager Termination (<1.10x) & Rapid Amortization Triggers, Inflated Systemwide Sales/Royalties/SNCF, Leverage >7.5x, Past-ARD, IRA Deficiency, SSS Contraction & Tranche Schedule Fraud", async () => {
    const brokenBytes = buildCleanXlsxBytes([
      {
        name: "Distressed_WBS",
        rows: [
          ["Distressed Franchise Whole-Business Securitization ($M)", "Q1 2026"],
          ["Total System Units", 2000],
          ["Franchised Units", 1200], // 60% (< 65% FAIL!)
          ["Franchised Mix (%)", 60.0],
          ["Average Unit Volume (AUV) ($M)", 1.0],
          ["Systemwide Sales ($M)", 2400], // Inflated vs 2000 * 1.0 = 2000!
          ["Same-Store Sales Growth (%)", -7.5], // Severe contraction (< -5% FAIL!)
          ["Effective Franchise Royalty Rate (%)", 5.0],
          ["Franchise Royalty Revenue ($M)", 150], // Inflated vs 5% * 2400 = 120!
          ["Supply-Chain & Ad-Fund Margin ($M)", 20],
          ["Manager G&A Expenses ($M)", 50],
          ["Securitized Net Cash Flow (SNCF) ($M)", 140], // Inflated vs 150 + 20 - 50 = 120!
          ["Annual Senior WBS Interest Expense ($M)", 110],
          ["Scheduled Principal Amortization ($M)", 25],
          ["Total Annual P&I Debt Service ($M)", 135], // 140 / 135 = 1.037x (< 1.10x Manager Termination!)
          ["P&I DSCR (x)", 1.85], // Falsely reported vs 1.04x!
          ["Total WBS Notes Par Outstanding ($M)", 1400], // 1400 / 140 = 10.0x (> 7.5x FAIL!)
          ["Senior WBS Leverage (Debt/SNCF) (x)", 10.0],
          ["Remaining Years to ARD", -0.5], // Past ARD!
          ["Interest Reserve Account Required ($M)", 27.5],
          ["Interest Reserve Account Funded ($M)", 10.0], // IRA deficiency!
          ["Top Franchisee Concentration (%)", 28.0], // > 25% FAIL!
        ],
      },
      {
        name: "WBS_Tranche_Schedule",
        rows: [
          ["Note Series", "Class", "Par Outstanding ($M)", "Coupon (%)", "Annual Interest ($M)", "Scheduled Amortization ($M)", "ARD Year"],
          ["Series 2020-1 A-2", "Class A-2 Senior", 1000, 6.5, 65, 15, 2025], // Par 1000 != 1400, Int 65 != 110, Amort 15 != 25!
        ],
      },
    ]);
    const wb = await parseXlsxBytes(brokenBytes, "distressed_wbs.xlsx");
    const report = runFranchiseWbsAudit(wb);

    expect(report.overallStatus).toBe("FAIL");
    expect(report.metrics.wbsScore).toBeLessThanOrEqual(35);
    const failedIds = new Set(report.checks.filter((c) => c.status === "FAIL").map((c) => c.id));
    expect(failedIds.has("WBS-SYSTEMWIDE-SALES-PROOF")).toBe(true);
    expect(failedIds.has("WBS-ROYALTY-REVENUE-PROOF")).toBe(true);
    expect(failedIds.has("WBS-FRANCHISED-MIX-FLOOR")).toBe(true);
    expect(failedIds.has("WBS-SSS-GROWTH-HEALTH")).toBe(true);
    expect(failedIds.has("WBS-SNCF-WATERFALL-PROOF")).toBe(true);
    expect(failedIds.has("WBS-PI-DSCR-PROOF")).toBe(true);
    expect(failedIds.has("WBS-INDENTURE-TRIGGERS")).toBe(true);
    expect(failedIds.has("WBS-LEVERAGE-CAP")).toBe(true);
    expect(failedIds.has("WBS-IRA-FUNDING-PROOF")).toBe(true);
    expect(failedIds.has("WBS-ARD-WALL")).toBe(true);
    expect(failedIds.has("WBS-FRANCHISEE-CONCENTRATION")).toBe(true);
    expect(failedIds.has("WBS-SCHEDULE-PAR-PROOF")).toBe(true);
    expect(failedIds.has("WBS-SCHEDULE-INTEREST-PROOF")).toBe(true);
    expect(failedIds.has("WBS-SCHEDULE-AMORT-PROOF")).toBe(true);
  });

  test("3. Rejects unrelated Media IP WBS (Music Catalog), Muni Revenue Bond, Auto ABS, Stablecoin PoR & SaaS workbooks as INCOMPLETE", async () => {
    const cases: Array<[string, Parameters<typeof buildCleanXlsxBytes>[0]]> = [
      [
        "media_ip.xlsx",
        [
          {
            name: "Media_IP_WBS",
            rows: [
              ["Music Catalog Securitization WBS — NPS Decay ($M)", "FY2026"],
              ["Net Publisher Share (NPS) ($M)", 85],
              ["Streaming Mix (%)", 78],
            ],
          },
        ],
      ],
      [
        "muni_rev.xlsx",
        [
          {
            name: "Airport_Indenture",
            rows: [
              ["Tax-Exempt Revenue Bond Master Bond Resolution ($M)", "FY2026"],
              ["Net Pledged Revenues ($M)", 280],
              ["Additional Bonds Test (ABT) Coverage (x)", 1.6],
            ],
          },
        ],
      ],
      [
        "stablecoin_por.xlsx",
        [
          {
            name: "Proof_of_Reserves",
            rows: [
              ["Stablecoin Proof of Reserves ($M)", "2026-03-31"],
              ["Total Stablecoin Reserve Assets ($M)", 60600],
              ["Merkle Tree Verified Liabilities ($M)", 60000],
            ],
          },
        ],
      ],
      [
        "saas.xlsx",
        [
          {
            name: "SaaS_KPIs",
            rows: [
              ["B2B SaaS ARR & Net Dollar Retention ($M)", "FY2026"],
              ["Ending ARR ($M)", 240],
              ["Net Dollar Retention (%)", 118],
            ],
          },
        ],
      ],
    ];

    for (const [name, sheets] of cases) {
      const wb = await parseXlsxBytes(buildCleanXlsxBytes(sheets), name);
      const rep = runFranchiseWbsAudit(wb);
      expect(rep.overallStatus).toBe("INCOMPLETE");
      expect(rep.checks.length).toBe(0);
    }
  });

  test("4. CLI `crossfoot wbs` runs end-to-end with --out-xlsx, --out-memo, --json & strict flag isolation", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v172-wbs-"));
    try {
      const inPath = join(dir, "qsr_wbs.xlsx");
      const outXlsx = join(dir, "wbs_audit.xlsx");
      const outMemo = join(dir, "wbs_audit.md");
      writeFileSync(inPath, buildCleanFranchiseWbsXlsx());

      const code = await runCli([
        "wbs",
        inPath,
        "--cash-trap-dscr",
        "1.75x",
        "--rapid-amort-dscr",
        "1.20x",
        "--max-wbs-leverage",
        "6.5x",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--json",
        "--fail-on-red",
      ]);
      expect(code).toBe(0);
      const memo = readFileSync(outMemo, "utf-8");
      expect(memo).toContain("100/100 (A+)");
      const reloaded = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "wbs_audit.xlsx");
      expect(reloaded.sheets.some((s) => s.name === "_Crossfoot_WBS_Audit")).toBe(true);
      expect(reloaded.sheets.some((s) => s.name === "_Crossfoot_WBS_Tranches")).toBe(true);

      // Strict flag isolation across commands
      expect(await runCli(["wbs", inPath, "--min-senior-dscr", "1.25"])).toBe(1);
      expect(await runCli(["munirev", inPath, "--cash-trap-dscr", "1.75"])).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("5. All 10 new v17.2.0 OASIS OpenFormula COM.MICROSOFT.{NORM.*,T.*} handlers (HISTORIC 1,850 Canonical Functions!!) evaluate cleanly + ARRAYFORMULA broadcast + strict guards", () => {
    const grid: Record<string, number> = {
      A1: 0.915, A2: 0.975,
      B1: 1200, B2: 850, B3: 950,
      C1: 100, C2: 120, C3: 140,
    };
    const ctx: EvalContext = {
      currentSheet: "Sheet1",
      getCellValue: (_sheet, col, row) => {
        const colL = String.fromCharCode(64 + col);
        return { status: "OK", value: grid[`${colL}${row}`] ?? null };
      },
      getSheetIndex: (n) => (n === "Sheet1" ? 1 : n === "Sheet2" ? 2 : undefined),
      getSheetCount: () => 2,
    };

    expect(Number(evaluateFormula("=COM.MICROSOFT.NORM.S.DIST(1.42,TRUE)", ctx).value)).toBeCloseTo(0.9221961595, 8);
    expect(Number(evaluateFormula("=COM.MICROSOFT.NORM.DIST(114,100,12,TRUE)", ctx).value)).toBeCloseTo(0.8783274954, 8);
    expect(Number(evaluateFormula("=COM.MICROSOFT.NORM.S.INV(0.915)", ctx).value)).toBeCloseTo(1.372203809, 7);
    expect(Number(evaluateFormula("=COM.MICROSOFT.NORM.INV(0.875,100,12)", ctx).value)).toBeCloseTo(113.8041925645, 7);
    expect(Number(evaluateFormula("=COM.MICROSOFT.T.DIST(1.72,13,TRUE)", ctx).value)).toBeCloseTo(0.9454336988, 8);
    expect(Number(evaluateFormula("=COM.MICROSOFT.T.DIST.2T(1.72,13)", ctx).value)).toBeCloseTo(0.1091326024, 8);
    expect(Number(evaluateFormula("=COM.MICROSOFT.T.DIST.RT(1.72,13)", ctx).value)).toBeCloseTo(0.0545663012, 8);
    expect(Number(evaluateFormula("=COM.MICROSOFT.T.INV(0.935,13)", ctx).value)).toBeCloseTo(1.6164218895, 7);
    expect(Number(evaluateFormula("=COM.MICROSOFT.T.INV.2T(0.065,13)", ctx).value)).toBeCloseTo(2.0155743778, 7);
    expect(Number(evaluateFormula("=COM.MICROSOFT.T.TEST(B1:B3,C1:C3,2,3)", ctx).value)).toBeCloseTo(0.0128867869, 8);

    // Unary & Multi-arg ARRAYFORMULA broadcast
    const unaryBcast = evaluateFormula("=ARRAYFORMULA(COM.MICROSOFT.NORM.S.INV(A1:A2))", ctx);
    expect(unaryBcast.status).toBe("OK");
    expect(unaryBcast.matrix?.length).toBe(2);
    expect(Number(unaryBcast.matrix![0]![0])).toBeCloseTo(1.372203809, 7);

    const multiBcast = evaluateFormula("=SUM(ARRAYFORMULA(COM.MICROSOFT.T.DIST.RT(A1:A2,13)))", ctx);
    expect(multiBcast.status).toBe("OK");

    // Strict guards: empty_arg, boolean, LAMBDA, 3D ref
    expect(evaluateFormula("=COM.MICROSOFT.NORM.S.DIST(,TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=COM.MICROSOFT.NORM.S.INV(TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=COM.MICROSOFT.T.INV(0.9,TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=COM.MICROSOFT.T.TEST(Sheet1:Sheet2!B1:B3,C1:C3,2,3)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=COM.MICROSOFT.NORM.DIST(Sheet1:Sheet2!A1,0,1,TRUE)", ctx).errorCode).toBe("#VALUE!");
  });
});
