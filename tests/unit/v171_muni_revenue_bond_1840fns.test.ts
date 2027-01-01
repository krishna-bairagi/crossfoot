import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  renderMuniRevenueBondMarkdown,
  runMuniRevenueBondAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportMuniRevenueBondAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

function buildCleanAirportRevenueBondXlsx(): Uint8Array {
  // $1.85B Major Hub Airport Tax-Exempt Revenue Bond Indenture ($M)
  // Gross Operating Revenues = $640M, O&M Expenses = $360M -> Net Pledged Revenues = $280M
  // Senior Lien DS = $112M -> Senior DSCR = 2.50x (>= 1.25x)
  // Subordinate Lien DS = $48M -> Total All-In DS = $160M -> All-In DSCR = 1.75x (>= 1.10x)
  // Pro-Forma MADS = $175M -> ABT Coverage = 1.60x (>= 1.25x)
  // Total Revenue Bonds Par = $1,850M; Avg Annual DS = $144M
  // IRS §148(d) 3-Prong DSRF = min(10% * 1850 = 185, 100% * 175 = 175, 125% * 144 = 180) = $175M; Funded = $175M
  // Unrestricted Cash = $320M -> DCOH = 320 / (360 / 365) = 324.4 days (>= 180 days)
  // R&R Deposit = $35M -> Residual Surplus = 280 - 160 - 35 = $85M
  // Net Plant in Service = $3,100M -> Debt-to-Plant = 1850 / 3100 = 59.68% (<= 80%)
  return buildCleanXlsxBytes([
    {
      name: "Revenue_Bond_Indenture",
      rows: [
        ["International Airport Authority — Master Bond Resolution ($M)", "FY2026"],
        ["Gross Operating Revenues ($M)", 640],
        ["Operating & Maintenance Expenses excl. D&A ($M)", 360],
        ["Net Pledged Revenues ($M)", 280],
        ["Senior Lien Annual Debt Service ($M)", 112],
        ["Subordinate Lien Annual Debt Service ($M)", 48],
        ["Total All-In Annual Debt Service ($M)", 160],
        ["Senior Lien DSCR (x)", 2.5],
        ["All-In DSCR (x)", 1.75],
        ["Pro-Forma Maximum Annual Debt Service (MADS) ($M)", 175],
        ["Additional Bonds Test (ABT) Coverage Ratio (x)", 1.6],
        ["Total Revenue Bonds Par Outstanding ($M)", 1850],
        ["Average Annual Debt Service ($M)", 144],
        ["DSRF Requirement ($M)", 175],
        ["DSRF Funded Balance ($M)", 175],
        ["Unrestricted Cash & Investments ($M)", 320],
        ["Days Cash on Hand (DCOH)", 324.4],
        ["Renewal & Replacement (R&R) Fund Deposit ($M)", 35],
        ["Residual Surplus Cash Flow ($M)", 85],
        ["Net Utility Plant in Service ($M)", 3100],
        ["Debt-to-Net-Plant Ratio (%)", 59.68],
      ],
    },
    {
      name: "Bond_Series_Schedule",
      rows: [
        ["Bond Series", "Lien Tier", "Par Outstanding ($M)", "Coupon (%)", "Annual Debt Service ($M)", "MADS ($M)", "Final Maturity"],
        ["Series 2019A Airport Revenue", "Senior Lien", 620, 5.0, 56, 62, 2049],
        ["Series 2022A Airport Revenue", "Senior Lien", 680, 5.25, 56, 63, 2052],
        ["Series 2024B Subordinate Revenue", "Subordinate Lien", 550, 4.75, 48, 50, 2054],
      ],
    },
  ]);
}

describe("Crossfoot v17.1.0 — Enterprise Super-Engine #49 (Institutional Municipal & Infrastructure Tax-Exempt Revenue Bond Indenture) + 1,840 Canonical Functions", () => {
  test("1. Clean Institutional $1.85B Airport Tax-Exempt Revenue Bond Indenture scores 100/100 (A+) PASS with 2-tab live-formula .xlsx export", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    const wb = await parseXlsxBytes(buildCleanAirportRevenueBondXlsx(), "airport_indenture.xlsx");
    const report = runMuniRevenueBondAudit(wb);

    expect(report.overallStatus).toBe("PASS");
    expect(report.failCount).toBe(0);
    expect(report.warningCount).toBe(0);
    expect(report.passCount).toBeGreaterThanOrEqual(15);
    expect(report.metrics.muniRevScore).toBe(100);
    expect(report.metrics.muniRevGrade).toBe("A+");
    expect(report.metrics.netPledgedRevenues).toBe(280_000_000);
    expect(report.metrics.seniorDscr).toBeCloseTo(2.5, 4);
    expect(report.metrics.allInDscr).toBeCloseTo(1.75, 4);
    expect(report.metrics.abtCoverageRatio).toBeCloseTo(1.6, 4);
    expect(report.metrics.dsrfIrs3ProngCap).toBe(175_000_000);
    expect(report.metrics.seriesCount).toBe(3);
    expect(report.metrics.scheduleTotalPar).toBe(1_850_000_000);
    expect(report.metrics.scheduleSeniorAnnualDs).toBe(112_000_000);

    const exported = exportMuniRevenueBondAuditXlsx(report, { clientName: "Metro International Airport Authority" });
    const parsedExp = await parseXlsxBytes(exported, "exported_munirev.xlsx");
    const auditTab = parsedExp.sheets.find((s) => s.name === "_Crossfoot_MuniRev_Audit");
    const seriesTab = parsedExp.sheets.find((s) => s.name === "_Crossfoot_MuniRev_Series");
    expect(auditTab).toBeDefined();
    expect(seriesTab).toBeDefined();
    expect(auditTab!.cells.get("B10")?.evaluatedValue).toBe(report.checks.length);
    expect(auditTab!.cells.get("B11")?.evaluatedValue).toBe(report.passCount);
    expect(auditTab!.cells.get("B14")?.evaluatedValue).toBe("PASS");
    expect(seriesTab!.cells.get("C5")?.evaluatedValue).toBe(1_850_000_000);
    expect(seriesTab!.cells.get("E5")?.evaluatedValue).toBe(160_000_000);

    const md = renderMuniRevenueBondMarkdown(report, { clientName: "Metro Airport" });
    expect(md).toContain("Metro Airport");
    expect(md).toContain("100/100 (A+)");
    expect(md).toContain("Series 2019A Airport Revenue");
  });

  test("2. Detects Rate Covenant Breach (<1.25x), ABT MADS Failure, IRS 3-Prong DSRF Deficiency, Low DCOH (<90d), Waterfall Deficit & Schedule Par/DS Fraud", async () => {
    const brokenBytes = buildCleanXlsxBytes([
      {
        name: "Toll_Road_Indenture",
        rows: [
          ["Regional Tollway Revenue Bond Indenture ($M)", "FY2026"],
          ["Gross Operating Revenues ($M)", 220],
          ["Operating & Maintenance Expenses excl. D&A ($M)", 125],
          ["Net Pledged Revenues ($M)", 110], // Broken! 220 - 125 = 95, overstated by $15M
          ["Senior Lien Annual Debt Service ($M)", 100], // 110 / 100 = 1.10x (< 1.25x covenant!)
          ["Subordinate Lien Annual Debt Service ($M)", 25],
          ["Total All-In Annual Debt Service ($M)", 125], // 110 / 125 = 0.88x (< 1.10x!)
          ["Senior Lien DSCR (x)", 1.35], // Falsely reported vs 1.10x!
          ["All-In DSCR (x)", 1.15], // Falsely reported vs 0.88x!
          ["Pro-Forma Maximum Annual Debt Service (MADS) ($M)", 130], // 110 / 130 = 0.85x (< 1.25x ABT!)
          ["Additional Bonds Test (ABT) Coverage Ratio (x)", 0.85],
          ["Total Revenue Bonds Par Outstanding ($M)", 1400],
          ["Average Annual Debt Service ($M)", 100], // 125% Avg DS = 125 < MADS 130 < 10% Par 140 -> IRS 3-prong = 125!
          ["DSRF Requirement ($M)", 100], // Understated vs IRS 3-prong $125M!
          ["DSRF Funded Balance ($M)", 80], // DSRF Deficiency!
          ["Unrestricted Cash & Investments ($M)", 20], // DCOH = 20 / (125/365) = 58.4 days (< 90d FAIL!)
          ["Days Cash on Hand (DCOH)", 58.4],
          ["Renewal & Replacement (R&R) Fund Deposit ($M)", 15],
          ["Residual Surplus Cash Flow ($M)", -30], // Negative waterfall deficit!
          ["Net Utility Plant in Service ($M)", 1350], // Debt/Plant = 103.7% (> 95% FAIL!)
          ["Debt-to-Net-Plant Ratio (%)", 103.7],
        ],
      },
      {
        name: "Bond_Series_Schedule",
        rows: [
          ["Bond Series", "Lien Tier", "Par Outstanding ($M)", "Coupon (%)", "Annual Debt Service ($M)", "MADS ($M)", "Final Maturity"],
          ["Series 2021A Toll Senior", "Senior Lien", 800, 5.0, 90, 95, 2051], // Sum Par 1200 != 1400; Senior DS 90 != 100!
          ["Series 2023B Toll Sub", "Subordinate Lien", 400, 5.5, 25, 35, 2053],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(brokenBytes, "broken_tollway.xlsx");
    const report = runMuniRevenueBondAudit(wb);

    expect(report.overallStatus).toBe("FAIL");
    expect(report.failCount).toBeGreaterThanOrEqual(10);
    const failedIds = new Set(report.checks.filter((c) => c.status === "FAIL").map((c) => c.id));
    expect(failedIds.has("MUNI-NET-REVENUE-PROOF")).toBe(true);
    expect(failedIds.has("MUNI-SENIOR-DSCR-PROOF")).toBe(true);
    expect(failedIds.has("MUNI-SENIOR-RATE-COVENANT")).toBe(true);
    expect(failedIds.has("MUNI-ALLIN-RATE-COVENANT")).toBe(true);
    expect(failedIds.has("MUNI-ABT-COVENANT")).toBe(true);
    expect(failedIds.has("MUNI-DSRF-3PRONG-PROOF")).toBe(true);
    expect(failedIds.has("MUNI-DSRF-FUNDING-PROOF")).toBe(true);
    expect(failedIds.has("MUNI-DCOH-LIQUIDITY")).toBe(true);
    expect(failedIds.has("MUNI-FLOW-OF-FUNDS-PROOF")).toBe(true);
    expect(failedIds.has("MUNI-DEBT-TO-PLANT-CAP")).toBe(true);
    expect(failedIds.has("MUNI-SCHEDULE-PAR-PROOF")).toBe(true);
    expect(failedIds.has("MUNI-SCHEDULE-SENIOR-LIEN-PROOF")).toBe(true);
  });

  test("3. Rejects unrelated Sovereign DSA, PPP/P3 Availability Concession, Stablecoin PoR & SaaS workbooks as INCOMPLETE (zero false positives)", async () => {
    const cases: Array<[string, Parameters<typeof buildCleanXlsxBytes>[0]]> = [
      [
        "sovereign_dsa.xlsx",
        [
          {
            name: "Sovereign_DSA",
            rows: [
              ["Sovereign Debt Sustainability Analysis (IMF r-g)", "FY2026"],
              ["Primary Fiscal Balance ($B)", -18.5],
              ["Sovereign External Debt ($B)", 142.0],
              ["GASB 68 Unfunded Pension Liability ($B)", 12.0],
            ],
          },
        ],
      ],
      [
        "ppp_concession.xlsx",
        [
          {
            name: "P3_Availability",
            rows: [
              ["PPP P3 Concession Availability Payment Model ($M)", "FY2026"],
              ["Unitary Charge / Availability Payment ($M)", 85],
              ["Handback Reserve Account ($M)", 22],
              ["Senior Debt Service ($M)", 55],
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
              ["Stablecoin Proof of Reserves (GENIUS Act) ($M)", "2026-03-31"],
              ["Total Stablecoin Reserve Assets ($M)", 60600],
              ["Total Circulating Tokens ($M)", 60000],
              ["Merkle Tree Verified Liabilities ($M)", 60000],
            ],
          },
        ],
      ],
      [
        "saas_arr.xlsx",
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
      const rep = runMuniRevenueBondAudit(wb);
      expect(rep.overallStatus).toBe("INCOMPLETE");
      expect(rep.checks.length).toBe(0);
    }
  });

  test("4. CLI `crossfoot munirev` runs end-to-end with --out-xlsx, --out-memo, --json & strict flag isolation", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v171-munirev-"));
    try {
      const inPath = join(dir, "airport.xlsx");
      const outXlsx = join(dir, "munirev_audit.xlsx");
      const outMemo = join(dir, "munirev_audit.md");
      writeFileSync(inPath, buildCleanAirportRevenueBondXlsx());

      const code = await runCli([
        "munirev",
        inPath,
        "--min-senior-dscr",
        "1.25x",
        "--min-abt-coverage",
        "1.25x",
        "--min-days-cash",
        "180d",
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
      const reloaded = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "munirev_audit.xlsx");
      expect(reloaded.sheets.some((s) => s.name === "_Crossfoot_MuniRev_Audit")).toBe(true);
      expect(reloaded.sheets.some((s) => s.name === "_Crossfoot_MuniRev_Series")).toBe(true);

      // Strict flag isolation: por flag rejected on munirev; munirev flag rejected on por!
      const bad1 = await runCli(["munirev", inPath, "--max-wam-days", "90"]);
      expect(bad1).toBe(1);
      const bad2 = await runCli(["por", inPath, "--min-senior-dscr", "1.25"]);
      expect(bad2).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("5. All 10 new v17.1.0 OASIS OpenFormula COM.MICROSOFT.* Chi-Square & F-Distribution handlers (1,840 Canonical Functions!!) evaluate cleanly + ARRAYFORMULA broadcast + strict guards", () => {
    const grid: Record<string, number> = {
      "A1": 4, "A2": 9.45,
      "B1": 2, "B2": 3, "B3": 1,
      "C1": 1, "C2": 2, "C3": 3,
      "D1": 1200, "D2": 850, "D3": 950,
    };
    const ctx: EvalContext = {
      currentSheet: "Sheet1",
      getCellValue: (_sheet, col, row) => {
        const colL = String.fromCharCode(64 + col);
        const v = grid[`${colL}${row}`];
        return { status: "OK", value: v ?? null };
      },
      getSheetIndex: (name) => (name === "Sheet1" ? 1 : name === "Sheet2" ? 2 : undefined),
      getSheetCount: () => 2,
    };

    // Exact parity against native Excel functions
    expect(Number(evaluateFormula("=COM.MICROSOFT.CHISQ.DIST(9.45,7,TRUE)", ctx).value)).toBeCloseTo(0.7780588002, 8);
    expect(Number(evaluateFormula("=COM.MICROSOFT.CHISQ.DIST.RT(9.45,7)", ctx).value)).toBeCloseTo(0.2219411998, 8);
    expect(Number(evaluateFormula("=COM.MICROSOFT.CHISQ.INV(0.77,7)", ctx).value)).toBeCloseTo(9.3273525085, 7);
    expect(Number(evaluateFormula("=COM.MICROSOFT.CHISQ.INV.RT(0.23,7)", ctx).value)).toBeCloseTo(9.3273525085, 7);
    expect(Number(evaluateFormula("=COM.MICROSOFT.CHISQ.TEST(B1:B3,C1:C3)", ctx).value)).toBeCloseTo(0.2425210746, 8);
    expect(Number(evaluateFormula("=COM.MICROSOFT.F.DIST(2.35,6,11,TRUE)", ctx).value)).toBeCloseTo(0.8958679063, 8);
    expect(Number(evaluateFormula("=COM.MICROSOFT.F.DIST.RT(2.35,6,11)", ctx).value)).toBeCloseTo(0.1041320937, 8);
    expect(Number(evaluateFormula("=COM.MICROSOFT.F.INV(0.82,6,11)", ctx).value)).toBeCloseTo(1.8413457799, 7);
    expect(Number(evaluateFormula("=COM.MICROSOFT.F.INV.RT(0.18,6,11)", ctx).value)).toBeCloseTo(1.8413457799, 7);
    expect(Number(evaluateFormula("=COM.MICROSOFT.F.TEST(D1:D3,B1:B3)", ctx).value)).toBeCloseTo(0.000061536568, 9);

    // ARRAYFORMULA broadcast on scalar COM.MICROSOFT.* distribution handlers
    const bcast = evaluateFormula("=SUM(ARRAYFORMULA(COM.MICROSOFT.CHISQ.DIST.RT(A1:A2,7)))", ctx);
    expect(bcast.status).toBe("OK");
    expect(Number(bcast.value)).toBeCloseTo(
      Number(evaluateFormula("=CHISQ.DIST.RT(4,7)", ctx).value) + Number(evaluateFormula("=CHISQ.DIST.RT(9.45,7)", ctx).value),
      9,
    );

    // Strict guards: empty_arg, boolean, and 3D ref rejection
    expect(evaluateFormula("=COM.MICROSOFT.CHISQ.DIST(,7,TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=COM.MICROSOFT.F.INV(TRUE,6,11)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=COM.MICROSOFT.CHISQ.TEST(Sheet1:Sheet2!B1:B3,C1:C3)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=COM.MICROSOFT.F.TEST(Sheet1:Sheet2!D1:D3,B1:B3)", ctx).errorCode).toBe("#VALUE!");
  });
});
