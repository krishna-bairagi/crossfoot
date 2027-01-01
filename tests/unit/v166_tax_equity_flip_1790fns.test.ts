import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  renderTaxEquityFlipMarkdown,
  runTaxEquityFlipAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportTaxEquityFlipAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v16.6.0 — Enterprise Super-Engine #44 (Institutional Renewable Energy & Tax-Equity Partnership Flip [IRS Rev. Proc. 2007-65], ITC/PTC, HLBV & DSCR) + 1,790 Canonical Functions", () => {
  const buildCleanTaxEqXlsx = () =>
    buildCleanXlsxBytes([
      {
        name: "Tax_Equity_Flip_Summary",
        rows: [
          ["SunMesa Solar & BESS Holdings LLC — IRS Rev. Proc. 2007-65 Partnership Flip Model (USD in millions)", "Q4 2026"],
          ["TE Pre-Flip Tax Allocation (%)", 99.0],
          ["Sponsor Pre-Flip Tax Allocation (%)", 1.0],
          ["TE Post-Flip Tax Allocation (%)", 5.0],
          ["Sponsor Post-Flip Tax Allocation (%)", 95.0],
          ["Target Flip IRR (%)", 8.5],
          ["Expected Flip Year (yrs)", 6.5],
          ["Total Project CapEx ($M)", 500.0],
          ["Eligible ITC Basis ($M)", 480.0],
          ["Effective ITC Rate (%)", 40.0],
          ["Total ITC Amount ($M)", 192.0],
          ["MACRS Depreciable Basis ($M)", 384.0],
          ["Annual Net Generation (MWh)", 600_000],
          ["PTC Credit Rate ($/MWh)", 27.5],
          ["Annual PTC Amount ($M)", 16.5],
          ["Tax-Equity Contribution ($M)", 211.2],
          ["TE Contribution per ITC ($/Credit)", 1.10],
          ["Sponsor Cash Equity ($M)", 138.8],
          ["Sponsor Equity Share (%)", 27.76],
          ["Back-Leverage Term Debt ($M)", 150.0],
          ["HLBV Beginning Capital Account ($M)", 0.0],
          ["HLBV TE Taxable Income/Loss Allocation ($M)", -160.0],
          ["HLBV TE Cash Distributions ($M)", 11.2],
          ["HLBV Ending Capital Account ($M)", 40.0],
          ["DRO Cap Amount ($M)", 42.24],
          ["DRO Cap (% of TE)", 20.0],
          ["Sponsor Distributable Cash Flow ($M)", 22.5],
          ["Back-Leverage Annual Debt Service ($M)", 15.0],
          ["Back-Leverage DSCR (x)", 1.50],
          ["1-Year P99 Downside DSCR (x)", 1.15],
        ],
      },
      {
        name: "TaxEq_Project_Schedule",
        rows: [
          ["Project Name", "Technology", "Capacity (MW)", "Project CapEx ($M)", "ITC Amount ($M)", "TE Contribution ($M)", "Sponsor Equity ($M)", "Flip IRR (%)", "Flip Year"],
          ["SunMesa Phase I (ERCOT)", "Solar + BESS", 250.0, 300.0, 115.2, 126.72, 83.28, 8.5, 6.5],
          ["SunMesa Phase II (CAISO)", "Solar + BESS", 160.0, 200.0, 76.8, 84.48, 55.52, 8.4, 6.6],
          ["Total Portfolio", "", 410.0, 500.0, 192.0, 211.2, 138.8, "", ""],
        ],
      },
    ]);

  test("1. Clean Institutional $500M Solar+BESS Tax-Equity Partnership Flip scores 100/100 (A+) PASS with 2-tab live-formula .xlsx export", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    const wb = await parseXlsxBytes(buildCleanTaxEqXlsx(), "sunmesa_taxeq_q4_26.xlsx");
    const rep = runTaxEquityFlipAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.taxEqScore).toBe(100);
    expect(rep.metrics.taxEqGrade).toBe("A+");
    expect(rep.passCount).toBeGreaterThanOrEqual(20);
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.metrics.currency).toBe("USD");
    expect(rep.projects.length).toBe(2);
    expect(rep.metrics.macrsDepreciableBasis).toBeCloseTo(384_000_000, -3);

    const outBytes = exportTaxEquityFlipAuditXlsx(rep, {
      clientName: "SunMesa Solar & BESS Holdings LLC",
      engagementPeriod: "Q4 2026",
      preparedBy: "KB",
      reviewer: "IC",
    });
    const outWb = await parseXlsxBytes(outBytes, "taxeq_out.xlsx");
    expect(outWb.sheets.map((s) => s.name)).toEqual(["_Crossfoot_TaxEq_Flip_Audit", "_Crossfoot_TaxEq_Projects"]);
    const s1 = outWb.sheets[0]!;
    expect(s1.cells.get("B10")?.evaluatedValue).toBe(rep.checks.length);
    expect(s1.cells.get("B11")?.evaluatedValue).toBe(rep.passCount);
    expect(s1.cells.get("B14")?.evaluatedValue).toBe("PASS");
    expect(s1.cells.get("B10")?.staleCheckStatus).toBe("OK");
    const s2 = outWb.sheets[1]!;
    expect(s2.cells.get("D4")?.formula).toBe("=SUM(D2:D3)");
    expect(s2.cells.get("F4")?.formula).toBe("=SUM(F2:F3)");
    expect(s2.cells.get("D4")?.staleCheckStatus).toBe("OK");
    expect(Number(s2.cells.get("D4")?.evaluatedValue)).toBeCloseTo(500_000_000, -3);

    const md = renderTaxEquityFlipMarkdown(rep, {
      clientName: "SunMesa Solar & BESS Holdings LLC",
      engagementPeriod: "Q4 2026",
      preparedBy: "KB",
      reviewer: "IC",
    });
    expect(md).toContain(`Crossfoot v${CROSSFOOT_VERSION}`);
    expect(md).toContain("- **Prepared By:** KB");
    expect(md).toContain("- **Reviewer:** IC");
  });

  test("2. Detects IRS Rev. Proc. 2007-65 Safe Harbor Breaches (TE>99%, Post-Flip<5%), §50(c) Basis Error, DRO>40%, Flip IRR<5%, Flip>12yrs & DSCR Breaches", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Tax_Equity_Distress",
          rows: [
            ["Broken Wind Tax-Equity Flip ($M)", "Q4 2026"],
            ["TE Pre-Flip Tax Allocation (%)", 99.5], // > 99% FAIL!
            ["Sponsor Pre-Flip Tax Allocation (%)", 0.5], // < 1% FAIL!
            ["TE Post-Flip Tax Allocation (%)", 2.0], // < 5% FAIL!
            ["Sponsor Post-Flip Tax Allocation (%)", 98.0],
            ["Target Flip IRR (%)", 4.2], // < 5.0% FAIL!
            ["Expected Flip Year (yrs)", 14.0], // > 12.0 yrs FAIL!
            ["Eligible ITC Basis ($M)", 200.0],
            ["Effective ITC Rate (%)", 30.0],
            ["Total ITC Amount ($M)", 60.0],
            ["MACRS Depreciable Basis ($M)", 200.0], // Forgot 50% IRC §50(c) reduction! Should be 170M -> FAIL!
            ["Tax-Equity Contribution ($M)", 70.0],
            ["DRO Cap Amount ($M)", 35.0], // 50% > 40% FAIL!
            ["Sponsor Distributable Cash Flow ($M)", 10.0],
            ["Back-Leverage Annual Debt Service ($M)", 10.0], // 1.00x < 1.10x FAIL!
            ["1-Year P99 Downside DSCR (x)", 0.85], // < 1.00x FAIL!
          ],
        },
      ]),
      "taxeq_distress.xlsx",
    );
    const rep = runTaxEquityFlipAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "TAXEQ-PREFLIP-SAFEHARBOR")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "TAXEQ-POSTFLIP-SAFEHARBOR")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "TAXEQ-FLIP-IRR-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "TAXEQ-FLIP-YEAR-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "TAXEQ-DEPR-BASIS-PROOF")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "TAXEQ-DRO-CAP-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "TAXEQ-BACKLEV-DSCR-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "TAXEQ-P99-DSCR-GATE")?.status).toBe("FAIL");
    expect(rep.metrics.taxEqScore).toBeLessThanOrEqual(55);
  });

  test("3. Rejects unrelated SaaS P&L & Pharma Royalty workbooks as INCOMPLETE (zero false positives)", async () => {
    const saasWb = await parseXlsxBytes(
      buildCleanXlsxBytes([{ name: "Income_Statement", rows: [["Acme SaaS ($M)", "FY2026"], ["ARR", 200], ["EBITDA", 45]] }]),
      "saas.xlsx",
    );
    expect(runTaxEquityFlipAudit({ xlsxModel: saasWb }).overallStatus).toBe("INCOMPLETE");

    const pharmaWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        { name: "Pharma_Royalty_Summary", rows: [["Helix Oncology ($M)", "Q3 2026"], ["Net Product Sales ($M)", 800], ["Pipeline rNPV ($M)", 620]] },
      ]),
      "pharma.xlsx",
    );
    expect(runTaxEquityFlipAudit({ xlsxModel: pharmaWb }).overallStatus).toBe("INCOMPLETE");
  });

  test("4. CLI `crossfoot taxeq` runs end-to-end with --out-xlsx, --out-memo, --json & strict flag isolation", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v166-cli-"));
    try {
      const inPath = join(dir, "taxeq.xlsx");
      const outXlsx = join(dir, "taxeq_audit.xlsx");
      const outMemo = join(dir, "taxeq_memo.md");
      writeFileSync(inPath, buildCleanTaxEqXlsx());
      const rc = await runCli([
        "taxeq",
        inPath,
        "--min-flip-irr",
        "8",
        "--max-flip-years",
        "7y",
        "--max-dro-pct",
        "25%",
        "--min-backlev-dscr",
        "1.35x",
        "--min-p99-dscr",
        "1.05x",
        "--client",
        "SunMesa Solar & BESS Holdings LLC",
        "--period",
        "Q4 2026",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--json",
        "--fail-on-red",
      ]);
      expect(rc).toBe(0);
      expect(readFileSync(outMemo, "utf-8")).toContain("SunMesa Solar");
      const parsedOut = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "out.xlsx");
      expect(parsedOut.sheets[0]!.name).toBe("_Crossfoot_TaxEq_Flip_Audit");
      expect(parsedOut.sheets[0]!.cells.get("B14")?.evaluatedValue).toBe("PASS");

      // Strict flag isolation
      expect(await runCli(["taxeq", inPath, "--min-rnpv-coverage", "1.4"])).toBe(1);
      expect(await runCli(["royalty", inPath, "--max-dro-pct", "20"])).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("5. All 10 new v16.6.0 OASIS OpenFormula COM.MICROSOFT.* LAMBDA/Functional handlers (1,790 Canonical Functions!) evaluate cleanly", () => {
    const data: Record<string, string | number> = {
      "1,2": "Eng", "2,2": "US", "3,2": 1200, "4,2": 2,
      "1,3": "Sales", "2,3": "US", "3,3": 850, "4,3": 3,
      "1,4": "Eng", "2,4": "EU", "3,4": 950, "4,4": 1,
      "1,5": "Ops", "2,5": "EU", "3,5": 400, "4,5": 4,
    };
    const ctx = {
      currentSheet: "Data",
      getCellValue: (s: string, col: number, row: number) => {
        if (s.toLowerCase() === "data") {
          const v = data[`${col},${row}`];
          if (v !== undefined) return { status: "OK" as const, value: v };
        }
        return { status: "OK" as const, value: null };
      },
    };
    expect(evaluateFormula("=SUM(COM.MICROSOFT.SCAN(0,Data!C2:C4,LAMBDA(a,v,a+v)))", ctx)).toEqual({ status: "OK", value: 6250 });
    expect(evaluateFormula("=COM.MICROSOFT.REDUCE(250,Data!C2:C5,LAMBDA(a,v,a+v))", ctx)).toEqual({ status: "OK", value: 3650 });
    expect(evaluateFormula("=SUM(COM.MICROSOFT.MAP(Data!D2:D5,LAMBDA(v,v*3)))", ctx)).toEqual({ status: "OK", value: 30 });
    expect(evaluateFormula("=SUM(COM.MICROSOFT.BYROW(Data!C2:D3,LAMBDA(r,SUM(r))))", ctx)).toEqual({ status: "OK", value: 2055 });
    expect(evaluateFormula("=SUM(COM.MICROSOFT.BYCOL(Data!C2:D5,LAMBDA(c,MAX(c))))", ctx)).toEqual({ status: "OK", value: 1204 });
    expect(evaluateFormula("=SUM(COM.MICROSOFT.MAKEARRAY(3,2,LAMBDA(r,c,r+c)))", ctx)).toEqual({ status: "OK", value: 21 });
    expect(evaluateFormula("=LAMBDA(x,COM.MICROSOFT.ISOMITTED(x))()", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=SUM(COM.MICROSOFT.TRIMRANGE(Data!C2:C5))", ctx)).toEqual({ status: "OK", value: 3400 });
    expect(evaluateFormula("=COM.MICROSOFT.SINGLE(Data!C4:C4)", ctx)).toEqual({ status: "OK", value: 950 });
    expect(evaluateFormula("=INDEX(COM.MICROSOFT.GROUPBY(Data!A2:A5,Data!C2:C5,SUM,0,0),1,2)", ctx)).toEqual({ status: "OK", value: 2150 });
    // Strict guards
    expect(evaluateFormula("=COM.MICROSOFT.SINGLE(Data!C2:D3)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.TRIMRANGE(Data!C2:C5,1.5)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
  });
});
