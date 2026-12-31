import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  renderCreDebtConstructionMarkdown,
  runCreDebtConstructionAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportCreDebtConstructionAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v16.3.0 — Enterprise Super-Engine #41 (Institutional CRE Debt, Construction Loan & Mezzanine Drawdown) + 1,760 Canonical Functions", () => {
  const buildCleanCreDebtXlsx = () =>
    buildCleanXlsxBytes([
      {
        name: "CRE_Debt_Summary",
        rows: [
          ["Hudson Logistics Park — Construction & Mezzanine Loan Draw #8 (USD in millions)", "Q3 2026"],
          ["Total Project Cost ($M)", 200.0],
          ["Senior Construction Loan ($M)", 120.0],
          ["Mezzanine Loan Commitment ($M)", 20.0],
          ["Total Debt Commitment ($M)", 140.0],
          ["Sponsor Equity Commitment ($M)", 60.0],
          ["Whole-Loan LTC (%)", 70.0],
          ["Senior LTC (%)", 60.0],
          ["Sponsor Equity Share (%)", 30.0],
          ["Stabilized NOI ($M)", 14.0],
          ["Exit Cap Rate (%)", 5.6],
          ["As-Stabilized Value ($M)", 250.0],
          ["Stabilized LTV (%)", 56.0],
          ["Stabilized Debt Yield (%)", 10.0],
          ["Senior Annual Debt Service ($M)", 8.4],
          ["Mezzanine Annual Debt Service ($M)", 2.4],
          ["Total Annual Debt Service ($M)", 10.8],
          ["Stabilized DSCR (x)", 1.30],
          ["Mezzanine DSCR (x)", 2.33],
          ["Senior All-In Rate (%)", 7.0],
          ["Mezzanine All-In Rate (%)", 12.0],
          ["Blended Interest Rate (%)", 7.71],
          ["Costs Incurred to Date ($M)", 110.0],
          ["Remaining Cost to Complete ($M)", 90.0],
          ["Remaining Unfunded Loan Availability ($M)", 80.0],
          ["Remaining Sponsor Equity ($M)", 12.0],
          ["Balancing Reserves ($M)", 3.0],
          ["In-Balance Surplus / (Deficiency) ($M)", 5.0],
          ["Remaining Hard Costs ($M)", 70.0],
          ["Remaining Hard Cost Contingency ($M)", 5.6],
          ["Hard Cost Contingency (%)", 8.0],
          ["Funded Interest Reserve ($M)", 9.0],
          ["Projected Construction Interest ($M)", 8.0],
          ["Interest Reserve Coverage (%)", 112.5],
        ],
      },
      {
        name: "Draw_Schedule",
        rows: [
          ["Cost Line Item", "Category", "Revised Budget ($M)", "Drawn to Date ($M)", "Current Draw ($M)", "Remaining Cost ($M)", "% Complete", "Retainage (%)"],
          ["Land Acquisition", "Land", 40.0, 40.0, 0.0, 0.0, 100.0, 0.0],
          ["Site Work & Foundations", "Hard Costs", 50.0, 40.0, 5.0, 10.0, 80.0, 10.0],
          ["Vertical Structure & MEP", "Hard Costs", 80.0, 20.0, 8.0, 60.0, 25.0, 10.0],
          ["Soft Costs & Interest Reserve", "Soft Costs", 30.0, 10.0, 2.0, 20.0, 33.3, 0.0],
          ["Total Project Costs", "", 200.0, 110.0, 15.0, 90.0, "", ""],
        ],
      },
    ]);

  test("1. Clean Institutional $200M Construction + Mezzanine Draw Model scores 100/100 (A+) PASS with 2-tab live-formula .xlsx export", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    const wb = await parseXlsxBytes(buildCleanCreDebtXlsx(), "hudson_logistics_draw8.xlsx");
    const rep = runCreDebtConstructionAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.creDebtScore).toBe(100);
    expect(rep.metrics.creDebtGrade).toBe("A+");
    expect(rep.passCount).toBeGreaterThanOrEqual(28);
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.metrics.currency).toBe("USD");
    expect(rep.drawLines.length).toBe(4);
    expect(rep.metrics.balancingSurplusDeficit).toBe(5_000_000);

    const outBytes = exportCreDebtConstructionAuditXlsx(rep, {
      clientName: "Hudson Logistics Partners",
      engagementPeriod: "Draw #8 Q3 2026",
      preparedBy: "KB",
      reviewer: "IC",
    });
    const outWb = await parseXlsxBytes(outBytes, "credebt_out.xlsx");
    expect(outWb.sheets.map((s) => s.name)).toEqual(["_Crossfoot_CRE_Debt_Audit", "_Crossfoot_Draw_Schedule"]);
    const s1 = outWb.sheets[0]!;
    expect(s1.cells.get("B10")?.evaluatedValue).toBe(rep.checks.length);
    expect(s1.cells.get("B11")?.evaluatedValue).toBe(rep.passCount);
    expect(s1.cells.get("B14")?.evaluatedValue).toBe("PASS");
    const s2 = outWb.sheets[1]!;
    expect(s2.cells.get("C6")?.formula).toBe("=SUM(C2:C5)");
    expect(s2.cells.get("F6")?.formula).toBe("=SUM(F2:F5)");
    expect(Number(s2.cells.get("F6")?.evaluatedValue)).toBeCloseTo(90_000_000, -3);

    const md = renderCreDebtConstructionMarkdown(rep, {
      clientName: "Hudson Logistics Partners",
      engagementPeriod: "Draw #8 Q3 2026",
      preparedBy: "KB",
      reviewer: "IC",
    });
    expect(md).toContain(`Crossfoot v${CROSSFOOT_VERSION}`);
    expect(md).toContain("- **Prepared By:** KB");
    expect(md).toContain("- **Reviewer:** IC");
  });

  test("2. Detects Out-of-Balance Construction Loan, >85% LTC, >80% LTV, <6% Debt Yield, <1.00x DSCR, Exhausted Contingency & Interest Reserve Shortfall", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Construction_Distress",
          rows: [
            ["Stressed Office Conversion ($M)", "Draw #12"],
            ["Total Project Cost ($M)", 200.0],
            ["Senior Construction Loan ($M)", 140.0],
            ["Mezzanine Loan Commitment ($M)", 40.0],
            ["Total Debt Commitment ($M)", 180.0], // 90% LTC > 85% FAIL!
            ["Sponsor Equity Commitment ($M)", 20.0],
            ["Stabilized NOI ($M)", 9.0], // 5.0% Debt Yield < 6% FAIL!
            ["Exit Cap Rate (%)", 5.0],
            ["As-Stabilized Value ($M)", 180.0], // 100% LTV > 80% FAIL!
            ["Senior Annual Debt Service ($M)", 10.5],
            ["Mezzanine Annual Debt Service ($M)", 5.0],
            ["Total Annual Debt Service ($M)", 15.5], // 0.58x DSCR < 1.00x FAIL!
            ["Costs Incurred to Date ($M)", 120.0],
            ["Remaining Cost to Complete ($M)", 80.0],
            ["Remaining Unfunded Loan Availability ($M)", 55.0], // -$25M OUT OF BALANCE!
            ["Remaining Hard Costs ($M)", 60.0],
            ["Remaining Hard Cost Contingency ($M)", 0.6], // 1.0% < 2.0% FAIL!
            ["Funded Interest Reserve ($M)", 4.0],
            ["Projected Construction Interest ($M)", 10.0], // 40% < 85% FAIL!
          ],
        },
      ]),
      "cre_distress.xlsx",
    );
    const rep = runCreDebtConstructionAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "CREDEBT-LTC-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "CREDEBT-LTV-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "CREDEBT-DEBT-YIELD-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "CREDEBT-DSCR-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "CREDEBT-IN-BALANCE-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "CREDEBT-CONTINGENCY-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "CREDEBT-INTRES-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "CREDEBT-MEZZ-DSCR-GATE")?.status).toBe("FAIL");
    expect(rep.metrics.creDebtScore).toBeLessThanOrEqual(55);
  });

  test("3. Rejects unrelated SaaS P&L & Carbon ETS workbooks as INCOMPLETE (zero false positives)", async () => {
    const saasWb = await parseXlsxBytes(
      buildCleanXlsxBytes([{ name: "Income_Statement", rows: [["Acme SaaS ($M)", "FY2026"], ["ARR", 200], ["EBITDA", 45]] }]),
      "saas.xlsx",
    );
    expect(runCreDebtConstructionAudit({ xlsxModel: saasWb }).overallStatus).toBe("INCOMPLETE");

    const carbonWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        { name: "Carbon_ETS_Summary", rows: [["Nordic Steel (€M)", "FY2026"], ["Verified EU ETS Emissions (tCO2e)", 1_000_000], ["ETS Cash Compliance Liability (€M)", 32.0]] },
      ]),
      "carbon.xlsx",
    );
    expect(runCreDebtConstructionAudit({ xlsxModel: carbonWb }).overallStatus).toBe("INCOMPLETE");
  });

  test("4. CLI `crossfoot credebt` runs end-to-end with --out-xlsx, --out-memo, --json & strict flag isolation", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v163-cli-"));
    try {
      const inPath = join(dir, "credebt.xlsx");
      const outXlsx = join(dir, "credebt_audit.xlsx");
      const outMemo = join(dir, "credebt_memo.md");
      writeFileSync(inPath, buildCleanCreDebtXlsx());
      const rc = await runCli([
        "credebt",
        inPath,
        "--max-ltc",
        "75",
        "--max-ltv",
        "65",
        "--min-debt-yield",
        "8.5",
        "--min-dscr",
        "1.25",
        "--min-contingency",
        "5",
        "--client",
        "Hudson Logistics Partners",
        "--period",
        "Draw #8",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--json",
        "--fail-on-red",
      ]);
      expect(rc).toBe(0);
      expect(readFileSync(outMemo, "utf-8")).toContain("Hudson Logistics Partners");
      const parsedOut = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "out.xlsx");
      expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_CRE_Debt_Audit", "_Crossfoot_Draw_Schedule"]);

      const badRc = await runCli(["carbon", inPath, "--max-ltc", "75"]);
      expect(badRc).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("5. 1,760 Canonical Functions: All +10 v16.3.0 OASIS OpenFormula COM.MICROSOFT.* handlers + strict 3D/empty/non-integer/LAMBDA guards", () => {
    const ctx = {
      currentSheet: "Sheet1",
      getCellValue: (sh: string, col: number, row: number) => {
        if (sh.toLowerCase() === "sheet1" && col === 1 && row === 1) return { status: "OK" as const, value: "Eng" };
        if (sh.toLowerCase() === "sheet1" && col === 1 && row === 2) return { status: "OK" as const, value: "Sales" };
        if (sh.toLowerCase() === "sheet1" && col === 1 && row === 3) return { status: "OK" as const, value: "Eng" };
        if (sh.toLowerCase() === "sheet1" && col === 1 && row === 4) return { status: "OK" as const, value: "Ops" };
        if (sh.toLowerCase() === "sheet1" && col === 2 && row === 1) return { status: "OK" as const, value: "US" };
        if (sh.toLowerCase() === "sheet1" && col === 2 && row === 2) return { status: "OK" as const, value: "US" };
        if (sh.toLowerCase() === "sheet1" && col === 2 && row === 3) return { status: "OK" as const, value: "EU" };
        if (sh.toLowerCase() === "sheet1" && col === 2 && row === 4) return { status: "OK" as const, value: "EU" };
        if (sh.toLowerCase() === "sheet1" && col === 3 && row === 1) return { status: "OK" as const, value: 1200 };
        if (sh.toLowerCase() === "sheet1" && col === 3 && row === 2) return { status: "OK" as const, value: 850 };
        if (sh.toLowerCase() === "sheet1" && col === 3 && row === 3) return { status: "OK" as const, value: 950 };
        if (sh.toLowerCase() === "sheet1" && col === 3 && row === 4) return { status: "OK" as const, value: 400 };
        return { status: "OK" as const, value: null };
      },
    };

    expect(evaluateFormula('=COM.MICROSOFT.XLOOKUP("Ops",A1:A4,C1:C4)', ctx)).toEqual({ status: "OK", value: 400 });
    expect(evaluateFormula('=COM.MICROSOFT.XMATCH("Ops",A1:A4)', ctx)).toEqual({ status: "OK", value: 4 });
    expect(evaluateFormula('=COM.MICROSOFT.SWITCH(3,1,"A",2,"B",3,"CRE163","Z")', ctx)).toEqual({ status: "OK", value: "CRE163" });
    expect(evaluateFormula('=COM.MICROSOFT.IFS(10>20,"Lo",10>5,"Mezz163",TRUE,"Hi")', ctx)).toEqual({ status: "OK", value: "Mezz163" });
    expect(evaluateFormula('=COM.MICROSOFT.MAXIFS(C1:C4,B1:B4,"EU")', ctx)).toEqual({ status: "OK", value: 950 });
    expect(evaluateFormula('=COM.MICROSOFT.MINIFS(C1:C4,B1:B4,"EU")', ctx)).toEqual({ status: "OK", value: 400 });
    expect(evaluateFormula('=COM.MICROSOFT.CONCAT("CRE","-","DEBT","-","163")', ctx)).toEqual({ status: "OK", value: "CRE-DEBT-163" });
    expect(evaluateFormula('=COM.MICROSOFT.TEXTJOIN("|",TRUE,"LTC","","LTV","DY163")', ctx)).toEqual({ status: "OK", value: "LTC|LTV|DY163" });
    expect(evaluateFormula("=COM.MICROSOFT.IFNA(NA(),1760)", ctx)).toEqual({ status: "OK", value: 1760 });
    expect(evaluateFormula("=COM.MICROSOFT.XOR(TRUE,FALSE,TRUE,TRUE)", ctx)).toEqual({ status: "OK", value: true });

    // Strict guards
    expect(evaluateFormula('=COM.MICROSOFT.XLOOKUP("Ops",A1:A4,C1:C4,,1.5)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=COM.MICROSOFT.XMATCH("Ops",A1:A4,1.5)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.IFS(TRUE,)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.IFNA(Sheet1:Sheet2!A1,1)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=COM.MICROSOFT.TEXTJOIN(LAMBDA(x,x),TRUE,"A")', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
  });
});
