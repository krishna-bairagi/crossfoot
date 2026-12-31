import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  renderFundFinanceSubLineMarkdown,
  runFundFinanceSubLineAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportFundFinanceSubLineAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v16.1.0 — Enterprise Super-Engine #39 (Fund Finance, Subscription Credit Facility & NAV Lending) + 1,740 Canonical Functions", () => {
  const buildCleanSubLineXlsx = () =>
    buildCleanXlsxBytes([
      {
        name: "SubLine_BBC_Summary",
        rows: [
          ["Apollo Infrastructure Fund IV — Subscription Line & NAV BBC ($ in millions)", "FY2026"],
          ["Total Fund Commitments", 2000],
          ["Cumulative Called Capital", 800],
          ["Called Capital (%)", 40.0],
          ["Uncalled Capital Commitments", 1200],
          ["Included LP Uncalled", 900],
          ["Designated LP Uncalled", 200],
          ["Excluded LP Uncalled", 100],
          ["Included LP Share (%)", 75.0],
          ["Excluded LP Share (%)", 8.33],
          ["Included LP Advance Rate (%)", 90.0],
          ["Designated LP Advance Rate (%)", 65.0],
          ["Included LP Borrowing Base", 810],
          ["Designated LP Borrowing Base", 130],
          ["Gross Borrowing Base", 940],
          ["Concentration Excess Haircut", 20],
          ["Excused / Defaulting LP Haircut", 0],
          ["Net Borrowing Base", 920],
          ["Effective Blended Advance Rate (%)", 76.67],
          ["Subscription Credit Facility Commitment", 850],
          ["Drawn Sub-Line Balance", 500],
          ["Outstanding Letters of Credit", 50],
          ["Total Facility Usage", 550],
          ["Available Borrowing Capacity", 300],
          ["Borrowing Base Coverage Ratio (x)", 1.673],
          ["Unfunded Coverage Ratio (x)", 2.182],
          ["Max Single-LP Concentration (%)", 16.67],
          ["Defaulting LP Share (%)", 0.0],
          ["Eligible Portfolio NAV", 1500],
          ["NAV Facility Debt", 300],
          ["NAV Facility LTV (%)", 20.0],
          ["NAV Asset Coverage Ratio (x)", 5.0],
          ["Eligible Portfolio Companies Count", 14],
          ["Top-1 Portfolio Company Concentration (%)", 14.0],
          ["NAV Cash Interest Coverage Ratio (x)", 2.8],
        ],
      },
      {
        name: "LP_Borrowing_Base_Roster",
        rows: [
          ["LP Investor", "Credit Tier", "Total Commitment ($M)", "Uncalled Commitment ($M)", "Advance Rate (%)", "Borrowing Base ($M)", "Status"],
          ["CalPERS", "Included", 300, 180, 90, 162, "Active"],
          ["ADIA Infrastructure", "Included", 300, 180, 90, 162, "Active"],
          ["CPP Investments", "Included", 300, 180, 90, 162, "Active"],
          ["GIC Singapore", "Included", 300, 180, 90, 162, "Active"],
          ["Ontario Teachers", "Included", 300, 180, 90, 162, "Active"],
          ["Nordic Family Office", "Designated", 333.33, 200, 65, 130, "Active"],
          ["Offshore Feeder LP", "Excluded", 166.67, 100, 0, 0, "Active"],
          ["Total LP Borrowing Base Roster", "", 2000, 1200, "", 940, ""],
        ],
      },
    ]);

  test("1. Clean Institutional Sub-Line + NAV Facility scores 100/100 (A+) PASS with 2-tab live-formula .xlsx export", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    const wb = await parseXlsxBytes(buildCleanSubLineXlsx(), "apollo_subline_fy26.xlsx");
    const rep = runFundFinanceSubLineAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.subLineScore).toBe(100);
    expect(rep.metrics.subLineGrade).toBe("A+");
    expect(rep.passCount).toBeGreaterThanOrEqual(25);
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.lpRows.length).toBe(7);
    expect(rep.metrics.borrowingBaseCoverageX).toBeCloseTo(1.673, 2);
    expect(rep.metrics.navLtvPct).toBeCloseTo(20.0, 2);

    const outBytes = exportFundFinanceSubLineAuditXlsx(rep, { clientName: "Apollo Infra IV", engagementPeriod: "FY2026" });
    const outWb = await parseXlsxBytes(outBytes, "subline_out.xlsx");
    expect(outWb.sheets.map((s) => s.name)).toEqual(["_Crossfoot_SubLine_Audit", "_Crossfoot_SubLine_LP_Roster"]);
    const s1 = outWb.sheets[0]!;
    expect(s1.cells.get("B10")?.evaluatedValue).toBe(rep.checks.length);
    expect(s1.cells.get("B11")?.evaluatedValue).toBe(rep.passCount);
    expect(s1.cells.get("B14")?.evaluatedValue).toBe("PASS");
    const s2 = outWb.sheets[1]!;
    expect(s2.cells.get("D9")?.formula).toBe("=SUM(D2:D8)");
    expect(s2.cells.get("F9")?.formula).toBe("=SUM(F2:F8)");
    expect(Number(s2.cells.get("F9")?.evaluatedValue)).toBeCloseTo(940_000_000, -4);

    const md = renderFundFinanceSubLineMarkdown(rep, { clientName: "Apollo Infra IV", engagementPeriod: "FY2026" });
    expect(md).toContain(`Crossfoot v${CROSSFOOT_VERSION}`);
    expect(md).toContain("- **Period:** FY2026");
  });

  test("2. Detects Borrowing Base Deficiency (< 1.00x Mandatory Prepayment), NAV LTV > 40% Default, Defaulting LPs > 5%, Excluded LP > 30% & Single-LP > 35%", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "SubLine_Distress",
          rows: [
            ["Distressed Buyout Fund III ($ in millions)", "FY2026"],
            ["Total Fund Commitments", 1000],
            ["Cumulative Called Capital", 500],
            ["Uncalled Capital Commitments", 500],
            ["Included LP Uncalled", 150],
            ["Designated LP Uncalled", 150],
            ["Excluded LP Uncalled", 200],
            ["Gross Borrowing Base", 232.5],
            ["Net Borrowing Base", 200],
            ["Drawn Sub-Line Balance", 250],
            ["Borrowing Base Coverage Ratio (x)", 0.80],
            ["Max Single-LP Concentration (%)", 42.0],
            ["Defaulting LP Share (%)", 8.5],
            ["Eligible Portfolio NAV", 800],
            ["NAV Facility Debt", 360],
            ["NAV Facility LTV (%)", 45.0],
            ["Eligible Portfolio Companies Count", 3],
            ["Top-1 Portfolio Company Concentration (%)", 40.0],
            ["NAV Cash Interest Coverage Ratio (x)", 0.85],
          ],
        },
      ]),
      "subline_distress.xlsx",
    );
    const rep = runFundFinanceSubLineAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "SUBLINE-INCL-QUALITY-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "SUBLINE-EXCL-SHARE-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "SUBLINE-BB-COV-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "SUBLINE-SINGLE-LP-CAP")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "SUBLINE-DEFAULTING-LP-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "SUBLINE-NAV-LTV-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "SUBLINE-NAV-DIVERSIFICATION-COUNT")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "SUBLINE-NAV-TOP-ASSET-CAP")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "SUBLINE-NAV-ICR-GATE")?.status).toBe("FAIL");
    expect(rep.metrics.subLineScore).toBeLessThanOrEqual(55);
  });

  test("3. Rejects unrelated corporate SaaS P&L & PPP Concession workbooks as INCOMPLETE (zero false positives)", async () => {
    const saasWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Income_Statement",
          rows: [
            ["Acme SaaS ($M)", "FY2026"],
            ["ARR", 200],
            ["EBITDA", 45],
          ],
        },
      ]),
      "saas.xlsx",
    );
    expect(runFundFinanceSubLineAudit({ xlsxModel: saasWb }).overallStatus).toBe("INCOMPLETE");

    const pppWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "PPP_Concession_Summary",
          rows: [
            ["Highway P3 ($M)", "FY2026"],
            ["Gross Annual Availability Payment", 100],
            ["ADSCR", 1.3],
          ],
        },
      ]),
      "ppp.xlsx",
    );
    expect(runFundFinanceSubLineAudit({ xlsxModel: pppWb }).overallStatus).toBe("INCOMPLETE");
  });

  test("4. CLI `crossfoot subline` runs end-to-end with --out-xlsx, --out-memo, --json & strict flag isolation", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v161-cli-"));
    try {
      const inPath = join(dir, "subline.xlsx");
      const outXlsx = join(dir, "subline_audit.xlsx");
      const outMemo = join(dir, "subline_memo.md");
      writeFileSync(inPath, buildCleanSubLineXlsx());
      const rc = await runCli([
        "subline",
        inPath,
        "--min-bb-coverage",
        "1.10",
        "--max-nav-ltv",
        "25",
        "--max-single-lp",
        "20",
        "--min-included-lp",
        "60",
        "--client",
        "Apollo Infra IV",
        "--period",
        "FY2026",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--json",
        "--fail-on-red",
      ]);
      expect(rc).toBe(0);
      expect(readFileSync(outMemo, "utf-8")).toContain("Apollo Infra IV");
      const parsedOut = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "out.xlsx");
      expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_SubLine_Audit", "_Crossfoot_SubLine_LP_Roster"]);

      // Flag isolation: --min-bb-coverage must be rejected on `crossfoot ppp`
      const badRc = await runCli(["ppp", inPath, "--min-bb-coverage", "1.10"]);
      expect(badRc).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("5. 1,740 Canonical Functions: All +10 v16.1.0 Dynamic-Array *_ADD handlers + strict 3D/empty/non-integer/top-level-error guards", () => {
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
        if (sh.toLowerCase() === "sheet1" && col === 4 && row === 1) return { status: "OK" as const, value: 2 };
        if (sh.toLowerCase() === "sheet1" && col === 4 && row === 2) return { status: "OK" as const, value: 3 };
        if (sh.toLowerCase() === "sheet1" && col === 4 && row === 3) return { status: "OK" as const, value: 1 };
        if (sh.toLowerCase() === "sheet1" && col === 4 && row === 4) return { status: "OK" as const, value: 4 };
        return { status: "OK" as const, value: null };
      },
    };

    expect(evaluateFormula("=SUM(HSTACK_ADD(C1:C3,D1:D3))", ctx)).toEqual({ status: "OK", value: 3006 });
    expect(evaluateFormula("=SUM(TOCOL_ADD(C1:D2))", ctx)).toEqual({ status: "OK", value: 2055 });
    expect(evaluateFormula("=SUM(TOROW_ADD(C2:D3))", ctx)).toEqual({ status: "OK", value: 1804 });
    expect(evaluateFormula("=SUM(WRAPROWS_ADD(C1:C4,3,10))", ctx)).toEqual({ status: "OK", value: 3420 });
    expect(evaluateFormula("=SUM(WRAPCOLS_ADD(D1:D4,3,5))", ctx)).toEqual({ status: "OK", value: 20 });
    expect(evaluateFormula("=SUM(EXPAND_ADD(D1:D2,3,2,7))", ctx)).toEqual({ status: "OK", value: 33 });
    expect(evaluateFormula("=COUNTA(UNIQUE_ADD(A1:A4))", ctx)).toEqual({ status: "OK", value: 3 });
    expect(evaluateFormula('=SUM(FILTER_ADD(C1:C4,B1:B4="US"))', ctx)).toEqual({ status: "OK", value: 2050 });
    expect(evaluateFormula("=INDEX(SORT_ADD(C1:C4,1,1),2,1)", ctx)).toEqual({ status: "OK", value: 850 });
    expect(evaluateFormula("=INDEX(SORTBY_ADD(C1:C4,D1:D4,-1),1,1)", ctx)).toEqual({ status: "OK", value: 400 });

    // Strict guards: non-integer indices, empty required arg, 3D ref, top-level error propagation
    expect(evaluateFormula("=TOCOL_ADD(C1:C4,1.5)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=WRAPROWS_ADD(C1:C4,2.5)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=EXPAND_ADD(D1:D2,3.5,2,0)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=SORT_ADD(C1:C4,1.5)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=SORTBY_ADD(C1:C4,D1:D4,1.5)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=HSTACK_ADD(1/0,C1:C2)", ctx)).toMatchObject({ status: "ERROR", errorCode: "#DIV/0!" });
    expect(evaluateFormula("=FILTER_ADD(1/0,B1:B4=\"US\")", ctx)).toMatchObject({ status: "ERROR", errorCode: "#DIV/0!" });
    expect(evaluateFormula("=UNIQUE_ADD(,FALSE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=TOCOL_ADD(Sheet1:Sheet2!A1:A2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
  });
});
