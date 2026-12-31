import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  renderPppInfraMarkdown,
  runPppInfraAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportPppInfraAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("LANDMARK Crossfoot v16.0.0 — Enterprise Super-Engine #38 (Infrastructure Debt & PPP / P3 Availability-Payment Concession) + 1,730 Canonical Functions", () => {
  const buildCleanPppXlsx = () =>
    buildCleanXlsxBytes([
      {
        name: "PPP_Concession_Summary",
        rows: [
          ["Thames Transit P3 Availability Concession ($ in millions)", "FY2026"],
          ["Gross Annual Availability Payment", 100],
          ["Performance Deductions", 1.0],
          ["Net Annual Availability Payment", 99.0],
          ["Performance Deduction Rate (%)", 1.0],
          ["Asset Availability Uptime (%)", 99.2],
          ["Annual O&M Costs", 20.0],
          ["SPV Admin Costs", 4.0],
          ["Lifecycle Major Maintenance", 10.0],
          ["Cash Flow Available for Debt Service (CFADS)", 65.0],
          ["Senior Project Interest Expense", 30.0],
          ["Scheduled Senior Principal Amortization", 20.0],
          ["Total Annual Debt Service", 50.0],
          ["Annual Debt Service Coverage Ratio (ADSCR)", 1.30],
          ["Senior Project Debt Outstanding", 850.0],
          ["NPV of CFADS (Loan Life)", 1147.5],
          ["NPV of CFADS (Project Life)", 1317.5],
          ["Loan Life Coverage Ratio (LLCR)", 1.35],
          ["Project Life Coverage Ratio (PLCR)", 1.55],
          ["Remaining Concession Life (Years)", 25.0],
          ["Remaining Senior Debt Tenor (Years)", 20.0],
          ["Concession Tail (Years)", 5.0],
          ["Total Project CapEx", 1000.0],
          ["Actual Project CapEx", 1020.0],
          ["Senior Debt Gearing (%)", 85.0],
          ["DSRA Balance", 25.0],
          ["DSRA Target", 25.0],
          ["DSRA Funding Ratio (%)", 100.0],
          ["MMRA Balance", 15.0],
          ["MMRA Target", 15.0],
          ["MMRA Funding Ratio (%)", 100.0],
          ["Handback Reserve Balance", 20.0],
          ["Estimated Handback Obligation", 20.0],
          ["Handback Reserve Funding (%)", 100.0],
        ],
      },
      {
        name: "Concession_Waterfall",
        rows: [
          ["Operating Year", "Availability Payment ($M)", "Deductions ($M)", "O&M / Lifecycle ($M)", "CFADS ($M)", "Debt Service ($M)", "ADSCR (x)", "Senior Debt Balance ($M)"],
          ["FY2026", 100, 1.0, 34.0, 65.0, 50.0, 1.30, 830],
          ["FY2027", 102, 1.0, 34.5, 66.5, 50.5, 1.317, 808],
          ["FY2028", 104, 1.0, 35.0, 68.0, 51.0, 1.333, 785],
          ["FY2029", 106, 1.0, 35.5, 69.5, 51.5, 1.350, 761],
          ["FY2030", 108, 1.0, 36.0, 71.0, 52.0, 1.365, 736],
          ["Total Concession Waterfall", 520, 5.0, 175.0, 340.0, 255.0, "", ""],
        ],
      },
    ]);

  test("1. Clean Institutional PPP Availability-Payment Concession scores 100/100 (A+) PASS with 2-tab live-formula .xlsx export", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    const wb = await parseXlsxBytes(buildCleanPppXlsx(), "thames_p3_fy26.xlsx");
    const rep = runPppInfraAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.pppScore).toBe(100);
    expect(rep.metrics.pppGrade).toBe("A+");
    expect(rep.passCount).toBeGreaterThanOrEqual(24);
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.periods.length).toBe(5);
    expect(rep.metrics.adscrX).toBeCloseTo(1.3, 2);
    expect(rep.metrics.llcrX).toBeCloseTo(1.35, 2);
    expect(rep.metrics.plcrX).toBeCloseTo(1.55, 2);
    expect(rep.metrics.concessionTailYears).toBeCloseTo(5.0, 1);

    const outBytes = exportPppInfraAuditXlsx(rep, { clientName: "Thames Transit P3 SPV", engagementPeriod: "FY2026" });
    const outWb = await parseXlsxBytes(outBytes, "ppp_out.xlsx");
    expect(outWb.sheets.map((s) => s.name)).toEqual(["_Crossfoot_PPP_Infra_Audit", "_Crossfoot_PPP_Waterfall"]);
    const s1 = outWb.sheets[0]!;
    expect(s1.cells.get("B10")?.evaluatedValue).toBe(rep.checks.length);
    expect(s1.cells.get("B11")?.evaluatedValue).toBe(rep.passCount);
    expect(s1.cells.get("B14")?.evaluatedValue).toBe("PASS");
    const s2 = outWb.sheets[1]!;
    expect(s2.cells.get("E7")?.formula).toBe("=SUM(E2:E6)");
    expect(Number(s2.cells.get("E7")?.evaluatedValue)).toBeCloseTo(340_000_000, -4);

    const md = renderPppInfraMarkdown(rep, { clientName: "Thames Transit P3 SPV", engagementPeriod: "FY2026" });
    expect(md).toContain(`Crossfoot v${CROSSFOOT_VERSION}`);
    expect(md).toContain("- **Period:** FY2026");
  });

  test("2. Detects > 5% Deduction Termination Trigger, ADSCR < 1.05x Default, PLCR < LLCR Inversion, < 1y Tail, DSRA < 50% & > 15% CapEx Overrun", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "PPP_Distress",
          rows: [
            ["Distressed Highway P3 ($ in millions)", "FY2026"],
            ["Gross Annual Availability Payment", 100],
            ["Performance Deductions", 7.5],
            ["Net Annual Availability Payment", 92.5],
            ["Performance Deduction Rate (%)", 7.5],
            ["Cash Flow Available for Debt Service (CFADS)", 50.0],
            ["Total Annual Debt Service", 50.0],
            ["Annual Debt Service Coverage Ratio (ADSCR)", 1.00],
            ["Senior Project Debt Outstanding", 900.0],
            ["Loan Life Coverage Ratio (LLCR)", 1.08],
            ["Project Life Coverage Ratio (PLCR)", 1.02],
            ["Remaining Concession Life (Years)", 15.5],
            ["Remaining Senior Debt Tenor (Years)", 15.0],
            ["Concession Tail (Years)", 0.5],
            ["Total Project CapEx", 1000.0],
            ["Actual Project CapEx", 1220.0],
            ["DSRA Balance", 10.0],
            ["DSRA Target", 25.0],
            ["DSRA Funding Ratio (%)", 40.0],
          ],
        },
      ]),
      "ppp_distress.xlsx",
    );
    const rep = runPppInfraAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "PPP-DEDUCTION-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "PPP-ADSCR-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "PPP-LLCR-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "PPP-PLCR-GE-LLCR")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "PPP-TAIL-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "PPP-DSRA-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "PPP-CAPEX-OVERRUN-GATE")?.status).toBe("FAIL");
    expect(rep.metrics.pppScore).toBeLessThanOrEqual(55);
  });

  test("3. Rejects unrelated corporate P&L & Aircraft EETC workbooks as INCOMPLETE (zero false positives)", async () => {
    const corpWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Income_Statement",
          rows: [
            ["Acme SaaS ($M)", "FY2026"],
            ["ARR", 200],
            ["EBITDA", 45],
            ["Net Income", 20],
          ],
        },
      ]),
      "saas.xlsx",
    );
    expect(runPppInfraAudit({ xlsxModel: corpWb }).overallStatus).toBe("INCOMPLETE");

    const eetcWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "EETC_Aircraft_Summary",
          rows: [
            ["Aviation EETC ($M)", "FY2026"],
            ["Half-Life Base Value", 1000],
            ["DSCR (x)", 1.5],
          ],
        },
      ]),
      "eetc.xlsx",
    );
    expect(runPppInfraAudit({ xlsxModel: eetcWb }).overallStatus).toBe("INCOMPLETE");
  });

  test("4. CLI `crossfoot ppp` runs end-to-end with --out-xlsx, --out-memo, --json, and strict flag isolation", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v160-cli-"));
    try {
      const inPath = join(dir, "ppp.xlsx");
      const outXlsx = join(dir, "ppp_audit.xlsx");
      const outMemo = join(dir, "ppp_memo.md");
      writeFileSync(inPath, buildCleanPppXlsx());
      const rc = await runCli([
        "ppp",
        inPath,
        "--min-adscr",
        "1.20",
        "--min-llcr",
        "1.25",
        "--min-tail-years",
        "3",
        "--client",
        "Thames Transit P3 SPV",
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
      expect(readFileSync(outMemo, "utf-8")).toContain("Thames Transit P3 SPV");
      const parsedOut = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "out.xlsx");
      expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_PPP_Infra_Audit", "_Crossfoot_PPP_Waterfall"]);

      const badRc = await runCli(["eetc", inPath, "--min-adscr", "1.20"]);
      expect(badRc).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("5. LANDMARK 1,730 Canonical Functions: All +10 v16.0.0 Dynamic-Array & Lambda *_ADD handlers + strict 3D/empty/non-integer/top-level-error guards", () => {
    const ctx = {
      currentSheet: "Sheet1",
      getCellValue: (sh: string, col: number, row: number) => {
        if (sh.toLowerCase() === "sheet1" && col === 1 && row === 1) return { status: "OK" as const, value: 1200 };
        if (sh.toLowerCase() === "sheet1" && col === 1 && row === 2) return { status: "OK" as const, value: 850 };
        if (sh.toLowerCase() === "sheet1" && col === 1 && row === 3) return { status: "OK" as const, value: 950 };
        if (sh.toLowerCase() === "sheet1" && col === 1 && row === 4) return { status: "OK" as const, value: 400 };
        if (sh.toLowerCase() === "sheet1" && col === 2 && row === 1) return { status: "OK" as const, value: 2 };
        if (sh.toLowerCase() === "sheet1" && col === 2 && row === 2) return { status: "OK" as const, value: 3 };
        if (sh.toLowerCase() === "sheet1" && col === 2 && row === 3) return { status: "OK" as const, value: 1 };
        if (sh.toLowerCase() === "sheet1" && col === 2 && row === 4) return { status: "OK" as const, value: 4 };
        return { status: "OK" as const, value: null };
      },
    };

    expect(evaluateFormula("=SUM(VSTACK_ADD(A1:A2,A3:A4))", ctx)).toEqual({ status: "OK", value: 3400 });
    expect(evaluateFormula("=SUM(TAKE_ADD(A1:A4,3))", ctx)).toEqual({ status: "OK", value: 3000 });
    expect(evaluateFormula("=SUM(DROP_ADD(A1:A4,2))", ctx)).toEqual({ status: "OK", value: 1350 });
    expect(evaluateFormula("=SUM(CHOOSEROWS_ADD(A1:A4,1,4))", ctx)).toEqual({ status: "OK", value: 1600 });
    expect(evaluateFormula("=SUM(CHOOSECOLS_ADD(A1:B3,2))", ctx)).toEqual({ status: "OK", value: 6 });
    expect(evaluateFormula("=SUM(MAP_ADD(B1:B4,LAMBDA(x,x*2)))", ctx)).toEqual({ status: "OK", value: 20 });
    expect(evaluateFormula("=SUM(SCAN_ADD(0,B1:B3,LAMBDA(a,v,a+v)))", ctx)).toEqual({ status: "OK", value: 13 });
    expect(evaluateFormula("=SUM(BYROW_ADD(A1:B2,LAMBDA(r,MAX(r))))", ctx)).toEqual({ status: "OK", value: 2050 });
    expect(evaluateFormula("=SUM(BYCOL_ADD(A1:B4,LAMBDA(c,MIN(c))))", ctx)).toEqual({ status: "OK", value: 401 });
    expect(evaluateFormula("=SUM(MAKEARRAY_ADD(3,2,LAMBDA(r,c,r*c)))", ctx)).toEqual({ status: "OK", value: 18 });

    // Strict guards: non-integer indices, multi-cell SCAN_ADD init, 3D ref, top-level error propagation
    expect(evaluateFormula("=TAKE_ADD(A1:A4,1.5)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=DROP_ADD(A1:A4,1.5)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=CHOOSEROWS_ADD(A1:A4,1.5)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=MAKEARRAY_ADD(2.5,2,LAMBDA(r,c,r+c))", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=SCAN_ADD(A1:A2,B1:B2,LAMBDA(a,v,v))", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=VSTACK_ADD(Sheet1:Sheet2!A1,A2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    const vsErr = evaluateFormula("=VSTACK_ADD(1/0,A1)", ctx);
    expect(vsErr.status).toBe("ERROR");
    expect(vsErr.errorCode).toBe("#DIV/0!");
  });
});
