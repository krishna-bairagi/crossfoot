import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  renderAircraftEetcMarkdown,
  runAircraftEetcAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportAircraftEetcAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v15.9.0 — Enterprise Super-Engine #37 (Aircraft, Railcar & Equipment Leasing ABS / EETC) + 1,720 Canonical Functions", () => {
  const buildCleanEetcXlsx = () =>
    buildCleanXlsxBytes([
      {
        name: "EETC_2026_1_Summary",
        rows: [
          ["Meridian Aviation Trust 2026-1 EETC ($ in millions)", "FY2026"],
          ["Half-Life Base Value", 1000],
          ["Maintenance Status Adjustment", 50],
          ["Maintenance-Adjusted Appraised Fleet Value", 1050],
          ["Class A Senior EETC Notes", 525],
          ["Class B Mezzanine EETC Notes", 157.5],
          ["Class C Junior EETC Notes", 105],
          ["Total Securitized EETC Debt", 787.5],
          ["Class A Senior LTV (%)", 50.0],
          ["Class B Cumulative LTV (%)", 65.0],
          ["Total Aggregate LTV (%)", 75.0],
          ["Collateral Equity Cushion", 262.5],
          ["Equity Cushion (%)", 25.0],
          ["Monthly Base Lease Revenue", 8.4],
          ["Annualized Lease Revenue", 100.8],
          ["Portfolio Lease Rate Factor (%)", 0.80],
          ["Servicing & Operating Expenses", 10.8],
          ["Cash Flow Available for Debt Service (CFADS)", 90.0],
          ["Annual EETC Interest Expense", 40.0],
          ["Scheduled Principal Amortization", 20.0],
          ["Total Annual Debt Service", 60.0],
          ["EETC DSCR (x)", 1.50],
          ["Interest Coverage Ratio (x)", 2.25],
          ["18-Month Liquidity Facility Size", 60.0],
          ["Liquidity Facility Coverage (Months)", 18.0],
          ["Maintenance Reserve Account Balance", 45.0],
          ["Lessee Security Deposits", 15.0],
          ["Total Cash Collateral Reserves", 60.0],
          ["Estimated Maintenance Liability", 50.0],
          ["Maintenance Reserve Coverage (%)", 90.0],
          ["Weighted Average Lease Term (WALT)", 6.5],
          ["Weighted Average Fleet Age", 5.8],
          ["Fleet Physical Utilization (%)", 98.5],
        ],
      },
      {
        name: "Collateral_Fleet",
        rows: [
          ["Aircraft Type", "MSN", "Lessee", "Age (Yrs)", "Remaining Term (Yrs)", "Appraised Value ($M)", "Monthly Rent ($M)", "LRF (%)"],
          ["Airbus A321neo", "MSN-10412", "Delta Air Lines", 3.5, 8.0, 175, 1.40, 0.80],
          ["Airbus A321neo", "MSN-10488", "United Airlines", 4.0, 7.5, 175, 1.40, 0.80],
          ["Boeing 737 MAX 8", "MSN-62101", "Lufthansa Group", 5.2, 6.8, 175, 1.40, 0.80],
          ["Boeing 737 MAX 8", "MSN-62144", "Air France-KLM", 6.0, 6.2, 175, 1.40, 0.80],
          ["Airbus A350-900", "MSN-4120", "Singapore Airlines", 7.1, 5.5, 175, 1.40, 0.80],
          ["Boeing 787-9", "MSN-66810", "ANA Holdings", 9.0, 5.0, 175, 1.40, 0.80],
          ["Total Fleet", "", "", "", "", 1050, 8.40, ""],
        ],
      },
    ]);

  test("1. Clean Institutional Aircraft EETC 2026-1 model scores 100/100 (A+) PASS with 2-tab live-formula .xlsx export", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    const wb = await parseXlsxBytes(buildCleanEetcXlsx(), "meridian_eetc_2026_1.xlsx");
    const rep = runAircraftEetcAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.eetcScore).toBe(100);
    expect(rep.metrics.eetcGrade).toBe("A+");
    expect(rep.passCount).toBeGreaterThanOrEqual(24);
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.assets.length).toBe(6);
    expect(rep.metrics.classALtvPct).toBeCloseTo(50, 2);
    expect(rep.metrics.dscrX).toBeCloseTo(1.5, 2);
    expect(rep.metrics.liquidityCoverageMonths).toBeCloseTo(18.0, 1);

    // 2-tab live-formula .xlsx export verification
    const outBytes = exportAircraftEetcAuditXlsx(rep, { clientName: "Meridian Aviation Trust 2026-1" });
    const outWb = await parseXlsxBytes(outBytes, "eetc_out.xlsx");
    expect(outWb.sheets.map((s) => s.name)).toEqual(["_Crossfoot_EETC_Audit", "_Crossfoot_EETC_Fleet"]);
    const s1 = outWb.sheets[0]!;
    expect(s1.cells.get("B10")?.evaluatedValue).toBe(rep.checks.length);
    expect(s1.cells.get("B11")?.evaluatedValue).toBe(rep.passCount);
    expect(s1.cells.get("B14")?.evaluatedValue).toBe("PASS");
    const s2 = outWb.sheets[1]!;
    expect(s2.cells.get("F8")?.formula).toBe("=SUM(F2:F7)");
    expect(Number(s2.cells.get("F8")?.evaluatedValue)).toBeCloseTo(1_050_000_000, -4);

    const md = renderAircraftEetcMarkdown(rep, { clientName: "Meridian Aviation Trust 2026-1" });
    expect(md).toContain(`Crossfoot v${CROSSFOOT_VERSION}`);
    expect(md).toContain("Airbus A321neo");
  });

  test("2. Detects Senior LTV > 70% breach, DSCR < 1.10x rapid amortization, < 12m liquidity shortfall, duplicate MSN & Lessee > 35%", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "EETC_Stress",
          rows: [
            ["Distressed Aviation ABS ($ in millions)", "FY2026"],
            ["Half-Life Base Value", 500],
            ["Maintenance Status Adjustment", -40],
            ["Maintenance-Adjusted Appraised Fleet Value", 460],
            ["Class A Senior EETC Notes", 345],
            ["Total Securitized EETC Debt", 445],
            ["Class A Senior LTV (%)", 75.0],
            ["Total Aggregate LTV (%)", 96.74],
            ["Monthly Base Lease Revenue", 2.0],
            ["Portfolio Lease Rate Factor (%)", 0.435],
            ["Cash Flow Available for Debt Service (CFADS)", 20.0],
            ["Annual EETC Interest Expense", 18.0],
            ["Total Annual Debt Service", 22.0],
            ["EETC DSCR (x)", 0.91],
            ["18-Month Liquidity Facility Size", 12.0],
            ["Liquidity Facility Coverage (Months)", 8.0],
            ["Weighted Average Fleet Age", 16.5],
            ["Fleet Physical Utilization (%)", 82.0],
          ],
        },
        {
          name: "Collateral_Fleet",
          rows: [
            ["Aircraft Type", "MSN", "Lessee", "Appraised Value ($M)", "Monthly Rent ($M)"],
            ["Boeing 737-800", "MSN-9901", "Distressed Air", 260, 1.1],
            ["Boeing 737-800", "MSN-9901", "Regional Air", 200, 0.9],
          ],
        },
      ]),
      "eetc_stress.xlsx",
    );
    const rep = runAircraftEetcAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "EETC-SENIOR-LTV-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "EETC-TOTAL-LTV-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "EETC-DSCR-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "EETC-LIQ-FACILITY-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "EETC-FLEET-AGE-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "EETC-DUP-MSN")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "EETC-LESSEE-CONC-GATE")?.status).toBe("FAIL");
    expect(rep.metrics.eetcScore).toBeLessThanOrEqual(55);
  });

  test("3. Rejects unrelated corporate income statement & commercial real estate REIT as INCOMPLETE (zero false positives)", async () => {
    const corpWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Income_Statement",
          rows: [
            ["Acme Corp ($M)", "FY2026"],
            ["Revenue", 500],
            ["EBITDA", 120],
            ["Interest Expense", 15],
            ["Net Income", 65],
          ],
        },
      ]),
      "corp.xlsx",
    );
    expect(runAircraftEetcAudit({ xlsxModel: corpWb }).overallStatus).toBe("INCOMPLETE");

    const reitWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Office_REIT_Summary",
          rows: [
            ["Office REIT ($M)", "FY2026"],
            ["Property Value", 1200],
            ["Total Debt", 600],
            ["NOI", 85],
            ["DSCR (x)", 1.9],
          ],
        },
      ]),
      "reit.xlsx",
    );
    expect(runAircraftEetcAudit({ xlsxModel: reitWb }).overallStatus).toBe("INCOMPLETE");
  });

  test("4. CLI `crossfoot eetc` executes end-to-end with --out-xlsx, --out-memo, --json, and strict flag isolation", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v159-cli-"));
    try {
      const inPath = join(dir, "eetc.xlsx");
      const outXlsx = join(dir, "eetc_audit.xlsx");
      const outMemo = join(dir, "eetc_memo.md");
      writeFileSync(inPath, buildCleanEetcXlsx());
      const rc = await runCli([
        "eetc",
        inPath,
        "--max-senior-ltv-pct",
        "55",
        "--min-dscr",
        "1.25",
        "--min-liq-months",
        "18",
        "--client",
        "Meridian Aviation Trust 2026-1",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--json",
        "--fail-on-red",
      ]);
      expect(rc).toBe(0);
      expect(readFileSync(outMemo, "utf-8")).toContain("Meridian");
      const parsedOut = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "out.xlsx");
      expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_EETC_Audit", "_Crossfoot_EETC_Fleet"]);

      // Flag isolation: eetc-only flag rejected on unrelated command
      const badRc = await runCli(["tradefin", inPath, "--max-senior-ltv-pct", "55"]);
      expect(badRc).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("5. 1,720 Canonical Functions: All +10 v15.9.0 *_ADD handlers + ARRAYFORMULA broadcast + strict 3D/empty/non-integer guards", () => {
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

    expect(evaluateFormula("=TO_TEXT_ADD(1720)", ctx)).toEqual({ status: "OK", value: "1720" });
    expect(evaluateFormula('=TO_PERCENT_ADD("55%")', ctx)).toEqual({ status: "OK", value: 0.55 });
    expect(evaluateFormula('=TO_DOLLARS_ADD("$1,720.50")', ctx)).toEqual({ status: "OK", value: 1720.5 });
    expect(evaluateFormula('=TO_PURE_NUMBER_ADD("($2,450.25)")', ctx)).toEqual({ status: "OK", value: -2450.25 });
    expect(evaluateFormula('=TO_DATE_ADD("2026-09-15")', ctx)).toEqual({ status: "OK", value: 46280 });
    expect(evaluateFormula('=INDEX(SPLIT_ADD("A321neo|B737MAX|B787","|"),1,2)', ctx)).toEqual({ status: "OK", value: "B737MAX" });
    expect(evaluateFormula("=INDEX(FLATTEN_ADD(A1:A4),3,1)", ctx)).toEqual({ status: "OK", value: 950 });
    expect(evaluateFormula("=SUM(ARRAY_CONSTRAIN_ADD(A1:B4,2,2))", ctx)).toEqual({ status: "OK", value: 2055 });
    expect(evaluateFormula("=SUM(SORTN_ADD(A1:A4,2,0,1,TRUE))", ctx)).toEqual({ status: "OK", value: 1250 });
    expect(evaluateFormula("=REDUCE_ADD(100,B1:B4,LAMBDA(a,v,a+v))", ctx)).toEqual({ status: "OK", value: 110 });

    // ARRAYFORMULA broadcast on unary coercion *_ADD
    const arrTxt = evaluateFormula("=ARRAYFORMULA(TO_TEXT_ADD(B1:B2))", ctx);
    expect(arrTxt.status).toBe("OK");
    expect(arrTxt.matrix).toEqual([["2"], ["3"]]);

    // Strict guards: negative TO_DATE_ADD -> #NUM!, non-integer ARRAY_CONSTRAIN_ADD / SORTN_ADD -> #VALUE!, top-level 1/0 propagation, 3D ref -> #VALUE!
    expect(evaluateFormula("=TO_DATE_ADD(-5)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=ARRAY_CONSTRAIN_ADD(A1:B4,1.5,2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=SORTN_ADD(A1:A4,1.5)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    const flatErr = evaluateFormula("=FLATTEN_ADD(1/0)", ctx);
    expect(flatErr.status).toBe("ERROR");
    expect(flatErr.errorCode).toBe("#DIV/0!");
    const redErr = evaluateFormula("=REDUCE_ADD(0,1/0,LAMBDA(a,v,a+v))", ctx);
    expect(redErr.status).toBe("ERROR");
    expect(redErr.errorCode).toBe("#DIV/0!");
    expect(evaluateFormula("=TO_TEXT_ADD(Sheet1:Sheet2!A1)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
  });
});
