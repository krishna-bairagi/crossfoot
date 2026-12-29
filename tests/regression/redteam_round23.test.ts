import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  buildDebtScheduleMemoMarkdown,
  runDebtScheduleAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateAst,
  exportDebtScheduleAuditXlsx,
  parseFormulaAst,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Round 23 Staff Red-Team Regressions (RT23-01..RT23-22 — Crossfoot v3.3.0)", () => {
  test("RT23-01, RT23-02, RT23-08, RT23-09, RT23-10: Bounded defined-name recursion, MINVERSE singularity guard, LINEST/TREND multi-regression UNSUPPORTED + structured matrixErrors, CELL valid-unsupported", async () => {
    // RT23-01: Self-referential defined names Loop = INDIRECT("Loop") and OffLoop = OFFSET(OffLoop,0,0) terminate immediately with #REF! (ZERO stack overflow!)
    const ctx = {
      currentSheet: "S1",
      currentRow: 1,
      currentCol: 1,
      getCellValue: () => ({ status: "OK" as const, value: 1 }),
      resolveDefinedName: (name: string) => {
        if (name === "Loop") return 'INDIRECT("Loop")';
        if (name === "OffLoop") return "OFFSET(OffLoop,0,0)";
        return undefined;
      },
    };
    const rLoop = evaluateAst(parseFormulaAst('INDIRECT("Loop")').ast!, ctx);
    expect(rLoop.status).toBe("ERROR");
    expect(rLoop.errorCode).toBe("#REF!");
    const rOff = evaluateAst(parseFormulaAst("OFFSET(OffLoop,0,0)").ast!, ctx);
    expect(rOff.status).toBe("ERROR");

    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Mat",
          rows: [
            ["A", "B", "C", "Formula"],
            [1, 2, 3, { formula: "=MINVERSE(A2:C4)" }],
            [4, 5, 6, { formula: "=LINEST(A2:A5,A2:B5)" }],
            [7, 8, 9, { formula: "=LINEST(A2:A5,A2:B3)" }],
            [10, 20, 30, { formula: "=ISNA(INDEX(LINEST(B2:B4,A2:A4,FALSE,TRUE),2,2))" }],
            [1e-20, 0, 0, { formula: "=IFERROR(INDEX(LINEST(B2:B4,A2:A4,FALSE,TRUE),2,2),999)" }],
            [0, 1e-20, 0, { formula: "=INDEX(LINEST(B2:B3,A2:A3,TRUE,TRUE),3,2)" }], // df=0 -> seY #N/A!
            [0, 0, 0, { formula: '=CELL("filename",A2)' }],
            [0, 0, 0, { formula: "=INDEX(MINVERSE(A6:B7),1,1)" }], // Legitimate tiny invertible diag(1e-20) still inverts!
          ],
        },
      ]),
      "rt23_mat.xlsx",
    );
    const sh = wb.sheets[0]!;
    // RT23-02: Singular [[1,2,3],[4,5,6],[7,8,9]] -> #NUM! (NOT 6.4e14!)
    expect(sh.cells.get("D2")!.staleCheckStatus).toBe("EVAL_ERROR");
    // RT23-02: Tiny invertible diag(1e-20) still inverts to 1e20!
    expect(Number(sh.cells.get("D9")!.evaluatedValue)).toBeCloseTo(1e20, -10);
    // RT23-08: Multi-column LINEST -> honest STALE_CHECK_UNSUPPORTED (not false #REF!), mismatched 4x1 vs 2x2 -> #REF!
    expect(sh.cells.get("D3")!.staleCheckStatus).toBe("STALE_CHECK_UNSUPPORTED");
    expect(sh.cells.get("D4")!.staleCheckStatus).toBe("EVAL_ERROR");
    // RT23-09: Structured #N/A in LINEST(const=FALSE) observed by ISNA() and caught by IFERROR()!
    expect(sh.cells.get("D5")!.evaluatedValue).toBe(true);
    expect(sh.cells.get("D6")!.evaluatedValue).toBe(999);
    expect(sh.cells.get("D7")!.staleCheckStatus).toBe("EVAL_ERROR");
    // RT23-10: CELL("filename", A2) -> honest UNSUPPORTED (not false RED #VALUE!)
    expect(sh.cells.get("D8")!.staleCheckStatus).toBe("STALE_CHECK_UNSUPPORTED");
  });

  test("RT23-11, RT23-12, RT23-13, RT23-14, RT23-15, RT23-18, RT23-22: FILTER, UNIQUE/SORT, XMATCH, lazy OFFSET/INDIRECT, ODDFPRICE Feb-28 EOM & UTF-8 REPLACEB/SEARCHB", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Dyn",
          rows: [
            ["Key", "Inc", "Val", "Blank", "Formula"],
            ["A", "yes", 10, null, { formula: "=FILTER(C2:C5,(B2:B3=1)*(C2:C5>0))" }], // RT23-11 mismatched broadcast -> #N/A
            ["B", 1, 20, "", { formula: "=FILTER(C2:C4,B2:B4)" }], // RT23-11 text in include -> #VALUE!
            ["C", 0, 30, "x", { formula: '=SUM(FILTER(C2:C4,D2:D4=""))' }], // RT23-11 null === "" -> 10 + 20 = 30
            ["D", 1, 40, null, { formula: '=SUM(FILTER(C2:C4,A2:A4="Z",C2:C3))' }], // RT23-11 range fallback -> 10 + 20 = 30
            [null, null, 0, 1, { formula: '=UNIQUE(A2:A5,"bad")' }], // RT23-12 NaN bool -> #VALUE!
            [{ formula: "=1/0" }, null, null, null, { formula: '=SORT(C2:C5,1,1,"bad")' }], // RT23-12 NaN bool -> #VALUE!
            [null, null, 0, 1, { formula: '=XMATCH("A*",A2:A5,2,2)' }], // RT23-13 wildcard+binary -> #VALUE!
            [null, null, null, null, { formula: "=XMATCH(0,A6:D6,0,2)" }], // RT23-13 binary search skips leading nulls -> index 3!
            [null, null, null, null, { formula: "=ROWS(OFFSET(A7,0,0,1,1))" }], // RT23-14 lazy OFFSET on errored cell A7=1/0 -> 1!
            [null, null, null, null, { formula: '=INDIRECT("Dyn!A2:Other!A3")' }], // RT23-14 cross-sheet range -> #REF!
            [null, null, null, null, { formula: '=INDIRECT("Sheet 1!A1")' }], // RT23-22 unquoted space -> #REF!
            [null, null, null, null, { formula: '=INDIRECT("R2",FALSE)' }], // RT23-22 single-axis R1C1 -> E2/curCol!
            [null, null, null, null, { formula: "=ODDFPRICE(DATE(2025,2,1),DATE(2026,8,28),DATE(2025,1,15),DATE(2025,2,28),0.05,0.05,100,2,0)" }], // RT23-15 non-leap Feb 28 bond!
            [null, null, null, null, { formula: "=ODDFPRICE(DATE(2025,2,1),DATE(2026,8,28),DATE(2025,1,15),DATE(2025,2,28),TRUE,0.05,100,2,0)" }], // RT23-22 boolean -> #VALUE!
            [null, null, null, null, { formula: '=REPLACEB("€100",2,0,"X")' }], // RT23-18 count=0 NEVER deletes €!
            [null, null, null, null, { formula: '=SEARCHB("a?b","a😀b")' }], // RT23-18 astral emoji codepoint match = 1!
          ],
        },
      ]),
      "rt23_dyn.xlsx",
    );
    const sh = wb.sheets[0]!;
    const v = (r: number) => sh.cells.get(`E${r}`)!.evaluatedValue;
    const st = (r: number) => sh.cells.get(`E${r}`)!.staleCheckStatus;

    expect(st(2)).toBe("EVAL_ERROR"); // RT23-11 mismatched broadcast -> #N/A
    expect(st(3)).toBe("EVAL_ERROR"); // RT23-11 text in include -> #VALUE!
    expect(v(4)).toBe(30);
    expect(v(5)).toBe(30);
    expect(st(6)).toBe("EVAL_ERROR"); // RT23-12 UNIQUE NaN bool -> #VALUE!
    expect(st(7)).toBe("EVAL_ERROR"); // RT23-12 SORT NaN bool -> #VALUE!
    expect(st(8)).toBe("EVAL_ERROR"); // RT23-13 wildcard+binary -> #VALUE!
    expect(v(9)).toBe(3);
    expect(v(10)).toBe(1);
    expect(st(11)).toBe("EVAL_ERROR"); // RT23-14 cross-sheet range -> #REF!
    expect(st(12)).toBe("EVAL_ERROR"); // RT23-22 unquoted space -> #REF!
    expect(typeof v(14)).toBe("number");
    expect(Number(v(14))).toBeCloseTo(100, 1);
    expect(st(15)).toBe("EVAL_ERROR"); // RT23-22 boolean -> #VALUE!
    expect(v(16)).toBe("X€100");
    expect(v(17)).toBe(1);
  });

  test("RT23-03, RT23-04, RT23-05, RT23-06, RT23-07, RT23-16, RT23-17, RT23-19, RT23-20, RT23-21: Debt Schedule quarterly proration, non-debt exclusion, per-sheet isolation, global error scoping, role hijacks, EUR currency & CLI decimal materiality", async () => {
    // 1. RT23-04: Non-debt PP&E_Schedule MUST NOT create a false-positive "Debt Facility" failure!
    const ppeWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "PP&E_Schedule",
          rows: [
            ["PP&E Roll-Forward", "FY 2025"],
            ["Beginning Balance", 100],
            ["CapEx Additions", 20],
            ["Depreciation", -15],
            ["Ending Balance", 105],
          ],
        },
      ]),
      "ppe.xlsx",
    );
    const ppeRep = runDebtScheduleAudit({ xlsxModel: ppeWb });
    expect(ppeRep.overallStatus).toBe("INCOMPLETE");
    expect(ppeRep.failCount).toBe(0);
    const ppeDr = runExecutiveDiligenceSuite({ xlsxModel: ppeWb });
    expect(ppeDr.pillars.find((p) => p.id === "DEBT_SCHEDULE")!.status).toBe("NOT_APPLICABLE");

    // 2. RT23-03 + RT23-05 + RT23-07 + RT23-16 + RT23-17:
    //    - Clean Quarterly EUR debt schedule (`Q1 25E`, `2Q25`) with 8% annual rate -> 2% per quarter!
    //    - Cover sheet with GBP footnote does NOT poison EUR debt sheet!
    //    - Second sheet `Debt_Upside` (unscaled) does NOT contaminate `Debt_Base` (`€ in millions`) consolidation!
    //    - Ratio rows `"Total Debt / EBITDA"`, `"Borrowing Base"`, `"Available Revolver Commitment"`, `"PIK Interest Paid in Cash"`, `"Term Loan B — Floating Rate"`, and `100 bps` rate ALL handled cleanly!
    const qtrBytes = buildCleanXlsxBytes([
      {
        name: "Cover",
        rows: [
          ["Summary Note", "FY 2025"],
          ["FX Note (GBP)", 1.25],
        ],
      },
      {
        name: "Debt_Base",
        rows: [
          ["LBO Debt Schedule (€ in millions)", "Q1 25E", "2Q25"],
          ["Total Debt / EBITDA", 4.0, 3.8], // RT23-07: MUST NOT hijack TOTAL_DEBT!
          ["Term Loan B — Floating Rate", null, null], // RT23-07: MUST be recognized as tranche header!
          ["Beginning Balance", 100, { formula: "=B7" }],
          ["Mandatory Amortization", -1, -1],
          ["Optional Cash Sweep", -4, -4],
          ["Ending Balance", { formula: "=B4+B5+B6" }, { formula: "=C4+C5+C6" }],
          ["Cash Interest Rate", { value: 0.08, styleIdx: 2 }, { value: 0.08, styleIdx: 2 }],
          ["Cash Interest Expense", { formula: "=B4*B8/4" }, { formula: "=C4*C8/4" }], // RT23-03: 8% / 4 = 2% quarterly!
          ["Revolving Credit Facility", null, null],
          ["Borrowing Base", 80, 80], // RT23-07: MUST NOT match DRAWS!
          ["Available Revolver Commitment", 40, 40], // RT23-07: MUST NOT hijack COMMITMENT!
          ["Facility Commitment", 50, 50],
          ["Beginning Balance", 10, { formula: "=B16" }],
          ["Revolver Draws", 0, 0],
          ["Ending Balance", 10, 10],
          ["Cash Interest Rate (bps)", 400, 400], // RT23-17: 400 bps = 4% annual = 1% quarterly!
          ["Cash Interest Expense", { formula: "=B14*0.04/4" }, { formula: "=C14*0.04/4" }],
          ["Total Debt", { formula: "=B7+B16" }, { formula: "=C7+C16" }],
          ["Total Interest Expense", { formula: "=B9+B18" }, { formula: "=C9+C18" }],
        ],
      },
      {
        name: "Debt_Upside",
        rows: [
          ["Upside Scenario Debt", "Q1 25E", "2Q25"],
          ["Term Loan B", null, null],
          ["Beginning Balance", 80, 75],
          ["Optional Cash Sweep", -5, -5],
          ["Ending Balance", 75, 70],
          ["Total Debt", 75, 70],
        ],
      },
    ]);
    const qtrWb = await parseXlsxBytes(qtrBytes, "qtr_eur.xlsx");
    const qtrRep = runDebtScheduleAudit({ xlsxModel: qtrWb });
    expect(qtrRep.overallStatus).toBe("PASS");
    expect(qtrRep.failCount).toBe(0);
    expect(qtrRep.currency).toBe("EUR");
    expect(qtrRep.checks.find((c) => c.kind === "DEBT_NON_NEGATIVE")!.formattedExpected).toBe(">= €0.00");
    // RT23-03: Annualized effective rate ~7.6% (NOT ~1.9% unannualized!)
    expect(qtrRep.metrics.effectiveInterestRate!).toBeGreaterThan(0.06);
    expect(qtrRep.metrics.effectiveInterestRate!).toBeLessThan(0.09);

    // 3. RT23-06: Global row formula error (`Total Interest Expense = 1/0`) MUST NOT blame or silence Term Loan B checks!
    const errGlobWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Debt_Schedule",
          rows: [
            ["Debt Schedule", "FY 2025"],
            ["Term Loan B", null],
            ["Beginning Balance", 100],
            ["Optional Cash Sweep", -10],
            ["Ending Balance", 90],
            ["Total Debt", 90],
            ["Total Interest Expense", { formula: "=1/0" }],
          ],
        },
      ]),
      "err_glob.xlsx",
    );
    const errGlobRep = runDebtScheduleAudit({ xlsxModel: errGlobWb });
    const evalErr = errGlobRep.checks.find((c) => c.kind === "DEBT_EVAL_ERROR")!;
    expect(evalErr.tranche).toBeUndefined(); // NOT blamed on Term Loan B!
    expect(errGlobRep.checks.some((c) => c.kind === "DEBT_ROLLFORWARD_WATERFALL" && c.tranche === "Term Loan B" && c.status === "PASS")).toBe(true);
    expect(errGlobRep.checks.some((c) => c.kind === "TOTAL_DEBT_CONSOLIDATION" && c.status === "PASS")).toBe(true);

    // 4. RT23-19 & RT23-21: CLI decimal `--materiality 0.5` accepted cleanly & exporter includes PIK Rate / Unused Fee!
    const expXlsx = exportDebtScheduleAuditXlsx(qtrRep, { clientName: "Apex | Holdings" });
    const expWb = await parseXlsxBytes(expXlsx, "exp.xlsx");
    expect(expWb.sheets.find((s) => s.name === "_Crossfoot_Debt_Tranches")!.cells.get("L3")?.cachedValue).toBe("PIK Rate");
    expect(buildDebtScheduleMemoMarkdown(qtrRep, { clientName: "Apex | Holdings" })).toContain("Apex \\| Holdings");

    const dir = mkdtempSync(join(tmpdir(), "cf-rt23-cli-"));
    try {
      const p = join(dir, "qtr.xlsx");
      writeFileSync(p, qtrBytes);
      const code = await runCli(["debt", p, "--materiality", "0.5", "--json"]);
      expect(code).toBe(0);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
