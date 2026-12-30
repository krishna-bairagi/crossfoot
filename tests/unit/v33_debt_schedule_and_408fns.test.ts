import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  buildDebtScheduleMemoMarkdown,
  runDebtScheduleAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  exportDebtScheduleAuditXlsx,
  parseXlsxBytes,
  prefixOoxmlFutureFunctions,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v3.3.0 — Institutional LBO / Debt Schedule, PIK & Cash Sweep Engine + 408 Institutional Excel Functions (+25 New — SMASHED 400+!)", () => {
  test("all 25 new institutional Excel functions evaluate accurately (OFFSET, INDIRECT, MMULT, MINVERSE, TRANSPOSE, MUNIT, TREND, GROWTH, LINEST, LOGEST, FREQUENCY, ODDFPRICE/YIELD, XMATCH, FILTER, UNIQUE, SORT, CELL, LENB..REPLACEB)", async () => {
    const xlsx = buildCleanXlsxBytes([
      {
        name: "Fn408",
        rows: [
          ["Fn", "Formula", "Dept", "Val", "X", "A", "B", "Bins"],
          ["OFFSET_SUM", { formula: "=SUM(OFFSET(D2,1,0,2,1))" }, "Eng", 100, 1, 4, 7, 150],
          ["INDIRECT_A1", { formula: '=INDIRECT("D3")' }, "Sales", 200, 2, 2, 6, 350],
          ["INDIRECT_R1C1", { formula: '=INDIRECT("R4C4",FALSE)' }, "Eng", 300, 3, null, null, null],
          ["MMULT_12", { formula: "=INDEX(MMULT(F2:G3,F2:G3),1,2)" }, "Ops", 400, 4, null, null, null],
          ["MINVERSE_11", { formula: "=INDEX(MINVERSE(F2:G3),1,1)" }],
          ["MINVERSE_IDENT", { formula: "=SUM(MMULT(F2:G3,MINVERSE(F2:G3)))" }],
          ["TRANSPOSE_21", { formula: "=INDEX(TRANSPOSE(F2:G3),2,1)" }],
          ["MUNIT_4", { formula: "=SUM(MUNIT(4))" }],
          ["TREND_5", { formula: "=TREND(D2:D5,E2:E5,5)" }],
          ["GROWTH_5", { formula: "=GROWTH(D2:D5,E2:E5,5)" }],
          ["LINEST_SLOPE", { formula: "=INDEX(LINEST(D2:D5,E2:E5,TRUE,TRUE),1,1)" }],
          ["LINEST_R2", { formula: "=INDEX(LINEST(D2:D5,E2:E5,TRUE,TRUE),3,1)" }],
          ["LOGEST_M", { formula: "=INDEX(LOGEST(D2:D5,E2:E5),1,1)" }],
          ["FREQ_2", { formula: "=INDEX(FREQUENCY(D2:D5,H2:H3),2,1)" }],
          ["ODDFPRICE", { formula: "=ODDFPRICE(DATE(2008,11,11),DATE(2021,3,1),DATE(2008,10,15),DATE(2009,3,1),0.0785,0.0625,100,2,1)" }],
          ["ODDFYIELD", { formula: "=ODDFYIELD(DATE(2008,11,11),DATE(2021,3,1),DATE(2008,10,15),DATE(2009,3,1),0.0785,113.597717474079,100,2,1)" }],
          ["XMATCH_REV", { formula: '=XMATCH("Eng",C2:C5,0,-1)' }],
          ["XMATCH_APPROX", { formula: "=XMATCH(250,D2:D5,-1)" }],
          ["FILTER_SUM", { formula: '=SUM(FILTER(D2:D5,C2:C5="Eng"))' }],
          ["FILTER_EMPTY", { formula: '=FILTER(D2:D5,C2:C5="None","No Match")' }],
          ["UNIQUE_CNT", { formula: "=COUNTA(UNIQUE(C2:C5))" }],
          ["SORT_DESC", { formula: "=INDEX(SORT(D2:D5,1,-1),1,1)" }],
          ["CELL_ADDR", { formula: '=CELL("address",D2)' }],
          ["LENB_UTF8", { formula: '=LENB("€100")' }],
          ["LEFTB_MIDB", { formula: '=LEFTB("EBITDA",4)&"-"&MIDB("EBITDA",5,2)' }],
          ["FINDB_SEARCHB", { formula: '=FINDB("IT","EBITDA")+SEARCHB("da","EBITDA")' }],
          ["REPLACEB", { formula: '=REPLACEB("FY2024",5,2,"25")' }],
          ["ROWS_MMULT", { formula: "=ROWS(MMULT(F2:G3,F2:G3))+COLUMNS(TRANSPOSE(C2:D5))" }],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(xlsx, "fn408.xlsx");
    const sh = wb.sheets[0]!;
    const v = (r: number) => sh.cells.get(`B${r}`)!.evaluatedValue;

    expect(v(2)).toBe(500); // 200 + 300
    expect(v(3)).toBe(200);
    expect(v(4)).toBe(300);
    expect(v(5)).toBe(70);
    expect(Number(v(6))).toBeCloseTo(0.6, 10);
    expect(Number(v(7))).toBeCloseTo(2, 10); // Trace of I_2 === 2
    expect(v(8)).toBe(7);
    expect(v(9)).toBe(4);
    expect(Number(v(10))).toBeCloseTo(500, 10);
    expect(Number(v(11))).toBeGreaterThan(500);
    expect(Number(v(12))).toBeCloseTo(100, 10);
    expect(Number(v(13))).toBeCloseTo(1, 10); // Perfect linear fit R^2 = 1
    expect(Number(v(14))).toBeGreaterThan(1.4);
    expect(v(15)).toBe(2); // 200, 300 in (150, 350]
    expect(Number(v(16))).toBeCloseTo(113.597717474079, 5);
    expect(Number(v(17))).toBeCloseTo(0.0625, 6);
    expect(v(18)).toBe(3); // Reverse XMATCH finds last "Eng" at index 3
    expect(v(19)).toBe(2); // Next smaller <= 250 is 200 at index 2
    expect(v(20)).toBe(400); // FILTER Eng -> 100 + 300 = 400
    expect(v(21)).toBe("No Match");
    expect(v(22)).toBe(3); // Eng, Sales, Ops
    expect(v(23)).toBe(400); // Max value first on desc sort
    expect(v(24)).toBe("$D$2");
    expect(v(25)).toBe(6); // "€" (3 UTF-8 bytes) + "100" (3 bytes) = 6
    expect(v(26)).toBe("EBIT-DA");
    expect(v(27)).toBe(8); // 3 + 5 = 8
    expect(v(28)).toBe("FY2025");
    expect(v(29)).toBe(6); // ROWS(2x2)=2 + COLUMNS(2x4)=4

    // OOXML _xlfn. / _xlfn._xlws. prefix verification
    expect(prefixOoxmlFutureFunctions("MUNIT(3)+XMATCH(1,A1:A3)+FILTER(A1:A3,B1:B3)+UNIQUE(A1:A3)+SORT(A1:A3)")).toBe(
      "_xlfn.MUNIT(3)+_xlfn.XMATCH(1,A1:A3)+_xlfn._xlws.FILTER(A1:A3,B1:B3)+_xlfn._xlws.UNIQUE(A1:A3)+_xlfn._xlws.SORT(A1:A3)",
    );
  });

  test("runDebtScheduleAudit ties clean multi-tranche LBO debt schedule (Revolver + Term Loan B + Mezzanine PIK) & catches uncapitalized PIK, negative debt, revolver breach & phantom cash sweep + Pillar 11 + CLI", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^(?:[3-9]|[1-9]\d+)\./);

    // 1. Clean 2-Year Multi-Tranche LBO Debt Schedule (Revolver + Term Loan B + Mezzanine PIK Notes)
    const cleanBytes = buildCleanXlsxBytes([
      {
        name: "LBO_Debt_Schedule",
        rows: [
          ["LBO Debt Schedule ($ in millions)", "FY 2025", "FY 2026"],
          ["Cash Available for Optional Sweep", 30, 35],
          ["Revolving Credit Facility", null, null],
          ["Facility Commitment", 50, 50],
          ["Beginning Balance", 10, { formula: "=B8" }],
          ["Revolver Draws", 5, 0],
          ["Optional Prepayment", -5, -10],
          ["Ending Balance", { formula: "=B5+B6+B7" }, { formula: "=C5+C6+C7" }],
          ["Cash Interest Rate", { value: 0.06, styleIdx: 2 }, { value: 0.06, styleIdx: 2 }],
          ["Cash Interest Expense", { formula: "=(B5+B8)/2*B9" }, { formula: "=(C5+C8)/2*C9" }],
          ["Term Loan B", null, null],
          ["Beginning Balance", 200, { formula: "=B15" }],
          ["Mandatory Amortization", -2, -2],
          ["Optional Cash Sweep", -20, -25],
          ["Ending Balance", { formula: "=B12+B13+B14" }, { formula: "=C12+C13+C14" }],
          ["Cash Interest Rate", { value: 0.08, styleIdx: 2 }, { value: 0.08, styleIdx: 2 }],
          ["Cash Interest Expense", { formula: "=(B12+B15)/2*B16" }, { formula: "=(C12+C15)/2*C16" }],
          ["Mezzanine PIK Notes", null, null],
          ["Beginning Balance", 50, { formula: "=B21" }],
          ["PIK Interest Rate", { value: 0.10, styleIdx: 2 }, { value: 0.10, styleIdx: 2 }],
          ["Ending Balance", { formula: "=B19+B22" }, { formula: "=C19+C22" }],
          ["PIK Interest", { formula: "=B19*B20" }, { formula: "=C19*C20" }],
          ["Total Debt", { formula: "=B8+B15+B21" }, { formula: "=C8+C15+C21" }],
          ["Total Interest Expense", { formula: "=B10+B17+B22" }, { formula: "=C10+C17+C22" }],
        ],
      },
    ]);

    const cleanWb = await parseXlsxBytes(cleanBytes, "clean_lbo_debt.xlsx");
    const cleanRep = runDebtScheduleAudit({ xlsxModel: cleanWb });
    expect(cleanRep.overallStatus).toBe("PASS");
    expect(cleanRep.failCount).toBe(0);
    expect(cleanRep.metrics.trancheCount).toBe(3);
    expect(cleanRep.passCount).toBeGreaterThanOrEqual(15);

    // Pillar 11 activates inside 11-pillar Unified IC Deal-Room Suite (weights === 100%)!
    const drRep = runExecutiveDiligenceSuite({ xlsxModel: cleanWb });
    expect(drRep.pillars.length).toBeGreaterThanOrEqual(11);
    expect(drRep.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const debtPillar = drRep.pillars.find((p) => p.id === "DEBT_SCHEDULE")!;
    expect(debtPillar.status).toBe("PASS");
    expect(debtPillar.score).toBe(100);

    // Export .xlsx with live =COUNTIF & Markdown memo
    const expBytes = exportDebtScheduleAuditXlsx(cleanRep, { clientName: "Summit Buyout Co" });
    const expWb = await parseXlsxBytes(expBytes, "debt_out.xlsx");
    expect(expWb.sheets.find((s) => s.name === "_Crossfoot_Debt_Audit")!.cells.get("F2")?.evaluatedValue).toBe(0);
    expect(buildDebtScheduleMemoMarkdown(cleanRep)).toContain("Debt Tranche Roll-Forward Summary");

    // 2. Adversarial LBO Debt Schedule:
    //    - Revolver Ending ($65M) > Facility Commitment ($50M) -> REVOLVER_COMMITMENT_CAP FAIL!
    //    - Term Loan B over-swept to -$10M Ending Balance -> DEBT_NON_NEGATIVE FAIL!
    //    - Mezzanine PIK Interest ($5M) omitted from Ending Debt -> UNCAPITALIZED PIK FAIL!
    //    - Total Optional Sweep ($50M) > Cash Available ($20M) -> CASH_SWEEP_CAP FAIL!
    //    - Carryforward break FY25 Ending ($65M) != FY26 Beginning ($40M) -> DEBT_PERIOD_CONTINUITY FAIL!
    const badBytes = buildCleanXlsxBytes([
      {
        name: "Debt_Schedule",
        rows: [
          ["Debt Schedule", "FY 2025", "FY 2026"],
          ["Cash Available for Sweep", 20, 20],
          ["Revolving Credit Facility", null, null],
          ["Facility Commitment", 50, 50],
          ["Beginning Balance", 45, 40], // Carryforward break from FY25 Ending 65!
          ["Revolver Draws", 20, 0],
          ["Ending Balance", 65, 40], // Exceeds $50M commitment!
          ["Term Loan B", null, null],
          ["Beginning Balance", 40, 0],
          ["Optional Cash Sweep", -50, 0], // Sweeps $50M > $20M cash available AND drives debt to -$10M!
          ["Ending Balance", -10, 0], // Negative debt!
          ["Mezzanine PIK Notes", null, null],
          ["Beginning Balance", 50, 50],
          ["PIK Interest Rate", { value: 0.10, styleIdx: 2 }, { value: 0.10, styleIdx: 2 }],
          ["PIK Interest", 5, 5],
          ["Ending Balance", 50, 50], // Forgot to capitalize $5M PIK!
        ],
      },
    ]);
    const badWb = await parseXlsxBytes(badBytes, "bad_lbo_debt.xlsx");
    const badRep = runDebtScheduleAudit({ xlsxModel: badWb });
    expect(badRep.overallStatus).toBe("FAIL");
    expect(badRep.checks.some((c) => c.kind === "REVOLVER_COMMITMENT_CAP" && c.status === "FAIL")).toBe(true);
    expect(badRep.checks.some((c) => c.kind === "DEBT_NON_NEGATIVE" && c.status === "FAIL")).toBe(true);
    expect(badRep.checks.some((c) => c.kind === "CASH_SWEEP_CAP" && c.status === "FAIL")).toBe(true);
    expect(badRep.checks.some((c) => c.kind === "DEBT_PERIOD_CONTINUITY" && c.status === "FAIL")).toBe(true);
    expect(
      badRep.checks.some((c) => c.kind === "DEBT_ROLLFORWARD_WATERFALL" && c.status === "FAIL" && c.detail.includes("UNCAPITALIZED PIK")),
    ).toBe(true);

    // CLI `crossfoot debt` exits 2 under --fail-on-red!
    const dir = mkdtempSync(join(tmpdir(), "cf-v33-cli-"));
    try {
      const p = join(dir, "bad_debt.xlsx");
      const outX = join(dir, "debt.xlsx");
      writeFileSync(p, badBytes);
      const code = await runCli(["debt", p, "--out-xlsx", outX, "--fail-on-red", "--json"]);
      expect(code).toBe(2);
      expect(readFileSync(outX).byteLength).toBeGreaterThan(500);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("Web Studio v3.3.0 DOM & Strict CSP Invariants (#debt-panel, 11-pillar Deal-Room, ZERO inline style=, ZERO innerHTML)", () => {
    const html = readFileSync(join(import.meta.dir, "../../apps/web/public/index.html"), "utf-8");
    const mainTs = readFileSync(join(import.meta.dir, "../../apps/web/src/main.ts"), "utf-8");
    expect(html).toContain(`Crossfoot v${CROSSFOOT_VERSION}`);
    expect(html).toContain('id="open-debt-btn"');
    expect(html).toContain('id="debt-panel"');
    expect(html).toContain('id="debt-tranches-grid"');
    expect(html).toContain('id="debt-checks-tbody"');
    expect(html).toContain("Pillars");
    expect(html).not.toMatch(/\sstyle\s*=/i);
    expect(mainTs).toContain("recomputeAndRenderDebtPanel");
    expect(mainTs).not.toMatch(/\.innerHTML\s*=/);
  });
});
