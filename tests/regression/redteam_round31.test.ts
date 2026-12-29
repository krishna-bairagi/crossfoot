import { describe, expect, test } from "bun:test";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { runCeclAudit, runExecutiveDiligenceSuite } from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportCeclAuditXlsx,
  parseCsvWorkbook,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot Round 31 Red-Team Regression Suite (RT31-01 .. RT31-18)", () => {
  test("RT31-01..RT31-07, RT31-13..RT31-16: CECL PercentFmt, Whole-%/Bps Scaling, Deal-Room Non-Suppression, Strategy Isolation, Regex & Contra Provision", async () => {
    // RT31-01: CSV % cells with 150%/200% MUST FAIL rate domain (NEVER silently become 1.5%/2.0% and PASS!)
    const csvBadPct = [
      "Line Item,FY2025",
      "Current AR,1000",
      "1-30 Days Past Due,1000",
      "Gross Accounts Receivable,2000",
      "Current Loss Rate,150%",
      "1-30 Days Loss Rate,200%",
      "Required Allowance,35",
    ].join("\n");
    const badPctRep = runCeclAudit({ xlsxModel: await parseCsvWorkbook(csvBadPct, "bad_pct.csv") });
    expect(badPctRep.overallStatus).toBe("FAIL");
    expect(badPctRep.checks.some((c) => c.title.includes("Invalid CECL Loss Rate Domain"))).toBe(true);

    // RT31-02: Unformatted whole-% sibling mode (`0.5, 1, 3, 10, 40`) & `(bps)` scaling (`/10_000`)!
    const wholePctBytes = buildCleanXlsxBytes([
      {
        name: "CECL_WholePct",
        rows: [
          ["Line Item", "FY2025"],
          ["Current AR", 100_000],
          ["1-30 Days", 50_000],
          ["31-60 Days", 20_000],
          ["61-90 Days", 10_000],
          ["90+ Days", 5_000],
          ["Gross AR", 185_000],
          ["Current Loss Rate (%)", 0.5],
          ["1-30 Days Loss Rate (%)", 1],
          ["31-60 Days Loss Rate (%)", 3],
          ["61-90 Days Loss Rate (%)", 10],
          ["90+ Days Loss Rate (%)", 40],
          ["Required Allowance", 4_600], // 500+500+600+1000+2000 = 4,600!
        ],
      },
    ]);
    expect(runCeclAudit({ xlsxModel: await parseXlsxBytes(wholePctBytes, "wp.xlsx") }).overallStatus).toBe("PASS");

    const bpsBytes = buildCleanXlsxBytes([
      {
        name: "CECL_Bps",
        rows: [
          ["Line Item", "FY2025"],
          ["Current AR", 100_000],
          ["1-30 Days", 100_000],
          ["Gross AR", 200_000],
          ["Current Loss Rate (bps)", 25], // 0.25% -> $250
          ["1-30 Days Loss Rate (bps)", 150], // 1.50% -> $1,500
          ["Required Allowance", 1_750],
        ],
      },
    ]);
    expect(runCeclAudit({ xlsxModel: await parseXlsxBytes(bpsBytes, "bps.xlsx") }).overallStatus).toBe("PASS");

    // RT31-03: Deal-Room MUST preserve independent Net AR break & cross-sheet GROSS_AR conflict alongside rollforward break!
    const indepNetArBytes = buildCleanXlsxBytes([
      {
        name: "CECL_Indep",
        rows: [
          ["Line Item", "FY2025"],
          ["Gross Accounts Receivable", 1_000],
          ["Beginning Allowance", 100],
          ["Credit Loss Provision", 30],
          ["Write-Offs", -20],
          ["Ending Allowance", 120], // Rollforward break (exp 110)
          ["Net Accounts Receivable", 950], // Independent Net AR break (1000-120=880, 1000-110=890, 950 matches neither!)
        ],
      },
    ]);
    const drIndep = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(indepNetArBytes, "indep.xlsx") });
    const ceclFlags = drIndep.redFlags.filter((f) => f.pillar === "CECL_ASC326");
    expect(ceclFlags.length).toBe(2);

    // RT31-04 & RT31-05: Combined vertical banner ("AR Aging and Expected Loss Rate Matrix") & separate strategy conflicts!
    const vertBannerBytes = buildCleanXlsxBytes([
      {
        name: "CECL_Vert",
        rows: [
          ["AR Aging Schedule and Expected Loss Rate Matrix", "", "", "", ""],
          ["Period", "Current AR", "1-30 Days", "31-60 Days", "Gross AR"],
          ["FY2024", 800, 150, 50, 1_000],
          ["FY2025", 900, 200, 100, 1_200],
        ],
      },
    ]);
    expect(runCeclAudit({ xlsxModel: await parseXlsxBytes(vertBannerBytes, "vb.xlsx") }).overallStatus).toBe("PASS");

    // RT31-06: ROLLFORWARD sheet name does NOT hijack Beginning AR / Ending AR / Interest Expense / FX Gain/(Loss)!
    const rfLeakBytes = buildCleanXlsxBytes([
      {
        name: "Allowance Rollforward",
        rows: [
          ["Line Item", "FY2025"],
          ["Beginning Allowance", 100],
          ["Credit Loss Provision", 30],
          ["Write-Offs", -20],
          ["Ending Allowance", 110],
          ["", ""],
          ["Beginning AR", 1_000],
          ["Ending AR", 1_200],
          ["Interest Expense", 50],
          ["FX Gain/(Loss)", -10],
        ],
      },
    ]);
    expect(runCeclAudit({ xlsxModel: await parseXlsxBytes(rfLeakBytes, "rfleak.xlsx") }).overallStatus).toBe("PASS");

    // RT31-07: Aging Mix (% of Total) excluded, "Write-Offs 90+ Days" -> WRITE_OFFS, 6-bucket 91-120 + 120+ Days, "Non-Cash Provision" & "Cash Recoveries"!
    const regex6Bytes = buildCleanXlsxBytes([
      {
        name: "CECL_Full",
        rows: [
          ["Line Item", "FY2025"],
          ["Current AR", 500],
          ["1-30 Days", 200],
          ["31-60 Days", 100],
          ["61-90 Days", 100],
          ["91-120 Days", 60],
          ["120+ Days", 40],
          ["Gross AR", 1_000],
          ["Current (% of Total)", { value: 0.5, styleIdx: 2 }],
          ["Beginning Allowance", 100],
          ["Non-Cash Credit Loss Provision", 30],
          ["Write-Offs 90+ Days", -20],
          ["Cash Recoveries", 5],
          ["Ending Allowance", 115],
        ],
      },
    ]);
    expect(runCeclAudit({ xlsxModel: await parseXlsxBytes(regex6Bytes, "r6.xlsx") }).overallStatus).toBe("PASS");

    // RT31-13 & RT31-16: Contra-negative provision sign normalized in metrics & FX included in PASS detail!
    const contraBytes = buildCleanXlsxBytes([
      {
        name: "CECL_Contra",
        rows: [
          ["Line Item", "FY2025"],
          ["Beginning Allowance", -100],
          ["Credit Loss Provision", -30],
          ["Write-Offs", 20],
          ["Recoveries", -5],
          ["FX Translation", -15],
          ["Ending Allowance", -130],
        ],
      },
    ]);
    const contraRep = runCeclAudit({ xlsxModel: await parseXlsxBytes(contraBytes, "contra.xlsx") });
    expect(contraRep.overallStatus).toBe("PASS");
    expect(contraRep.metrics.latestProvisionExpense).toBe(30); // Positive expense matching positive End Allowance $130!
    expect(contraRep.checks[0]!.detail).toContain("FX/Acq");

    // RT31-14: Descending Q4 FY2025 | Q3 FY2025 sorted chronologically!
    const descQtrBytes = buildCleanXlsxBytes([
      {
        name: "CECL_Qtr",
        rows: [
          ["Line Item", "Q4 FY2025", "Q3 FY2025"],
          ["Beginning Allowance", 110, 100],
          ["Credit Loss Provision", 20, 10],
          ["Ending Allowance", 130, 110],
        ],
      },
    ]);
    const dqRep = runCeclAudit({ xlsxModel: await parseXlsxBytes(descQtrBytes, "dq.xlsx") });
    expect(dqRep.overallStatus).toBe("PASS");
    expect(dqRep.metrics.latestPeriod).toBe("Q4 FY2025");

    // RT31-15: Cross-sectional Segment sheet does NOT disable carryforward check on temporal Rollforward sheet!
    const multiSheetBytes = buildCleanXlsxBytes([
      {
        name: "AR Aging By Segment",
        rows: [
          ["Segment", "Current AR", "1-30 Days", "Gross AR"],
          ["Enterprise", 800, 200, 1_000],
          ["SMB", 400, 100, 500],
        ],
      },
      {
        name: "Allowance Rollforward",
        rows: [
          ["Line Item", "FY2024", "FY2025"],
          ["Beginning Allowance", 100, 999], // Carryforward break!
          ["Credit Loss Provision", 20, 10],
          ["Ending Allowance", 120, 1_009],
        ],
      },
    ]);
    const msRep = runCeclAudit({ xlsxModel: await parseXlsxBytes(multiSheetBytes, "ms.xlsx") });
    expect(msRep.overallStatus).toBe("FAIL");
    expect(msRep.checks.some((c) => c.title.includes("Allowance Opening Carryforward") && c.status === "FAIL")).toBe(true);

    // RT31-16: Unrated non-zero aging bucket warns AND ceiling proof upgrades to exact precision on collision!
    const unratedBytes = buildCleanXlsxBytes([
      {
        name: "CECL_Unrated",
        rows: [
          ["Line Item", "FY2025"],
          ["Current AR", 100_000], // Unrated non-zero!
          ["1-30 Days", 1_000],
          ["31-60 Days", 500],
          ["Gross AR", 101_500],
          ["1-30 Days Loss Rate", { value: 0.02, styleIdx: 2 }],
          ["31-60 Days Loss Rate", { value: 0.05, styleIdx: 2 }],
          ["Required Allowance", 45],
        ],
      },
    ]);
    const unratedRep = runCeclAudit({ xlsxModel: await parseXlsxBytes(unratedBytes, "unr.xlsx") });
    expect(unratedRep.checks.some((c) => c.title.includes("Unrated Non-Zero") && c.status === "WARNING")).toBe(true);

    const ceilCollBytes = buildCleanXlsxBytes([
      {
        name: "CECL_Ceil",
        rows: [
          ["Line Item", "FY2025"],
          ["Gross Accounts Receivable", 1_000_000],
          ["Ending Allowance", 1_000_500],
        ],
      },
    ]);
    const ceilRep = runCeclAudit({ xlsxModel: await parseXlsxBytes(ceilCollBytes, "ceil.xlsx") });
    expect(ceilRep.checks[0]!.formattedExpected).toContain("1,000,000.00");
    expect(ceilRep.checks[0]!.formattedActual).toContain("1,000,500.00");
  });

  test("RT31-08..RT31-12, RT31-17, RT31-18: ISDATE Cell/Expr, Range POW/UMINUS/SORTN, Strict AVERAGE.WEIGHTED, Case-Sensitive COUNTUNIQUE/SORTN, Error Sort, UPLUS Text & CLI Bare Flag", async () => {
    const wbBytes = buildCleanXlsxBytes([
      {
        name: "S1",
        rows: [
          ["Val", "Wt", "Mix", "Case", "DateExpr"],
          [10, 1, 10, "Apple", { formula: "=DATE(2025,1,15)" }],
          ["bad", -5, null, "apple", { formula: "=DATE(2025,1,15)+1" }],
          [20, 3, { formula: "=1/0" }, "", { formula: "=IF(TRUE,DATE(2025,1,15),0)" }],
        ],
      },
      {
        name: "Out",
        rows: [
          ["K", "V"],
          ["ISDATE_REF_FORMULA", { formula: "=ISDATE(S1!E2)" }],
          ["ISDATE_PLUS1", { formula: "=ISDATE(DATE(2025,1,15)+1)" }],
          ["ISDATE_IF", { formula: "=ISDATE(IF(TRUE,DATE(2025,1,15),0))" }],
          ["POW_RANGE", { formula: "=SUM(POW(S1!B2:B2, 2))" }],
          ["UMINUS_RANGE", { formula: "=SUM(UMINUS(S1!B2:B2))" }],
          ["UPLUS_STR", { formula: '=UPLUS("hello")' }],
          ["AVGW_BAD_NEG", { formula: "=IFERROR(AVERAGE.WEIGHTED(S1!A2:A4, S1!B2:B4), -999)" }],
          ["AVGW_BLANK_WT", { formula: "=IFERROR(AVERAGE.WEIGHTED(S1!A2:A2, S1!C3:C3), -888)" }],
          ["COUNTUNIQUE_CASE", { formula: '=COUNTUNIQUE("Apple", "apple")' }],
          ["COUNTUNIQUE_EMPTYSTR", { formula: '=COUNTUNIQUE(S1!D4, "a")' }],
          ["SORTN_CASE_DEDUP", { formula: "=ROWS(SORTN(S1!D2:D3, 2, 2, 1, TRUE))" }],
          ["SORTN_RANGE_COL", { formula: "=INDEX(SORTN(S1!A2:B2, 1, 0, S1!B2:B2, FALSE), 1, 1)" }],
          ["SORTN_ERR_NOBLANK", { formula: "=ROWS(SORTN(S1!C2:C4, 2, 3, 1, TRUE))" }],
          ["PERCENTIF_BLANK", { formula: '=PERCENTIF(S1!C2:C3, "")' }],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(wbBytes, "rt31_fns.xlsx");
    const sh = wb.sheets.find((s) => s.name === "Out")!;
    const v = (r: number) => sh.cells.get(`B${r}`)?.evaluatedValue;

    expect(v(2)).toBe(true); // ISDATE on ref to DATE() cell
    expect(v(3)).toBe(true); // ISDATE(DATE()+1)
    expect(v(4)).toBe(true); // ISDATE(IF(TRUE,DATE(),0))
    expect(v(5)).toBe(1); // POW on range
    expect(v(6)).toBe(-1); // UMINUS on range
    expect(v(7)).toBe("hello"); // UPLUS preserves string
    expect(v(8)).toBe(-999); // AVERAGE.WEIGHTED rejects text & negative weight!
    expect(v(9)).toBe(-888); // 1x1 blank weight -> #DIV/0! (caught by IFERROR)
    expect(v(10)).toBe(2); // COUNTUNIQUE is case-sensitive!
    expect(v(11)).toBe(2); // COUNTUNIQUE counts "" as unique text!
    expect(v(12)).toBe(2); // SORTN tiesMode=2 is case-sensitive!
    expect(v(13)).toBe(10); // SORTN accepts 1-column range sort_column!
    expect(v(14)).toBe(2); // SORTN tiesMode=3 does NOT merge #DIV/0! with blank!
    expect(v(15)).toBe(0.5); // PERCENTIF([10, null], "") === 0.5!

    // RT31-18: Exporter uses 0.00% (styleIdx 4) & CLI rejects bare `--out-xlsx` without path!
    const expBytes = exportCeclAuditXlsx(
      runCeclAudit({ xlsxModel: await parseXlsxBytes(buildCleanXlsxBytes([{ name: "CECL", rows: [["Line", "FY25"], ["Current AR", 1000], ["1-30 Days", 500], ["Gross AR", 1500], ["Current Loss Rate", { value: 0.0025, styleIdx: 2 }], ["1-30 Days Loss Rate", { value: 0.02, styleIdx: 2 }], ["Required Allowance", 12.5]] }]), "c.xlsx") }),
    );
    const expWb = await parseXlsxBytes(expBytes, "exp_cecl.xlsx");
    const sched = expWb.sheets.find((s) => s.name === "_Crossfoot_CECL_Schedule")!;
    const rateCell = [...sched.cells.values()].find((c) => c.row === 4 && c.cachedValue === 0.0025);
    expect(rateCell?.numFmt).toBe("0.00%");

    const dir = mkdtempSync(join(tmpdir(), "cf-rt31-cli-"));
    try {
      const f = join(dir, "cecl.xlsx");
      writeFileSync(f, buildCleanXlsxBytes([{ name: "CECL", rows: [["Line", "FY25"], ["Gross AR", 1000], ["Ending Allowance", 50], ["Net AR", 950]] }]));
      expect(await runCli(["cecl", f, "--out-xlsx"])).toBe(1);
      expect(await runCli(["cecl", f, "--out-memo"])).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
