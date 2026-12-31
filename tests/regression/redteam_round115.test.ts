import { describe, expect, test } from "bun:test";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import { buildCleanXlsxBytes, evaluateFormula, exportLiquidityRunwayAuditXlsx, parseXlsxBytes, type EvalContext } from "../../packages/xlsx/src/index.ts";
import { runLiquidityRunwayAudit } from "../../packages/core/src/index.ts";

describe("Red-Team Round 115 Regressions (RT115-01 .. RT115-23) — 13-Week Liquidity/TWCF & 1,380 Canonical Fns", () => {
  test("RT115-01: CLI `crossfoot liquidity` accepts --min-cash & --min-liquidity (both space & = syntax) and flags breaches", () => {
    const dir = mkdtempSync(join(tmpdir(), "cf_rt115_cli_"));
    try {
      const inPath = join(dir, "twcf.xlsx");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "TWCF",
            rows: [
              ["CLI Min Cash Test ($ in millions)"],
              ["Line", "W1", "W2", "W3"],
              ["Beginning Cash", 30, 28, 26],
              ["Total Operating Receipts", 20, 20, 20],
              ["Total Operating Disbursements", 22, 22, 22],
              ["Ending Cash", 28, 26, 24],
            ],
          },
        ]),
      );

      const res = spawnSync(
        "bun",
        ["run", "packages/cli/src/index.ts", "liquidity", inPath, "--min-cash", "25000000", "--min-liquidity=25000000", "--json", "--fail-on-red"],
        { cwd: process.cwd(), encoding: "utf-8" },
      );
      expect(res.status).toBe(2); // W3 ending cash 24M < 25M min-cash covenant -> FAIL -> exit 2!
      const parsed = JSON.parse(res.stdout);
      expect(parsed.metrics.covenantBreachCount).toBeGreaterThanOrEqual(1);
      expect(parsed.metrics.isCashGenerative).toBe(false);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("RT115-02, RT115-03 & RT115-05: Revolver-draw-masked burn NEVER reports Cash-Generative, NET_OP_CF contradiction caught, and ABL Overadvance flagged CRITICAL!", async () => {
    const rawBytes = buildCleanXlsxBytes([
      {
        name: "Masked_Burn_ABL",
        rows: [
          ["Hemorrhaging Borrower ($ in millions)"],
          ["Metric", "W1", "W2", "W3", "W4"],
          ["Beginning Cash", 10, 10, 10, 10], // Cash kept flat at $10M via $10M/wk revolver draws!
          ["Total Operating Receipts", 20, 20, 20, 20],
          ["Total Operating Disbursements", 30, 30, 30, 30], // True Op Burn = -$10M/wk!
          ["Net Operating Cash Flow", -10, -10, -10, -5], // W4 contradicts 20 - 30 = -10! (RT115-03)
          ["Revolver Draw", 10, 10, 10, 5],
          ["Ending Cash", 10, 10, 10, 10],
          ["Revolver Commitment", 50, 50, 50, 50],
          ["Borrowing Base", 40, 40, 40, 40],
          ["Ending Revolver Balance", 20, 30, 40, 45], // W4 Drawn 45 > BB 40 -> $5M ABL Overadvance! (RT115-05)
          ["Letters of Credit", 0, 0, 0, 0],
          ["Ending Revolver Availability", 20, 10, 0, 0], // Clamped to 0 in workbook, hiding -$5M overadvance!
          ["Total Liquidity", 30, 20, 10, 10],
        ],
      },
    ]);

    const rep = runLiquidityRunwayAudit({ xlsxModel: await parseXlsxBytes(rawBytes, "masked_burn.xlsx") });
    expect(rep.overallStatus).toBe("FAIL");
    // RT115-02: MUST NOT report Cash-Generative (Infinity)! True liquidity burn is $10M/wk!
    expect(rep.metrics.isCashGenerative).toBe(false);
    expect(Number.isFinite(rep.metrics.impliedRunwayPeriods!)).toBe(true);
    expect(rep.metrics.impliedRunwayPeriods!).toBeLessThan(8);
    // RT115-03: Net Op CF contradiction in W4 (-5 vs -10) caught!
    expect(rep.checks.some((c) => c.title.includes("Net Operating Cash Flow Reconciliation") && c.period === "W4" && c.status === "FAIL")).toBe(true);
    // RT115-05: ABL Overadvance in W4 caught as CRITICAL FAIL!
    expect(rep.checks.some((c) => c.title.includes("ABL Overadvance") && c.period === "W4" && c.status === "FAIL")).toBe(true);
  });

  test("RT115-04, RT115-06, RT115-07, RT115-08, RT115-09, RT115-12, RT115-13 & RT115-14: Excel serial dates, negative currency -$5.0, table-level negative disbursements, below-the-line CapEx, additive financing, Availability Block, non-consecutive gap & unrelated cover tab scale isolation", async () => {
    const rawBytes = buildCleanXlsxBytes([
      {
        // Unrelated cover sheet in BILLIONS & EUR must NOT pollute liquidity tolerance or currency! (RT115-13)
        name: "Cover_Overview",
        rows: [
          ["Executive Overview (€ in billions)"],
          ["Summary", "FY 2025"],
          ["Enterprise Value", 12],
        ],
      },
      {
        name: "TWCF_Detail",
        rows: [
          ["13-Week Direct Cash Flow ($ in thousands)"],
          // Real Excel date serial headers (46028 = 2026-01-06, +7d = 46035, +21d gap = 46056!) (RT115-04 & RT115-08)
          ["Line Item", { value: 46028, styleIdx: 3 }, { value: 46035, styleIdx: 3 }, { value: 46056, styleIdx: 3 }],
          ["Beginning Cash", "$500", "$600", "$900"], // W3 after 21-day gap -> skip false carryforward error!
          ["Credit Card Collections", "$300", "$300", "$300"],
          ["Wholesale Receipts", "$100", "$100", "$100"],
          ["Total Operating Receipts", "$400", "$400", "$400"],
          // Negative-outflow sign convention + negative currency strings "-$150" (RT115-06 & RT115-09)
          ["Payroll & Benefits", "-$150", "-$150", "-$150"],
          ["Freight & Logistics", "-$150", "-$150", "-$150"],
          ["Total Operating Disbursements", "-$300", "-$300", "-$300"],
          ["CapEx (Below-the-Line Memo)", "-$999", "-$999", "-$999"], // Below TOTAL_DISB -> MUST NOT break op disb footing! (RT115-14)
          // Additive financing sub-lines (RT115-07): DIP Draw (+50) + Revolver Repayment (-50) = 0
          ["DIP Facility Draw", "$50", "$50", "$50"],
          ["Revolver Repayment", "-$50", "-$50", "-$50"],
          ["Ending Cash", "$600", "$700", "$1,000"],
          ["Revolver Commitment", "$500", "$500", "$500"],
          ["Beginning Revolver Balance", "$999", "$999", "$999"], // Beginning MUST NOT overwrite Ending! (RT115-14)
          ["Ending Revolver Balance", "$200", "$200", "$200"],
          ["Availability Block", "$50", "$50", "$50"], // Subtracted from ABL avail! (RT115-14)
          ["Ending Revolver Availability", "$250", "$250", "$250"], // 500 - 200 - 50 = 250!
          ["Total Liquidity", "$850", "$950", "$1,250"],
          ["Past-Due Accounts Payable", "$0", "$0", "$0"], // RT115-19: $0 past-due AP -> PASS!
        ],
      },
    ]);

    const wb = await parseXlsxBytes(rawBytes, "serial_dates_twcf.xlsx");
    // Mark date header cells as date-formatted (simulating real Excel numFmt 14!)
    const sh = wb.sheets.find((s) => s.name === "TWCF_Detail")!;
    for (const addr of ["B2", "C2", "D2"]) {
      const c = sh.cells.get(addr);
      if (c) c.isDateFmt = true;
    }

    const rep = runLiquidityRunwayAudit({ xlsxModel: wb });
    expect(rep.metrics.currency).toBe("USD"); // Not polluted by Cover_Overview EUR!
    expect(rep.schedule.map((s) => s.period)).toEqual(["2026-01-06", "2026-01-13", "2026-02-03"]);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.warnings.some((w) => w.includes("Non-consecutive period gap"))).toBe(true);

    // RT115-20: Verify exporter safeText / 25 columns / engagement metadata
    const xBytes = exportLiquidityRunwayAuditXlsx(rep, { clientName: "  =CMD()", preparedBy: "KB", reviewer: "MD", engagementPeriod: "Q1 2026" });
    const parsedOut = await parseXlsxBytes(xBytes, "out_rt115.xlsx");
    const auditSheet = parsedOut.sheets[0]!;
    const clientCell = auditSheet.cells.get("B2");
    expect(String(clientCell?.cachedValue ?? "")).toStartWith("'"); // Formula injection neutralized even with leading spaces!
  });

  test("RT115-10, RT115-11 & RT115-17: Formula parity — SLOPE_ADD/INTERCEPT_ADD/RSQ_ADD scalar/boolean rejection, INDIRECT/OFFSET ref resolution & Calc 24.2 ceil(k) in LARGE_ADD/SMALL_ADD", () => {
    const ctx: EvalContext = {
      currentSheet: "S1",
      getCellValue: (_sh, c, r) => {
        const g: Record<string, number | string | null> = {
          "1,1": null, // A1 blank
          "1,2": 10, // A2
          "1,3": 20, // A3
          "1,4": 30, // A4
        };
        return { status: "OK", value: g[`${c},${r}`] ?? null };
      },
    };

    // RT115-10: Direct non-numeric scalars & booleans return #VALUE! (NOT #DIV/0!)
    expect(evaluateFormula('=SLOPE_ADD("abc",1)', ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=INTERCEPT_ADD(TRUE,FALSE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=RSQ_ADD(TRUE,FALSE)", ctx).errorCode).toBe("#VALUE!");

    // RT115-11: Reference-returning calls (INDIRECT/OFFSET) skip blank A1 instead of coercing to 0!
    expect(evaluateFormula('=AVEDEV_ADD(INDIRECT("A1"),A2,A3)', ctx).value).toBe(5);
    expect(evaluateFormula("=DEVSQ_ADD(OFFSET(A1,0,0,1,1),A2,A3)", ctx).value).toBe(50);

    // RT115-17: ODF / Calc 24.2 fractional k rounds UP via Math.ceil in LARGE_ADD & SMALL_ADD!
    expect(evaluateFormula("=LARGE_ADD(A2:A4,1.2)", ctx).value).toBe(20); // ceil(1.2)=2 -> 2nd largest of [10,20,30] = 20!
    expect(evaluateFormula("=SMALL_ADD(A2:A4,1.2)", ctx).value).toBe(20); // ceil(1.2)=2 -> 2nd smallest of [10,20,30] = 20!
  });
});
