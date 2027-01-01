import { describe, expect, test } from "bun:test";
import {
  detectRowScaleOverride,
  runLitigationFinanceAudit,
  renderLitigationFinanceMarkdown,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportLitigationFinanceAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Round 169 Red-Team Regressions (RT169-01..RT169-17 — v18.2.0 Litigation Finance & 1,920 Fns)", () => {
  test("RT169-01 + RT169-05 + RT169-17: Exact NOMINAL precision (<1e-12), FVSCHEDULE scalar non-finite #NUM!, and clean XNPV/XIRR error shapes", () => {
    const ctx = {
      currentSheet: "Sheet1",
      getCellValue: (sh: string, col: number, row: number) => {
        if (sh === "Sheet1" && col === 26 && row === 1) return { status: "OK" as const, value: Infinity };
        return { status: "ERROR" as const, errorCode: "#REF!" };
      },
    };
    const nom = evaluateFormula("=COM.MICROSOFT.NOMINAL(0.09924758408100887,12)", ctx);
    expect(nom.status).toBe("OK");
    expect(Math.abs(Number(nom.value) - 0.095)).toBeLessThan(1e-12);

    // RT169-05: FVSCHEDULE scalar Infinity must return #NUM! even when principal = 0
    expect(evaluateFormula("=COM.MICROSOFT.FVSCHEDULE(0,IF(TRUE,Sheet1!Z1,0))", ctx)).toEqual({
      status: "ERROR",
      errorCode: "#NUM!",
    });

    // RT169-17: XNPV/XIRR error returns must NOT leak `values: []`
    const xErr = evaluateFormula('=COM.MICROSOFT.XNPV(0.1,INDIRECT("Missing!A1:A3"),INDIRECT("Missing!B1:B3"))', ctx);
    expect(xErr).toEqual({ status: "ERROR", errorCode: "#REF!" });
    expect("values" in xErr).toBe(false);
    const xiErr = evaluateFormula('=COM.MICROSOFT.XIRR(INDIRECT("Missing!A1:A3"),INDIRECT("Missing!B1:B3"))', ctx);
    expect(xiErr).toEqual({ status: "ERROR", errorCode: "#REF!" });
    expect("values" in xiErr).toBe(false);
  });

  test("RT169-02 + RT169-08 + RT169-14 + RT169-15: Unrealized Markup Multiple, small whole percentages under (%) labels, tiny duration overflow & Row-1 year skip", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Litigation Finance",
          rows: [
            ["Total Commitments", 2025, 1_000], // RT169-15: Row 1 calendar year 2025 skipped, picks 1,000!
            ["Litigation Finance Portfolio ($ in millions)", "FY2025"],
            ["Deployed Capital", 700],
            ["Undrawn Commitments", 300],
            ["Active Case Cost Basis", 400],
            ["Realized Case Cost Basis", 300],
            ["Net Unrealized Gain", 300],
            ["Portfolio Fair Value", 700],
            ["Unrealized Markup Multiple (x)", 1.75], // RT169-02: MUST map to markupMultipleX, NOT netUnrealizedGain!
            ["Realized Proceeds", 304.5],
            ["Realized ROIC (%)", 1.5], // RT169-08: Explicit (%) label -> stays 1.5%, NOT 150%!
            ["Realized Losses", 3.0],
            ["Realized Loss Rate (%)", 1.0], // RT169-08: stays 1.0%, NOT 100%!
            ["Weighted-Average Case Duration (Years)", 0.00001], // RT169-14: tiny duration overflows annualized IRR -> skipped cleanly with warning!
            ["Realized IRR (%)", 0.75],
          ],
        },
      ]),
      "rt169_02_08_14_15.xlsx",
    );
    const rep = runLitigationFinanceAudit(wb);
    expect(rep.metrics.totalCommitments).toBe(1_000_000_000);
    expect(rep.metrics.netUnrealizedGain).toBe(300_000_000);
    expect(rep.metrics.markupMultipleX).toBeCloseTo(1.75, 2);
    expect(rep.metrics.realizedRoicPct).toBeCloseTo(1.5, 2);
    expect(rep.metrics.lossRatePct).toBeCloseTo(1.0, 2);
    expect(rep.metrics.realizedIrrPct).toBeCloseTo(0.75, 2);
    expect(rep.checks.find((c) => c.id === "LF-04A")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.id === "LF-06A")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.id === "LF-07A")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.id === "LF-06B")).toBeUndefined();
    expect(rep.warnings.some((w) => w.includes("LF-06B"))).toBe(true);
    expect(renderLitigationFinanceMarkdown(rep)).not.toContain("Infinity");
  });

  test("RT169-03 + RT169-10 + RT169-11 + RT169-12 + RT169-07: 100% single-firm concentration, case-insensitive firm merge, 'Total Energies' litigant & multi-docket dedup/refs", async () => {
    const wbSingleFirm = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Litigation Finance",
          rows: [
            ["Litigation Finance Portfolio ($ in millions)", "FY2025"],
            ["Portfolio Fair Value", 200],
            ["Active Case Cost Basis", 120],
            ["Net Unrealized Gain", 80],
          ],
        },
        {
          name: "Case Docket",
          rows: [
            ["Litigation Case Docket ($ in millions)"],
            ["Matter Name", "Law Firm", "Deployed Cost", "Damages Claimed", "Win Prob (%)", "Fair Value"],
            ["Total Energies v. State", "Quinn Emanuel", 30, 150, 1, 50], // RT169-11: NOT dropped as Total row; RT169-08: Win Prob (%) = 1 stays 1%!
            ["Consolidated Edison Claim", "quinn emanuel", 30, 150, 50, 50], // RT169-10: merged case-insensitively!
            ["Apex Claim", "QUINN EMANUEL", 30, 150, 60, 50],
            ["Helios Claim", "Quinn Emanuel", 30, 150, 70, 50],
          ],
        },
        {
          name: "Case Docket 2",
          rows: [
            ["Litigation Case Docket 2 ($ in millions)"],
            ["Matter Name", "Law Firm", "Deployed Cost", "Damages Claimed", "Win Prob (%)", "Fair Value"],
            ["Total Energies v. State", "Quinn Emanuel", 30, 30, 1, 50], // RT169-07: Damages changed 150 -> 30 (< FV 50)! Must NOT be deduped!
            ["Consolidated Edison Claim", "Other LLP", 30, 150, 50, 50],
            ["Apex Claim", "Other LLP", 30, 150, 60, 50],
            ["Helios Claim", "Other LLP", 30, 150, 70, 40], // RT169-12: Docket 2 FV sum = 190 != 200 -> LF-10A refs must cite Case Docket 2!
          ],
        },
      ]),
      "rt169_docket.xlsx",
    );
    const rep = runLitigationFinanceAudit(wbSingleFirm);
    expect(rep.matters.length).toBe(8); // Both dockets extracted & Total Energies / Consolidated Edison preserved!
    expect(rep.matters[0]!.winProbPct).toBe(1);
    const lf10d = rep.checks.find((c) => c.id === "LF-10D");
    expect(lf10d?.status).toBe("FAIL");
    expect(lf10d?.actualValue).toBeCloseTo(100, 1);
    const lf10b = rep.checks.find((c) => c.id === "LF-10B");
    expect(lf10b?.status).toBe("FAIL");
    const lf10a = rep.checks.find((c) => c.id === "LF-10A");
    expect(lf10a?.status).toBe("FAIL");
    expect(lf10a?.refs.some((r) => r.sheet === "Case Docket 2")).toBe(true);
  });

  test("RT169-04: detectRowScaleOverride handles Fair-Value Markup Multiple, aliases & preserves $M on Bonus/monetary lines", () => {
    expect(detectRowScaleOverride("Fair-Value Markup Multiple")).toBe(1n);
    expect(detectRowScaleOverride("Fair-Value Markup Multiple (x)")).toBe(1n);
    expect(detectRowScaleOverride("Unrealized Markup Ratio")).toBe(1n);
    expect(detectRowScaleOverride("FV / Cost Multiple (x)")).toBe(1n);
    expect(detectRowScaleOverride("Total Value to Paid-In")).toBe(1n);
    expect(detectRowScaleOverride("Distributions to Paid-In (x)")).toBe(1n);
    expect(detectRowScaleOverride("Residual Value to Paid-In (x)")).toBe(1n);
    expect(detectRowScaleOverride("Average Case Duration (Years)")).toBe(1n);
    expect(detectRowScaleOverride("Weighted-Avg Duration (Yrs)")).toBe(1n);
    expect(detectRowScaleOverride("Weighted-Average Case Duration (Months)")).toBe(1n);
    expect(detectRowScaleOverride("Portfolio IRR")).toBe(1n);
    expect(detectRowScaleOverride("Net Realized IRR")).toBe(1n);
    expect(detectRowScaleOverride("Return on Invested Capital")).toBe(1n);

    // Monetary lines MUST NOT be stripped of $M banner!
    expect(detectRowScaleOverride("Realized ROIC Bonus")).toBeUndefined();
    expect(detectRowScaleOverride("DPI Bonus")).toBeUndefined();
    expect(detectRowScaleOverride("MOIC Bonus")).toBeUndefined();
    expect(detectRowScaleOverride("Markup Multiple Bonus")).toBeUndefined();
    expect(detectRowScaleOverride("Realized Losses ($M)")).toBeUndefined();
    expect(detectRowScaleOverride("Unfunded Commitments ($M)")).toBeUndefined();
  });

  test("RT169-06 + RT169-09 + RT169-13: KRW docket export has zero STALE_CACHE, footnote bypass blocked, and FAIL report never scores A", async () => {
    // RT169-06: KRW zero-decimal docket =SUM matches live evaluation
    const krwWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Litigation Finance",
          rows: [
            ["Litigation Finance Portfolio (KRW)", "FY2025"],
            ["Portfolio Fair Value", 100.2],
            ["Active Case Cost Basis", 100.2],
            ["Net Unrealized Gain", 0],
          ],
        },
        {
          name: "Case Docket",
          rows: [
            ["Matter Name", "Deployed Cost", "Fair Value"],
            ["Matter A", 33.4, 33.4],
            ["Matter B", 33.4, 33.4],
            ["Matter C", 33.4, 33.4],
          ],
        },
      ]),
      "krw_litfin.xlsx",
    );
    const krwRep = runLitigationFinanceAudit(krwWb, { currency: "KRW", materialityDollars: 1 });
    const exported = await parseXlsxBytes(exportLitigationFinanceAuditXlsx(krwRep), "krw_out.xlsx");
    for (const sh of exported.sheets) {
      for (const c of sh.cells.values()) {
        expect(c.staleCheckStatus).not.toBe("STALE_CACHE");
        expect(c.staleCheckStatus).not.toBe("EVAL_ERROR");
      }
    }

    // RT169-09: Non-LF MSR workbook mentioning 3 LF phrases in a footnote stays INCOMPLETE
    const spoofMsr = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "MSR Valuation",
          rows: [
            ["Mortgage-Servicing Rights (MSR) Valuation & FHFA Covenants ($M)", "FY2025"],
            ["Total Commitments", 100],
            ["Deployed Capital", 60],
            ["Undrawn Commitments", 40],
            ["Note", "Disclosure: zero litigation finance exposure, no damages claimed, no law firm contingent fee agreements in MSR portfolio."],
          ],
        },
      ]),
      "spoof_msr.xlsx",
    );
    expect(runLitigationFinanceAudit(spoofMsr).overallStatus).toBe("INCOMPLETE");

    // RT169-13: Failing LF-07A (loss rate mismatch) caps score <= 40 (never 93/100 A!)
    const fail7aWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Litigation Finance",
          rows: [
            ["Litigation Finance Portfolio ($ in millions)", "FY2025"],
            ["Total Commitments", 1000],
            ["Deployed Capital", 700],
            ["Undrawn Commitments", 300],
            ["Active Case Cost Basis", 400],
            ["Realized Case Cost Basis", 300],
            ["Realized Losses", 45],
            ["Realized Loss Rate (%)", 9.0], // Break: 45/300 = 15% != 9%
            ["Realized Proceeds", 525],
            ["Net Unrealized Gain", 300],
            ["Portfolio Fair Value", 700],
          ],
        },
      ]),
      "fail7a.xlsx",
    );
    const fail7aRep = runLitigationFinanceAudit(fail7aWb);
    expect(fail7aRep.overallStatus).toBe("FAIL");
    expect(fail7aRep.metrics.lfScore).toBeLessThanOrEqual(40);
    expect(fail7aRep.metrics.lfGrade).not.toBe("A");
    expect(fail7aRep.metrics.lfGrade).not.toBe("A+");
  });
});
