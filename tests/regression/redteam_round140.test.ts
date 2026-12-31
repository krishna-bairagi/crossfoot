import { describe, expect, test } from "bun:test";
import {
  detectRowScaleOverride,
  runCmbsRmbsPrepayAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  exportCmbsRmbsAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Red-Team Round 140 Regressions — Crossfoot v15.0.0 (RT140-01..RT140-15)", () => {
  test("RT140-01 & RT140-02: Pari-passu AAA subordination, Pro-rata BBB loss sharing, reverse-ordered stack PASS & stale original subordination FAILS on current column", async () => {
    // 1. Pari-passu AAA classes (A-1, A-2, A-3) all share 30% AAA subordination & BBB pari-passu classes (B-1, B-2) share losses pro-rata!
    const pariWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "CMBS_PariPassu",
          rows: [
            ["Conduit Pari-Passu Stack ($ in millions)"],
            ["Original Pool Balance", 1000],
            ["Ending Pool Balance", 980],
            ["Tranche", "Rating", "Orig Balance ($M)", "Curr Balance ($M)", "Factor", "Coupon (%)", "Subord (%)", "Realized Loss ($M)"],
            ["Class A-1", "AAA", 200, 200, 1.0, 5.1, 28.57, 0],
            ["Class A-2", "AAA", 250, 250, 1.0, 5.2, 28.57, 0],
            ["Class A-3", "AAA", 250, 250, 1.0, 5.3, 28.57, 0],
            ["Class B-1", "BBB", 150, 140, 0.9333, 6.8, 0.0, 10],
            ["Class B-2", "BBB", 150, 140, 0.9333, 6.8, 0.0, 10],
          ],
        },
      ]),
      "rt140_pari.xlsx",
    );
    const pariRep = runCmbsRmbsPrepayAudit({ xlsxModel: pariWb });
    expect(pariRep.overallStatus).toBe("PASS");
    expect(pariRep.checks.some((c) => /Subordination Waterfall Proof/i.test(c.title) && c.status === "PASS")).toBe(true);
    expect(pariRep.checks.some((c) => /Principal Loss Priority Guard/i.test(c.title) && c.status === "PASS")).toBe(true);

    // 2. Reverse-ordered stack (Class B at top, Class A at bottom) with clean loss on junior Class B PASSES!
    const revWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "CMBS_ReverseOrder",
          rows: [
            ["Reverse Ordered Tranche Table ($ in millions)"],
            ["Tranche", "Rating", "Orig Balance ($M)", "Curr Balance ($M)", "Subord (%)", "Realized Loss ($M)"],
            ["Class B", "BBB", 300, 250, 0.0, 50],
            ["Class A", "AAA", 700, 700, 26.32, 0],
          ],
        },
      ]),
      "rt140_rev.xlsx",
    );
    const revRep = runCmbsRmbsPrepayAudit({ xlsxModel: revWb });
    expect(revRep.overallStatus).toBe("PASS");

    // 3. RT140-02: Stale original subordination (30%) on wiped junior tranche (curr subord = 12.5%) MUST FAIL when header is not "Orig Subord"!
    const staleSubWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "CMBS_StaleSub",
          rows: [
            ["Stale Subord Pack ($ in millions)"],
            ["Tranche", "Rating", "Orig Balance ($M)", "Curr Balance ($M)", "Subord (%)"],
            ["Class A", "AAA", 700, 700, 30.0], // Actual current subord = 100/800 = 12.5%!
            ["Class B", "BBB", 300, 100, 0.0],
          ],
        },
      ]),
      "rt140_stale.xlsx",
    );
    const staleRep = runCmbsRmbsPrepayAudit({ xlsxModel: staleSubWb });
    expect(staleRep.overallStatus).toBe("FAIL");
    expect(staleRep.checks.some((c) => /Subordination Waterfall Proof/i.test(c.title) && c.status === "FAIL")).toBe(true);
  });

  test("RT140-03, RT140-04, RT140-05 & RT140-06: Over-par Pool Factor (1.2) fails guard, monetary Reserve rows not misclassified as %, Default Rate/Loss Severity headers isolated & Ex-IO vs XA/X1/A-X IO detection", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "CMBS_Guards",
          rows: [
            ["CMBS Edge Pack ($ in millions)"],
            ["Original Pool Balance", 1000],
            ["Ending Pool Balance", 1200], // > Original Pool FAIL!
            ["Pool Factor", 1.2], // MUST NOT silently divide by 100 -> 0.012! MUST FAIL [0,1] guard!
            ["Excess Spread Reserve", 12.5], // Monetary reserve, NOT excessSpreadPct!
            ["Subordination Reserve", 25.0], // Monetary reserve, NOT subordinationPct!
            ["Pool WA DSCR", "1.45×"], // RT140-12: Unicode multiplication sign U+00D7 parsed cleanly!
            [],
            ["Tranche", "Rating", "Orig Balance ($M)", "Curr Balance ($M)", "Default Rate", "Loss Severity (%)"],
            ["Class A (Ex-IO)", "AAA", 700, 700, 2.0, 40.0], // NOT IO; Default Rate NOT coupon; Loss Severity NOT realizedLoss!
            ["Class B", "BBB", 300, 300, 2.0, 40.0],
            ["XA", "AAA", 700, 700, 0, 0], // IO!
            ["Class A-X", "AAA", 300, 300, 0, 0], // IO!
          ],
        },
      ]),
      "rt140_03_06.xlsx",
    );
    const rep = runCmbsRmbsPrepayAudit({ xlsxModel: wb });
    expect(rep.metrics.poolFactor).toBeCloseTo(1.2, 4);
    expect(rep.checks.some((c) => /Pool Factor Domain Guard/i.test(c.title) && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => /Ending Pool <= Original Pool/i.test(c.title) && c.status === "FAIL")).toBe(true);
    expect(rep.metrics.excessSpreadPct).toBeUndefined();
    expect(rep.metrics.subordinationPct).toBeUndefined();
    expect(rep.metrics.waDscrX).toBeCloseTo(1.45, 3);
    expect(rep.metrics.piTrancheCount).toBe(2);
    expect(rep.metrics.ioTrancheCount).toBe(2);
    expect(rep.tranches.find((t) => t.trancheName === "Class A (Ex-IO)")?.isIoClass).toBe(false);
    expect(rep.tranches.find((t) => t.trancheName === "Class A (Ex-IO)")?.couponPct).toBeUndefined();
    expect(rep.tranches.find((t) => t.trancheName === "Class A (Ex-IO)")?.realizedLoss).toBeUndefined();
  });

  test("RT140-07, RT140-08 & RT140-09: Negative/zero-denom guards, CRE-only sheet rejected as INCOMPLETE & uncapped Breakeven Default (>100%) accepted", async () => {
    // 1. Generic CRE / REIT property sheet with ONLY NOI, Debt Yield, DSCR, LTV -> INCOMPLETE (not a CMBS securitization!)
    const creWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Property_Summary",
          rows: [
            ["Midtown Office REIT ($ in millions)"],
            ["Net Operating Income", 45],
            ["Debt Yield (%)", 9.5],
            ["WA DSCR", 1.5],
            ["WA LTV (%)", 62.0],
          ],
        },
      ]),
      "rt140_cre.xlsx",
    );
    const creRep = runCmbsRmbsPrepayAudit({ xlsxModel: creWb });
    expect(creRep.overallStatus).toBe("INCOMPLETE");

    // 2. Uncapped Breakeven Default (CE 30% / Severity 20% = 150%) PASSES cleanly!
    const beWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "CMBS_BE",
          rows: [
            ["Breakeven Pack ($ in millions)"],
            ["Senior Subordination (%)", 30.0],
            ["Total Credit Enhancement (%)", 30.0],
            ["Loss Severity (%)", 20.0],
            ["Breakeven Cumulative Default (%)", 150.0],
          ],
        },
      ]),
      "rt140_be.xlsx",
    );
    const beRep = runCmbsRmbsPrepayAudit({ xlsxModel: beWb });
    expect(beRep.overallStatus).toBe("PASS");

    // 3. Domain violations: Sched > Beg, Monthly Loss > Defaults, Total CE < Subord, Zero Pool Debt Yield, Negative Delinq/LTV -> FAIL!
    const badWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "CMBS_BadDom",
          rows: [
            ["Bad Domain Pack ($ in millions)"],
            ["Original Pool Balance", 500],
            ["Beginning Pool Balance", 400],
            ["Scheduled Principal", 450], // > Beg FAIL!
            ["Ending Pool Balance", 0],
            ["CMBS Debt Yield (%)", 500.0], // Zero denom FAIL!
            ["Liquidated Defaults", 10],
            ["Monthly Realized Loss", 20], // > Defaults FAIL!
            ["60+ Day Delinquency Rate (%)", -2.0], // Neg FAIL!
            ["Senior Subordination (%)", 30.0],
            ["Total Credit Enhancement (%)", 10.0], // < Subord FAIL!
          ],
        },
      ]),
      "rt140_bad.xlsx",
    );
    const badRep = runCmbsRmbsPrepayAudit({ xlsxModel: badWb });
    expect(badRep.overallStatus).toBe("FAIL");
    expect(badRep.checks.some((c) => /Scheduled Principal <= Beginning Pool/i.test(c.title) && c.status === "FAIL")).toBe(true);
    expect(badRep.checks.some((c) => /Monthly Realized Loss <= Liquidated Defaults/i.test(c.title) && c.status === "FAIL")).toBe(true);
    expect(badRep.checks.some((c) => /Debt Yield Denominator Guard/i.test(c.title) && c.status === "FAIL")).toBe(true);
    expect(badRep.checks.some((c) => /Non-Negative Domain Guard \(60\+ Day Delinquency/i.test(c.title) && c.status === "FAIL")).toBe(true);
    expect(badRep.checks.some((c) => /Total Credit Enhancement >= Subordination/i.test(c.title) && c.status === "FAIL")).toBe(true);
  });

  test("RT140-10 & RT140-11: decimal.ts monetary exclusions + Breakeven Default exemption & Exporter SUMIF denominator excludes blank-coupon tranches", async () => {
    expect(detectRowScaleOverride("Breakeven Default")).toBe(1n);
    expect(detectRowScaleOverride("Breakeven Cumulative Default")).toBe(1n);
    expect(detectRowScaleOverride("Excess Spread Cash Flow")).toBeUndefined();
    expect(detectRowScaleOverride("Credit Enhancement Deposit")).toBeUndefined();
    expect(detectRowScaleOverride("Subordination Haircut")).toBeUndefined();
    expect(detectRowScaleOverride("LGD Provision")).toBeUndefined();

    // Exporter SUMIF denominator when Class B has blank coupon/WAL: live formula must match 5.00% (0.05) and 4.00y!
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "CMBS_Exp",
          rows: [
            ["Partial Coupon Stack ($ in millions)"],
            ["Original Pool Balance", 1000],
            ["Ending Pool Balance", 1000],
            ["Tranche", "Rating", "Orig Balance ($M)", "Curr Balance ($M)", "Coupon (%)", "WAL (yrs)"],
            ["Class A", "AAA", 600, 600, 5.0, 4.0],
            ["Class B", "BBB", 400, 400, "—", "—"],
          ],
        },
      ]),
      "rt140_exp.xlsx",
    );
    const rep = runCmbsRmbsPrepayAudit({ xlsxModel: wb });
    const outBytes = exportCmbsRmbsAuditXlsx(rep);
    const expWb = await parseXlsxBytes(outBytes, "out.xlsx");
    const wf = expWb.sheets.find((s) => s.name === "_Crossfoot_Tranche_Waterfall")!;
    const sumProdCells = Array.from(wf.cells.values()).filter((c) => c.formula?.includes("SUMPRODUCT("));
    expect(sumProdCells.length).toBe(2);
    expect(sumProdCells[0]!.formula).toContain("SUMIF(");
    expect(Number(sumProdCells[0]!.evaluatedValue)).toBeCloseTo(0.05, 6);
    expect(Number(sumProdCells[1]!.evaluatedValue)).toBeCloseTo(4.0, 4);
  });

  test("RT140-13 & RT140-14: CELL_ADD nonexistent-sheet #REF! + args[0] 3D #VALUE! & HYPERLINK_ADD bare-range #VALUE!", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        { name: "S1", rows: [[10, 20]] },
        { name: "S2", rows: [[30, 40]] },
        {
          name: "Guards",
          rows: [
            ["CELL_NO_SHEET", { formula: '=CELL_ADD("col", NoSuchSheet!D3)' }], // #REF!
            ["CELL_3D_A0", { formula: "=CELL_ADD(S1:S2!A1, S1!A1)" }], // #VALUE!
            ["HYP_RANGE", { formula: '=HYPERLINK_ADD("https://x", S1!A1:B1)' }], // #VALUE!
          ],
        },
      ]),
      "rt140_formula.xlsx",
    );
    const g = wb.sheets.find((s) => s.name === "Guards")!;
    const err = (addr: string) => {
      const c = g.cells.get(addr);
      if (c?.staleCheckStatus !== "EVAL_ERROR") return undefined;
      return wb.structuralFindings.find((f) => f.kind === "FORMULA_ERROR" && f.sheet === "Guards" && f.address === addr)?.detail?.match(/#[A-Z0-9/!?]+/)?.[0];
    };
    expect(err("B1")).toBe("#REF!");
    expect(err("B2")).toBe("#VALUE!");
    expect(err("B3")).toBe("#VALUE!");
  });
});
