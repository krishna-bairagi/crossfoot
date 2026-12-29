import { describe, expect, test } from "bun:test";
import {
  runExecutiveDiligenceSuite,
  runTaxProvisionAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportTaxProvisionAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";

function makeCtx(): EvalContext {
  return {
    currentSheet: "Sheet1",
    getCellValue: () => ({ status: "OK", value: null }),
  };
}

function evalNum(formula: string): number {
  const res = evaluateFormula(formula, makeCtx());
  if (res.status !== "OK" || typeof res.value !== "number" || !Number.isFinite(res.value)) {
    throw new Error(`Expected finite number for ${formula}, got ${JSON.stringify(res)}`);
  }
  return res.value;
}

function evalStr(formula: string): string {
  const res = evaluateFormula(formula, makeCtx());
  if (res.status !== "OK" || typeof res.value !== "string") {
    throw new Error(`Expected string for ${formula}, got ${JSON.stringify(res)}`);
  }
  return res.value;
}

function evalErr(formula: string): string {
  const res = evaluateFormula(formula, makeCtx());
  if (res.status !== "ERROR") {
    throw new Error(`Expected ERROR for ${formula}, got ${JSON.stringify(res)}`);
  }
  return res.errorCode ?? "";
}

describe("Crossfoot Round 27 Red-Team Regression Suite (RT27-01 .. RT27-20)", () => {
  test("RT27-01..RT27-05: OPT_BARRIER negative r / low-vol overflow, exact Ikeda-Kunitomo double-barrier, European 'e' monitoring, Calc GETOPT* prefix & barrier-safe Greeks", () => {
    // RT27-01: Negative r with rebate=0 skips F (never NaN!); rebate>0 with negative discriminant fails closed to #NUM!; low-vol high-drift never returns NaN!
    expect(evalNum('=OPT_BARRIER(100,0.2,-0.1,-0.12,1,100,80,0,0,"c","o","c")')).toBeGreaterThan(0);
    expect(evalErr('=OPT_BARRIER(100,0.2,-0.1,-0.12,1,100,80,0,5,"c","o","c")')).toBe("#NUM!");
    const lowVol = evalNum('=OPT_BARRIER(100,0.005,0.1,0,1,130,0,120,0,"c","i","c")');
    expect(Number.isFinite(lowVol)).toBe(true);

    // RT27-02: Exact Ikeda-Kunitomo double-barrier knock-out & knock-in parity + K >= U KO call = 0!
    expect(evalNum('=OPT_BARRIER(100,0.2,0.05,0,1,130,80,120,0,"c","o","c")')).toBe(0);
    const dbOut = evalNum('=OPT_BARRIER(100,0.2,0.05,0,1,100,80,120,0,"c","o","c")');
    const dbIn = evalNum('=OPT_BARRIER(100,0.2,0.05,0,1,100,80,120,0,"c","i","c")');
    const van = evalNum('=OPT_BARRIER(100,0.2,0.05,0,1,100,0,0,0,"c","o","c")');
    expect(dbOut).toBeGreaterThan(0.5);
    expect(dbOut).toBeLessThan(1.8); // True Ikeda-Kunitomo ≈ 1.07 (NOT 3.86 independence approx!)
    expect(dbOut + dbIn).toBeCloseTo(van, 8);
    // Double-barrier KI with positive rebate never double-subtracts rebate!
    const dbInReb = evalNum('=OPT_BARRIER(100,0.2,0.05,0,1,100,80,120,100,"c","i","c")');
    expect(dbInReb).toBeGreaterThan(35);

    // RT27-03: European end-of-period ("e") monitoring differs cleanly from continuous ("c") and equals vanilla when L <= K!
    const euroDownOut = evalNum('=OPT_BARRIER(100,0.2,0.05,0,1,100,85,0,0,"c","o","e")');
    const contDownOut = evalNum('=OPT_BARRIER(100,0.2,0.05,0,1,100,85,0,0,"c","o","c")');
    expect(euroDownOut).toBeCloseTo(van, 8);
    expect(euroDownOut).toBeGreaterThan(contDownOut);

    // RT27-04: LibreOffice Calc UNO method names GETOPTBARRIER / GETOPTTOUCH / GETOPTPROBHIT / GETOPTPROBINMONEY
    expect(
      evalNum('=COM.SUN.STAR.SHEET.ADDIN.PRICINGFUNCTIONS.GETOPTBARRIER(100,0.2,0.05,0,1,100,85,0,0,"c","o","c")'),
    ).toBeCloseTo(contDownOut, 10);
    expect(
      evalNum('=COM.SUN.STAR.SHEET.ADDIN.PRICINGFUNCTIONS.GETOPTPROBHIT(100,0.2,0.02,1,0,120)'),
    ).toBeGreaterThan(0.3);

    // RT27-05: Barrier-safe finite-difference Greeks never step across L/U & accept "p" / "price" aliases!
    const nearDelta = evalNum('=OPT_BARRIER(85.001,0.2,0.05,0,1,100,85,0,0,"c","o","c","d")');
    const nearGamma = evalNum('=OPT_BARRIER(85.001,0.2,0.05,0,1,100,85,0,0,"c","o","c","g")');
    expect(nearDelta).toBeGreaterThan(0);
    expect(Math.abs(nearGamma)).toBeLessThan(2); // No barrier-crossing spike (was 72.7!)
    expect(evalNum('=OPT_BARRIER(100,0.2,0.05,0,1,100,80,0,0,"c","o","c","p")')).toBeCloseTo(
      evalNum('=OPT_BARRIER(100,0.2,0.05,0,1,100,80,0,0,"c","o","c","price")'),
      10,
    );
  });

  test("RT27-06..RT27-08: NUMBERSTRING zero-dedup, IMASINH/IMATANH cancellation & C99 branch cut, BAHTTEXT exact decimal rounding", () => {
    // RT27-06: ZERO double 零零 across 亿/万 boundaries!
    expect(evalStr("=NUMBERSTRING(100000010,1)")).toBe("一亿零一十");
    expect(evalStr("=NUMBERSTRING(100000010,2)")).toBe("壹亿零壹拾");

    // RT27-07: Small-|z| cancellation-free IMASINH & IMATANH + C99 Annex G.6.2.3 branch cut for IMATANH("-2")!
    expect(evalNum('=IMREAL(IMASINH("1e-12"))')).toBeCloseTo(1e-12, 22);
    expect(evalNum('=IMAGINARY(IMASINH("1e-12j"))')).toBeCloseTo(1e-12, 22);
    expect(evalNum('=IMREAL(IMATANH("1e-12"))')).toBeCloseTo(1e-12, 22);
    expect(evalNum('=IMAGINARY(IMATANH("-2"))')).toBeCloseTo(Math.PI / 2, 10);

    // RT27-08: Exact decimal half-away-from-zero BAHTTEXT(1.005) -> 1.01 (NOT 1.00!)
    expect(evalStr("=BAHTTEXT(1.005)")).toBe("หนึ่งบาทหนึ่งสตางค์");
    expect(evalStr("=BAHTTEXT(9999999999999.99)")).toContain("เก้าสิบเก้าสตางค์");
  });

  test("RT27-09..RT27-19: Hardened ASC 740 Tax Provision Engine, Cross-Currency Guard, Regex Order, Section Hints, Whole-Pct Mode, FIN 48 & Deal-Room Deduplication", async () => {
    // RT27-09: Cross-currency multi-sheet merge emits explicit warning & never silently merges EUR into USD!
    const crossCurBytes = buildCleanXlsxBytes([
      {
        name: "Tax_USD",
        rows: [
          ["ASC 740 Tax Provision ($ in millions)", ""],
          ["Line Item", "FY2025"],
          ["Total Current Tax Expense", 15],
          ["Total Deferred Tax Expense", 5],
          ["Total Income Tax Provision", 20],
        ],
      },
      {
        name: "DTA_EUR",
        rows: [
          ["Deferred Tax Rollforward (€ in thousands)", ""],
          ["Line Item", "FY2025"],
          ["Beginning Net DTA/(DTL)", 15000],
          ["Ending Net DTA/(DTL)", 10000],
        ],
      },
    ]);
    const crossCurRep = runTaxProvisionAudit({ xlsxModel: await parseXlsxBytes(crossCurBytes, "cross_cur.xlsx") });
    expect(crossCurRep.warnings.some((w) => /cross-currency/i.test(w))).toBe(true);
    expect(crossCurRep.checks.some((c) => c.kind === "DEFERRED_TAX_ROLLFORWARD")).toBe(false);

    // RT27-10 & RT27-13: Sub-lines like "Current Tax Expense - Canada" / "Other Current Tax" do NOT hijack Total Current Tax and DO sum cleanly!
    const subLineBytes = buildCleanXlsxBytes([
      {
        name: "Tax_Sub",
        rows: [
          ["ASC 740 (in $M)", ""], // Also tests RT27-17 `(in $M)` scale detection!
          ["Line Item", "FY2025"],
          ["Current Tax Expense - Federal", 10],
          ["Current Tax Expense - State", 4],
          ["Current Tax Expense - Canada", 2],
          ["Total Current Tax Expense", 16],
          ["Total Deferred Tax Expense", 4],
          ["Total Income Tax Provision", 20],
          ["Tax at U.S. Federal Statutory Rate", 21], // RT27-11: Dollar statutory line without "$"
          ["R&D Tax Credits", -1],
          ["Gross DTA", 30],
          ["Valuation Allowance", -8],
          ["Deferred Tax Assets, Net of Valuation Allowance", 22], // RT27-11: Classified as NET_DTA, not VALUATION_ALLOWANCE!
        ],
      },
    ]);
    const subRep = runTaxProvisionAudit({ xlsxModel: await parseXlsxBytes(subLineBytes, "sub_tax.xlsx") });
    expect(subRep.overallStatus).toBe("PASS");
    expect(subRep.metrics.latestCurrentTax).toBe(16_000_000); // RT27-17 `(in $M)` = 1e6!
    expect(subRep.metrics.latestNetDta).toBe(22_000_000);
    expect(subRep.checks.some((c) => c.kind === "DTA_VALUATION_ALLOWANCE_NET_PROOF" && c.status === "PASS")).toBe(true);

    // RT27-12 & RT27-14: Banner-initialized Rate Rec (%) with whole-percentage mode (`21`, `1`, `22`) & non-sticky section reset!
    const wholePctBytes = buildCleanXlsxBytes([
      {
        name: "RateRecPct",
        rows: [
          ["ASC 740 Rate Reconciliation (%)", ""],
          ["Line Item", "FY2025"],
          ["Pre-Tax Income (EBT)", 100],
          ["Total Income Tax Provision", 22],
          ["Federal Statutory Tax Rate (%)", 21],
          ["State Income Taxes", 1],
          ["Effective Tax Rate (ETR %)", 22],
          ["Other Disclosures", ""], // Resets RATE_REC_PCT so lines below are NOT swallowed!
          ["Gross DTA", 20],
          ["Valuation Allowance", -5],
          ["Net DTA", 15],
        ],
      },
    ]);
    const wholePctRep = runTaxProvisionAudit({ xlsxModel: await parseXlsxBytes(wholePctBytes, "whole_pct.xlsx") });
    expect(wholePctRep.overallStatus).toBe("PASS");
    expect(wholePctRep.checks.some((c) => c.kind === "STATUTORY_TO_ETR_RATE_REC" && c.status === "PASS")).toBe(true);
    expect(wholePctRep.checks.some((c) => c.kind === "DTA_VALUATION_ALLOWANCE_NET_PROOF" && c.status === "PASS")).toBe(true);

    // RT27-15: FIN 48 UTB rejects negative additions/increases & vertical layout accumulates multiple NOL adjustment columns!
    const badUtbBytes = buildCleanXlsxBytes([
      {
        name: "UTB_Bad",
        rows: [
          ["FIN 48 Unrecognized Tax Benefits Rollforward", ""],
          ["Line Item", "FY2025"],
          ["Beginning UTB", 10],
          ["Current Year Additions", -3],
          ["Prior Year Increases", -2],
          ["Ending UTB", 5],
        ],
      },
    ]);
    expect(runTaxProvisionAudit({ xlsxModel: await parseXlsxBytes(badUtbBytes, "bad_utb.xlsx") }).overallStatus).toBe("FAIL");

    const vertNolBytes = buildCleanXlsxBytes([
      {
        name: "NOL_Vert",
        rows: [
          ["Period", "Beginning NOL", "NOL FX Adjustment", "NOL Acquisition Adjustment", "Ending NOL"],
          ["FY2025", 100, 5, 3, 108],
        ],
      },
    ]);
    expect(runTaxProvisionAudit({ xlsxModel: await parseXlsxBytes(vertNolBytes, "vert_nol.xlsx") }).overallStatus).toBe("PASS");

    // RT27-16 & RT27-17: Contradictory duplicate scalar row warning & plain BS with sole Deferred Tax Liabilities -> INCOMPLETE without warning!
    const plainBsBytes = buildCleanXlsxBytes([
      {
        name: "Balance_Sheet",
        rows: [
          ["Line Item", "FY2025"],
          ["Cash", 100],
          ["Deferred Tax Liabilities", 15],
          ["Total Liabilities", 50],
        ],
      },
    ]);
    expect(runTaxProvisionAudit({ xlsxModel: await parseXlsxBytes(plainBsBytes, "plain_bs.xlsx") }).overallStatus).toBe("INCOMPLETE");

    // RT27-18: Deal-Room deduplicates cascading ETR/Rate-Rec failures when TOTAL_TAX_PROVISION_SUM fails for the same period!
    const typoBytes = buildCleanXlsxBytes([
      {
        name: "ASC740_Typo",
        rows: [
          ["ASC 740 Tax Provision ($ in millions)", ""],
          ["Line Item", "FY2025"],
          ["Pre-Tax Income (EBT)", 100],
          ["Total Current Tax Expense", 18],
          ["Total Deferred Tax Expense", 3],
          ["Total Income Tax Provision", 26], // Single typo (+5M) cascading to ETR & Rate Rec!
          ["Effective Tax Rate (ETR %)", { value: 0.21, styleIdx: 2 }],
          ["Federal Statutory Tax Rate (%)", { value: 0.21, styleIdx: 2 }],
          ["R&D Tax Credits ($)", 0],
        ],
      },
    ]);
    const drTypo = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(typoBytes, "typo.xlsx") });
    const taxPillar = drTypo.pillars.find((p) => p.id === "TAX_ASC740")!;
    expect(taxPillar.score).toBe(76); // Only 1 distinct root-cause penalty (-24), NOT -72!
    const taxFlags = drTypo.redFlags.filter((f) => f.pillar === "TAX_ASC740");
    expect(taxFlags.length).toBe(1);

    // RT27-19: Exported Tax Schedule includes NOL Adjustment, Taxable Income Pre-NOL & all 5 FIN 48 UTB movement columns!
    const expBytes = exportTaxProvisionAuditXlsx(subRep);
    const expWb = await parseXlsxBytes(expBytes, "tax_exp.xlsx");
    const sched = expWb.sheets.find((s) => s.name === "_Crossfoot_Tax_Schedule")!;
    const headerRow = [...sched.cells.values()].filter((c) => c.row === 3).map((c) => String(c.cachedValue));
    expect(headerRow).toContain("NOL Adj");
    expect(headerRow).toContain("Taxable Income Pre-NOL");
    expect(headerRow).toContain("UTB Curr Additions");
    expect(headerRow).toContain("UTB Settlements");
  });
});
