import { describe, expect, test } from "bun:test";
import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  buildTaxProvisionMemoMarkdown,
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
import { runCli } from "../../packages/cli/src/index.ts";

function makeCtx(): EvalContext {
  return {
    currentSheet: "Sheet1",
    getCellValue: () => ({ status: "OK", value: null }),
  };
}

function evalNum(formula: string): number {
  const res = evaluateFormula(formula, makeCtx());
  if (res.status !== "OK" || typeof res.value !== "number") {
    throw new Error(`Expected number for ${formula}, got ${JSON.stringify(res)}`);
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

describe("Crossfoot v3.7.0 — 485 Canonical Excel Functions (+10 New) & Commercial Engine #15 (ASC 740 / IAS 12 Tax Provision Audit)", () => {
  test("BAHTTEXT & NUMBERSTRING financial currency/numeral text parity", () => {
    expect(evalStr("=BAHTTEXT(0)")).toBe("ศูนย์บาทถ้วน");
    expect(evalStr("=BAHTTEXT(1)")).toBe("หนึ่งบาทถ้วน");
    expect(evalStr("=BAHTTEXT(11)")).toBe("สิบเอ็ดบาทถ้วน");
    expect(evalStr("=BAHTTEXT(21.5)")).toBe("ยี่สิบเอ็ดบาทห้าสิบสตางค์");
    expect(evalStr("=BAHTTEXT(0.75)")).toBe("เจ็ดสิบห้าสตางค์");
    expect(evalStr("=BAHTTEXT(-101.25)")).toBe("ลบหนึ่งร้อยหนึ่งบาทยี่สิบห้าสตางค์");
    expect(evalStr("=BAHTTEXT(1234)")).toBe("หนึ่งพันสองร้อยสามสิบสี่บาทถ้วน");
    expect(evalStr("=BAHTTEXT(1000001)")).toBe("หนึ่งล้านหนึ่งบาทถ้วน");

    expect(evalStr("=NUMBERSTRING(12345, 1)")).toBe("一万二千三百四十五");
    expect(evalStr("=NUMBERSTRING(12345, 2)")).toBe("壹万贰仟叁佰肆拾伍");
    expect(evalStr("=NUMBERSTRING(12345, 3)")).toBe("一二三四五");
    expect(evalStr("=NUMBERSTRING(15, 1)")).toBe("十五");
    expect(evalStr("=NUMBERSTRING(15, 2)")).toBe("壹拾伍");
    expect(evalStr("=NUMBERSTRING(10005, 1)")).toBe("一万零五");
    expect(evalErr("=NUMBERSTRING(-5, 1)")).toBe("#NUM!");
    expect(evalErr("=NUMBERSTRING(5, 4)")).toBe("#VALUE!");
  });

  test("Extended complex inverse hyperbolic & general-base logarithm (IMLOG, IMASINH, IMACOSH, IMATANH)", () => {
    // IMLOG(100, 10) = 2; IMLOG(8, 2) = 3; IMLOG("-1", EXP(1)) = pi*i; overflow-safe huge modulus!
    expect(evalNum('=IMREAL(IMLOG("100", 10))')).toBeCloseTo(2, 10);
    expect(evalNum('=IMREAL(IMLOG("8", 2))')).toBeCloseTo(3, 10);
    expect(evalNum('=IMAGINARY(IMLOG("-1", EXP(1)))')).toBeCloseTo(Math.PI, 10);
    expect(evalNum('=IMREAL(IMLOG("1e200+1e200i", 10))')).toBeCloseTo(200 + Math.log10(Math.SQRT2), 8);
    expect(evalErr('=IMLOG("0", 10)')).toBe("#NUM!");
    expect(evalErr('=IMLOG("10", 1)')).toBe("#NUM!");

    // Round-trip identities: sinh(asinh(z)) === z, cosh(acosh(z)) === z, tanh(atanh(z)) === z!
    expect(evalNum('=IMREAL(IMSINH(IMASINH("1.5-0.7i")))')).toBeCloseTo(1.5, 9);
    expect(evalNum('=IMAGINARY(IMSINH(IMASINH("1.5-0.7i")))')).toBeCloseTo(-0.7, 9);
    expect(evalNum('=IMREAL(IMCOSH(IMACOSH("-2+0.5i")))')).toBeCloseTo(-2, 9);
    expect(evalNum('=IMAGINARY(IMCOSH(IMACOSH("-2+0.5i")))')).toBeCloseTo(0.5, 9);
    expect(evalNum('=IMREAL(IMTANH(IMATANH("0.4+0.8i")))')).toBeCloseTo(0.4, 9);
    expect(evalNum('=IMAGINARY(IMTANH(IMATANH("0.4+0.8i")))')).toBeCloseTo(0.8, 9);

    // Branch cuts & poles
    expect(evalNum('=IMREAL(IMACOSH("-2"))')).toBeCloseTo(Math.acosh(2), 10);
    expect(evalNum('=IMAGINARY(IMACOSH("-2"))')).toBeCloseTo(Math.PI, 10);
    expect(evalErr('=IMATANH("1")')).toBe("#NUM!");
    expect(evalErr('=IMATANH("-1")')).toBe("#NUM!");
  });

  test("Black-Scholes Exotic Quant Suite (OPT_PROB_INMONEY, OPT_PROB_HIT, OPT_TOUCH, OPT_BARRIER)", () => {
    // 1. OPT_PROB_INMONEY: S=100, vol=0.2, drift=0.05, T=1, K=100 call => Phi((0.05 - 0.02)/0.2) = Phi(0.15)
    expect(evalNum('=OPT_PROB_INMONEY(100, 0.2, 0.05, 1, 0, 0, 100, "c")')).toBeCloseTo(0.55961769, 6);
    expect(evalNum("=OPT_PROB_INMONEY(100, 0.2, 0.05, 1, 80, 120)")).toBeGreaterThan(0.65);

    // 2. OPT_PROB_HIT: reflection principle for zero-drift symmetric barrier
    const pHitUpper = evalNum("=OPT_PROB_HIT(100, 0.2, 0.02, 1, 0, 120)");
    expect(pHitUpper).toBeGreaterThan(0.3);
    expect(pHitUpper).toBeLessThan(0.5);
    expect(evalNum("=OPT_PROB_HIT(100, 0.2, 0.05, 1, 105, 0)")).toBe(1); // Already breached!

    // 3. OPT_TOUCH: One-Touch + No-Touch === exp(-r*T) exactly!
    const oneTouch = evalNum('=OPT_TOUCH(100, 0.2, 0.05, 0.01, 1, 0, 120, "d", "i", "c")');
    const noTouch = evalNum('=OPT_TOUCH(100, 0.2, 0.05, 0.01, 1, 0, 120, "d", "o", "c")');
    expect(oneTouch + noTouch).toBeCloseTo(Math.exp(-0.05), 10);

    // 4. OPT_BARRIER: Down-and-In + Down-and-Out === Vanilla BS Call (Reiner-Rubinstein exact parity!)
    const vanillaCall = evalNum('=OPT_BARRIER(100, 0.2, 0.05, 0, 1, 100, 0, 0, 0, "c", "o", "c")');
    expect(vanillaCall).toBeCloseTo(10.45058357, 5);
    const downOut = evalNum('=OPT_BARRIER(100, 0.2, 0.05, 0, 1, 100, 85, 0, 0, "c", "o", "c")');
    const downIn = evalNum('=OPT_BARRIER(100, 0.2, 0.05, 0, 1, 100, 85, 0, 0, "c", "i", "c")');
    expect(downOut + downIn).toBeCloseTo(vanillaCall, 8);
    expect(downOut).toBeGreaterThan(0);
    expect(downIn).toBeGreaterThan(0);
    // Delta of vanilla call = N(d1) ≈ 0.6368
    const delta = evalNum('=OPT_BARRIER(100, 0.2, 0.05, 0, 1, 100, 0, 0, 0, "c", "o", "c", "d")');
    expect(delta).toBeCloseTo(0.63683, 3);
    // Prefix stripping of Calc Add-in prefix
    expect(evalNum('=COM.SUN.STAR.SHEET.ADDIN.PRICINGFUNCTIONS.OPT_PROB_HIT(100, 0.2, 0.02, 1, 0, 120)')).toBeCloseTo(
      pHitUpper,
      10,
    );
  });

  test("Commercial Engine #15: ASC 740 / IAS 12 Income Tax Provision, ETR Bridge, DTA/VA/DTL, NOL & FIN 48 UTB + 15-Pillar Deal-Room + CLI", async () => {
    // Clean institutional multi-year ASC 740 tax workpaper ($ in millions)
    const cleanBytes = buildCleanXlsxBytes([
      {
        name: "ASC740_Tax_Provision",
        rows: [
          ["Meridian Cloud Inc. — ASC 740 Income Tax Provision ($ in millions)", ""],
          [],
          ["Line Item", "FY2024", "FY2025"],
          ["Pre-Tax Income (EBT)", 100, 120],
          ["Current Tax Expense - Federal", 15, 18],
          ["Current Tax Expense - State", 4, 5],
          ["Current Tax Expense - Foreign", 2, 3],
          ["Total Current Tax Expense", { formula: "=SUM(B5:B7)", cachedValue: 21 }, { formula: "=SUM(C5:C7)", cachedValue: 26 }],
          ["Deferred Tax Expense - Federal", -2, -3],
          ["Deferred Tax Expense - State", -1, -1],
          ["Total Deferred Tax Expense", { formula: "=SUM(B9:B10)", cachedValue: -3 }, { formula: "=SUM(C9:C10)", cachedValue: -4 }],
          ["Total Income Tax Provision", { formula: "=B8+B11", cachedValue: 18 }, { formula: "=C8+C11", cachedValue: 22 }],
          ["Effective Tax Rate (ETR %)", { value: 0.18, styleIdx: 2 }, { value: 22 / 120, styleIdx: 2 }],
          [],
          ["Rate Reconciliation ($)", "", ""],
          ["Federal Statutory Tax Rate (%)", { value: 0.21, styleIdx: 2 }, { value: 0.21, styleIdx: 2 }],
          ["Expected Tax at Statutory Rate ($)", { formula: "=B4*B16", cachedValue: 21 }, { formula: "=C4*C16", cachedValue: 25.2 }],
          ["State and Local Income Taxes ($)", 3, 4],
          ["R&D Tax Credits ($)", -4, -5],
          ["SBC Excess Tax Benefit ($)", -2.5, -2.7],
          ["Non-Deductible Expenses ($)", 0.5, 0.5],
          [],
          ["Deferred Tax Assets & Liabilities (DTA / DTL)", "", ""],
          ["Beginning Net DTA/(DTL)", 10, 13],
          ["Gross DTA", 30, 35],
          ["Valuation Allowance", -8, -9],
          ["Net DTA", { formula: "=B25+B26", cachedValue: 22 }, { formula: "=C25+C26", cachedValue: 26 }],
          ["Gross DTL", -9, -9],
          ["Ending Net DTA/(DTL)", { formula: "=B27+B28", cachedValue: 13 }, { formula: "=C27+C28", cachedValue: 17 }],
          [],
          ["NOL Carryforward Rollforward", "", ""],
          ["Beginning NOL", 50, 40],
          ["NOL Generated", 0, 0],
          ["NOL Utilized", -10, -15],
          ["Ending NOL", { formula: "=B32+B33+B34", cachedValue: 40 }, { formula: "=C32+C33+C34", cachedValue: 25 }],
          ["Taxable Income Before NOL", 20, 25],
          [],
          ["FIN 48 Unrecognized Tax Benefits (UTB)", "", ""],
          ["Beginning UTB", 5, 6],
          ["Current Year Additions", 1.5, 2],
          ["Settlements", -0.5, -1],
          ["Ending UTB", { formula: "=B39+B40+B41", cachedValue: 6 }, { formula: "=C39+C40+C41", cachedValue: 7 }],
        ],
      },
    ]);

    const cleanWb = await parseXlsxBytes(cleanBytes, "clean_tax_asc740.xlsx");
    const cleanRep = runTaxProvisionAudit({ xlsxModel: cleanWb });
    expect(cleanRep.overallStatus).toBe("PASS");
    expect(cleanRep.failCount).toBe(0);
    expect(cleanRep.warningCount).toBe(0);
    expect(cleanRep.passCount).toBeGreaterThanOrEqual(20);
    expect(cleanRep.metrics.latestTotalTaxProvision).toBe(22_000_000);
    expect(cleanRep.metrics.latestNetDtaDtl).toBe(17_000_000);
    expect(cleanRep.metrics.latestEndingNol).toBe(25_000_000);
    expect(cleanRep.metrics.latestEndingUtb).toBe(7_000_000);

    // 15+ Pillar Deal-Room integration & weights sum strictly to 100%!
    const drRep = runExecutiveDiligenceSuite({ xlsxModel: cleanWb });
    expect(drRep.pillars.length).toBeGreaterThanOrEqual(15);
    expect(drRep.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const taxPillar = drRep.pillars.find((p) => p.id === "TAX_ASC740")!;
    expect(taxPillar.status).toBe("PASS");
    expect(taxPillar.score).toBe(100);

    // Export Tax Audit .xlsx & Memo Markdown
    const expBytes = exportTaxProvisionAuditXlsx(cleanRep, { clientName: "Meridian Cloud" });
    const expWb = await parseXlsxBytes(expBytes, "tax_out.xlsx");
    expect(expWb.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Tax_Audit", "_Crossfoot_Tax_Schedule"]);
    const memo = buildTaxProvisionMemoMarkdown(cleanRep, { clientName: "Meridian Cloud" });
    expect(memo).toContain("ASC 740 / IAS 12");
    expect(memo).toContain("Effective Tax Rate");

    // Non-tax 3-statement exclusion: plain P&L with EBT + Income Tax Expense MUST return INCOMPLETE (0 false positives!)
    const plainPnlBytes = buildCleanXlsxBytes([
      {
        name: "Income_Statement",
        rows: [
          ["Line Item", "FY2024", "FY2025"],
          ["Revenue", 500, 600],
          ["Pre-Tax Income", 100, 120],
          ["Income Tax Expense", 21, 25],
          ["Net Income", 79, 95],
        ],
      },
    ]);
    const plainPnlWb = await parseXlsxBytes(plainPnlBytes, "plain_pnl.xlsx");
    expect(runTaxProvisionAudit({ xlsxModel: plainPnlWb }).overallStatus).toBe("INCOMPLETE");

    // Broken ASC 740 schedule: bad provision sum, ETR mismatch, VA > Gross DTA, BS/P&L deferred tax mismatch, TCJA 80% NOL warning!
    const badBytes = buildCleanXlsxBytes([
      {
        name: "ASC740_Broken",
        rows: [
          ["ASC 740 Tax Provision ($ in millions)", ""],
          [],
          ["Line Item", "FY2025"],
          ["Pre-Tax Income (EBT)", 100],
          ["Total Current Tax Expense", 20],
          ["Total Deferred Tax Expense", 5],
          ["Total Income Tax Provision", 22], // Wrong! 20 + 5 = 25, not 22!
          ["Effective Tax Rate (ETR %)", { value: 0.19, styleIdx: 2 }], // Wrong! 22/100 = 22%, not 19%!
          ["Federal Statutory Tax Rate (%)", { value: 0.21, styleIdx: 2 }],
          ["R&D Tax Credits ($)", -1], // 21 - 1 = 20 != 22!
          ["Gross DTA", 10],
          ["Valuation Allowance", -12], // Domain breach! VA (12) > Gross DTA (10)!
          ["Net DTA", -2],
          ["Beginning Net DTA/(DTL)", 15],
          ["Ending Net DTA/(DTL)", 14], // Wrong! 15 - 5 = 10, not 14!
          ["Beginning NOL", 50],
          ["NOL Utilized", -18], // 18 / 20 = 90% > 80% TCJA cap -> WARNING!
          ["Ending NOL", 32],
          ["Taxable Income Before NOL", 20],
        ],
      },
    ]);
    const badWb = await parseXlsxBytes(badBytes, "bad_tax.xlsx");
    const badRep = runTaxProvisionAudit({ xlsxModel: badWb });
    expect(badRep.overallStatus).toBe("FAIL");
    expect(badRep.checks.some((c) => c.kind === "TOTAL_TAX_PROVISION_SUM" && c.status === "FAIL")).toBe(true);
    expect(badRep.checks.some((c) => c.kind === "EFFECTIVE_TAX_RATE_PROOF" && c.status === "FAIL")).toBe(true);
    expect(badRep.checks.some((c) => c.kind === "STATUTORY_TO_ETR_RATE_REC" && c.status === "FAIL")).toBe(true);
    expect(badRep.checks.some((c) => c.kind === "DTA_VALUATION_ALLOWANCE_NET_PROOF" && c.status === "FAIL")).toBe(true);
    expect(badRep.checks.some((c) => c.kind === "DEFERRED_TAX_ROLLFORWARD" && c.status === "FAIL")).toBe(true);
    expect(badRep.checks.some((c) => c.kind === "NOL_CARRYFORWARD_ROLLFORWARD" && c.status === "WARNING")).toBe(true);

    // CLI `crossfoot tax` end-to-end
    const dir = mkdtempSync(join(tmpdir(), "cf-tax-cli-"));
    try {
      const cleanPath = join(dir, "clean_tax.xlsx");
      const badPath = join(dir, "bad_tax.xlsx");
      const outXlsx = join(dir, "audit.xlsx");
      const outMemo = join(dir, "memo.md");
      writeFileSync(cleanPath, cleanBytes);
      writeFileSync(badPath, badBytes);

      const okCode = await runCli(["tax", cleanPath, "--out-xlsx", outXlsx, "--out-memo", outMemo, "--fail-on-red"]);
      expect(okCode).toBe(0);
      expect(existsSync(outXlsx)).toBe(true);
      expect(existsSync(outMemo)).toBe(true);

      const failCode = await runCli(["tax", badPath, "--fail-on-red", "--json"]);
      expect(failCode).toBe(2);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("Web Studio v3.7.0 DOM & Strict CSP Invariants (#tax-panel, 15-pillar Deal-Room, ZERO inline style=, ZERO innerHTML)", () => {
    const html = readFileSync(join(import.meta.dir, "../../apps/web/public/index.html"), "utf-8");
    const mainTs = readFileSync(join(import.meta.dir, "../../apps/web/src/main.ts"), "utf-8");
    expect(html).toMatch(/Crossfoot v(?:[3-9]|[1-9]\d+)\./);
    expect(html).toContain('id="open-tax-btn"');
    expect(html).toContain('id="tax-panel"');
    expect(html).toContain('id="tax-summary-grid"');
    expect(html).toContain('id="tax-checks-tbody"');
    expect(html).toMatch(/(?:1[5-9]|[2-9]\d) Pillars/);
    expect(html).not.toMatch(/\sstyle\s*=/i);
    expect(mainTs).not.toMatch(/\.innerHTML\s*=/);
    expect(mainTs).toContain("recomputeAndRenderTaxPanel");
  });
});
