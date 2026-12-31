import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  buildPensionAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runPensionAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportPensionAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v4.2.0 — ASC 715 / IAS 19 Defined Benefit Pension & OPEB Engine, 20-Pillar Deal-Room & 540 Canonical Functions (+10 New)", () => {
  test("Institutional ASC 715 / IAS 19 Pension & OPEB audit verifies PBO, Plan Assets, Funded Status, NPBC, 10% Corridor, 20-Pillar Deal-Room & CLI", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^(?:[4-9]|[1-9]\d+)\.\d+\.\d+/);

    // 1. Clean 2-period ASC 715 Defined Benefit Pension disclosure (USD in millions)
    const cleanBytes = buildCleanXlsxBytes([
      {
        name: "Pension_ASC715",
        rows: [
          ["ASC 715 Defined Benefit Pension Plan (USD in millions)", "FY 2024", "FY 2025"],
          ["Change in Projected Benefit Obligation", "", ""],
          ["Beginning PBO", 1000, 1080],
          ["Service Cost", 60, 65],
          ["Interest Cost", 50, 54],
          ["Plan Amendments", 10, 0],
          ["Actuarial Loss/(Gain)", 20, -15],
          ["Benefits Paid", -60, -64],
          ["Ending PBO", 1080, 1120],
          ["", "", ""],
          ["Change in Fair Value of Plan Assets", "", ""],
          ["Beginning Plan Assets", 850, 920],
          ["Actual Return on Plan Assets", 80, 95],
          ["Employer Contributions", 50, 55],
          ["Benefits Paid", -60, -64],
          ["Ending Plan Assets", 920, 1006],
          ["", "", ""],
          ["Funded Status", -160, -114],
          ["Funded Ratio", { value: 920 / 1080, styleIdx: 2 }, { value: 1006 / 1120, styleIdx: 2 }],
          ["Net Pension Liability", 160, 114],
          ["", "", ""],
          ["Net Periodic Benefit Cost", "", ""],
          ["Expected Return on Plan Assets", -59.5, -64.4],
          ["Amortization of Prior Service Cost", 4, 4],
          ["Amortization of Actuarial Loss", 5.5, 6.4],
          ["Net Periodic Benefit Cost", 60, 65],
          ["", "", ""],
          ["Actuarial Assumptions", "", ""],
          ["Discount Rate", { value: 0.05, styleIdx: 2 }, { value: 0.05, styleIdx: 2 }],
          ["Expected Return on Plan Assets Rate", { value: 0.07, styleIdx: 2 }, { value: 0.07, styleIdx: 2 }],
          ["Rate of Compensation Increase", { value: 0.03, styleIdx: 2 }, { value: 0.03, styleIdx: 2 }],
          ["Unrecognized Actuarial Loss", 140, 150],
          ["10% Corridor", 100, 108],
          ["Corridor Excess", 40, 42],
          ["Average Remaining Service Life", 10, 10],
        ],
      },
    ]);
    const cleanModel = await parseXlsxBytes(cleanBytes, "pension_clean.xlsx");
    const cleanRep = runPensionAudit({ xlsxModel: cleanModel });
    expect(cleanRep.overallStatus).toBe("PASS");
    expect(cleanRep.failCount).toBe(0);
    expect(cleanRep.warningCount).toBe(0);
    expect(cleanRep.passCount).toBeGreaterThanOrEqual(16);
    expect(cleanRep.metrics.latestEndPbo).toBeCloseTo(1120e6, 2);
    expect(cleanRep.metrics.latestEndPlanAssets).toBeCloseTo(1006e6, 2);
    expect(cleanRep.metrics.latestFundedStatus).toBeCloseTo(-114e6, 2);
    expect(cleanRep.metrics.latestFundedRatioPct).toBeCloseTo(1006 / 1120, 4);
    expect(cleanRep.metrics.latestNetPeriodicBenefitCost).toBeCloseTo(65e6, 2);

    // 20-Pillar IC Deal-Room integration & 100% normalized weights!
    const dr = runExecutiveDiligenceSuite({ xlsxModel: cleanModel });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(20);
    const totalWeight = dr.pillars.reduce((acc, p) => acc + p.weight, 0);
    expect(totalWeight).toBe(100);
    const penPillar = dr.pillars.find((p) => p.id === "PENSION_ASC715");
    expect(penPillar).toBeDefined();
    expect(penPillar!.status).toBe("PASS");
    expect(penPillar!.score).toBe(100);

    // XLSX export with live =COUNTIF + 0.00% formatting + memo
    const expBytes = exportPensionAuditXlsx(cleanRep, { clientName: "Apex Industrial Corp" });
    const expModel = await parseXlsxBytes(expBytes, "exp_pension.xlsx");
    expect(expModel.sheets.map((s) => s.name)).toContain("_Crossfoot_Pension_Audit");
    expect(expModel.sheets.map((s) => s.name)).toContain("_Crossfoot_Pension_Schedule");
    const passFormulaCell = expModel.sheets[0]!.cells.get("B2")!;
    expect(passFormulaCell.formula).toContain("COUNTIF");
    expect(passFormulaCell.evaluatedValue).toBe(cleanRep.passCount);
    const memo = buildPensionAuditMemoMarkdown(cleanRep, { clientName: "Apex Industrial Corp" });
    expect(memo).toContain("ASC 715 / IAS 19");
    expect(memo).toContain("Apex Industrial Corp");

    // 2. Broken ASC 715 model catches PBO break, Plan Assets break, Funded Status break, NPBC break & Corridor break!
    const brokenBytes = buildCleanXlsxBytes([
      {
        name: "Pension_Broken",
        rows: [
          ["ASC 715 Pension Plan", "FY 2025"],
          ["Change in Projected Benefit Obligation", ""],
          ["Beginning PBO", 1000],
          ["Service Cost", 60],
          ["Interest Cost", 50],
          ["Benefits Paid", -40],
          ["Ending PBO", 1100], // should be 1070 (+30 break!)
          ["", ""],
          ["Change in Fair Value of Plan Assets", ""],
          ["Beginning Plan Assets", 900],
          ["Actual Return on Plan Assets", 70],
          ["Employer Contributions", 30],
          ["Benefits Paid", -40],
          ["Ending Plan Assets", 940], // should be 960 (-20 break!)
          ["", ""],
          ["Funded Status", -100], // should be 940 - 1100 = -160!
          ["Expected Return on Plan Assets", -60],
          ["Net Periodic Benefit Cost", 80], // should be 60 + 50 - 60 = 50!
          ["Discount Rate", { value: 0.30, styleIdx: 2 }], // out of bounds > 25%!
          ["10% Corridor", 150], // should be 100!
        ],
      },
    ]);
    const brokenRep = runPensionAudit({ xlsxModel: await parseXlsxBytes(brokenBytes, "broken_pension.xlsx") });
    expect(brokenRep.overallStatus).toBe("FAIL");
    expect(brokenRep.failCount).toBeGreaterThanOrEqual(6);
    expect(brokenRep.checks.some((c) => c.kind === "PENSION_PBO_ROLLFORWARD_PROOF" && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.kind === "PENSION_PLAN_ASSETS_ROLLFORWARD_PROOF" && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.kind === "PENSION_FUNDED_STATUS_PROOF" && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.kind === "PENSION_NPBC_PROOF" && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.kind === "PENSION_CORRIDOR_AND_ASSUMPTIONS_PROOF" && c.status === "FAIL")).toBe(true);

    // 3. CLI `crossfoot pension` round-trip (--json, --out-xlsx, --out-memo, --fail-on-red)
    const dir = mkdtempSync(join(tmpdir(), "cf-v42-pen-"));
    try {
      const inClean = join(dir, "clean.xlsx");
      const inBroken = join(dir, "broken.xlsx");
      const outXlsx = join(dir, "out.xlsx");
      const outMemo = join(dir, "out.md");
      writeFileSync(inClean, cleanBytes);
      writeFileSync(inBroken, brokenBytes);
      expect(await runCli(["pension", inClean, "--out-xlsx", outXlsx, "--out-memo", outMemo, "--fail-on-red"])).toBe(0);
      expect(await runCli(["pension", inBroken, "--json", "--fail-on-red"])).toBe(2);
      expect(readFileSync(outMemo, "utf-8")).toContain("ASC 715 / IAS 19");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("All 10 new v4.2.0 canonical Google Sheets & ODF/Calc functions evaluate accurately (530 -> 540 Functions!)", () => {
    const grid = new Map<string, number | string>([
      ["S!A1", 10],
      ["S!A2", 20],
      ["S!A3", 30],
      ["S!A4", 40],
      ["S!A5", 100],
      // Timeline 1..8 and multiplicative seasonal series (period 4: ~0.8, 1.0, 1.2, 1.0 around linear trend)
      ["S!B1", 1], ["S!C1", 80],
      ["S!B2", 2], ["S!C2", 110],
      ["S!B3", 3], ["S!C3", 144],
      ["S!B4", 4], ["S!C4", 130],
      ["S!B5", 5], ["S!C5", 112],
      ["S!B6", 6], ["S!C6", 150],
      ["S!B7", 7], ["S!C7", 192],
      ["S!B8", 8], ["S!C8", 170],
    ]);
    const ctx = {
      currentSheet: "S",
      getCellValue: (sh: string, c: number, r: number) => {
        const col = String.fromCharCode(64 + c);
        const v = grid.get(`${sh}!${col}${r}`);
        return { status: "OK" as const, value: v ?? null };
      },
    };

    // 1. ISEMAIL
    expect(evaluateFormula('=ISEMAIL("audit.partner@big4-firm.com")', ctx).value).toBe(true);
    expect(evaluateFormula('=ISEMAIL("user+tag@sub.domain.co.uk")', ctx).value).toBe(true);
    expect(evaluateFormula('=ISEMAIL("bad..dots@example.com")', ctx).value).toBe(false);
    expect(evaluateFormula('=ISEMAIL("missing-tld@localhost")', ctx).value).toBe(false);
    expect(evaluateFormula("=ISEMAIL(1/0)", ctx).value).toBe(false);

    // 2. EPOCHTODATE (seconds, ms, us -> Excel serial date)
    expect(evaluateFormula("=EPOCHTODATE(0)", ctx).value).toBe(25569); // 1970-01-01
    expect(evaluateFormula("=EPOCHTODATE(1735689600)", ctx).value).toBe(45658); // 2025-01-01
    expect(evaluateFormula("=EPOCHTODATE(1735689600000, 2)", ctx).value).toBe(45658);
    expect(evaluateFormula("=EPOCHTODATE(1735689600000000, 3)", ctx).value).toBe(45658);
    expect(evaluateFormula("=EPOCHTODATE(-1)", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=EPOCHTODATE(0, 4)", ctx).errorCode).toBe("#NUM!");

    // 3. ARRAYFORMULA
    const af = evaluateFormula("=ARRAYFORMULA(MULTIPLY(A1:A3, 2))", ctx);
    expect(af.status).toBe("OK");
    expect(af.matrix).toEqual([[20], [40], [60]]);
    const afRange = evaluateFormula("=ARRAYFORMULA(A1:A2)", ctx);
    expect(afRange.matrix).toEqual([[10], [20]]);

    // 4. SKEWP (ODF / Calc population skewness)
    const skp = evaluateFormula("=SKEWP(A1:A5)", ctx);
    const skDotP = evaluateFormula("=SKEW.P(A1:A5)", ctx);
    expect(skp.status).toBe("OK");
    expect(Number(skp.value)).toBeCloseTo(Number(skDotP.value), 10);

    // 5..7. FORECAST.ETS.ADD / PI.ADD / STAT.ADD
    const etsAdd = evaluateFormula("=FORECAST.ETS.ADD(9, C1:C8, B1:B8, 4)", ctx);
    const etsBase = evaluateFormula("=FORECAST.ETS(9, C1:C8, B1:B8, 4)", ctx);
    expect(etsAdd.status).toBe("OK");
    expect(Number(etsAdd.value)).toBeCloseTo(Number(etsBase.value), 10);

    const piAdd = evaluateFormula("=FORECAST.ETS.PI.ADD(9, C1:C8, B1:B8, 0.95, 4)", ctx);
    expect(piAdd.status).toBe("OK");
    expect(Number(piAdd.value)).toBeGreaterThanOrEqual(0);

    const statAddPeriod = evaluateFormula("=FORECAST.ETS.STAT.ADD(C1:C8, B1:B8, 9, 4)", ctx);
    expect(statAddPeriod.status).toBe("OK");
    expect(statAddPeriod.value).toBe(4);

    // 8..10. FORECAST.ETS.MULT / PI.MULT / STAT.MULT
    const etsMult = evaluateFormula("=FORECAST.ETS.MULT(9, C1:C8, B1:B8, 4)", ctx);
    expect(etsMult.status).toBe("OK");
    expect(Number(etsMult.value)).toBeGreaterThan(100);
    expect(Number(etsMult.value)).toBeLessThan(220);

    const piMult = evaluateFormula("=FORECAST.ETS.PI.MULT(9, C1:C8, B1:B8, 0.95, 4)", ctx);
    expect(piMult.status).toBe("OK");
    expect(Number(piMult.value)).toBeGreaterThanOrEqual(0);

    const statMultPeriod = evaluateFormula("=FORECAST.ETS.STAT.MULT(C1:C8, B1:B8, 9, 4)", ctx);
    expect(statMultPeriod.status).toBe("OK");
    expect(statMultPeriod.value).toBe(4);
  });

  test("Web Studio v4.2.0 DOM & Strict CSP Invariants (#open-pension-btn, #pension-panel, 20-Pillar Deal-Room, ZERO inline style=, ZERO innerHTML)", () => {
    const html = readFileSync("apps/web/public/index.html", "utf-8");
    const mainTs = readFileSync("apps/web/src/main.ts", "utf-8");
    expect(html).toContain('id="open-pension-btn"');
    expect(html).toContain('id="pension-panel"');
    expect(html).toContain('id="pension-summary-grid"');
    expect(html).toContain('id="pension-checks-tbody"');
    expect(html).toMatch(/\b\d{2,3}-Pillar Institutional IC Deal-Room/);
    expect(html).not.toMatch(/\bstyle=/);
    expect(mainTs).not.toMatch(/\.innerHTML\s*=/);
  });
});
