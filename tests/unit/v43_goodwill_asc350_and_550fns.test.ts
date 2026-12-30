import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  buildGoodwillAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runGoodwillAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportGoodwillAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v4.3.0 — ASC 350-20 / IAS 36 Goodwill & Indefinite-Lived Intangibles Impairment Engine, 21-Pillar Deal-Room & 550 Canonical Functions (+10 New)", () => {
  test("Institutional ASC 350-20 / IAS 36 Goodwill audit verifies Rollforward, Gross-to-Net, IAS 36 Recoverable Amount, Headroom, Impairment Cap, DCF, Indefinite Intangibles, 21-Pillar Deal-Room & CLI", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^(?:[4-9]|[1-9]\d+)\.\d+\.\d+/);

    // 1. Clean 2-period Goodwill Rollforward + IAS 36 Recoverable Amount + Headroom + Impairment Cap + DCF + Indefinite Intangibles
    const cleanBytes = buildCleanXlsxBytes([
      {
        name: "Goodwill_ASC350",
        rows: [
          ["ASC 350-20 / IAS 36 Goodwill & Impairment Schedule (USD in millions)", "FY 2024", "FY 2025"],
          ["Goodwill Rollforward", "", ""],
          ["Beginning Goodwill", 500, 620],
          ["Acquisitions", 150, 40],
          ["Disposals", -20, 0],
          ["Goodwill Impairment Loss", 0, -50],
          ["Measurement Period Adjustments", -5, 5],
          ["FX Translation", -5, 10],
          ["Ending Goodwill", 620, 625],
          ["Gross Goodwill", 620, 675],
          ["Accumulated Impairment", 0, -50],
          ["", "", ""],
          ["Reporting Unit Quantitative Impairment Test", "", ""],
          ["Allocated Goodwill", 620, 200],
          ["Carrying Amount", 1000, 950],
          ["PV of Projected Cash Flows", 600, 400],
          ["PV of Terminal Value", 700, 500],
          ["Value in Use", 1300, 900],
          ["Fair Value Less Costs of Disposal", 1250, 880],
          ["Recoverable Amount", 1300, 900],
          ["Headroom", 300, -50],
          ["Headroom %", { value: 0.30, styleIdx: 2 }, { value: -50 / 950, styleIdx: 2 }],
          ["WACC", { value: 0.095, styleIdx: 2 }, { value: 0.10, styleIdx: 2 }],
          ["Terminal Growth Rate", { value: 0.025, styleIdx: 2 }, { value: 0.025, styleIdx: 2 }],
          ["", "", ""],
          ["Indefinite-Lived Intangibles", "", ""],
          ["Indefinite-Lived Intangible Carrying Amount", 100, 100],
          ["Indefinite-Lived Intangible Fair Value", 120, 85],
          ["Indefinite-Lived Intangible Impairment", 0, 15],
        ],
      },
    ]);
    const cleanModel = await parseXlsxBytes(cleanBytes, "goodwill_clean.xlsx");
    const cleanRep = runGoodwillAudit({ xlsxModel: cleanModel });
    expect(cleanRep.overallStatus).toBe("PASS");
    expect(cleanRep.failCount).toBe(0);
    expect(cleanRep.warningCount).toBe(0);
    expect(cleanRep.passCount).toBeGreaterThanOrEqual(16);
    expect(cleanRep.metrics.latestEndGoodwill).toBeCloseTo(625e6, 2);
    expect(cleanRep.metrics.latestImpairmentLoss).toBeCloseTo(50e6, 2);

    // 21-Pillar IC Deal-Room integration & 100% normalized weights!
    const dr = runExecutiveDiligenceSuite({ xlsxModel: cleanModel });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(21);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const gwPillar = dr.pillars.find((p) => p.id === "GOODWILL_ASC350");
    expect(gwPillar).toBeDefined();
    expect(gwPillar!.status).toBe("PASS");
    expect(gwPillar!.score).toBe(100);

    // XLSX export with live =COUNTIF & Memo
    const expBytes = exportGoodwillAuditXlsx(cleanRep, { clientName: "Apex Global Holdings" });
    const expModel = await parseXlsxBytes(expBytes, "exp_gw.xlsx");
    expect(expModel.sheets.map((s) => s.name)).toContain("_Crossfoot_Goodwill_Audit");
    expect(expModel.sheets.map((s) => s.name)).toContain("_Crossfoot_Goodwill_Sched");
    expect(expModel.sheets[0]!.cells.get("B2")!.evaluatedValue).toBe(cleanRep.passCount);
    const memo = buildGoodwillAuditMemoMarkdown(cleanRep, { clientName: "Apex Global Holdings" });
    expect(memo).toContain("ASC 350-20 / IAS 36");
    expect(memo).toContain("Apex Global Holdings");

    // 2. Broken Goodwill Impairment Test (Impairment exceeds Allocated Goodwill cap + Gordon Growth g >= WACC + Narrow Headroom Warning + Rollforward Break!)
    const brokenBytes = buildCleanXlsxBytes([
      {
        name: "Goodwill_Broken",
        rows: [
          ["ASC 350-20 Impairment Test", "North America RU", "EMEA RU"],
          ["Beginning Goodwill", 200, 100],
          ["Acquisitions", 50, 0],
          ["Ending Goodwill", 290, 100], // NA break (expected 250)!
          ["Allocated Goodwill", 100, 100],
          ["Carrying Amount", 500, 400],
          ["Fair Value", 350, 420], // NA deficit = 150, capped at 100 GW! EMEA headroom = +20 (5% < 10% warning!)
          ["Goodwill Impairment Loss", 150, 0], // NA FAIL: exceeded 100 allocated goodwill cap!
          ["WACC", { value: 0.08, styleIdx: 2 }, { value: 0.09, styleIdx: 2 }],
          ["Terminal Growth Rate", { value: 0.09, styleIdx: 2 }, { value: 0.025, styleIdx: 2 }], // NA FAIL: g >= WACC!
        ],
      },
    ]);
    const brokenRep = runGoodwillAudit({ xlsxModel: await parseXlsxBytes(brokenBytes, "broken_gw.xlsx") });
    expect(brokenRep.overallStatus).toBe("FAIL");
    expect(brokenRep.checks.some((c) => c.kind === "GW_ROLLFORWARD_PROOF" && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.kind === "GW_IMPAIRMENT_CHARGE_PROOF" && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.title.includes("Gordon Growth Convergence") && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.title.includes("Narrow Headroom") && c.status === "WARNING")).toBe(true);

    // 3. CLI `crossfoot goodwill` round-trip
    const dir = mkdtempSync(join(tmpdir(), "cf-v43-gw-"));
    try {
      const inClean = join(dir, "clean.xlsx");
      const inBroken = join(dir, "broken.xlsx");
      const outXlsx = join(dir, "out.xlsx");
      const outMemo = join(dir, "out.md");
      writeFileSync(inClean, cleanBytes);
      writeFileSync(inBroken, brokenBytes);
      expect(await runCli(["goodwill", inClean, "--out-xlsx", outXlsx, "--out-memo", outMemo, "--fail-on-red"])).toBe(0);
      expect(await runCli(["goodwill", inBroken, "--json", "--fail-on-red"])).toBe(2);
      expect(readFileSync(outMemo, "utf-8")).toContain("ASC 350-20 / IAS 36");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("All 10 new v4.3.0 canonical ODF/Calc/Excel functions evaluate accurately (540 -> 550 Functions MILESTONE!)", () => {
    const ctx = {
      currentSheet: "S",
      getCellValue: () => ({ status: "OK" as const, value: null }),
    };

    // 1. G_DURATION === PDURATION
    expect(Number(evaluateFormula("=G_DURATION(0.05, 1000, 2000)", ctx).value)).toBeCloseTo(Math.log(2) / Math.log(1.05), 10);
    // 2. EFFECT_ADD === EFFECT
    expect(Number(evaluateFormula("=EFFECT_ADD(0.08, 12)", ctx).value)).toBeCloseTo(Math.pow(1 + 0.08 / 12, 12) - 1, 10);
    // 3. NOMINAL_ADD === NOMINAL
    expect(Number(evaluateFormula("=NOMINAL_ADD(EFFECT_ADD(0.08, 12), 12)", ctx).value)).toBeCloseTo(0.08, 10);
    // 4. GCD_ADD === GCD
    expect(evaluateFormula("=GCD_ADD(48, 18, 30)", ctx).value).toBe(6);
    // 5. LCM_ADD === LCM
    expect(evaluateFormula("=LCM_ADD(4, 6, 15)", ctx).value).toBe(60);
    // 6. WEEKNUM_ADD === WEEKNUM
    expect(evaluateFormula("=WEEKNUM_ADD(DATE(2025,1,1), 1)", ctx).value).toBe(1);
    expect(evaluateFormula("=WEEKNUM_ADD(DATE(2025,1,8), 1)", ctx).value).toBe(2);
    // 7. WEEKNUM_OOO (mode=1 Sunday start, mode=2 ISO Monday start)
    expect(evaluateFormula("=WEEKNUM_OOO(DATE(2025,1,1), 1)", ctx).value).toBe(1);
    expect(evaluateFormula("=WEEKNUM_OOO(DATE(2025,1,1), 2)", ctx).value).toBe(1);
    expect(evaluateFormula("=WEEKNUM_OOO(DATE(2025,1,5), 1)", ctx).value).toBe(2);
    expect(evaluateFormula("=WEEKNUM_OOO(DATE(2025,1,5), 2)", ctx).value).toBe(1);
    // 8. ISO.WEEKNUM === ISOWEEKNUM
    expect(evaluateFormula("=ISO.WEEKNUM(DATE(2025,1,1))", ctx).value).toBe(1);
    // 9. LEGACY.CHIDIST === CHISQ.DIST.RT
    expect(Number(evaluateFormula("=LEGACY.CHIDIST(18.307, 10)", ctx).value)).toBeCloseTo(
      Number(evaluateFormula("=CHISQ.DIST.RT(18.307, 10)", ctx).value),
      10,
    );
    // 10. LEGACY.CHIINV === CHISQ.INV.RT
    expect(Number(evaluateFormula("=LEGACY.CHIINV(0.05, 10)", ctx).value)).toBeCloseTo(18.307038053275146, 6);
  });

  test("Web Studio v4.3.0 DOM & Strict CSP Invariants (#open-goodwill-btn, #goodwill-panel, 21-Pillar Deal-Room, ZERO inline style=, ZERO innerHTML)", () => {
    const html = readFileSync("apps/web/public/index.html", "utf-8");
    const mainTs = readFileSync("apps/web/src/main.ts", "utf-8");
    expect(html).toContain('id="open-goodwill-btn"');
    expect(html).toContain('id="goodwill-panel"');
    expect(html).toContain('id="goodwill-summary-grid"');
    expect(html).toContain('id="goodwill-checks-tbody"');
    expect(html).toMatch(/(?:2[1-9]|[3-9]\d) Pillars/);
    expect(html).not.toMatch(/\bstyle=/);
    expect(mainTs).not.toMatch(/\.innerHTML\s*=/);
  });
});
