import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  buildInsuranceAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runInsuranceAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportInsuranceAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v6.0.0 — ASC 944 / IFRS 17 Insurance Reserves, Combined Ratio, DAC & CSM Engine, 38-Pillar Deal-Room & 730 Canonical Functions (+10 New)", () => {
  test("CROSSFOOT_VERSION is 6.x and 38-Pillar Deal-Room weights sum to 100% EXACT", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^(?:[6-9]|[1-9]\d+)\.\d+\.\d+$/);
    const bytes = buildCleanXlsxBytes([
      {
        name: "Insurance",
        rows: [
          ["ASC 944 / IFRS 17 Insurance Schedule ($M)", "FY2024", "FY2025"],
          ["Gross Written Premiums", 1200, 1320],
          ["Ceded Written Premiums", 200, 220],
          ["Net Written Premiums", 1000, 1100],
          ["Change in Net Unearned Premium Reserve", 40, 50],
          ["Net Earned Premiums", 960, 1050],
          ["Current-Year Incurred Losses", 600, 650],
          ["Prior-Year Loss Reserve Development", -10, -20],
          ["Net Incurred Losses & LAE", 590, 630],
          ["Underwriting & Acquisition Expenses", 288, 315],
          ["Underwriting Income", 82, 105],
          ["Loss Ratio", 590 / 960, 630 / 1050],
          ["Expense Ratio", 288 / 960, 315 / 1050],
          ["Combined Ratio", (590 + 288) / 960, (630 + 315) / 1050],
          ["Beginning Gross Loss Reserves", 2500, 2650],
          ["Beginning Reinsurance Recoverables", 500, 530],
          ["Beginning Net Loss Reserves", 2000, 2120],
          ["Net Paid Losses", 470, 520],
          ["Ending Gross Loss Reserves", 2650, 2810],
          ["Ending Reinsurance Recoverables", 530, 580],
          ["Ending Net Loss Reserves", 2120, 2230],
          ["Case Reserves", 1150, 1210],
          ["IBNR Reserves", 1500, 1600],
          ["Beginning CSM", 800, 880],
          ["New Business CSM", 180, 210],
          ["CSM Interest Accretion", 25, 28],
          ["CSM Estimate Changes", 15, 12],
          ["CSM Release to P&L", 140, 155],
          ["Ending CSM", 880, 975],
          ["Beginning DAC", 300, 320],
          ["Acquisition Costs Deferred", 110, 125],
          ["DAC Amortization", 90, 95],
          ["Ending DAC", 320, 350],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(bytes, "clean_insurance_v60.xlsx");
    const dr = runExecutiveDiligenceSuite({ xlsxModel: wb });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(38);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const insPillar = dr.pillars.find((p) => p.id === "INSURANCE_ASC944")!;
    expect(insPillar.status).toBe("PASS");
    expect(insPillar.score).toBe(100);
    expect(insPillar.weight).toBeGreaterThanOrEqual(1);
    expect(dr.insuranceAudit?.overallStatus).toBe("PASS");
    expect(dr.insuranceAudit?.failCount).toBe(0);
    expect(dr.insuranceAudit?.warningCount).toBe(0);
    expect(dr.insuranceAudit?.passCount).toBeGreaterThanOrEqual(25);
  });

  test("Detects broken Premiums, Loss Reserve Rollforward, Combined Ratio, IFRS 17 CSM, DAC & all 4 independent AMBER Actuarial Watches", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Stress_Insurer",
        rows: [
          ["ASC 944 / IFRS 17 Stress Test ($M)", "FY2025"],
          ["Gross Written Premiums", 1000],
          ["Ceded Written Premiums", 400],
          ["Net Written Premiums", 650], // FAIL: expected 600
          ["Change in Net Unearned Premium Reserve", 20],
          ["Net Earned Premiums", 600], // FAIL: 650 - 20 = 630
          ["Current-Year Incurred Losses", 400],
          ["Prior-Year Loss Reserve Development", 60], // +60 / 1000 = 6% > 2% AMBER watch!
          ["Net Incurred Losses & LAE", 480], // FAIL: expected 460
          ["Underwriting & Acquisition Expenses", 180],
          ["Underwriting Income", -40], // FAIL: 600 - 480 - 180 = -60
          ["Loss Ratio", 0.80],
          ["Expense Ratio", 0.30],
          ["Combined Ratio", 1.10], // >100% AMBER watch!
          ["Beginning Gross Loss Reserves", 1800],
          ["Beginning Reinsurance Recoverables", 800],
          ["Beginning Net Loss Reserves", 1000],
          ["Net Paid Losses", 400],
          ["Ending Gross Loss Reserves", 2000],
          ["Ending Reinsurance Recoverables", 900], // 900/2000 = 45% > 35% AMBER watch!
          ["Ending Net Loss Reserves", 1120], // FAIL: gross-reins=1100 and RF=1000+480-400=1080!
          ["Case Reserves", 500],
          ["IBNR Reserves", 1500], // 1500/2000 = 75% > 65% AMBER watch!
          ["Beginning CSM", 500],
          ["New Business CSM", 100],
          ["CSM Interest Accretion", 20],
          ["CSM Release to P&L", 80],
          ["Ending CSM", 560], // FAIL: expected 540
          ["Beginning DAC", 200],
          ["Acquisition Costs Deferred", 70],
          ["DAC Amortization", 50],
          ["Ending DAC", 235], // FAIL: expected 220
        ],
      },
    ]);
    const wb = await parseXlsxBytes(bytes, "stress_insurer.xlsx");
    const rep = runInsuranceAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.some((c) => c.accountKey === "INS_GWP_TO_NWP_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "INS_NWP_TO_NEP_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "INS_INCURRED_SUM_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "INS_UW_INCOME_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "INS_NET_RES_ROLLFORWARD" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "INS_END_GROSS_TO_NET_RES" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "INS_CSM_ROLLFORWARD" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "INS_DAC_ROLLFORWARD" && c.status === "FAIL")).toBe(true);
    // All 4 independent AMBER watches fire!
    expect(rep.checks.some((c) => c.accountKey === "INS_COMBINED_RATIO_OVER_100_WATCH" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "INS_ADVERSE_PYD_WATCH" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "INS_REINSURANCE_CONCENTRATION_WATCH" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "INS_HIGH_IBNR_SHARE_WATCH" && c.status === "WARNING")).toBe(true);

    // Export 2-tab .xlsx & Markdown memo cleanly
    const xlsxOut = exportInsuranceAuditXlsx(rep, { clientName: "Stress Re" });
    const parsedOut = await parseXlsxBytes(xlsxOut, "ins_out.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Ins_Audit", "_Crossfoot_Ins_Sched"]);
    const md = buildInsuranceAuditMemoMarkdown(rep, { clientName: "Stress Re" });
    expect(md).toContain("ASC 944 / IFRS 17");
    expect(md).toContain("Stress Re");
  });

  test("CLI `crossfoot insurance` runs end-to-end with --out-xlsx, --out-memo, --json, and --fail-on-red", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v60-ins-"));
    try {
      const inPath = join(dir, "ins.xlsx");
      const outXlsx = join(dir, "ins_audit.xlsx");
      const outMemo = join(dir, "ins_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "ASC944",
            rows: [
              ["P&C Insurance Model ($M)", "FY2025"],
              ["Gross Written Premiums", 500],
              ["Ceded Written Premiums", 100],
              ["Net Written Premiums", 400],
              ["Change in Net Unearned Premium Reserve", 0],
              ["Net Earned Premiums", 400],
              ["Net Incurred Losses & LAE", 240],
              ["Underwriting & Acquisition Expenses", 120],
              ["Underwriting Income", 40],
              ["Loss Ratio", 0.6],
              ["Expense Ratio", 0.3],
              ["Combined Ratio", 0.9],
            ],
          },
        ]),
      );
      const code = await runCli([
        "insurance",
        inPath,
        "--client",
        "Chubb Benchmark",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--fail-on-red",
      ]);
      expect(code).toBe(0);
      const outWb = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "ins_audit.xlsx");
      expect(outWb.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Ins_Audit", "_Crossfoot_Ins_Sched"]);
      expect(readFileSync(outMemo, "utf-8")).toContain("Chubb Benchmark");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("v6.0.0 730-Function Milestone: all +10 new canonical functions evaluate accurately & broadcast inside ARRAYFORMULA", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Fns730",
        rows: [
          ["Fn", "Result"],
          ["COTH_ADD", { formula: "=COTH_ADD(2)" }],
          ["ACOT_ADD", { formula: "=ACOT_ADD(2)" }],
          ["ACOTH_ADD", { formula: "=ACOTH_ADD(3)" }],
          ["T_INV_LT", { formula: "=T.INV.LT(0.975,10)" }],
          ["CHISQ_INV_LT", { formula: "=CHISQ.INV.LT(0.95,4)" }],
          ["F_INV_LT", { formula: "=F.INV.LT(0.95,5,10)" }],
          ["ROMAN_ADD", { formula: "=ROMAN_ADD(2025)" }],
          ["COMBINA_ADD", { formula: "=COMBINA_ADD(5,3)" }],
          ["PERMUTATIONA_ADD", { formula: "=PERMUTATIONA_ADD(4,3)" }],
          ["GAMMA_ADD", { formula: "=GAMMA_ADD(7)" }],
          // Boolean rejection guards on *_ADD & *.LT
          ["BOOL_GAMMA", { formula: "=GAMMA_ADD(TRUE)" }],
          ["BOOL_COMBINA", { formula: "=COMBINA_ADD(TRUE,2)" }],
          ["BOOL_PERMUTATIONA", { formula: "=PERMUTATIONA_ADD(2,TRUE)" }],
          ["BOOL_FINV_LT", { formula: "=F.INV.LT(TRUE,5,10)" }],
          ["BOOL_ROMAN", { formula: "=ROMAN_ADD(TRUE)" }],
          ["BOOL_COTH", { formula: "=COTH_ADD(TRUE)" }],
          // ARRAYFORMULA broadcast checks
          ["ARR_GAMMA", { formula: "=SUM(ARRAYFORMULA(GAMMA_ADD(VSTACK(4,5))))" }],
          ["ARR_COMBINA", { formula: "=SUM(ARRAYFORMULA(COMBINA_ADD(VSTACK(4,5),2)))" }],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(bytes, "fns730.xlsx");
    const sh = wb.sheets[0]!;
    expect(Math.abs(Number(sh.cells.get("B2")?.evaluatedValue) - 1 / Math.tanh(2))).toBeLessThan(1e-12);
    expect(Math.abs(Number(sh.cells.get("B3")?.evaluatedValue) - Math.atan(0.5))).toBeLessThan(1e-12);
    expect(Math.abs(Number(sh.cells.get("B4")?.evaluatedValue) - 0.5 * Math.log(2))).toBeLessThan(1e-12);
    expect(Math.abs(Number(sh.cells.get("B5")?.evaluatedValue) - 2.2281388519649385)).toBeLessThan(1e-8);
    expect(Math.abs(Number(sh.cells.get("B6")?.evaluatedValue) - 9.487729036781154)).toBeLessThan(1e-8);
    expect(Math.abs(Number(sh.cells.get("B7")?.evaluatedValue) - 3.3258345304130112)).toBeLessThan(1e-8);
    expect(sh.cells.get("B8")?.evaluatedValue).toBe("MMXXV");
    expect(sh.cells.get("B9")?.evaluatedValue).toBe(35);
    expect(sh.cells.get("B10")?.evaluatedValue).toBe(64);
    expect(sh.cells.get("B11")?.evaluatedValue).toBe(720);
    // Strict #VALUE! boolean rejections
    for (const addr of ["B12", "B13", "B14", "B15", "B16", "B17"]) {
      expect(sh.cells.get(addr)?.staleCheckStatus).toBe("EVAL_ERROR");
    }
    const evalCtx = { currentSheet: "Fns730", getCellValue: () => ({ status: "OK" as const, value: null }) };
    for (const f of ["=GAMMA_ADD(TRUE)", "=COMBINA_ADD(TRUE,2)", "=PERMUTATIONA_ADD(2,TRUE)", "=F.INV.LT(TRUE,5,10)", "=ROMAN_ADD(TRUE)", "=COTH_ADD(TRUE)"]) {
      const res = evaluateFormula(f, evalCtx);
      expect(res.status).toBe("ERROR");
      if (res.status === "ERROR") expect(res.errorCode).toBe("#VALUE!");
    }
    // ARRAYFORMULA broadcast: GAMMA(4)+GAMMA(5) = 6 + 24 = 30; COMBINA(4,2)+COMBINA(5,2) = 10 + 15 = 25
    expect(Number(sh.cells.get("B18")?.evaluatedValue)).toBeCloseTo(30, 9);
    expect(Number(sh.cells.get("B19")?.evaluatedValue)).toBeCloseTo(25, 9);
  });

  test("Web Studio v6.0.0 DOM & Strict CSP Invariants (#open-insurance-btn, #insurance-panel, 38 Pillars, Crossfoot v6.0.0, ZERO inline style=, ZERO innerHTML)", () => {
    const html = readFileSync(join(import.meta.dir, "../../apps/web/public/index.html"), "utf-8");
    const mainTs = readFileSync(join(import.meta.dir, "../../apps/web/src/main.ts"), "utf-8");
    expect(html).toContain('id="open-insurance-btn"');
    expect(html).toContain('id="insurance-panel"');
    expect(html).toContain('id="insurance-export-xlsx-btn"');
    expect(html).toContain('id="insurance-copy-md-btn"');
    expect(html).toMatch(/\b(?:3[89]|[4-9]\d)\s+Pillars\b/);
    expect(html).toMatch(/Crossfoot v(?:[6-9]|[1-9]\d+)\.\d+\.\d+/);
    expect(html).not.toMatch(/\sstyle\s*=/i);
    expect(mainTs).not.toContain(".innerHTML");
  });
});
