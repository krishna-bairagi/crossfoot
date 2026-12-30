import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  buildProvisionAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runProvisionAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportProvisionAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v4.6.0 — ASC 410/420/450/460 & IAS 37 ARO, Restructuring, Warranty & Contingencies Engine, 24-Pillar Deal-Room & 580 Canonical Functions (+10 New)", () => {
  test("Institutional ASC 410/420/450/460 Provisions Audit verifies ARO Rollforward/Accretion/Split, Restructuring Rollforward/Cookie-Jar, Warranty Rollforward/Rate, Legal Range Bounds/Exposure, 24-Pillar Deal-Room & CLI", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^(?:[4-9]|[1-9]\d+)\.\d+\.\d+/);

    // 1. Clean 2-period Comprehensive Provisions & Contingencies Schedule
    const cleanBytes = buildCleanXlsxBytes([
      {
        name: "Provisions_ASC410",
        rows: [
          ["ASC 410 / 420 / 450 / 460 Provisions & Contingencies Schedule (USD in millions)", "FY 2024", "FY 2025"],
          ["Asset Retirement Obligations (ARO)", "", ""],
          ["Beginning ARO Balance", 200, 224],
          ["Liabilities Incurred", 20, 15],
          ["Accretion Expense", 12, 13.44],
          ["Liabilities Settled", -10, -12],
          ["Revisions in Estimated Cash Flows", 2, 0.56],
          ["Ending ARO Balance", 224, 241],
          ["Current Portion of ARO", 14, 16],
          ["Non-Current Portion of ARO", 210, 225],
          ["Credit-Adjusted Risk-Free Rate", { value: 0.06, styleIdx: 2 }, { value: 0.06, styleIdx: 2 }],
          ["", "", ""],
          ["Restructuring Reserves (ASC 420)", "", ""],
          ["Beginning Restructuring Reserve", 40, 25],
          ["Restructuring Charges", 15, 20],
          ["Cash Payments", -28, -22],
          ["Unused Releases", -2, -1],
          ["Ending Restructuring Reserve", 25, 22],
          ["", "", ""],
          ["Product Warranties (ASC 460)", "", ""],
          ["Product Revenue", 1000, 1200],
          ["Warranty Accrual Rate", { value: 0.025, styleIdx: 2 }, { value: 0.025, styleIdx: 2 }],
          ["Beginning Warranty Reserve", 30, 33],
          ["New Warranties Issued", 25, 30],
          ["Pre-Existing Revisions", 2, -1],
          ["Warranty Claims Paid", -24, -27],
          ["Ending Warranty Reserve", 33, 35],
          ["", "", ""],
          ["Legal & Loss Contingencies (ASC 450)", "", ""],
          ["Beginning Legal Reserve", 50, 60],
          ["Litigation Provisions", 25, 15],
          ["Legal Settlements Paid", -15, -10],
          ["Ending Legal Reserve", 60, 65],
          ["Loss Range Low", 45, 50],
          ["Loss Range High", 95, 110],
          ["Unaccrued Reasonably Possible Exposure", 35, 45],
        ],
      },
    ]);
    const cleanModel = await parseXlsxBytes(cleanBytes, "prov_clean.xlsx");
    const cleanRep = runProvisionAudit({ xlsxModel: cleanModel });
    expect(cleanRep.overallStatus).toBe("PASS");
    expect(cleanRep.failCount).toBe(0);
    expect(cleanRep.warningCount).toBe(0);
    expect(cleanRep.passCount).toBeGreaterThanOrEqual(20);
    expect(cleanRep.metrics.latestEndAro).toBeCloseTo(241e6, 2);
    expect(cleanRep.metrics.latestEndRestruct).toBeCloseTo(22e6, 2);
    expect(cleanRep.metrics.latestEndWarranty).toBeCloseTo(35e6, 2);
    expect(cleanRep.metrics.latestEndLegal).toBeCloseTo(65e6, 2);
    // RT36-01: Explicitly assert ARO Current / Non-Current Balance Sheet Split actually fired and PASSED!
    expect(
      cleanRep.checks.filter((c) => c.title.includes("ARO Current / Non-Current Balance Sheet Split") && c.status === "PASS").length,
    ).toBe(2);

    // 24-Pillar IC Deal-Room integration & EXACT 100% normalized weights!
    const dr = runExecutiveDiligenceSuite({ xlsxModel: cleanModel });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(24);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const provPillar = dr.pillars.find((p) => p.id === "PROVISIONS_ASC410");
    expect(provPillar).toBeDefined();
    expect(provPillar!.status).toBe("PASS");
    expect(provPillar!.score).toBe(100);

    // XLSX export with live =COUNTIF & Memo
    const expBytes = exportProvisionAuditXlsx(cleanRep, { clientName: "Titan Energy Corp" });
    const expModel = await parseXlsxBytes(expBytes, "exp_prov.xlsx");
    expect(expModel.sheets.map((s) => s.name)).toContain("_Crossfoot_Provisions_Audit");
    expect(expModel.sheets.map((s) => s.name)).toContain("_Crossfoot_Provisions_Sched");
    expect(expModel.sheets[0]!.cells.get("B2")!.evaluatedValue).toBe(cleanRep.passCount);
    const memo = buildProvisionAuditMemoMarkdown(cleanRep, { clientName: "Titan Energy Corp" });
    expect(memo).toContain("ASC 410");
    expect(memo).toContain("Titan Energy Corp");

    // 2. Broken Provisions Schedule: ARO Accretion Break + Cookie-Jar Restructuring Release (35%) + Under-Accrued Legal Loss (< Range Low) + Unaccrued Exposure Break
    const brokenBytes = buildCleanXlsxBytes([
      {
        name: "Provisions_Broken",
        rows: [
          ["IAS 37 Provisions & Contingencies (EUR in millions)", "FY 2025"],
          ["Asset Retirement Obligations (ARO)", ""],
          ["Beginning ARO Balance", 200],
          ["Accretion Expense", 30], // 15% vs 6% rate -> FAIL!
          ["Ending ARO Balance", 230],
          ["Credit-Adjusted Risk-Free Rate", { value: 0.06, styleIdx: 2 }],
          ["Restructuring Reserves", ""],
          ["Beginning Restructuring Reserve", 40],
          ["Unused Releases", -14], // 35% >= 25% -> Cookie-Jar WARNING!
          ["Ending Restructuring Reserve", 26],
          ["Legal & Loss Contingencies", ""],
          ["Accrued Legal Reserve", 30], // < Range Low 50 -> ASC 450-20-30-1 FAIL!
          ["Loss Range Low", 50],
          ["Loss Range High", 100],
          ["Unaccrued Reasonably Possible Exposure", 50], // Should be 100 - 30 = 70 -> FAIL!
        ],
      },
    ]);
    const brokenModel = await parseXlsxBytes(brokenBytes, "prov_broken.xlsx");
    const brokenRep = runProvisionAudit({ xlsxModel: brokenModel });
    expect(brokenRep.currency).toBe("EUR");
    expect(brokenRep.metrics.standardLabel).toBe("IAS 37");
    expect(brokenRep.overallStatus).toBe("FAIL");
    expect(brokenRep.checks.some((c) => c.title.includes("ARO Accretion Expense Calculation Break") && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.title.includes('Cookie-Jar') && c.status === "WARNING")).toBe(true);
    expect(brokenRep.checks.some((c) => c.title.includes("Under-Accrued Probable Loss Floor Violation") && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.title.includes("Unaccrued Reasonably Possible Exposure Break") && c.status === "FAIL")).toBe(true);

    // 3. CLI `crossfoot provisions` E2E
    const dir = mkdtempSync(join(tmpdir(), "cf-v46-prov-"));
    try {
      const cleanPath = join(dir, "clean_prov.xlsx");
      const brokenPath = join(dir, "broken_prov.xlsx");
      const outXlsx = join(dir, "out_prov.xlsx");
      const outMemo = join(dir, "out_prov.md");
      writeFileSync(cleanPath, cleanBytes);
      writeFileSync(brokenPath, brokenBytes);

      const okCode = await runCli([
        "provisions",
        cleanPath,
        "--client",
        "Titan Energy Corp",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--fail-on-red",
      ]);
      expect(okCode).toBe(0);
      expect(readFileSync(outMemo, "utf8")).toContain("Titan Energy Corp");
      const failCode = await runCli(["provisions", brokenPath, "--fail-on-red"]);
      expect(failCode).toBe(2);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("580 Canonical Institutional Excel, Sheets & ODF Functions (+10 New: DEC2BIN/HEX/OCT_ADD, HEX2BIN/DEC/OCT_ADD, BIN2DEC/HEX/OCT_ADD, OCT2DEC_ADD)", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "R",
          rows: [["101010", "CAFE", "777"]],
        },
      ]),
      "r580.xlsx",
    );
    const sh = wb.sheets[0]!;
    const evalF = (f: string) =>
      evaluateFormula(f, {
        currentSheet: "R",
        getCellValue: (_sh, col, row) => {
          const c = sh.cells.get(`${String.fromCharCode(64 + col)}${row}`);
          const v = c?.evaluatedValue ?? c?.cachedValue ?? null;
          return { status: "OK" as const, value: typeof v === "string" || typeof v === "number" ? v : null };
        },
      });

    expect(evalF("=DEC2BIN_ADD(42, 8)").value).toBe("00101010");
    expect(evalF("=DEC2HEX_ADD(4095, 4)").value).toBe("0FFF");
    expect(evalF("=DEC2OCT_ADD(511, 4)").value).toBe("0777");
    expect(evalF('=HEX2BIN_ADD("2A", 8)').value).toBe("00101010");
    expect(evalF('=HEX2DEC_ADD("CAFE")').value).toBe(51966);
    expect(evalF('=HEX2OCT_ADD("FF", 4)').value).toBe("0377");
    expect(evalF('=BIN2DEC_ADD("101010")').value).toBe(42);
    expect(evalF('=BIN2HEX_ADD("11111111", 4)').value).toBe("00FF");
    expect(evalF('=BIN2OCT_ADD("111111", 4)').value).toBe("0077");
    expect(evalF('=OCT2DEC_ADD("777")').value).toBe(511);
    expect(evalF('=OCT2BIN_ADD("77", 8)').value).toBe("00111111");
    expect(evalF('=OCT2HEX_ADD("777", 4)').value).toBe("01FF");

    // Two's complement negative parity & ARRAYFORMULA broadcast!
    expect(evalF("=DEC2BIN_ADD(-1)").value).toBe("1111111111");
    expect(evalF('=BIN2DEC_ADD("1111111111")').value).toBe(-1);
    const arrHex = evalF("=ARRAYFORMULA(HEX2DEC_ADD(B1:B1))");
    expect(arrHex.status).toBe("OK");
    expect(arrHex.matrix).toEqual([[51966]]);
  });

  test("Web Studio v4.6.0 DOM & Strict CSP Invariants (#open-provisions-btn, #provisions-panel, 24 Pillars, ZERO inline style=, ZERO innerHTML)", () => {
    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(html).toContain('id="open-provisions-btn"');
    expect(html).toContain('id="provisions-panel"');
    expect(html).toContain('id="provisions-summary-grid"');
    expect(html).toContain('id="provisions-checks-tbody"');
    expect(html).toMatch(/\b(?:2[4-9]|[3-9]\d)\s+Pillars\b/);
    expect(html).toMatch(/Crossfoot v(?:[4-9]|[1-9]\d+)\.\d+\.\d+/);
    expect(html).not.toMatch(/\sstyle\s*=/i);
    expect(mainTs).not.toMatch(/\.innerHTML\s*=/);
  });
});
