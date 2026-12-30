import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  buildSaleLeasebackAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runSaleLeasebackAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportSaleLeasebackAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v5.9.0 — ASC 842-40 / IFRS 16.100 Sale-Leaseback, Failed SLB Financing Obligations & ASC 845 Non-Monetary Exchanges Engine, 37-Pillar Deal-Room & 720 Canonical Functions (+10 New)", () => {
  test("Institutional ASC 842-40 Full Gain + Off-Market Financing/Prepaid, IFRS 16.100(a) Rights-Transferred Partial Gain & Initial ROU, Failed SLB Rollforward, ASC 845 Non-Monetary Exchange, 37-Pillar Deal-Room & CLI", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^(?:[5-9]|[1-9]\d+)\.\d+\.\d+$/);

    // 1. Clean 2-Year US GAAP ASC 842-40 Sale-Leaseback + ASC 845 Non-Monetary Exchange (USD in millions)
    // FY 2024: Sale Price = 105, Asset FV = 100 (5% <= 10% no distortion watch!), Additional Financing Liab = 5,
    //          Carrying Amount = 70, Direct Selling Costs = 2 -> Full Gain = 100 - 70 - 2 = 28 (OpInc 250 -> 11.2% <= 15%)
    //          ASC 845 Non-Monetary Exchange: FV Received = 40, Cash Boot Received = 5, Carrying Surrendered = 35 -> Gain = 40 + 5 - 35 = 10
    // FY 2025: Sale Price = 114, Asset FV = 120 (5% <= 10%!), Prepaid Lease Payment = 6,
    //          Carrying Amount = 80, Direct Selling Costs = 3 -> Full Gain = 120 - 80 - 3 = 37 (OpInc 300 -> 12.3% <= 15%)
    //          ASC 845 Non-Monetary Exchange: FV Received = 55, Cash Boot Paid = 5, Carrying Surrendered = 42 -> Gain = 55 - 5 - 42 = 8
    const cleanBytes = buildCleanXlsxBytes([
      {
        name: "ASC842_SLB_ASC845",
        rows: [
          ["ASC 842-40 Sale-Leaseback & ASC 845 Non-Monetary Exchange (USD in millions)", "FY 2024", "FY 2025"],
          ["Sale-Leaseback Transaction", null, null],
          ["Sale Price", 105, 114],
          ["Fair Value of Asset Sold", 100, 120],
          ["Carrying Amount of Asset Sold", 70, 80],
          ["Direct Selling Costs", 2, 3],
          ["Additional Financing Liability", 5, 0],
          ["Prepaid Lease Payment", 0, 6],
          ["Recognized Gain/(Loss) on Sale-Leaseback", 28, 37],
          ["Operating Income", 250, 300],
          ["ASC 845 Non-Monetary Exchange", null, null],
          ["Fair Value of Asset Received", 40, 55],
          ["Cash Boot Received", 5, 0],
          ["Cash Boot Paid", 0, 5],
          ["Carrying Amount of Asset Surrendered", 35, 42],
          ["Gain/(Loss) on Non-Monetary Exchange", 10, 8],
        ],
      },
    ]);

    const cleanModel = await parseXlsxBytes(cleanBytes, "slb_clean.xlsx");
    const cleanRep = runSaleLeasebackAudit({ xlsxModel: cleanModel });
    expect(cleanRep.overallStatus).toBe("PASS");
    expect(cleanRep.failCount).toBe(0);
    expect(cleanRep.warningCount).toBe(0);
    expect(cleanRep.metrics.standardLabel).toBe("ASC 842-40 / ASC 845");
    expect(cleanRep.metrics.hasTrueSlb).toBe(true);
    expect(cleanRep.metrics.hasNonMonetaryExchange).toBe(true);
    expect(cleanRep.checks.length).toBeGreaterThanOrEqual(8);

    // 37-Pillar IC Deal-Room integration & EXACT 100% normalized weights!
    const dr = runExecutiveDiligenceSuite({ xlsxModel: cleanModel });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(37);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const slbPillar = dr.pillars.find((p) => p.id === "SALE_LEASEBACK_ASC842");
    expect(slbPillar).toBeDefined();
    expect(slbPillar!.status).toBe("PASS");
    expect(slbPillar!.score).toBe(100);

    // 2. IFRS 16.100(a) Textbook Illustrative Example 24 (EUR in millions):
    //    Sale Price = 200 (above FV = 180 -> 11.1% > 10% AMBER distortion watch; Additional Financing = 20)
    //    Carrying Amount = 100, Total Gain = 180 - 100 = 80
    //    PV of Leaseback Payments = 145.92 -> Adjusted Lease PV = 145.92 - 20 = 125.92 -> Retained Ratio = 125.92 / 180
    //    Initial ROU Asset = 100 * (125.92 / 180) = 69.9555...
    //    Recognized Gain (rights transferred) = 80 * (1 - 125.92 / 180) = 24.0355...
    const ifrsBytes = buildCleanXlsxBytes([
      {
        name: "IFRS16_SLB_Example24",
        rows: [
          ["IFRS 16.100 Sale-Leaseback Transaction (EUR in millions)", "FY 2025"],
          ["Sale Price", 200],
          ["Fair Value of Asset Sold", 180],
          ["Carrying Amount of Asset Sold", 100],
          ["PV of Leaseback Payments", 145.92],
          ["Additional Financing Liability", 20],
          ["Initial ROU Asset", 69.9556],
          ["Recognized Gain/(Loss) on Sale-Leaseback", 24.0356],
        ],
      },
    ]);
    const ifrsRep = runSaleLeasebackAudit({ xlsxModel: await parseXlsxBytes(ifrsBytes, "ifrs_slb.xlsx") });
    expect(ifrsRep.overallStatus).toBe("WARNING");
    expect(ifrsRep.failCount).toBe(0);
    expect(ifrsRep.warningCount).toBe(1); // 11.11% Off-Market Distortion Watch!
    expect(ifrsRep.currency).toBe("EUR");
    expect(ifrsRep.metrics.standardLabel).toBe("IFRS 16.98-103");
    expect(ifrsRep.checks.some((c) => c.accountKey === "SLB_RECOGNIZED_GAIN_LOSS" && c.status === "PASS")).toBe(true);
    expect(ifrsRep.checks.some((c) => c.accountKey === "SLB_IFRS_INITIAL_ROU" && c.status === "PASS")).toBe(true);

    // 3. Broken Failed SLB Financing Obligation + Non-Recurring Gain Watch + 2-Tab XLSX Export & CLI!
    const brokenBytes = buildCleanXlsxBytes([
      {
        name: "Failed_SLB_Broken",
        rows: [
          ["ASC 842-40 Failed Sale-Leaseback Financing Obligation (USD in millions)", "FY 2024", "FY 2025"],
          ["Beginning Failed Sale-Leaseback Financing Obligation", 100, 110],
          ["New Failed SLB Proceeds", 20, 0],
          ["Interest Accretion", 8, 9],
          ["Financing Payments Made", 18, 20],
          ["Ending Failed Sale-Leaseback Financing Obligation", 110, 105], // FY25 Exp: 110 + 9 - 20 = 99 != 105 -> RED FAIL!
        ],
      },
    ]);
    const brokenRep = runSaleLeasebackAudit({ xlsxModel: await parseXlsxBytes(brokenBytes, "failed_slb.xlsx") });
    expect(brokenRep.overallStatus).toBe("FAIL");
    expect(brokenRep.failCount).toBe(1);
    expect(brokenRep.checks.some((c) => c.accountKey === "SLB_FAILED_DEBT_WATCH" && c.status === "WARNING")).toBe(true);

    // 2-Tab XLSX Export with live =COUNTIF & Memo
    const expBytes = exportSaleLeasebackAuditXlsx(cleanRep, {
      clientName: "Apex Industrial REIT",
      engagementPeriod: "FY 2025",
      preparedBy: "KB",
      reviewer: "VP Real Estate Finance",
    });
    const expModel = await parseXlsxBytes(expBytes, "exp_slb.xlsx");
    expect(expModel.sheets.map((s) => s.name)).toContain("_Crossfoot_SLB_Audit");
    expect(expModel.sheets.map((s) => s.name)).toContain("_Crossfoot_SLB_Sched");
    expect(expModel.sheets[0]!.cells.get("B2")!.evaluatedValue).toBe(cleanRep.passCount);
    const memo = buildSaleLeasebackAuditMemoMarkdown(cleanRep, {
      clientName: "Apex Industrial REIT",
      engagementPeriod: "FY 2025",
      reviewer: "VP Real Estate Finance",
    });
    expect(memo).toContain("ASC 842-40");
    expect(memo).toContain("Apex Industrial REIT");
    expect(memo).toContain("**Reviewer:** VP Real Estate Finance");

    // CLI `crossfoot saleleaseback` E2E
    const dir = mkdtempSync(join(tmpdir(), "cf-v59-slb-"));
    try {
      const cleanPath = join(dir, "clean.xlsx");
      const brokenPath = join(dir, "broken.xlsx");
      const outXlsx = join(dir, "out.xlsx");
      const outMemo = join(dir, "out.md");
      writeFileSync(cleanPath, cleanBytes);
      writeFileSync(brokenPath, brokenBytes);
      const okCode = await runCli([
        "saleleaseback",
        cleanPath,
        "--currency",
        "USD",
        "--client",
        "Apex Industrial REIT",
        "--period",
        "FY 2025",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--fail-on-red",
      ]);
      expect(okCode).toBe(0);
      expect(readFileSync(outMemo, "utf8")).toContain("Apex Industrial REIT");
      const failCode = await runCli(["saleleaseback", brokenPath, "--fail-on-red"]);
      expect(failCode).toBe(2);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("720 CANONICAL Institutional Excel, Sheets & ODF Functions (+10 New: LEGACY.VARPA, DAYS360_ADD, ARABIC_ADD, BASE_ADD, DECIMAL_ADD, CSC_ADD, CSCH_ADD, SEC_ADD, SECH_ADD, COT_ADD)", () => {
    const evalF = (f: string) =>
      evaluateFormula(f, {
        currentSheet: "Fin720",
        getCellValue: () => ({ status: "OK" as const, value: null }),
      });

    expect(Number(evalF("=LEGACY.VARPA(10,20,30,TRUE)").value)).toBeCloseTo(470.75 / 4, 10);
    expect(Number(evalF("=DAYS360_ADD(DATE(2025,1,31),DATE(2025,7,31),TRUE)").value)).toBe(180);
    expect(Number(evalF('=ARABIC_ADD("MMXXV")').value)).toBe(2025);
    expect(evalF("=BASE_ADD(255,16,4)").value).toBe("00FF");
    expect(Number(evalF('=DECIMAL_ADD("1F4",16)').value)).toBe(500);
    expect(Number(evalF("=CSC_ADD(PI()/6)").value)).toBeCloseTo(2, 10);
    expect(Number(evalF("=CSCH_ADD(1)").value)).toBeCloseTo(1 / Math.sinh(1), 10);
    expect(Number(evalF("=SEC_ADD(PI()/3)").value)).toBeCloseTo(2, 10);
    expect(Number(evalF("=SECH_ADD(0)").value)).toBeCloseTo(1, 10);
    expect(Number(evalF("=COT_ADD(PI()/4)").value)).toBeCloseTo(1, 10);

    // Boolean guards & ARRAYFORMULA broadcast on *_ADD handlers!
    expect(evalF("=CSC_ADD(TRUE)").errorCode).toBe("#VALUE!");
    expect(evalF("=BASE_ADD(TRUE,16)").errorCode).toBe("#VALUE!");
    expect(evalF("=DAYS360_ADD(TRUE,DATE(2025,1,1))").errorCode).toBe("#VALUE!");
    const af = evalF('=ARRAYFORMULA(ARABIC_ADD(VSTACK("X","XX")))');
    expect(af.matrix).toEqual([[10], [20]]);
  });

  test("Web Studio v5.9.0 DOM & Strict CSP Invariants (#open-slb-btn, #slb-panel, 37 Pillars, Crossfoot v5.9.0, ZERO inline style=, ZERO innerHTML)", () => {
    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(html).toContain('id="open-slb-btn"');
    expect(html).toContain('id="slb-panel"');
    expect(html).toContain('id="slb-summary-grid"');
    expect(html).toContain('id="slb-checks-tbody"');
    expect(html).toMatch(/\b(?:3[7-9]|[4-9]\d)\s+Pillars\b/);
    expect(html).toMatch(/Crossfoot v(?:[5-9]|[1-9]\d+)\.\d+\.\d+/);
    expect(html).not.toMatch(/\sstyle\s*=/i);
    expect(mainTs).not.toMatch(/\.innerHTML\s*=/);
  });
});
