import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  buildDiscontinuedOpsAuditMemoMarkdown,
  runDiscontinuedOpsAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportDiscontinuedOpsAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v5.2.0 — TRIPLE MILESTONE: ASC 205-20 / IFRS 5 Discontinued Ops & HFS Engine, 30-Pillar IC Deal-Room & 650 Canonical Functions (+12 New)", () => {
  test("Institutional ASC 205-20 / IFRS 5 Discontinued Operations, HFS Lower-of-CV-or-FVLCTS & Carve-Out Disposal Audit, 30-Pillar Deal-Room & CLI", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^(?:[5-9]|[1-9]\d+)\.\d+\.\d+$/);

    const cleanBytes = buildCleanXlsxBytes([
      {
        name: "DiscOps_ASC205",
        rows: [
          ["ASC 205-20 Discontinued Operations, Held-for-Sale & Carve-Out Schedule (USD in millions)", "FY 2024", "FY 2025"],
          ["Income from Continuing Operations", 420, 460],
          ["Pre-Tax Income from Discontinued Operations", 30, 20],
          ["Pre-Tax Gain on Disposal of Discontinued Operations", 0, 50],
          ["Income Tax Expense on Discontinued Operations", -7.5, -17.5],
          ["Income from Discontinued Operations, Net of Tax", 22.5, 52.5],
          ["Consolidated Net Income", 442.5, 512.5],
          ["Basic EPS - Continuing Operations", 4.2, 4.6],
          ["Basic EPS - Discontinued Operations", 0.23, 0.53],
          ["Basic EPS - Consolidated Total", 4.43, 5.13],
          ["Diluted EPS - Continuing Operations", 4.1, 4.5],
          ["Diluted EPS - Discontinued Operations", 0.22, 0.51],
          ["Diluted EPS - Consolidated Total", 4.32, 5.01],
          ["Total Assets Held for Sale", 180, 140],
          ["Total Liabilities Held for Sale", 60, 40],
          ["Net Assets Held for Sale", 120, 100],
          ["Carrying Value Before HFS Write-Down", 135, 100],
          ["Fair Value of Disposal Group", 126, 118],
          ["Estimated Costs to Sell", 6, 8],
          ["Fair Value Less Costs to Sell", 120, 110],
          ["HFS Impairment Loss", 15, 0],
          ["Reported HFS Carrying Value", 120, 100],
          ["Gross Sale Proceeds", "", 170],
          ["Transaction and Selling Costs", "", 8],
          ["Net Carrying Value of Assets Disposed", "", 107],
          ["CTA Reclassified to Earnings", "", -5],
        ],
      },
    ]);

    const cleanModel = await parseXlsxBytes(cleanBytes, "discops_clean.xlsx");
    const cleanRep = runDiscontinuedOpsAudit({ xlsxModel: cleanModel });
    expect(cleanRep.overallStatus).toBe("PASS");
    expect(cleanRep.failCount).toBe(0);
    expect(cleanRep.warningCount).toBe(0);
    expect(cleanRep.metrics.hasIncomeBridge).toBe(true);
    expect(cleanRep.metrics.hasHfsValuation).toBe(true);
    expect(cleanRep.metrics.hasDisposalGain).toBe(true);
    expect(cleanRep.checks.some((c) => c.kind === "DISC_OPS_INCOME_BRIDGE" && c.status === "PASS")).toBe(true);
    expect(cleanRep.checks.some((c) => c.kind === "DISC_OPS_HFS_PROOF" && c.status === "PASS")).toBe(true);
    expect(cleanRep.checks.some((c) => c.kind === "DISC_OPS_DISPOSAL_GAIN_PROOF" && c.status === "PASS")).toBe(true);

    // 30-Pillar IC Deal-Room Milestone & EXACT 100% normalized weights!
    const dr = runExecutiveDiligenceSuite({ xlsxModel: cleanModel });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(30);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const discPillar = dr.pillars.find((p) => p.id === "DISC_OPS_ASC205");
    expect(discPillar).toBeDefined();
    expect(discPillar!.status).toBe("PASS");
    expect(discPillar!.score).toBe(100);

    // 2-Tab XLSX Export with live =COUNTIF & Memo
    const expBytes = exportDiscontinuedOpsAuditXlsx(cleanRep, {
      clientName: "Meridian Carve-Out Holdings",
      engagementPeriod: "FY 2025",
    });
    const expModel = await parseXlsxBytes(expBytes, "exp_discops.xlsx");
    expect(expModel.sheets.map((s) => s.name)).toContain("_Crossfoot_DiscOps_Audit");
    expect(expModel.sheets.map((s) => s.name)).toContain("_Crossfoot_DiscOps_Sched");
    expect(expModel.sheets[0]!.cells.get("B2")!.evaluatedValue).toBe(cleanRep.passCount);
    const memo = buildDiscontinuedOpsAuditMemoMarkdown(cleanRep, {
      clientName: "Meridian Carve-Out Holdings",
      engagementPeriod: "FY 2025",
    });
    expect(memo).toContain("ASC 205-20");
    expect(memo).toContain("Meridian Carve-Out Holdings");
    expect(memo).toContain("**Period:** FY 2025");

    // 2. Broken IFRS 5 Schedule: Missing HFS Write-Down, Illegal Write-Up, Disposal Gain Plug, Income Bridge Break & >25% Quality Watch!
    const brokenBytes = buildCleanXlsxBytes([
      {
        name: "IFRS5_Broken_CarveOut",
        rows: [
          ["IFRS 5 Discontinued Operations & Disposal Group Held for Sale (EUR in millions)", "FY 2024", "FY 2025"],
          ["Income from Continuing Operations", 100, 100],
          ["Pre-Tax Income from Discontinued Operations", 40, 20],
          ["Pre-Tax Gain on Disposal of Discontinued Operations", 0, 80], // Expected: 150 - 10 - 90 - 5 = 45 != 80!
          ["Income Tax Expense on Discontinued Operations", -10, -25],
          ["Income from Discontinued Operations, Net of Tax", 45, 75], // FY24: 40-10=30 != 45; FY25: 75/175 = 42.9% > 25% WATCH!
          ["Consolidated Net Income", 150, 175], // FY24: 100+45=145 != 150!
          ["Carrying Value Before HFS Write-Down", 100, 100],
          ["Fair Value of Disposal Group", 90, 130],
          ["Estimated Costs to Sell", 5, 10],
          ["Fair Value Less Costs to Sell", 85, 120],
          ["Reported HFS Carrying Value", 100, 120], // FY24 missing write-down (should be 85); FY25 illegal write-up above CV 100!
          ["Gross Sale Proceeds", "", 150],
          ["Transaction and Selling Costs", "", 10],
          ["Net Carrying Value of Assets Disposed", "", 90],
          ["CTA Reclassified to Earnings", "", -5],
        ],
      },
    ]);
    const brokenModel = await parseXlsxBytes(brokenBytes, "discops_broken.xlsx");
    const brokenRep = runDiscontinuedOpsAudit({ xlsxModel: brokenModel });
    expect(brokenRep.currency).toBe("EUR");
    expect(brokenRep.metrics.standardLabel).toBe("IFRS 5");
    expect(brokenRep.overallStatus).toBe("FAIL");
    expect(brokenRep.checks.some((c) => c.title.includes("Missing HFS Write-Down") && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.title.includes("Illegal HFS Write-Up") && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.title.includes("Pre-Tax Gain/(Loss) on Disposal Break") && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.kind === "DISC_OPS_QUALITY_WATCH" && c.status === "WARNING")).toBe(true);

    // 3. CLI `crossfoot discops` E2E
    const dir = mkdtempSync(join(tmpdir(), "cf-v52-discops-"));
    try {
      const cleanPath = join(dir, "clean_discops.xlsx");
      const brokenPath = join(dir, "broken_discops.xlsx");
      const outXlsx = join(dir, "out_discops.xlsx");
      const outMemo = join(dir, "out_discops.md");
      writeFileSync(cleanPath, cleanBytes);
      writeFileSync(brokenPath, brokenBytes);

      const okCode = await runCli([
        "discops",
        cleanPath,
        "--client",
        "Meridian Carve-Out Holdings",
        "--period",
        "FY 2025",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--fail-on-red",
      ]);
      expect(okCode).toBe(0);
      expect(readFileSync(outMemo, "utf8")).toContain("Meridian Carve-Out Holdings");
      const failCode = await runCli(["discops", brokenPath, "--fail-on-red"]);
      expect(failCode).toBe(2);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("650 Canonical Institutional Excel, Sheets & ODF Functions (+12 New ODF *_ADD Functions)", async () => {
    const evalF = (f: string) =>
      evaluateFormula(f, {
        currentSheet: "Fin650",
        getCellValue: () => ({ status: "OK" as const, value: null }),
      });

    expect(Number(evalF("=TBILLEQ_ADD(DATE(2025,2,1),DATE(2025,5,2),0.048)").value)).toBeCloseTo((365 * 0.048) / (360 - 0.048 * 90), 8);
    expect(Number(evalF("=TBILLPRICE_ADD(DATE(2025,2,1),DATE(2025,5,2),0.048)").value)).toBeCloseTo(98.8, 8);
    expect(Number(evalF("=TBILLYIELD_ADD(DATE(2025,2,1),DATE(2025,5,2),98.8)").value)).toBeCloseTo(((100 - 98.8) / 98.8) * 4, 8);
    expect(Number(evalF("=YIELD_ADD(DATE(2025,1,1),DATE(2035,1,1),0.06,107.7945811428234,100,2,0)").value)).toBeCloseTo(0.05, 6);
    expect(Number(evalF("=YIELDDISC_ADD(DATE(2025,1,1),DATE(2025,7,1),97.5,100,0)").value)).toBeCloseTo(2.5 / 48.75, 8);
    const pm = Number(evalF("=PRICEMAT_ADD(DATE(2025,3,1),DATE(2025,9,1),DATE(2025,1,1),0.05,0.04,0)").value);
    expect(pm).toBeCloseTo((100 + 100 * 0.05 * (240 / 360)) / (1 + 0.04 * (180 / 360)) - 100 * 0.05 * (60 / 360), 8);
    expect(Number(evalF(`=YIELDMAT_ADD(DATE(2025,3,1),DATE(2025,9,1),DATE(2025,1,1),0.05,${pm},0)`).value)).toBeCloseTo(0.04, 8);
    const rb = Number(evalF("=RANDBETWEEN_ADD(10,20)").value);
    expect(Number.isInteger(rb) && rb >= 10 && rb <= 20).toBe(true);
    expect(Number(evalF('=IMREAL(IMLOG_ADD("100+0i",10))').value)).toBeCloseTo(2, 8);
    expect(Number(evalF('=IMREAL(IMTAN_ADD("1+1i"))').value)).toBeCloseTo(Math.sin(2) / (Math.cos(2) + Math.cosh(2)), 8);
    expect(Number(evalF('=IMREAL(IMSINH_ADD("1+2i"))').value)).toBeCloseTo(Math.sinh(1) * Math.cos(2), 8);
    expect(Number(evalF('=IMREAL(IMCOSH_ADD("1+2i"))').value)).toBeCloseTo(Math.cosh(1) * Math.cos(2), 8);
  });

  test("Web Studio v5.2.0 DOM & Strict CSP Invariants (#open-discops-btn, #discops-panel, 30 Pillars, Crossfoot v5.2.0, ZERO inline style=, ZERO innerHTML)", () => {
    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(html).toContain('id="open-discops-btn"');
    expect(html).toContain('id="discops-panel"');
    expect(html).toContain('id="discops-summary-grid"');
    expect(html).toContain('id="discops-checks-tbody"');
    expect(html).toMatch(/\b(?:\d{2,3})\s+Pillars/);
    expect(html).toMatch(/Crossfoot v(?:[5-9]|[1-9]\d+)\.\d+\.\d+/);
    expect(html).not.toMatch(/\sstyle\s*=/i);
    expect(mainTs).not.toMatch(/\.innerHTML\s*=/);
  });
});
