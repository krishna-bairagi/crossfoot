import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  buildEquityAuditMemoMarkdown,
  runEquityAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportEquityAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v4.9.0 — ASC 505 / IAS 1 Statement of Stockholders' Equity Matrix, Share Rollforward, 27-Pillar Deal-Room & 615 Canonical Functions (+10 New)", () => {
  test("Institutional ASC 505 Stockholders' Equity Audit verifies Multi-Year Matrix Horizontal & Vertical Rollforwards, RE/AOCI/Treasury/Share Count/Par Value/Buyback Proofs, 27-Pillar Deal-Room & CLI", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^(?:[4-9]|[1-9]\d+)\.\d+\.\d+/);

    // 1. Clean 2-tab Workbook: Tab 1 Stacked 2-Year ASC 505 Statement of Stockholders' Equity Matrix + Tab 2 Multi-Period RE/AOCI/Treasury/Share Count Schedule
    const cleanBytes = buildCleanXlsxBytes([
      {
        name: "Equity_Matrix_ASC505",
        rows: [
          ["ASC 505 Consolidated Statement of Stockholders' Equity (USD in millions)", "", "", "", "", "", ""],
          [
            "Activity",
            "Common Stock",
            "Additional Paid-In Capital",
            "Retained Earnings",
            "AOCI",
            "Treasury Stock",
            "Total Stockholders' Equity",
          ],
          ["Balance as of December 31, 2023", 10, 490, 600, -20, -80, 1000],
          ["Net Income", 0, 0, 150, 0, 0, 150],
          ["Other Comprehensive Income", 0, 0, 0, 12, 0, 12],
          ["Stock-Based Compensation", 0, 35, 0, 0, 0, 35],
          ["Issuance of Common Stock", 1, 19, 0, 0, 0, 20],
          ["Share Repurchases", 0, 0, 0, 0, -50, -50],
          ["Cash Dividends Declared", 0, 0, -40, 0, 0, -40],
          ["Balance as of December 31, 2024", 11, 544, 710, -8, -130, 1127],
          ["Net Income", 0, 0, 180, 0, 0, 180],
          ["Other Comprehensive Income", 0, 0, 0, 15, 0, 15],
          ["Stock-Based Compensation", 0, 40, 0, 0, 0, 40],
          ["Share Repurchases", 0, 0, 0, 0, -60, -60],
          ["Cash Dividends Declared", 0, 0, -45, 0, 0, -45],
          ["Balance as of December 31, 2025", 11, 584, 845, 7, -190, 1257],
        ],
      },
      {
        name: "Share_Rollforward",
        rows: [
          ["ASC 505 Retained Earnings, Treasury & Share Rollforward (USD in millions)", "FY 2024", "FY 2025"],
          ["Beginning Retained Earnings", 600, 710],
          ["Net Income", 150, 180],
          ["Dividends Declared", -40, -45],
          ["Ending Retained Earnings", 710, 845],
          ["Beginning AOCI", -20, -8],
          ["Net Other Comprehensive Income", 12, 15],
          ["Ending AOCI", -8, 7],
          ["Beginning Treasury Stock", -80, -130],
          ["Share Repurchases ($)", -50, -60],
          ["Ending Treasury Stock", -130, -190],
          ["Common Stock ($)", 11, 11],
          ["Ending Total Stockholders' Equity", 1127, 1257],
          ["Par Value per Share ($)", 0.1, 0.1],
          ["Common Shares Issued (M)", 110, 110],
          ["Treasury Shares (M)", 10, 13],
          ["Beginning Shares Outstanding (M)", 102, 100],
          ["Shares Issued in Period (M)", 1, 0],
          ["Shares Repurchased in Period (M)", 3, 3],
          ["Ending Shares Outstanding (M)", 100, 97],
          ["Average Repurchase Price ($)", 16.6666667, 20],
        ],
      },
    ]);

    const cleanModel = await parseXlsxBytes(cleanBytes, "equity_clean.xlsx");
    const cleanRep = runEquityAudit({ xlsxModel: cleanModel });
    expect(cleanRep.overallStatus).toBe("PASS");
    expect(cleanRep.failCount).toBe(0);
    expect(cleanRep.warningCount).toBe(0);
    expect(cleanRep.metrics.hasEquityMatrix).toBe(true);
    expect(cleanRep.metrics.matrixColumnCount).toBe(6);
    expect(cleanRep.metrics.matrixRowCount).toBe(14);
    expect(cleanRep.passCount).toBeGreaterThanOrEqual(30);
    expect(cleanRep.checks.some((c) => c.kind === "EQ_HORIZONTAL_PROOF" && c.status === "PASS")).toBe(true);
    expect(cleanRep.checks.some((c) => c.kind === "EQ_VERTICAL_ROLLFORWARD_PROOF" && c.status === "PASS")).toBe(true);
    expect(cleanRep.checks.some((c) => c.title.includes("AOCI Rollforward Proof") && c.status === "PASS")).toBe(true);
    expect(cleanRep.checks.some((c) => c.title.includes("ASC 505-30 Treasury Stock Rollforward") && c.status === "PASS")).toBe(true);
    expect(cleanRep.checks.some((c) => c.title.includes("AOCI Opening Carryforward") && c.status === "PASS")).toBe(true);
    expect(cleanRep.checks.some((c) => c.title.includes("Treasury Stock Opening Carryforward") && c.status === "PASS")).toBe(true);
    expect(cleanRep.checks.some((c) => c.title.includes("Common Stock Par Value Proof") && c.status === "PASS")).toBe(true);
    expect(cleanRep.checks.some((c) => c.title.includes("Share Repurchase Cost Proof") && c.status === "PASS")).toBe(true);

    // 27-Pillar IC Deal-Room integration & EXACT 100% normalized weights!
    const dr = runExecutiveDiligenceSuite({ xlsxModel: cleanModel });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(27);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const eqPillar = dr.pillars.find((p) => p.id === "EQUITY_ASC505");
    expect(eqPillar).toBeDefined();
    expect(eqPillar!.status).toBe("PASS");
    expect(eqPillar!.score).toBe(100);

    // 3-Tab XLSX Export with live =COUNTIF & Memo
    const expBytes = exportEquityAuditXlsx(cleanRep, { clientName: "Apex Precision Holdings" });
    const expModel = await parseXlsxBytes(expBytes, "exp_equity.xlsx");
    expect(expModel.sheets.map((s) => s.name)).toContain("_Crossfoot_Equity_Audit");
    expect(expModel.sheets.map((s) => s.name)).toContain("_Crossfoot_Equity_Matrix");
    expect(expModel.sheets.map((s) => s.name)).toContain("_Crossfoot_Equity_Sched");
    expect(expModel.sheets[0]!.cells.get("B2")!.evaluatedValue).toBe(cleanRep.passCount);
    const memo = buildEquityAuditMemoMarkdown(cleanRep, { clientName: "Apex Precision Holdings" });
    expect(memo).toContain("ASC 505");
    expect(memo).toContain("Apex Precision Holdings");

    // 2. Broken IAS 1 Equity Matrix + Share Count Schedule:
    //    Horizontal Break + Vertical Break + Treasury Shares > Shares Issued + Par Value Break + Buyback Cost Break + Capital Deficiency Watch!
    const brokenBytes = buildCleanXlsxBytes([
      {
        name: "IAS1_Broken_Equity",
        rows: [
          ["IAS 1 Statement of Changes in Equity (EUR in millions)", "", "", "", ""],
          ["Activity", "Common Stock", "Retained Earnings", "Treasury Stock", "Total Equity"],
          ["Opening Balance FY 2025", 10, -50, -20, -60],
          ["Net Loss", 0, -40, 0, -35], // Horizontal break (-40 != -35)!
          ["Share Repurchases", 0, 0, -10, -10],
          ["Ending Balance FY 2025", 10, -80, -30, -100], // Vertical break on RE (-50 - 40 = -90 != -80) + Capital Deficiency (-100 < 0)!
        ],
      },
      {
        name: "Share_Breaks",
        rows: [
          ["IAS 1 Share Capital Rollforward (EUR in millions)", "FY 2025"],
          ["Common Stock ($)", 12], // Par value break (100 * 0.1 = 10 != 12)!
          ["Par Value per Share ($)", 0.1],
          ["Common Shares Issued (M)", 100],
          ["Treasury Shares (M)", 120], // Treasury Shares > Shares Issued FAIL!
          ["Ending Shares Outstanding (M)", 90], // 100 - 120 = -20 != 90 FAIL!
          ["Share Repurchases ($)", -50],
          ["Shares Repurchased in Period (M)", 2],
          ["Average Repurchase Price ($)", 15], // 2 * 15 = 30 != 50 Buyback Cost Break!
          ["Ending Total Stockholders' Equity", -100], // Capital Deficiency Watch!
        ],
      },
    ]);

    const brokenModel = await parseXlsxBytes(brokenBytes, "equity_broken.xlsx");
    const brokenRep = runEquityAudit({ xlsxModel: brokenModel });
    expect(brokenRep.currency).toBe("EUR");
    expect(brokenRep.metrics.standardLabel).toBe("IAS 1");
    expect(brokenRep.overallStatus).toBe("FAIL");
    expect(brokenRep.checks.some((c) => c.kind === "EQ_HORIZONTAL_PROOF" && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.kind === "EQ_VERTICAL_ROLLFORWARD_PROOF" && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.title.includes("Treasury Shares Exceed Shares Issued") && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.title.includes("Common Stock Par Value Break") && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.title.includes("Share Repurchase Cost Break") && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.title.includes("Capital Deficiency Watch") && c.status === "WARNING")).toBe(true);

    // 3. CLI `crossfoot equity` E2E
    const dir = mkdtempSync(join(tmpdir(), "cf-v49-equity-"));
    try {
      const cleanPath = join(dir, "clean_eq.xlsx");
      const brokenPath = join(dir, "broken_eq.xlsx");
      const outXlsx = join(dir, "out_eq.xlsx");
      const outMemo = join(dir, "out_eq.md");
      writeFileSync(cleanPath, cleanBytes);
      writeFileSync(brokenPath, brokenBytes);

      const okCode = await runCli([
        "equity",
        cleanPath,
        "--client",
        "Apex Precision Holdings",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--fail-on-red",
      ]);
      expect(okCode).toBe(0);
      expect(readFileSync(outMemo, "utf8")).toContain("Apex Precision Holdings");
      const failCode = await runCli(["equity", brokenPath, "--fail-on-red"]);
      expect(failCode).toBe(2);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("615 Canonical Institutional Excel, Sheets & ODF Functions (+10 New: BESSELI_ADD, BESSELJ_ADD, BESSELK_ADD, BESSELY_ADD, CONVERT_ADD, NETWORKDAYS_ADD, WORKDAY_ADD, XIRR_ADD, XNPV_ADD, ACCRINT_ADD)", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Add615",
          rows: [
            [-1000, 45658, 2, 1],
            [400, 45748, 3, 2],
            [500, 45839, 5, 10],
            [600, 46023, 0, 0],
          ],
        },
      ]),
      "add615.xlsx",
    );
    const sh = wb.sheets[0]!;
    const evalF = (f: string) =>
      evaluateFormula(f, {
        currentSheet: "Add615",
        getCellValue: (_sh, col, row) => {
          const c = sh.cells.get(`${String.fromCharCode(64 + col)}${row}`);
          const v = c?.evaluatedValue ?? c?.cachedValue ?? null;
          return { status: "OK" as const, value: typeof v === "string" || typeof v === "number" ? v : null };
        },
      });

    expect(Number(evalF("=BESSELI_ADD(2,2)").value)).toBeCloseTo(0.6889484476987374, 9);
    expect(Number(evalF("=BESSELJ_ADD(3,1)").value)).toBeCloseTo(0.3390589585259365, 9);
    expect(Number(evalF("=BESSELK_ADD(2,0)").value)).toBeCloseTo(0.11389387274953355, 9);
    expect(Number(evalF("=BESSELY_ADD(3.5,2)").value)).toBeCloseTo(0.04537143772918045, 9);
    expect(Number(evalF('=CONVERT_ADD(5,"lbm","kg")').value)).toBeCloseTo(2.26796185, 7);
    expect(evalF("=NETWORKDAYS_ADD(DATE(2025,3,3),DATE(2025,3,14))").value).toBe(10);
    expect(evalF("=WORKDAY_ADD(DATE(2025,6,2),15)").value).toBe(45831);
    expect(evalF("=ISDATE(WORKDAY_ADD(DATE(2025,6,2),15))").value).toBe(true);
    expect(Number(evalF("=XNPV_ADD(0.08,A1:A4,B1:B4)").value)).toBeCloseTo(429.3138649197177, 6);
    expect(Number(evalF("=XIRR_ADD(A1:A4,B1:B4,0.15)").value)).toBeCloseTo(0.9707481581088263, 6);
    expect(Number(evalF("=ACCRINT_ADD(DATE(2025,1,1),DATE(2025,7,1),DATE(2025,5,1),0.08,1000,2,0)").value)).toBeCloseTo(
      26.666666666666664,
      8,
    );

    // ARRAYFORMULA broadcast on BESSEL*_ADD and CONVERT_ADD
    const besselArr = evalF("=ARRAYFORMULA(BESSELI_ADD(C1:C2, D1:D2))");
    expect(besselArr.status).toBe("OK");
    expect(Number(besselArr.matrix![0]![0])).toBeCloseTo(1.590636854637329, 8);
    expect(Number(besselArr.matrix![1]![0])).toBeCloseTo(2.2452124409299506, 8);

    const convArr = evalF('=ARRAYFORMULA(CONVERT_ADD(C1:C3,"lbm","kg"))');
    expect(convArr.status).toBe("OK");
    expect(Number(convArr.matrix![2]![0])).toBeCloseTo(2.26796185, 7);
  });

  test("Web Studio v4.9.0 DOM & Strict CSP Invariants (#open-equity-btn, #equity-panel, 27 Pillars, Crossfoot v4.9.0, ZERO inline style=, ZERO innerHTML)", () => {
    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(html).toContain('id="open-equity-btn"');
    expect(html).toContain('id="equity-panel"');
    expect(html).toContain('id="equity-summary-grid"');
    expect(html).toContain('id="equity-checks-tbody"');
    expect(html).toMatch(/\b(?:2[7-9]|[3-9]\d)\s+Pillars\b/);
    expect(html).toMatch(/Crossfoot v(?:[4-9]|[1-9]\d+)\.\d+\.\d+/);
    expect(html).not.toMatch(/\sstyle\s*=/i);
    expect(mainTs).not.toMatch(/\.innerHTML\s*=/);
  });
});
