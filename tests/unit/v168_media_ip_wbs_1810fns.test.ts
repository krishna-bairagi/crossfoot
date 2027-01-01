import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  renderMediaIpSecuritizationMarkdown,
  runMediaIpSecuritizationAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportMediaIpSecuritizationAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

function buildCleanMediaIpXlsx(): Uint8Array {
  return buildCleanXlsxBytes([
    {
      name: "Media_IP_WBS_Summary",
      rows: [
        ["Music Catalog & Media Rights WBS ($M)", "FY2026"],
        ["Annual Net Publisher Share ($M)", 48],
        ["Annual Net Label Share ($M)", 32],
        ["Total Annual Catalog Cash Flow ($M)", 80],
        ["Appraised Catalog Valuation Multiple (x)", 16.0],
        ["Appraised Catalog Valuation ($M)", 1280],
        ["WBS Securitized Notes Balance ($M)", 768],
        ["Securitization Advance Rate LTV (%)", 60.0],
        ["Streaming Revenue Share (%)", 68.0],
        ["Sync & Performance Share (%)", 32.0],
        ["Weighted Average Catalog Vintage (Years)", 14.5],
        ["Modeled Annual Catalog Decay Rate (%)", 3.5],
        ["Admin & Servicing Fee Rate (%)", 8.0],
        ["Annual Admin & Servicing Fee ($M)", 6.4],
        ["Net Securitized Cash Flow / CFADS ($M)", 73.6],
        ["Annual WBS Debt Service ($M)", 46.0],
        ["WBS DSCR (x)", 1.60],
        ["Cash-Trap Trigger DSCR (x)", 1.25],
        ["Rapid-Amortization Trigger DSCR (x)", 1.15],
        ["Top Single Artist Concentration (%)", 14.0],
        ["Interest Reserve Account Coverage (Months)", 6.0],
      ],
    },
    {
      name: "IP_Catalog_Schedule",
      rows: [
        [
          "Catalog Name",
          "Asset Class",
          "Annual NPS/NLS Cash Flow ($M)",
          "Valuation Multiple (x)",
          "Appraised Valuation ($M)",
          "Allocated Debt ($M)",
          "Catalog LTV (%)",
          "Catalog Vintage (Years)",
          "Streaming Share (%)",
        ],
        ["Classic Rock Publishing Vault", "Music Publishing", 48, 16.5, 792, 475.2, 60.0, 18.0, 64.0],
        ["Pop & R&B Master Rights Pool", "Recorded Music", 32, 15.25, 488, 292.8, 60.0, 9.5, 74.0],
      ],
    },
  ]);
}

describe("Crossfoot v16.8.0 — Enterprise Super-Engine #46 (Institutional Music Catalog, Film Library & Media Rights IP Securitization WBS) + 1,810 Canonical Functions", () => {
  test("1. Clean Institutional $1.28B Music Catalog WBS scores 100/100 (A+) PASS with 2-tab live-formula .xlsx export", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    const wb = await parseXlsxBytes(buildCleanMediaIpXlsx(), "concord_music_wbs.xlsx");
    const report = runMediaIpSecuritizationAudit(wb);

    expect(report.overallStatus).toBe("PASS");
    expect(report.failCount).toBe(0);
    expect(report.warningCount).toBe(0);
    expect(report.passCount).toBeGreaterThanOrEqual(20);
    expect(report.metrics.mediaIpScore).toBe(100);
    expect(report.metrics.mediaIpGrade).toBe("A+");
    expect(report.metrics.totalCatalogCashFlow).toBeCloseTo(80_000_000, 0);
    expect(report.metrics.catalogValuation).toBeCloseTo(1_280_000_000, 0);
    expect(report.metrics.ipAdvanceRateLtvPct).toBeCloseTo(60, 2);
    expect(report.metrics.wbsDscrX).toBeCloseTo(1.6, 2);
    expect(report.catalogs.length).toBe(2);

    const exported = exportMediaIpSecuritizationAuditXlsx(report, {
      clientName: "Concord Music WBS 2026-1",
      engagementPeriod: "FY2026",
      preparedBy: "KB",
      reviewer: "IC",
    });
    const parsedExp = await parseXlsxBytes(exported, "exported_mediaip.xlsx");
    const auditSh = parsedExp.sheets.find((s) => s.name === "_Crossfoot_MediaIP_Audit");
    const catSh = parsedExp.sheets.find((s) => s.name === "_Crossfoot_IP_Catalogs");
    expect(auditSh).toBeDefined();
    expect(catSh).toBeDefined();
    expect(auditSh!.cells.get("B10")?.formula).toContain("COUNTA(A21:");
    expect(auditSh!.cells.get("B11")?.formula).toContain('COUNTIF(F21:');
    expect(auditSh!.cells.get("B14")?.formula).toContain("=IF(B10=0");
    expect(catSh!.cells.get("C4")?.formula).toBe("=SUM(C2:C3)");
    expect(catSh!.cells.get("E4")?.formula).toBe("=SUM(E2:E3)");
    expect(catSh!.cells.get("F4")?.formula).toBe("=SUM(F2:F3)");

    const md = renderMediaIpSecuritizationMarkdown(report, { clientName: "Concord Music WBS 2026-1" });
    expect(md).toContain("Media IP WBS Integrity Score **100/100 (A+)**");
    expect(md).toContain("Concord Music WBS 2026-1");
  });

  test("2. Detects >70% Advance LTV, >20x Inflated Multiple, Unseasoned <5yr Catalog with 0% Decay Manipulation, Rapid-Amort DSCR Breach, <3mo Reserve & >25% Artist Concentration", async () => {
    const distressedBytes = buildCleanXlsxBytes([
      {
        name: "Media_IP_WBS",
        rows: [
          ["Front-Line Music IP ABS ($M)", "FY2026"],
          ["Annual Net Publisher Share ($M)", 20],
          ["Annual Net Label Share ($M)", 10],
          ["Total Annual Catalog Cash Flow ($M)", 35], // Broken sum (should be 30)
          ["Appraised Catalog Valuation Multiple (x)", 24.0], // > 20x FAIL
          ["Appraised Catalog Valuation ($M)", 840],
          ["WBS Securitized Notes Balance ($M)", 672],
          ["Securitization Advance Rate LTV (%)", 80.0], // > 70% FAIL
          ["Streaming Revenue Share (%)", 65.0],
          ["Sync & Performance Share (%)", 45.0], // Sum = 110% > 100% FAIL
          ["Weighted Average Catalog Vintage (Years)", 2.5], // < 5 yrs FAIL
          ["Modeled Annual Catalog Decay Rate (%)", 0.0], // 0% decay on young catalog FAIL
          ["Admin & Servicing Fee Rate (%)", 10.0],
          ["Annual Admin & Servicing Fee ($M)", 3.5],
          ["Net Securitized Cash Flow / CFADS ($M)", 31.5],
          ["Annual WBS Debt Service ($M)", 30.0],
          ["WBS DSCR (x)", 1.05], // Below 1.15x Rapid-Amort FAIL
          ["Cash-Trap Trigger DSCR (x)", 1.25],
          ["Rapid-Amortization Trigger DSCR (x)", 1.15],
          ["Top Single Artist Concentration (%)", 38.0], // > 25% FAIL
          ["Interest Reserve Account Coverage (Months)", 1.5], // < 3 mos FAIL
        ],
      },
    ]);
    const wb = await parseXlsxBytes(distressedBytes, "distressed_ip_wbs.xlsx");
    const report = runMediaIpSecuritizationAudit(wb);
    expect(report.overallStatus).toBe("FAIL");
    expect(report.metrics.mediaIpScore).toBeLessThanOrEqual(45);
    const failedIds = new Set(report.checks.filter((c) => c.status === "FAIL").map((c) => c.id));
    expect(failedIds.has("IP-CASHFLOW-SUM-PROOF")).toBe(true);
    expect(failedIds.has("IP-VALUATION-MULTIPLE-CAP")).toBe(true);
    expect(failedIds.has("IP-ADVANCE-LTV-CAP")).toBe(true);
    expect(failedIds.has("IP-REV-MIX-PROOF")).toBe(true);
    expect(failedIds.has("IP-CATALOG-AGE-SEASONING")).toBe(true);
    expect(failedIds.has("IP-DECAY-RATE-SANITY")).toBe(true);
    expect(failedIds.has("IP-CASH-TRAP-GATE")).toBe(true);
    expect(failedIds.has("IP-TOP-ARTIST-CONCENTRATION")).toBe(true);
    expect(failedIds.has("IP-RESERVE-ACCOUNT-FLOOR")).toBe(true);
  });

  test("3. Rejects unrelated SaaS P&L and GPU SPV Debt workbooks as INCOMPLETE (zero false positives)", async () => {
    const saasBytes = buildCleanXlsxBytes([
      {
        name: "SaaS_PL",
        rows: [
          ["SaaS Income Statement ($M)", "FY2026"],
          ["ARR ($M)", 240],
          ["Subscription Revenue ($M)", 220],
          ["Gross Profit ($M)", 176],
          ["Operating Income ($M)", 44],
        ],
      },
    ]);
    const gpuBytes = buildCleanXlsxBytes([
      {
        name: "GPU_SPV_Summary",
        rows: [
          ["GPU SPV Summary ($M)", "FY2026"],
          ["Total Deployed GPU Count", 16000],
          ["Total GPU Hardware Cost ($M)", 600],
          ["GPU-Backed SPV Debt ($M)", 420],
          ["Power Usage Effectiveness (PUE)", 1.22],
        ],
      },
    ]);
    const r1 = runMediaIpSecuritizationAudit(await parseXlsxBytes(saasBytes, "saas.xlsx"));
    const r2 = runMediaIpSecuritizationAudit(await parseXlsxBytes(gpuBytes, "gpu.xlsx"));
    expect(r1.overallStatus).toBe("INCOMPLETE");
    expect(r2.overallStatus).toBe("INCOMPLETE");
  });

  test("4. CLI `crossfoot mediaip` runs end-to-end with --out-xlsx, --out-memo, --json & strict flag isolation", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v168-mediaip-"));
    try {
      const inPath = join(dir, "mediaip.xlsx");
      const outXlsx = join(dir, "mediaip_out.xlsx");
      const outMemo = join(dir, "mediaip_out.md");
      writeFileSync(inPath, buildCleanMediaIpXlsx());

      const rc = await runCli([
        "mediaip",
        inPath,
        "--max-ip-ltv",
        "70%",
        "--max-ip-multiple",
        "20x",
        "--min-ip-age",
        "5yrs",
        "--min-ip-dscr",
        "1.35x",
        "--max-artist-pct",
        "25%",
        "--min-reserve-months",
        "3mos",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--json",
      ]);
      expect(rc).toBe(0);
      expect(readFileSync(outMemo, "utf-8")).toContain("100/100 (A+)");
      const parsedOut = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "mediaip_out.xlsx");
      expect(parsedOut.sheets.some((s) => s.name === "_Crossfoot_MediaIP_Audit")).toBe(true);

      // Strict flag isolation across commands
      expect(await runCli(["mediaip", inPath, "--max-gpu-ltv", "75"])).toBe(1);
      expect(await runCli(["gpuspv", inPath, "--max-ip-ltv", "70"])).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("5. All 10 new v16.8.0 OASIS OpenFormula COM.MICROSOFT.* handlers (1,810 Canonical Functions!!) evaluate cleanly + ARRAYFORMULA broadcast + strict guards", () => {
    const cells: Record<string, string | number> = {
      "Data!A1": 46054, // 2026-02-01
      "Data!A2": 46614, // 2027-08-15
      "Data!B1": 65,
      "Data!B2": 66,
      "Data!C1": "Alpha",
      "Data!C2": "Beta",
    };
    const formulas: Record<string, string> = {
      "Model!B1": "=SUM(Data!B1:B2)",
    };
    const ctx: EvalContext = {
      currentSheet: "Model",
      getCellValue: (sheet, col, row) => {
        const colL = String.fromCharCode(64 + col);
        const v = cells[`${sheet}!${colL}${row}`];
        return v !== undefined ? { status: "OK", value: v } : { status: "OK", value: null };
      },
      getCellFormula: (sheet, col, row) => {
        const colL = String.fromCharCode(64 + col);
        return formulas[`${sheet}!${colL}${row}`];
      },
      getSheetIndex: (name) => (name === "Data" ? 1 : name === "Model" ? 2 : undefined),
      getSheetCount: () => 2,
    };

    expect(evaluateFormula("=COM.MICROSOFT.DAYS(DATE(2027,8,15),DATE(2026,2,1))", ctx)).toEqual({ status: "OK", value: 560 });
    expect(evaluateFormula("=COM.MICROSOFT.ISOWEEKNUM(DATE(2026,9,17))", ctx)).toEqual({ status: "OK", value: 38 });
    expect(evaluateFormula("=COM.MICROSOFT.UNICHAR(9835)", ctx)).toEqual({ status: "OK", value: "♫" });
    expect(evaluateFormula('=COM.MICROSOFT.UNICODE("WBS-2026")', ctx)).toEqual({ status: "OK", value: 87 });
    expect(evaluateFormula("=COM.MICROSOFT.FORMULATEXT(Model!B1)", ctx)).toEqual({ status: "OK", value: "=SUM(Data!B1:B2)" });
    expect(evaluateFormula("=COM.MICROSOFT.SHEET(Data!A1)", ctx)).toEqual({ status: "OK", value: 1 });
    expect(evaluateFormula("=COM.MICROSOFT.SHEETS(Data!A1:B2)", ctx)).toEqual({ status: "OK", value: 1 });
    expect(evaluateFormula("=COM.MICROSOFT.CEILING.MATH(-17.3,5,1)", ctx)).toEqual({ status: "OK", value: -20 });
    expect(evaluateFormula("=COM.MICROSOFT.FLOOR.MATH(-17.3,5,1)", ctx)).toEqual({ status: "OK", value: -15 });
    expect(evaluateFormula("=COM.MICROSOFT.ISO.CEILING(-17.3,5)", ctx)).toEqual({ status: "OK", value: -15 });

    // ARRAYFORMULA broadcast over ranges
    expect(evaluateFormula("=ARRAYFORMULA(COM.MICROSOFT.UNICHAR(Data!B1:B2))", ctx)).toEqual({
      status: "OK",
      value: "A",
      matrix: [["A"], ["B"]],
    });
    expect(evaluateFormula("=ARRAYFORMULA(COM.MICROSOFT.UNICODE(Data!C1:C2))", ctx)).toEqual({
      status: "OK",
      value: 65,
      matrix: [[65], [66]],
    });

    // Strict empty_arg and 3D-ref guards
    expect(evaluateFormula("=COM.MICROSOFT.DAYS(,DATE(2026,2,1))", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.CEILING.MATH(Data:Model!A1,5)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.UNICHAR(Data:Model!B1)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
  });
});
