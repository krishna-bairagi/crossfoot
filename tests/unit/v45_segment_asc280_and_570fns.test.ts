import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  buildSegmentAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runSegmentAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportSegmentAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v4.5.0 — ASC 280 / IFRS 8 & ASU 2023-07 Segment Reporting Engine, 23-Pillar Deal-Room & 570 Canonical Functions (+10 New)", () => {
  test("Institutional ASC 280 / IFRS 8 Segment Audit verifies Columnar & Stacked layouts, Intersegment Eliminations, ASU 2023-07 Expenses, CODM Bridge, 75% Limit, 10% Thresholds, Geographic Disaggregation, 23-Pillar Deal-Room & CLI", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^(?:[4-9]|[1-9]\d+)\.\d+\.\d+/);

    // 1. Clean Fortune 500 Columnar ASC 280 / ASU 2023-07 Segment Table + Embedded Geographic Disaggregation
    const cleanBytes = buildCleanXlsxBytes([
      {
        name: "Segment_ASC280",
        rows: [
          ["ASC 280 / ASU 2023-07 Segment Reporting & Geographic Disaggregation (USD in millions)", "", "", "", "", "", ""],
          ["Line Item", "Cloud Platform", "Enterprise Data", "All Other", "Corporate", "Eliminations", "Consolidated"],
          ["External Revenue", 600, 350, 50, 0, 0, 1000],
          ["Intersegment Revenue", 40, 20, 0, 0, -60, 0],
          ["Total Segment Revenue", 640, 370, 50, 0, -60, 1000],
          ["Significant Segment Expenses", -380, -220, -35, 0, 0, -635],
          ["Other Segment Items", -60, -50, -5, 0, 0, -115],
          ["Segment Profit", 200, 100, 10, -55, -5, 250],
          ["Interest Expense", "", "", "", "", "", -30],
          ["Income Before Income Taxes", "", "", "", "", "", 220],
          ["Segment Assets", 1200, 800, 150, 350, -100, 2400],
          ["Capital Expenditures", 90, 50, 10, 15, 0, 165],
          ["Depreciation and Amortization", 60, 40, 5, 10, 0, 115],
          ["", "", "", "", "", "", ""],
          ["Geographic Revenue Disaggregation", "", "", "", "", "", ""],
          ["Americas", 550, "", "", "", "", ""],
          ["EMEA", 280, "", "", "", "", ""],
          ["APAC", 170, "", "", "", "", ""],
          ["Total Consolidated Geographic Revenue", 1000, "", "", "", "", ""],
        ],
      },
    ]);
    const cleanModel = await parseXlsxBytes(cleanBytes, "segment_clean.xlsx");
    const cleanRep = runSegmentAudit({ xlsxModel: cleanModel });
    expect(cleanRep.overallStatus).toBe("PASS");
    expect(cleanRep.failCount).toBe(0);
    expect(cleanRep.warningCount).toBe(0);
    expect(cleanRep.passCount).toBeGreaterThanOrEqual(14);
    expect(cleanRep.metrics.reportableSegmentCount).toBe(2);
    expect(cleanRep.metrics.geographicRegionCount).toBe(3);
    expect(cleanRep.metrics.consolidatedRevenue).toBeCloseTo(1000e6, 2);
    expect(cleanRep.metrics.reportableExternalRevCoveragePct).toBeCloseTo(0.95, 4);

    // 23-Pillar IC Deal-Room integration & EXACT 100% normalized weights!
    const dr = runExecutiveDiligenceSuite({ xlsxModel: cleanModel });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(23);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const segPillar = dr.pillars.find((p) => p.id === "SEGMENT_ASC280");
    expect(segPillar).toBeDefined();
    expect(segPillar!.status).toBe("PASS");
    expect(segPillar!.score).toBe(100);

    // XLSX export with live =COUNTIF & Markdown Memo
    const expBytes = exportSegmentAuditXlsx(cleanRep, { clientName: "Meridian Global Corp" });
    const expModel = await parseXlsxBytes(expBytes, "exp_seg.xlsx");
    expect(expModel.sheets.map((s) => s.name)).toContain("_Crossfoot_Segment_Audit");
    expect(expModel.sheets.map((s) => s.name)).toContain("_Crossfoot_Segment_Sched");
    expect(expModel.sheets[0]!.cells.get("B2")!.evaluatedValue).toBe(cleanRep.passCount);
    const memo = buildSegmentAuditMemoMarkdown(cleanRep, { clientName: "Meridian Global Corp" });
    expect(memo).toContain("ASC 280");
    expect(memo).toContain("Meridian Global Corp");

    // 2. Broken Segment Schedule: 75% External Revenue Threshold Failure (70% < 75%) + Uneliminated Intersegment Revenue + All Other > 10% + Major Customer 18% Watch!
    const brokenBytes = buildCleanXlsxBytes([
      {
        name: "Segment_Broken",
        rows: [
          ["IFRS 8 Segment Reporting (EUR in millions)", "", "", "", "", ""],
          ["Line Item", "Core SaaS", "All Other", "Corporate", "Eliminations", "Consolidated"],
          ["External Revenue", 700, 300, 0, 0, 1000],
          ["Intersegment Revenue", 50, 0, 0, -20, 30], // $30M uneliminated intersegment revenue!
          ["Total Segment Revenue", 750, 300, 0, -20, 1030],
          ["Segment Profit", 180, 60, -40, 0, 210], // Plug: sum = 200 vs reported 210!
          ["Major Customer Concentration (%)", { value: 0.18, styleIdx: 2 }, "", "", "", { value: 0.18, styleIdx: 2 }],
        ],
      },
    ]);
    const brokenModel = await parseXlsxBytes(brokenBytes, "segment_broken.xlsx");
    const brokenRep = runSegmentAudit({ xlsxModel: brokenModel });
    expect(brokenRep.currency).toBe("EUR");
    expect(brokenRep.metrics.standardLabel).toBe("IFRS 8");
    expect(brokenRep.overallStatus).toBe("FAIL");
    expect(brokenRep.checks.some((c) => c.kind === "SEG_75PCT_THRESHOLD_PROOF" && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.title.includes("Uneliminated Intersegment Revenue Break") && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.title.includes("CODM Segment Profit Bridge Break") && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.title.includes('"All Other" Exceeds 10%') && c.status === "WARNING")).toBe(true);
    expect(brokenRep.checks.some((c) => c.title.includes("Major Customer Concentration") && c.status === "WARNING")).toBe(true);

    // 3. Multi-Period Stacked Layout (Layout B) — pure external segment revenue + geographic long-lived assets
    const stackedBytes = buildCleanXlsxBytes([
      {
        name: "Stacked_Segments",
        rows: [
          ["ASC 280 Segment & Geographic Disaggregation ($M)", "FY 2024", "FY 2025"],
          ["Segment Revenue", "", ""],
          ["North America Cloud", 420, 500],
          ["Global Services", 260, 325],
          ["Consolidated Total", 680, 825],
          ["Geographic Long-Lived Assets", "", ""],
          ["United States", 600, 680],
          ["International", 300, 320],
          ["Total Consolidated", 900, 1000],
        ],
      },
    ]);
    const stackedRep = runSegmentAudit({ xlsxModel: await parseXlsxBytes(stackedBytes, "stacked.xlsx") });
    expect(stackedRep.overallStatus).toBe("PASS");
    expect(stackedRep.failCount).toBe(0);
    expect(stackedRep.checks.some((c) => c.kind === "SEG_GEOGRAPHIC_DISAGGREGATION_PROOF" && c.status === "PASS")).toBe(true);

    // 4. CLI `crossfoot segment` E2E
    const dir = mkdtempSync(join(tmpdir(), "cf-v45-seg-"));
    try {
      const cleanPath = join(dir, "clean_seg.xlsx");
      const brokenPath = join(dir, "broken_seg.xlsx");
      const outXlsx = join(dir, "out_seg.xlsx");
      const outMemo = join(dir, "out_seg.md");
      writeFileSync(cleanPath, cleanBytes);
      writeFileSync(brokenPath, brokenBytes);

      const okCode = await runCli([
        "segment",
        cleanPath,
        "--client",
        "Meridian Global Corp",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--fail-on-red",
      ]);
      expect(okCode).toBe(0);
      expect(readFileSync(outMemo, "utf8")).toContain("Meridian Global Corp");
      const failCode = await runCli(["segment", brokenPath, "--fail-on-red"]);
      expect(failCode).toBe(2);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("570 Canonical Institutional Excel, Sheets & ODF Functions (+10 New: MROUND_ADD, QUOTIENT_ADD, SQRTPI_ADD, FACTDOUBLE_ADD, MULTINOMIAL_ADD, SERIESSUM_ADD, ERF_ADD, ERFC_ADD, ISODD_ADD, ISEVEN_ADD)", async () => {
    const wbBytes = buildCleanXlsxBytes([
      {
        name: "S",
        rows: [
          [2, 7],
          [3, 8],
          [1, 9],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(wbBytes, "s570.xlsx");
    const sheet = wb.sheets[0]!;
    const evalF = (f: string) =>
      evaluateFormula(f, {
        currentSheet: "S",
        getCellValue: (_sh, col, row) => {
          const c = sheet.cells.get(`${String.fromCharCode(64 + col)}${row}`);
          const v = c?.evaluatedValue ?? c?.cachedValue ?? null;
          return { status: "OK" as const, value: typeof v === "number" ? v : null };
        },
      });

    expect(evalF("=MROUND_ADD(37.4, 5)").value).toBe(35);
    expect(evalF("=QUOTIENT_ADD(47, 6)").value).toBe(7);
    expect(Number(evalF("=SQRTPI_ADD(4)").value)).toBeCloseTo(Math.sqrt(4 * Math.PI), 10);
    expect(evalF("=FACTDOUBLE_ADD(9)").value).toBe(945);
    expect(evalF("=MULTINOMIAL_ADD(2, 3, 4)").value).toBe(1260);
    expect(evalF("=SERIESSUM_ADD(2, 1, 2, A1:A3)").value).toBe(60);
    expect(Number(evalF("=ERF_ADD(0.5, 1.5)").value)).toBeCloseTo(0.44560526866226424, 9);
    expect(Number(evalF("=ERFC_ADD(0.5)").value)).toBeCloseTo(0.4795001221869535, 9);
    // RT35-05: Calc Analysis Add-In ISODD_ADD / ISEVEN_ADD return numeric 1/0 (TYPE=1)!
    expect(evalF("=ISODD_ADD(7)").value).toBe(1);
    expect(evalF("=ISEVEN_ADD(8)").value).toBe(1);
    expect(evalF("=ISODD_ADD(8)").value).toBe(0);
    expect(evalF("=ISEVEN_ADD(7)").value).toBe(0);
    expect(evalF("=TYPE(ISODD_ADD(7))").value).toBe(1);
    expect(evalF("=ISODD_ADD(7)=1").value).toBe(true);

    // ARRAYFORMULA broadcast on new unary _ADD functions!
    const arrOdd = evalF("=ARRAYFORMULA(ISODD_ADD(B1:B3))");
    expect(arrOdd.status).toBe("OK");
    expect(arrOdd.matrix).toEqual([[1], [0], [1]]);
  });

  test("Web Studio v4.5.0 DOM & Strict CSP Invariants (#open-segment-btn, #segment-panel, 23 Pillars, ZERO inline style=, ZERO innerHTML)", () => {
    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(html).toContain('id="open-segment-btn"');
    expect(html).toContain('id="segment-panel"');
    expect(html).toContain('id="segment-summary-grid"');
    expect(html).toContain('id="segment-checks-tbody"');
    expect(html).toMatch(/(?:2[3-9]|[3-9]\d) Pillars/);
    expect(html).toMatch(/Crossfoot v(?:4\.[5-9]|(?:[5-9]|[1-9]\d+)\.\d+)\.\d+/);
    expect(html).not.toMatch(/\sstyle\s*=/i);
    expect(mainTs).not.toMatch(/\.innerHTML\s*=/);
  });
});
