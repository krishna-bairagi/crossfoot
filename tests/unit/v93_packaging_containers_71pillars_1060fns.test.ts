import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  CROSSFOOT_VERSION,
  buildPackagingContainersAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runPackagingContainersAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportPackagingContainersAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v9.3.0 — Packaging, Paperboard, Corrugated & Beverage Containers (#71), 71-Pillar Deal-Room & 1,060 CANONICAL FUNCTIONS!", () => {
  test("PASS: Clean Smurfit Westrock / PKG / Ball Corp 2-period schedule ties all 16 proofs (32 PASS checks) + 2-tab live COUNTIF 39-col .xlsx export", async () => {
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "PKG_Smurfit_Packaging",
        rows: [
          ["Packaging Corp of America (PKG) — Corrugated & Containerboard Supplement ($ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Containerboard Shipments (M tons)", 10, 10.5],
          ["Mill Production Volume (M tons)", 10.2, 10.8],
          ["Mill Nameplate Capacity (M tons)", 11.0, 11.5],
          ["Mill Operating Rate (%)", 10.2 / 11.0, 10.8 / 11.5],
          ["Internal Box Plant Consumption (M tons)", 8.67, 9.18],
          ["Vertical Integration Rate (%)", 8.67 / 10.2, 9.18 / 10.8],
          ["Realized Containerboard Price ($/ton)", 900, 940],
          ["OCC Fiber Cost ($/ton)", 420, 440],
          ["Unit Fiber Spread ($/ton)", 480, 500],
          ["Price/Mix Growth (%)", 0.044, 0.044],
          ["Volume Growth (%)", 0.030, 0.050],
          ["Organic Revenue Growth (%)", 0.074, 0.094],
          ["Corrugated Packaging Revenue ($M)", 9000, 9870],
          ["Beverage Can Revenue ($M)", 2000, 2130],
          ["Flexible Plastics Revenue ($M)", 1000, 1000],
          ["Total Packaging Revenue ($M)", 12000, 13000],
          ["Raw Material Cost ($M)", 5400, 5720],
          ["Raw Material Cost (%)", 5400 / 12000, 5720 / 13000],
          ["Cost of Revenues ($M)", 9120, 9750],
          ["Gross Profit ($M)", 2880, 3250],
          ["Gross Margin (%)", 0.24, 0.25],
          ["SG&A Expenses ($M)", 1200, 1300],
          ["Depreciation and Amortization ($M)", 720, 780],
          ["Adjusted EBITDA ($M)", 2400, 2730],
          ["Adjusted EBITDA Margin (%)", 0.20, 0.21],
          ["Unit Adjusted EBITDA ($/ton)", 240, 260],
          ["Operating Cash Flow ($M)", 2000, 2300],
          ["Capital Expenditures ($M)", 600, 650],
          ["Free Cash Flow ($M)", 1400, 1650],
          ["FCF Conversion (%)", 1400 / 2400, 1650 / 2730],
          ["Total Debt ($M)", 6000, 5800],
          ["Cash and Cash Equivalents ($M)", 1200, 1400],
          ["Net Debt ($M)", 4800, 4400],
          ["Net Debt / EBITDA (x)", 4800 / 2400, 4400 / 2730],
        ],
      },
    ]);

    const rep = runPackagingContainersAudit({ xlsxModel: await parseXlsxBytes(xlsxBytes, "pkg_clean.xlsx") });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBe(32);
    expect(rep.metrics.latestShipmentsTons).toBe(10.5e6);
    expect(rep.metrics.latestMillOperRatePct).toBeCloseTo(10.8 / 11.5, 4);
    expect(rep.metrics.latestIntegrationRatePct).toBeCloseTo(0.85, 4);
    expect(rep.metrics.latestAdjEbitdaMarginPct).toBeCloseTo(0.21, 4);
    expect(rep.metrics.latestNetLeverage).toBeCloseTo(4400 / 2730, 4);

    // 2-tab live COUNTIF 39-col .xlsx export
    const outXlsx = exportPackagingContainersAuditXlsx(rep, { clientName: "Packaging Corp of America" });
    const parsedOut = await parseXlsxBytes(outXlsx, "pkg_audit.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Pkg_Audit", "_Crossfoot_Pkg_Sched"]);
    expect(parsedOut.sheets[1]!.colCount).toBe(39);
    const passCell = Array.from(parsedOut.sheets[0]!.cells.values()).find((c) => c.formula?.includes("COUNTIF(") && c.formula.includes('"PASS"'));
    expect(passCell?.evaluatedValue).toBe(rep.passCount);
  });

  test("FAIL & 5 AMBER Watches: catches Rev Mix break, Mill Rate < 85%, Integration < 70%, RawMat > 55%, EBITDA Margin < 14% & Net Lev > 3.5x", async () => {
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "StressPackaging",
        rows: [
          ["Stressed Containerboard & Can Packaging ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Mill Production Volume (M tons)", 8.0],
          ["Mill Nameplate Capacity (M tons)", 10.0],
          ["Mill Operating Rate (%)", 0.80], // < 85% AMBER
          ["Internal Box Plant Consumption (M tons)", 5.2],
          ["Vertical Integration Rate (%)", 0.65], // < 70% AMBER
          ["Corrugated Packaging Revenue ($M)", 6000],
          ["Beverage Can Revenue ($M)", 2000],
          ["Total Packaging Revenue ($M)", 8500], // Broken! Expected 8000 -> FAIL
          ["Raw Material Cost ($M)", 5100],
          ["Raw Material Cost (%)", 0.60], // > 55% AMBER
          ["Adjusted EBITDA ($M)", 1020],
          ["Adjusted EBITDA Margin (%)", 0.12], // < 14% AMBER
          ["Total Debt ($M)", 4500],
          ["Cash and Cash Equivalents ($M)", 400],
          ["Net Debt ($M)", 4100],
          ["Net Debt / EBITDA (x)", 4100 / 1020], // 4.02x > 3.5x AMBER
        ],
      },
    ]);
    const rep = runPackagingContainersAudit({ xlsxModel: await parseXlsxBytes(xlsxBytes, "stress_pkg.xlsx") });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.some((c) => c.accountKey === "PKG_REV_MIX_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "PKG_WATCH_LOW_MILL_RATE" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "PKG_WATCH_LOW_INTEGRATION" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "PKG_WATCH_HIGH_RAWMAT_COST" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "PKG_WATCH_WEAK_EBITDA_MARGIN" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "PKG_WATCH_HIGH_NET_LEVERAGE" && c.status === "WARNING")).toBe(true);
  });

  test("71-PILLAR IC DEAL-ROOM: exact 100% weights (29×2% + 42×1% = 100%), PACKAGING_PAPER_CONTAINERS integrated & SALE_LEASEBACK_ASC842 rebalanced to 1%", async () => {
    const pkgBytes = buildCleanXlsxBytes([
      {
        name: "BallCorp_Cans",
        rows: [
          ["Ball Corp — Beverage Can & Aluminum Packaging ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Mill Production Volume (M tons)", 9.0],
          ["Mill Nameplate Capacity (M tons)", 10.0],
          ["Mill Operating Rate (%)", 0.90],
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(pkgBytes, "ball.xlsx") });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(71);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const pkgPillar = dr.pillars.find((p) => p.id === "PACKAGING_PAPER_CONTAINERS");
    expect(pkgPillar?.status).toBe("PASS");
    expect(pkgPillar?.weight).toBe(1);
    const slbPillar = dr.pillars.find((p) => p.id === "SALE_LEASEBACK_ASC842");
    expect(slbPillar?.weight).toBe(1);

    const emptyDr = runExecutiveDiligenceSuite({});
    expect(emptyDr.pillars.length).toBeGreaterThanOrEqual(71);
    expect(emptyDr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
  });

  test("1,060 CANONICAL FUNCTIONS: +10 new v9.3.0 LEGACY.* Text, Reference & Regression handlers + strict empty_arg + 1,060/1,060 STRICTLY UNIQUE Oracle rows!", () => {
    const grid: Record<string, number | string | null> = {
      "1,1": 1, "1,2": 2, "1,3": 3, "1,4": 4,
      "2,1": 100, "2,2": 120, "2,3": 140, "2,4": 160,
      "3,1": 1200, "3,2": 850, "3,3": 950, "3,4": 400,
      "4,1": 500, "4,2": 1000, "4,3": 2000,
    };
    const ctx = {
      currentSheet: "Model",
      getCellValue: (_s: string, col: number, row: number) => ({ status: "OK" as const, value: grid[`${col},${row}`] ?? null }),
      getSheetIndex: (name: string) => (name === "Model" ? 2 : 1),
      getSheetCount: () => 2,
    };

    expect(evaluateFormula('=LEGACY.UNICODE("Packaging")', ctx)).toEqual({ status: "OK", value: 80 });
    expect(evaluateFormula('=LEGACY.NUMBERVALUE("2.500,75",",",".")', ctx)).toEqual({ status: "OK", value: 2500.75 });
    expect(evaluateFormula("=LEGACY.FIXED(1845.678,1,TRUE)", ctx)).toEqual({ status: "OK", value: "1845.7" });
    expect(evaluateFormula('=LEGACY.SHEET("Model")', ctx)).toEqual({ status: "OK", value: 2 });
    expect(evaluateFormula("=LEGACY.SHEETS(A1:D4)", ctx)).toEqual({ status: "OK", value: 1 });
    expect(evaluateFormula('=LEGACY.HYPERLINK("https://crossfoot.dev","PkgAudit")', ctx)).toEqual({ status: "OK", value: "PkgAudit" });
    expect(evaluateFormula("=INDEX(LEGACY.LINEST(B1:B4,A1:A4,TRUE,FALSE),1,2)", ctx).value).toBeCloseTo(80, 10);
    expect(evaluateFormula("=INDEX(LEGACY.TREND(B1:B4,A1:A4,5,TRUE),1,1)", ctx).value).toBeCloseTo(180, 10);
    expect(Number(evaluateFormula("=INDEX(LEGACY.GROWTH(B1:B4,A1:A4,4,TRUE),1,1)", ctx).value)).toBeGreaterThan(155);
    expect(evaluateFormula("=INDEX(LEGACY.FREQUENCY(C1:C4,D1:D3),2,1)", ctx)).toEqual({ status: "OK", value: 2 });

    // Strict empty_arg guards across all 10 new LEGACY.* handlers
    for (const f of [
      "=LEGACY.UNICODE()",
      '=LEGACY.NUMBERVALUE("100",)',
      "=LEGACY.FIXED(100,)",
      "=LEGACY.SHEET(,)",
      "=LEGACY.SHEETS(,)",
      '=LEGACY.HYPERLINK("https://crossfoot.dev",)',
      "=LEGACY.LINEST(B1:B4,)",
      "=LEGACY.TREND(B1:B4,)",
      "=LEGACY.GROWTH(B1:B4,)",
      "=LEGACY.FREQUENCY(C1:C4,)",
    ]) {
      expect(evaluateFormula(f, ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    }

    // Verify 1,060 / 1,060 STRICTLY UNIQUE LIVE CALC ORACLE ROWS!
    const oracleSrc = readFileSync(join(process.cwd(), "tests/oracle/libreoffice_xlsx_oracle.test.ts"), "utf8");
    const rowRe = /^\s*\["([A-Z0-9_]+)",\s*\{\s*formula:\s*(?:"([^"]+)"|'([^']+)')\s*\}\],/gm;
    const seenLabels = new Set<string>();
    const seenFormulas = new Set<string>();
    const dupLabels: string[] = [];
    const dupFormulas: string[] = [];
    let m: RegExpExecArray | null;
    while ((m = rowRe.exec(oracleSrc)) !== null) {
      const lbl = m[1]!;
      const f = m[2] ?? m[3]!;
      if (seenLabels.has(lbl)) dupLabels.push(lbl);
      if (seenFormulas.has(f)) dupFormulas.push(f);
      seenLabels.add(lbl);
      seenFormulas.add(f);
    }
    expect(seenLabels.size).toBeGreaterThanOrEqual(1060);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot packaging` end-to-end + Web Studio v9.3.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v93-"));
    try {
      const inPath = join(dir, "amcr.xlsx");
      const outXlsx = join(dir, "amcr_audit.xlsx");
      const outMemo = join(dir, "amcr_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "Amcor_Flexibles",
            rows: [
              ["Amcor plc (AMCR) — Flexible & Rigid Packaging ($ in millions)"],
              ["Metric", "FY 2025"],
              ["Mill Production Volume (M tons)", 4.6],
              ["Mill Nameplate Capacity (M tons)", 5.0],
              ["Mill Operating Rate (%)", 0.92],
              ["Price/Mix Growth (%)", 0.02],
              ["Volume Growth (%)", 0.03],
              ["Organic Revenue Growth (%)", 0.05],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "packaging",
          inPath,
          "--client",
          "Amcor plc",
          "--out-xlsx",
          outXlsx,
          "--out-memo",
          outMemo,
          "--json",
          "--fail-on-red",
        ],
        { encoding: "utf-8" },
      );
      expect(res.status).toBe(0);
      const parsed = JSON.parse(res.stdout);
      expect(parsed.overallStatus).toBe("PASS");
      expect(readFileSync(outMemo, "utf-8")).toContain("Amcor plc");
      const parsedXlsx = await parseXlsxBytes(readFileSync(outXlsx), "amcr_audit.xlsx");
      expect(parsedXlsx.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Pkg_Audit", "_Crossfoot_Pkg_Sched"]);

      const memo = buildPackagingContainersAuditMemoMarkdown(parsed, { clientName: "Amcor plc" });
      expect(memo).toContain("Packaging, Paperboard, Corrugated & Beverage Containers Audit Memo");

      const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
      expect(CROSSFOOT_VERSION).toMatch(/^(?:9\.[3-9]|\d{2,})\./);
      expect(html).toMatch(/Crossfoot v(?:9\.[3-9]|\d{2,})\./);
      expect(html).toContain('id="open-packaging-btn"');
      expect(html).toContain('id="packaging-panel"');
      expect(html).toMatch(/\((?:71|[7-9]\d) Pillars\)/);
      expect(html).not.toMatch(/\sstyle=/i);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
