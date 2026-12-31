import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  CROSSFOOT_VERSION,
  renderSelfStorageColdStorageAuditMarkdown,
  runExecutiveDiligenceSuite,
  runSelfStorageColdStorageReitAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  exportSelfStorageColdStorageAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { evaluateFormula, type EvalContext } from "../../packages/xlsx/src/formula.ts";

describe("Crossfoot v11.0.0 — MEGA MILESTONE (100th Red-Team Edition): Institutional Self-Storage, Cold-Storage & Specialty Infra REITs (#88), 88-Pillar Deal-Room & 1,230 CANONICAL FUNCTIONS!", () => {
  test("PASS: Clean Public Storage / Extra Space 2-period schedule ties all 16 proofs + 2 carryforwards + 66-col 2-tab live COUNTIF .xlsx export", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "PSA_EXR_SelfStorage",
        rows: [
          ["Public Storage / Extra Space Storage — Supplemental Package ($ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Self-Storage Rental Revenue", 4200, 4440],
          ["Tenant Reinsurance & Ancillary Revenue", 350, 380],
          ["Third-Party Management Fee Revenue", 150, 180],
          ["Total Consolidated Revenue", 4700, 5000],
          ["Net Rentable SqFt (millions)", 220, 224],
          ["Occupied SqFt (millions)", 202.4, 208.32],
          ["Physical Occupancy %", 92.0, 93.0],
          ["Economic Occupancy %", 89.5, 90.5],
          ["Discount Spread %", 2.5, 2.5],
          ["Realized Annual Rent per Occupied SqFt ($/sf)", 21.33, 21.89],
          ["RevPAF ($/sf)", 19.09, 19.81],
          ["Street Rate ($/sf)", 19.62, 20.58],
          ["In-Place Rent ($/sf)", 21.33, 21.89],
          ["Street-to-In-Place Rent Spread %", -8.02, -5.98],
          ["Same-Store Revenue", 4200, 4437.44],
          ["Same-Store Operating Expenses", 1050, 1087.17],
          ["Same-Store NOI", 3150, 3350.27],
          ["Same-Store NOI Margin %", 75.0, 75.5],
          ["Same-Store Expense Ratio %", 25.0, 24.5],
          ["Property Operating Expenses", 1222, 1275],
          ["Total Property NOI", 3478, 3725],
          ["Total NOI Margin %", 74.0, 74.5],
          ["Beginning Facilities", 3300, 3360],
          ["Facilities Added", 75, 80],
          ["Facilities Disposed", 15, 10],
          ["Ending Facilities", 3360, 3430],
          ["Beginning NRSF (millions)", 216, 220],
          ["NRSF Added (millions)", 5, 5],
          ["NRSF Disposed (millions)", 1, 1],
          ["Ending NRSF (millions)", 220, 224],
          ["GAAP Net Income", 1850, 2020],
          ["Real Estate Depreciation & Amortization", 1150, 1200],
          ["Gains on Sale of Real Estate", 50, 40],
          ["Non-Core FFO Adjustments", 50, 40],
          ["Core FFO", 3000, 3220],
          ["Diluted Shares (millions)", 175, 175],
          ["Core FFO per Diluted Share", 17.14, 18.4],
          ["Recurring CapEx", 250, 260],
          ["Straight-Line Rent & SBC Adjustments", 50, 50],
          ["AFFO", 2800, 3010],
          ["AFFO per Diluted Share", 16.0, 17.2],
          ["Dividends per Share", 12.0, 12.6],
          ["AFFO Payout Ratio %", 75.0, 73.26],
          ["Market Cap Rate %", 5.5, 5.5],
          ["Implied Gross Asset Value", 63236.36, 67727.27],
          ["Total Debt", 9500, 9600],
          ["Cash and Cash Equivalents", 500, 600],
          ["Preferred Equity", 4000, 4000],
          ["Implied Net Asset Value", 50236.36, 54727.27],
          ["Implied NAV per Share", 287.06, 312.73],
          ["Net Debt", 9000, 9000],
          ["Adjusted EBITDAre", 3300, 3550],
          ["Net Debt / Adj. EBITDAre", 2.73, 2.54],
          ["Fixed Charges", 550, 560],
          ["Fixed Charge Coverage Ratio", 6.0, 6.34],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "psa_exr_2025.xlsx");
    const rep = runSelfStorageColdStorageReitAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBeGreaterThanOrEqual(48);
    expect(rep.metrics.subsector).toBe("SELF_STORAGE_REIT");
    expect(rep.metrics.latestTotalRevenue).toBeCloseTo(5e9, -5);
    expect(rep.metrics.latestPhysicalOccupancyPct).toBeCloseTo(93.0, 1);
    expect(rep.metrics.latestRevPaf).toBeCloseTo(19.81, 2);
    expect(rep.metrics.latestSameStoreNoiMarginPct).toBeCloseTo(75.5, 1);
    expect(rep.metrics.latestAffoPerShare).toBeCloseTo(17.2, 2);
    expect(rep.metrics.latestImpliedNavPerShare).toBeCloseTo(312.73, 1);
    expect(rep.metrics.latestNetDebtToEbitdare).toBeCloseTo(2.54, 2);

    const md = renderSelfStorageColdStorageAuditMarkdown(rep);
    expect(md).toContain("Self-Storage, Cold-Storage & Specialty Infrastructure REITs");
    expect(md).toContain("$5.00B");

    const expBytes = exportSelfStorageColdStorageAuditXlsx(rep, { clientName: "Public Storage" });
    const expWb = await parseXlsxBytes(expBytes, "psa_audit.xlsx");
    expect(expWb.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Storage_Audit", "_Crossfoot_Storage_Sched"]);
    const schedSheet = expWb.sheets.find((s) => s.name === "_Crossfoot_Storage_Sched")!;
    const headerCols = [...schedSheet.cells.values()].filter((c) => c.row === 1).length;
    expect(headerCols).toBe(66);
  });

  test("Cold-Storage (Lineage / Americold) Pallet/Throughput proofs + FAIL & 5 Peer-Tiered AMBER Watches", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "LINE_COLD_Stress",
        rows: [
          ["Lineage Inc. Cold-Storage REIT ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Warehouse Services Revenue", 3000],
          ["Ancillary Revenue", 500],
          ["Total Revenue", 3800], // $300M mix break!
          ["Total Pallet Positions (millions)", 5.0],
          ["Occupied Pallets (millions)", 3.5],
          ["Economic Pallet Occupancy %", 70.0], // < 75% Cold-Storage watch!
          ["Revenue per Occupied Pallet", 857.14], // 3.5M * 857.14 = 3000M PASS
          ["Same-Store Revenue", 3000],
          ["Same-Store Operating Expenses", 2250],
          ["Same-Store NOI", 750],
          ["Same-Store NOI Margin %", 25.0], // < 30% Cold-Storage watch!
          ["Street Rate ($/sf)", 16.0],
          ["In-Place Rent ($/sf)", 20.0],
          ["Street-to-In-Place Rent Spread %", -20.0], // < -15% roll-down watch!
          ["AFFO", 400],
          ["Total Common Dividends", 380],
          ["AFFO Payout Ratio %", 95.0], // > 90% watch!
          ["Total Debt", 7200],
          ["Cash and Cash Equivalents", 200],
          ["Net Debt", 7000],
          ["Adjusted EBITDAre", 1000],
          ["Net Debt / Adj. EBITDAre", 7.0], // > 6.5x Cold-Storage watch!
        ],
      },
    ]);
    const rep = runSelfStorageColdStorageReitAudit({ xlsxModel: await parseXlsxBytes(bytes, "cold_stress.xlsx") });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.metrics.subsector).toBe("COLD_STORAGE_REIT");
    expect(rep.checks.some((c) => c.kind === "STOR_REV_MIX_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "STOR_COLD_PALLET_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "STOR_WATCH_OCCUPANCY" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "STOR_WATCH_SS_NOI_MARGIN" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "STOR_WATCH_STREET_SPREAD" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "STOR_WATCH_AFFO_PAYOUT" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "STOR_WATCH_LEVERAGE" && c.status === "WARNING")).toBe(true);
  });

  test("88-PILLAR IC DEAL-ROOM: exact 100% weights (12×2% + 76×1% = 100%), SELF_STORAGE_COLD_REITS integrated & PENSION_ASC715 rebalanced to 1%", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "CUBE_SelfStorage",
        rows: [
          ["CubeSmart Self-Storage REIT ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Self-Storage Rental Revenue", 950],
          ["Ancillary Revenue", 120],
          ["Third-Party Management Fees", 40],
          ["Total Revenue", 1110],
          ["Same-Store Revenue", 950],
          ["Same-Store Operating Expenses", 266],
          ["Same-Store NOI", 684],
          ["Same-Store NOI Margin %", 72.0],
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(bytes, "cube.xlsx") });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(88);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const storPillar = dr.pillars.find((p) => p.id === "SELF_STORAGE_COLD_REITS");
    expect(storPillar?.status).toBe("PASS");
    expect(storPillar?.weight).toBe(1);
    const penPillar = dr.pillars.find((p) => p.id === "PENSION_ASC715");
    expect(penPillar?.weight).toBe(1);

    const emptyDr = runExecutiveDiligenceSuite({});
    expect(emptyDr.pillars.length).toBeGreaterThanOrEqual(88);
    expect(emptyDr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
  });

  test("1,230 CANONICAL FUNCTIONS: +10 new v11.0.0 LEGACY.* handlers (FORECAST.ETS.{ADD,PI.ADD,STAT.ADD,MULT,PI.MULT,STAT.MULT}, NUMBERSTRING, B, ROT13, REGEX) + 1,230/1,230 STRICTLY UNIQUE Oracle rows!", () => {
    const grid: Record<string, number | string | null> = {
      A1: 1, B1: 100,
      A2: 2, B2: 110,
      A3: 3, B3: 120,
      A4: 4, B4: 130,
      A5: 5, B5: 140,
      A6: 6, B6: 150,
    };
    const ctx: EvalContext = {
      currentSheet: "Model",
      getCellValue: (_s: string, col: number, row: number) => {
        const key = `${String.fromCharCode(64 + col)}${row}`;
        return { status: "OK", value: grid[key] ?? null };
      },
      resolveDefinedName: (name: string) => (name.toUpperCase() === "MY_RNG" ? "Model!A1:A2" : undefined),
    };

    expect(Number(evaluateFormula("=LEGACY.FORECAST.ETS.ADD(7,B1:B6,A1:A6)", ctx).value)).toBeCloseTo(160, 0);
    expect(Number(evaluateFormula("=LEGACY.FORECAST.ETS.PI.ADD(7,B1:B6,A1:A6)", ctx).value)).toBeGreaterThanOrEqual(0);
    expect(evaluateFormula("=LEGACY.FORECAST.ETS.STAT.ADD(B1:B6,A1:A6,1)", ctx).status).toBe("OK");
    expect(Number(evaluateFormula("=LEGACY.FORECAST.ETS.MULT(7,B1:B6,A1:A6)", ctx).value)).toBeCloseTo(160, 0);
    expect(Number(evaluateFormula("=LEGACY.FORECAST.ETS.PI.MULT(7,B1:B6,A1:A6)", ctx).value)).toBeGreaterThanOrEqual(0);
    expect(evaluateFormula("=LEGACY.FORECAST.ETS.STAT.MULT(B1:B6,A1:A6,1)", ctx).status).toBe("OK");
    expect(evaluateFormula("=LEGACY.NUMBERSTRING(123,1)", ctx).status).toBe("OK");
    expect(Number(evaluateFormula("=LEGACY.B(10,0.4,3,5)", ctx).value)).toBeCloseTo(0.6664716288, 6);
    expect(evaluateFormula('=LEGACY.ROT13("PublicStorage")', ctx).value).toBe("ChoyvpFgbentr");
    expect(evaluateFormula('=LEGACY.REGEX("PSA-2026-REIT","\\d{4}")', ctx).value).toBe("2026");

    // Strict guards (bool, empty_arg, defined-name range, negative fraction)
    expect(evaluateFormula("=LEGACY.FORECAST.ETS.ADD(TRUE,B1:B6,A1:A6)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.NUMBERSTRING(TRUE,1)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.NUMBERSTRING(MY_RNG,1)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.B(10,0.4,-0.5)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=LEGACY.B(TRUE,0.4,3)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.ROT13(MY_RNG)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEGACY.REGEX(MY_RNG,"\\d+")', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEGACY.REGEX(TRUE,"\\d+")', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // Verify 1,230 / 1,230 STRICTLY UNIQUE LIVE CALC ORACLE ROWS!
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
    expect(seenLabels.size).toBeGreaterThanOrEqual(1230);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot storage` end-to-end + Web Studio v11.0.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v110-"));
    try {
      const inPath = join(dir, "exr.xlsx");
      const outXlsx = join(dir, "exr_audit.xlsx");
      const outMemo = join(dir, "exr_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "EXR_SelfStorage",
            rows: [
              ["Extra Space Storage Inc. ($ in millions)"],
              ["Metric", "FY 2025"],
              ["Self-Storage Rental Revenue", 2900],
              ["Tenant Insurance Revenue", 300],
              ["Third-Party Management Fees", 120],
              ["Total Revenue", 3320],
              ["Same-Store Revenue", 2900],
              ["Same-Store Operating Expenses", 725],
              ["Same-Store NOI", 2175],
              ["Same-Store NOI Margin %", 75.0],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "storage",
          inPath,
          "--client",
          "Extra Space Storage",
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
      expect(readFileSync(outMemo, "utf-8")).toContain("Self-Storage, Cold-Storage & Specialty Infrastructure REITs");
      const parsedXlsx = await parseXlsxBytes(readFileSync(outXlsx), "exr_audit.xlsx");
      expect(parsedXlsx.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Storage_Audit", "_Crossfoot_Storage_Sched"]);

      const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
      expect(CROSSFOOT_VERSION).toMatch(/^1[1-9]\.\d+\./);
      expect(html).toMatch(/Crossfoot v1[1-9]\.\d+\./);
      expect(html).toContain('id="open-storage-btn"');
      expect(html).toContain('id="storage-panel"');
      expect(html).toMatch(/\((?:88|89|9\d) Pillars\)/);
      expect(html).not.toMatch(/\sstyle=/i);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
