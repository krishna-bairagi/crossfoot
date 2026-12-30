import { describe, expect, test } from "bun:test";
import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  buildInventoryMemoMarkdown,
  CROSSFOOT_VERSION,
  runExecutiveDiligenceSuite,
  runInventoryAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  exportInventoryAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v4.0.0 — 520 Canonical Excel Functions (+10 New) & Commercial Engine #18 (ASC 330 / IAS 2 Inventory Valuation)", () => {
  test("Version & +10 New Canonical Functional Operators (ADD, MINUS, MULTIPLY, DIVIDE, GT, GTE, LT, LTE, EQ, NE)", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^(?:[4-9]|[1-9]\d+)\./);
    const wbBytes = buildCleanXlsxBytes([
      {
        name: "Ops",
        rows: [
          ["Metric", "Formula"],
          ["ADD", { formula: "=ADD(125.5, 74.5)" }],
          ["MINUS", { formula: "=MINUS(500, 125)" }],
          ["MULTIPLY", { formula: "=MULTIPLY(12, 15)" }],
          ["DIVIDE", { formula: "=DIVIDE(900, 12)" }],
          ["DIVIDE_ZERO", { formula: "=IFERROR(DIVIDE(10, 0), -1)" }],
          ["GT_T", { formula: "=GT(10, 5)" }],
          ["GT_F", { formula: "=GT(5, 5)" }],
          ["GTE_T", { formula: "=GTE(5, 5)" }],
          ["LT_T", { formula: "=LT(3, 9)" }],
          ["LTE_T", { formula: "=LTE(9, 9)" }],
          ["EQ_CI", { formula: '=EQ("ASC330", "asc330")' }],
          ["NE_T", { formula: "=NE(10, 20)" }],
          ["NE_F", { formula: "=NE(20, 20)" }],
          ["MAP_ADD", { formula: "=SUM(MAP(B2:B4, LAMBDA(x, ADD(x, 10))))" }],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(wbBytes, "v40_520fns.xlsx");
    const sh = wb.sheets[0]!;
    const v = (r: number) => sh.cells.get(`B${r}`)?.evaluatedValue;
    expect(v(2)).toBe(200);
    expect(v(3)).toBe(375);
    expect(v(4)).toBe(180);
    expect(v(5)).toBe(75);
    expect(v(6)).toBe(-1);
    expect(v(7)).toBe(true);
    expect(v(8)).toBe(false);
    expect(v(9)).toBe(true);
    expect(v(10)).toBe(true);
    expect(v(11)).toBe(true);
    expect(v(12)).toBe(true);
    expect(v(13)).toBe(true);
    expect(v(14)).toBe(false);
    expect(v(15)).toBe(785); // (200+10)+(375+10)+(180+10)
  });

  test("Commercial Engine #18: Clean ASC 330 Inventory Rollforward + Components + LIFO Reserve + LCNRV + Unit Costing + 18-Pillar Deal-Room + Export + CLI + Broken Detection", async () => {
    const cleanBytes = buildCleanXlsxBytes([
      {
        name: "Inventory_Rollforward",
        rows: [
          ["Meridian Manufacturing — ASC 330 / IAS 2 Inventory Valuation ($ in thousands, units in thousands)", "", ""],
          ["Line Item", "FY2024", "FY2025"],
          ["Inventory Rollforward", "", ""],
          ["Beginning Inventory", 10_000, 12_000],
          ["Inventory Purchases", 40_000, 45_000],
          ["Cost of Goods Sold", -37_500, -43_000],
          ["Inventory Write-Down", -500, -400],
          ["Ending Inventory", { formula: "=B4+B5+B6+B7", cachedValue: 12_000 }, { formula: "=C4+C5+C6+C7", cachedValue: 13_600 }],
          ["Inventory Components", "", ""],
          ["Raw Materials", 3_500, 4_000],
          ["Work-in-Process", 2_500, 2_800],
          ["Finished Goods", 6_600, 7_500],
          ["Gross Inventory", { formula: "=B10+B11+B12", cachedValue: 12_600 }, { formula: "=C10+C11+C12", cachedValue: 14_300 }],
          ["Obsolescence Reserve", -600, -700],
          ["LIFO Reserve Bridge", "", ""],
          ["FIFO Inventory", 13_500, 15_400],
          ["Beginning LIFO Reserve", 1_200, 1_500],
          ["Change in LIFO Reserve", 300, 300],
          ["LIFO Reserve", 1_500, 1_800],
          ["LIFO Inventory", { formula: "=B16-B19", cachedValue: 12_000 }, { formula: "=C16-C19", cachedValue: 13_600 }],
          ["Unit Costing", "", ""],
          ["Beginning Units", 1_000, 1_200],
          ["Units Purchased", 4_000, 4_500],
          ["Units Sold", -3_800, -4_340],
          ["Ending Units", { formula: "=B22+B23+B24", cachedValue: 1_200 }, { formula: "=C22+C23+C24", cachedValue: 1_360 }],
          ["Unit Cost", 10.0, 10.0],
        ],
      },
    ]);

    const cleanWb = await parseXlsxBytes(cleanBytes, "meridian_inv.xlsx");
    const cleanRep = runInventoryAudit({ xlsxModel: cleanWb });
    expect(cleanRep.overallStatus).toBe("PASS");
    expect(cleanRep.failCount).toBe(0);
    expect(cleanRep.passCount).toBeGreaterThanOrEqual(14);
    expect(cleanRep.metrics.latestEndingInventory).toBe(13_600_000);
    expect(cleanRep.metrics.latestLifoReserve).toBe(1_800_000);
    expect(cleanRep.metrics.latestInventoryTurnover).toBeCloseTo(43_000_000 / 12_800_000, 3);

    // 18+-Pillar Deal-Room integration & weights sum strictly to 100%!
    const drRep = runExecutiveDiligenceSuite({ xlsxModel: cleanWb });
    expect(drRep.pillars.length).toBeGreaterThanOrEqual(18);
    expect(drRep.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const invPillar = drRep.pillars.find((p) => p.id === "INVENTORY_ASC330")!;
    expect(invPillar.status).toBe("PASS");
    expect(invPillar.score).toBe(100);

    // Export Inventory Audit .xlsx & Memo Markdown
    const expBytes = exportInventoryAuditXlsx(cleanRep, { clientName: "Meridian Manufacturing" });
    const expWb = await parseXlsxBytes(expBytes, "inv_out.xlsx");
    expect(expWb.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Inv_Audit", "_Crossfoot_Inv_Schedule"]);
    const memo = buildInventoryMemoMarkdown(cleanRep, { clientName: "Meridian Manufacturing" });
    expect(memo).toContain("ASC 330 / IAS 2");
    expect(memo).toContain("LIFO Reserve");

    // Non-inventory plain 3-statement exclusion (0% false positives!)
    const plainBs = buildCleanXlsxBytes([
      {
        name: "Financials",
        rows: [
          ["Line Item", "FY2025"],
          ["Revenue", 100_000_000],
          ["COGS", 60_000_000],
          ["Inventory", 12_000_000],
        ],
      },
    ]);
    expect(runInventoryAudit({ xlsxModel: await parseXlsxBytes(plainBs, "plain.xlsx") }).overallStatus).toBe("INCOMPLETE");

    // Broken LCNRV + Broken LIFO + Broken Rollforward + Broken Unit Costing detection
    const brokenBytes = buildCleanXlsxBytes([
      {
        name: "ASC330_Broken",
        rows: [
          ["ASC 330 Inventory Valuation (USD)", ""],
          ["Line Item", "FY2025"],
          ["Beginning Inventory", 1_000_000],
          ["Inventory Purchases", 2_000_000],
          ["Cost of Goods Sold", -1_800_000],
          ["Ending Inventory", 1_500_000], // Break! 1M + 2M - 1.8M = 1.2M AND exceeds NRV 900k!
          ["Historical Cost", 1_200_000],
          ["Estimated Selling Price", 1_000_000],
          ["Costs to Complete & Sell", 100_000],
          ["Net Realizable Value", 950_000], // Break! 1,000k - 100k = 900k!
          ["LCNRV Write-Down", 50_000], // Break! 1,200k - 950k = 250k!
          ["FIFO Inventory", 1_400_000],
          ["LIFO Reserve", 200_000],
          ["LIFO Inventory", 1_350_000], // Break! 1,400k - 200k = 1,200k!
          ["Cost of Goods Available", 3_000_000],
          ["Units Available", 100_000],
          ["Weighted-Avg Unit Cost", 42.0], // Break! 3M / 100k = $30!
        ],
      },
    ]);
    const badRep = runInventoryAudit({ xlsxModel: await parseXlsxBytes(brokenBytes, "bad_inv.xlsx") });
    expect(badRep.overallStatus).toBe("FAIL");
    expect(badRep.checks.some((c) => c.kind === "INV_ROLLFORWARD_COGS_PROOF" && c.status === "FAIL")).toBe(true);
    expect(badRep.checks.some((c) => c.kind === "INV_LCNRV_CEILING_PROOF" && c.status === "FAIL")).toBe(true);
    expect(badRep.checks.some((c) => c.kind === "INV_LIFO_RESERVE_PROOF" && c.status === "FAIL")).toBe(true);
    expect(badRep.checks.some((c) => c.kind === "INV_UNIT_COST_PROOF" && c.status === "FAIL")).toBe(true);

    // CLI `crossfoot inventory` end-to-end
    const dir = mkdtempSync(join(tmpdir(), "cf-inv-cli-"));
    try {
      const cleanPath = join(dir, "clean_inv.xlsx");
      const badPath = join(dir, "bad_inv.xlsx");
      const outXlsx = join(dir, "inv_audit.xlsx");
      const outMemo = join(dir, "inv_memo.md");
      writeFileSync(cleanPath, cleanBytes);
      writeFileSync(badPath, brokenBytes);

      const okCode = await runCli(["inventory", cleanPath, "--out-xlsx", outXlsx, "--out-memo", outMemo, "--fail-on-red"]);
      expect(okCode).toBe(0);
      expect(existsSync(outXlsx)).toBe(true);
      expect(existsSync(outMemo)).toBe(true);

      const failCode = await runCli(["inventory", badPath, "--fail-on-red", "--json"]);
      expect(failCode).toBe(2);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("Web Studio v4.0.0 DOM & Strict CSP Invariants (#inventory-panel, 18-pillar Deal-Room, ZERO inline style=, ZERO innerHTML)", () => {
    const html = readFileSync(join(import.meta.dir, "../../apps/web/public/index.html"), "utf-8");
    const mainTs = readFileSync(join(import.meta.dir, "../../apps/web/src/main.ts"), "utf-8");
    expect(html).toContain(`Crossfoot v${CROSSFOOT_VERSION}`);
    expect(html).toContain('id="open-inventory-btn"');
    expect(html).toContain('id="inventory-panel"');
    expect(html).toContain('id="inventory-summary-grid"');
    expect(html).toContain('id="inventory-checks-tbody"');
    expect(html).toMatch(/\b(?:1[8-9]|[2-9]\d)\s+Pillars\b/);
    expect(html).not.toMatch(/\sstyle\s*=/i);
    expect(mainTs).not.toMatch(/\.innerHTML\s*=/);
    expect(mainTs).toContain("recomputeAndRenderInventoryPanel");
  });
});
