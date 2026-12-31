import { describe, expect, test } from "bun:test";
import { readFileSync, mkdtempSync, rmSync, writeFileSync, existsSync } from "node:fs";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import { tmpdir } from "node:os";
import {
  buildSemiconductorAiInfraAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runSemiconductorAiInfraAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportSemiconductorAiInfraAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v7.0.0 — LANDMARK Engine #48 Semiconductor, Foundry & AI Data Center Infrastructure + 48-Pillar Deal-Room + 830 Canonical Functions", () => {
  test("Institutional Foundry (Wafer ASP/Util/Yield, Book-to-Bill, CHIPS Net CapEx, DIO) + AI Data Center (PUE, Rack Density, $/MW-yr, $/kW-mo, GPU Cluster Power) PASS", async () => {
    const cleanBytes = buildCleanXlsxBytes([
      {
        name: "Foundry_And_AI_DC",
        rows: [
          ["Meridian Foundry & AI Cloud — Semiconductor & Hyperscale Data Center ($ in millions, wafers in thousands, MW)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Wafer Shipments", 1000, 1200], // 1M / 1.2M wafers
          ["Installed Wafer Capacity", 1250, 1333.3333],
          ["Fab Utilization Rate", { value: 0.8, styleIdx: 4 }, { value: 0.9, styleIdx: 4 }],
          ["Wafer ASP", 15000, 16000], // $15K / $16K per wafer -> $15B / $19.2B wafer rev!
          ["Wafer Revenue", 15000, 19200],
          ["Gross Dies per Wafer", 500, 500],
          ["Good Dies per Wafer", 425, 440],
          ["Wafer Yield", { value: 0.85, styleIdx: 4 }, { value: 0.88, styleIdx: 4 }],
          ["Net Bookings", 18000, 24000],
          ["Billings", 15000, 20000],
          ["Book-to-Bill Ratio", 1.2, 1.2],
          ["Order Backlog", 22500, 30000],
          ["Backlog Coverage (Years)", 1.5, 1.5],
          ["Total Revenue", 15000, 20000],
          ["Cost of Revenues (COGS)", 6000, 7400],
          ["Gross Margin", { value: 0.6, styleIdx: 4 }, { value: 0.63, styleIdx: 4 }],
          ["Gross CapEx", 5000, 6800],
          ["CHIPS Act Grants", 500, 800],
          ["Net CapEx", 4500, 6000],
          ["CapEx Intensity", { value: 0.3, styleIdx: 4 }, { value: 0.3, styleIdx: 4 }], // matches Net CapEx / Total Rev!
          ["Total Inventory", 1475.41, 1824.66], // FY24 leap 366d: 90d, FY25 365d: 90d!
          ["Days Inventory Outstanding (DIO)", 90, 90],
          ["Total Facility Power (MW)", 125, 240],
          ["Critical IT Load (MW)", 100, 200],
          ["PUE", 1.25, 1.2],
          ["Deployed AI Racks", 2000, 2500],
          ["Rack Power Density (kW/Rack)", 50, 80],
          ["AI Data Center Revenue", 240, 480],
          ["Revenue per MW ($ in actual)", 2400000, 2400000],
          ["Revenue per kW-Month", 200, 200],
          ["Total GPUs", 50000, 100000],
          ["Power per GPU (W)", 1000, 1200],
          ["GPU Cluster IT Load (MW)", 50, 120],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(cleanBytes, "meridian_semi_ai.xlsx");
    const rep = runSemiconductorAiInfraAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBe(28); // 14 proofs * 2 periods!
    expect(rep.metrics.latestFabUtilizationPct).toBeCloseTo(0.9, 4);
    expect(rep.metrics.latestPue).toBeCloseTo(1.2, 4);
    expect(rep.metrics.latestRackDensityKw).toBeCloseTo(80, 4);

    // 48-Pillar IC Deal-Room Suite — weights MUST sum to 100% EXACT!
    const dr = runExecutiveDiligenceSuite({ xlsxModel: wb });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(48);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const sPillar = dr.pillars.find((p) => p.id === "SEMICONDUCTOR_AI_INFRA");
    expect(sPillar?.status).toBe("PASS");
    expect(sPillar?.score).toBe(100);

    // 2-tab live =COUNTIF .xlsx export & memo
    const outBytes = exportSemiconductorAiInfraAuditXlsx(rep, {
      clientName: "Meridian Foundry & AI",
      engagementPeriod: "FY 2025",
      preparedBy: "KB",
      reviewer: "IC",
    });
    const parsedOut = await parseXlsxBytes(outBytes, "semi_out.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Semi_Audit", "_Crossfoot_Semi_Sched"]);
    const md = buildSemiconductorAiInfraAuditMemoMarkdown(rep, {
      clientName: "Meridian Foundry & AI",
      engagementPeriod: "FY 2025",
    });
    expect(md).toContain("Meridian Foundry & AI");
    expect(md).toContain("Book-to-Bill");
    expect(md).toContain("AI Data Center PUE");
  });

  test("4 Independent AMBER Semi/AI Watches (Book-to-Bill < 0.95x, Fab Util < 70%, DIO > 120d, PUE > 1.50) + Non-Semi Rejection", async () => {
    const stressBytes = buildCleanXlsxBytes([
      {
        name: "SemiStress",
        rows: [
          ["LegacyFab Semiconductor & Colocation ($ in millions, wafers in thousands, MW)"],
          ["Metric", "FY 2025"],
          ["Wafer Shipments", 600],
          ["Installed Wafer Capacity", 1000],
          ["Fab Utilization Rate", { value: 0.6, styleIdx: 4 }], // < 70%
          ["Net Bookings", 800],
          ["Billings", 1000],
          ["Book-to-Bill Ratio", 0.8], // < 0.95x
          ["Total Revenue", 1000],
          ["COGS", 600],
          ["Inventory", 250], // 250/600*365 = 152.1d > 120d!
          ["Days Inventory Outstanding (DIO)", 152.1],
          ["Total Facility Power (MW)", 165],
          ["Critical IT Load (MW)", 100],
          ["PUE", 1.65], // > 1.50!
        ],
      },
    ]);
    const rep = runSemiconductorAiInfraAudit({ xlsxModel: await parseXlsxBytes(stressBytes, "stress.xlsx") });
    expect(rep.overallStatus).toBe("WARNING");
    expect(rep.failCount).toBe(0);
    const wKeys = new Set(rep.checks.filter((c) => c.status === "WARNING").map((c) => c.accountKey));
    expect(wKeys.has("SEMI_BOOK_TO_BILL_WATCH")).toBe(true);
    expect(wKeys.has("SEMI_FAB_UTIL_WATCH")).toBe(true);
    expect(wKeys.has("SEMI_DIO_WATCH")).toBe(true);
    expect(wKeys.has("AI_DC_PUE_WATCH")).toBe(true);

    // Generic Retailer with Inventory/DIO/Gross Margin MUST return INCOMPLETE!
    const retailBytes = buildCleanXlsxBytes([
      {
        name: "GroceryChain",
        rows: [
          ["FreshMart Grocery Retail ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Total Revenue", 5000],
          ["COGS", 3500],
          ["Gross Margin", { value: 0.3, styleIdx: 4 }],
          ["Inventory", 400],
          ["Days Inventory Outstanding (DIO)", 41.7],
        ],
      },
    ]);
    expect(runSemiconductorAiInfraAudit({ xlsxModel: await parseXlsxBytes(retailBytes, "retail.xlsx") }).overallStatus).toBe("INCOMPLETE");
  });

  test("830 Canonical Functions: +10 new LEGACY.* bitwise/radix/parity/delta handlers + ARRAYFORMULA + 830/830 strictly unique Oracle rows", () => {
    const ctx = {
      currentSheet: "S1",
      getCellValue: (_s: string, col: number, row: number) => ({
        status: "OK" as const,
        value: col === 1 && row === 1 ? true : null,
      }),
    };
    expect(evaluateFormula("=LEGACY.BASE(65535, 16, 4)", ctx).value).toBe("FFFF");
    expect(evaluateFormula('=LEGACY.DECIMAL("CAFE", 16)', ctx).value).toBe(51966);
    expect(evaluateFormula("=LEGACY.BITAND(1234, 567)", ctx).value).toBe(18);
    expect(evaluateFormula("=LEGACY.BITOR(1234, 567)", ctx).value).toBe(1783);
    expect(evaluateFormula("=LEGACY.BITXOR(1234, 567)", ctx).value).toBe(1765);
    expect(evaluateFormula("=LEGACY.BITLSHIFT(19, 5)", ctx).value).toBe(608);
    expect(evaluateFormula("=LEGACY.BITRSHIFT(608, 5)", ctx).value).toBe(19);
    expect(evaluateFormula("=LEGACY.ISODD(99)", ctx).value).toBe(true);
    expect(evaluateFormula("=LEGACY.ISEVEN(100)", ctx).value).toBe(true);
    expect(evaluateFormula("=LEGACY.DELTA(77, 77)", ctx).value).toBe(1);

    // Strict empty_arg, boolean, domain & ARRAYFORMULA checks
    expect(evaluateFormula("=LEGACY.BITAND(12,)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.BITAND(TRUE, 1)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.BASE(10, 16,)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.DECIMAL(A1, 16)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.DELTA(5,)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.ISODD(TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=ARRAYFORMULA(LEGACY.BITAND(VSTACK(15, 7), 6))", ctx).matrix).toEqual([[6], [6]]);
    expect(evaluateFormula("=ARRAYFORMULA(LEGACY.ISODD(VSTACK(3, 4)))", ctx).matrix).toEqual([[true], [false]]);

    // 830/830 strictly unique Oracle rows
    const oracleSrc = readFileSync(join(import.meta.dir, "..", "oracle", "libreoffice_xlsx_oracle.test.ts"), "utf8");
    const rowRe = /\["([A-Z0-9_]+)",\s*\{\s*formula:\s*(?:"([^"]+)"|'([^']+)')\s*\}\]/g;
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
    expect(seenLabels.size).toBeGreaterThanOrEqual(830);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot semi` end-to-end & Web Studio v7.0.0 CSP/DOM invariants", () => {
    const dir = mkdtempSync(join(tmpdir(), "crossfoot-v70-cli-"));
    try {
      const inPath = join(dir, "semi.xlsx");
      const outXlsx = join(dir, "semi_out.xlsx");
      const outMemo = join(dir, "semi_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "TSMC_Fab",
            rows: [
              ["Taiwan Foundry Co. — Wafer Schedule (TWD in millions, wafers in thousands)"],
              ["Metric", "FY 2025"],
              ["Wafer Shipments", 1000],
              ["Wafer ASP", 500000],
              ["Wafer Revenue", 500000],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        ["run", "packages/cli/src/index.ts", "semi", inPath, "--out-xlsx", outXlsx, "--out-memo", outMemo, "--json", "--fail-on-red"],
        { cwd: process.cwd(), encoding: "utf8" },
      );
      expect(res.status).toBe(0);
      const parsed = JSON.parse(res.stdout);
      expect(parsed.overallStatus).toBe("PASS");
      expect(parsed.currency).toBe("TWD");
      expect(parsed.passCount).toBe(1);
      expect(existsSync(outXlsx)).toBe(true);
      expect(existsSync(outMemo)).toBe(true);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }

    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
    expect(html).toContain('id="open-semi-btn"');
    expect(html).toContain('id="semi-panel"');
    expect(html).toMatch(/\b(?:\d{2,3})\s+Pillars/);
    expect(html).toMatch(/Crossfoot v(?:[7-9]|[1-9]\d+)\./);
    expect(html).not.toMatch(/\sstyle=/i);
    const mainSrc = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(mainSrc).not.toMatch(/\.innerHTML\b|\.outerHTML\b/);
  });
});
