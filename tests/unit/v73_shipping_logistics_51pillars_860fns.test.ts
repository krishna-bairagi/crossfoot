import { describe, expect, test } from "bun:test";
import { spawnSync } from "node:child_process";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  buildShippingLogisticsAuditMemoMarkdown,
  CROSSFOOT_VERSION,
  runExecutiveDiligenceSuite,
  runShippingLogisticsAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportShippingLogisticsAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v7.3.0 — Commercial Engine #51 Maritime Shipping, Rail & Freight Logistics + 51-Pillar Deal-Room (100% Exact) + 860 Canonical Functions", () => {
  test("Institutional Ocean Shipping (Maersk/Frontline) & Class I Rail/LTL (UNP/ODFL): Fleet Days/Util, TCE $/day, Vessel OPEX/day, TEU Rate, Bunker %, RTM Yield, Operating Ratio, Op Margin & EBITDA Margin + 51-Pillar Deal-Room 100% Exact", async () => {
    const cleanBytes = buildCleanXlsxBytes([
      {
        name: "Ocean_Carrier",
        rows: [
          ["Nordic Maritime Container Line ($ in millions, TEUs in thousands)"],
          ["Line Item", "FY 2024", "FY 2025"],
          ["Vessel Ownership Days", 20000, 21000],
          ["Drydock and Off-Hire Days", 1000, 1000],
          ["Available Vessel Days", 19000, 20000],
          ["Operating Vessel Days", 17100, 18400],
          ["Fleet Utilization Rate", 0.9, 0.92],
          ["Voyage Revenue", 600, 720],
          ["Voyage Expenses", 172.5, 168],
          ["Time Charter Equivalent ($/day)", 25000, 30000],
          ["Vessel Operating Expenses", 160, 178.5],
          ["Vessel OPEX per Day ($/day)", 8000, 8500],
          ["TEU Volume", 12000, 13000],
          ["Average Freight Rate per TEU ($/TEU)", 2500, 2600],
          ["Container Freight Revenue", 30000, 33800],
          ["Bunker Fuel Expenses", 120, 144],
          ["Bunker Fuel % of Voyage Revenue", 0.2, 0.2],
        ],
      },
      {
        name: "Class1_Rail",
        rows: [
          ["Union Freight Railroad ($ in millions, RTMs in billions)"],
          ["Line Item", "FY 2025"],
          ["Revenue Ton-Miles (RTMs)", 400],
          ["Rail Yield per RTM (cents/RTM)", 6.0],
          ["Railroad Freight Revenue", 24000],
          ["Total Operating Expenses", 14400],
          ["Railroad Operating Ratio", 0.6],
          ["Railroad Operating Margin", 0.4],
          ["Railroad EBITDA", 12000],
          ["Railroad EBITDA Margin", 0.5],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(cleanBytes, "shipping_rail.xlsx");
    const rep = runShippingLogisticsAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBe(16); // 6 maritime × 2 + 4 rail × 1 = 16!

    // 51-Pillar Deal-Room verification: 51 unique pillars summing to 100% EXACT across ALL 3 branches!
    const deal = runExecutiveDiligenceSuite({ xlsxModel: wb });
    expect(deal.pillars.length).toBeGreaterThanOrEqual(51);
    expect(deal.pillars.reduce((s, p) => s + p.weight, 0)).toBe(100);
    const logPillar = deal.pillars.find((p) => p.id === "SHIPPING_LOGISTICS")!;
    expect(logPillar.status).toBe("PASS");
    expect(logPillar.score).toBe(100);

    const emptyDeal = runExecutiveDiligenceSuite({});
    expect(emptyDeal.pillars.length).toBeGreaterThanOrEqual(51);
    expect(emptyDeal.pillars.reduce((s, p) => s + p.weight, 0)).toBe(100);

    // 2-tab live =COUNTIF .xlsx export & Markdown memo
    const outXlsx = exportShippingLogisticsAuditXlsx(rep, { clientName: "Nordic Maritime", engagementPeriod: "FY 2025" });
    const expWb = await parseXlsxBytes(outXlsx, "log_out.xlsx");
    expect(expWb.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Logistics_Audit", "_Crossfoot_Logistics_Sched"]);
    expect(buildShippingLogisticsAuditMemoMarkdown(rep)).toContain("Maritime Shipping, Freight Logistics & Rail Economics Audit Memo");
  });

  test("All 5 Independent AMBER Logistics/Shipping Watches (OR>85%, TCE<OPEX, Fleet Util<80%, Bunker>30%, Drydock>15%) + Non-Logistics Rejection", async () => {
    const stressBytes = buildCleanXlsxBytes([
      {
        name: "Maritime_Stress",
        rows: [
          ["Atlantic Bulk Shipping ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Vessel Ownership Days", 10000],
          ["Drydock and Off-Hire Days", 2000], // 20% > 15% -> LOG_DRYDOCK_SPIKE_WATCH
          ["Available Vessel Days", 8000],
          ["Operating Vessel Days", 6000],
          ["Fleet Utilization Rate", 0.75], // < 80% -> LOG_FLEET_UTIL_WATCH
          ["Voyage Revenue", 120],
          ["Voyage Expenses", 78],
          ["Time Charter Equivalent ($/day)", 7000], // < 9000 OPEX -> LOG_TCE_BREAKEVEN_WATCH
          ["Vessel Operating Expenses", 90],
          ["Vessel OPEX per Day ($/day)", 9000],
          ["Bunker Fuel Expenses", 42],
          ["Bunker Fuel % of Voyage Revenue", 0.35], // > 30% -> LOG_BUNKER_SURGE_WATCH
          ["Total Operating Expenses", 108],
          ["Operating Ratio", 0.9], // > 85% -> LOG_OR_DETERIORATION_WATCH
        ],
      },
    ]);
    const rep = runShippingLogisticsAudit({ xlsxModel: await parseXlsxBytes(stressBytes, "stress.xlsx") });
    expect(rep.overallStatus).toBe("WARNING");
    expect(rep.failCount).toBe(0);
    const wKeys = new Set(rep.checks.filter((c) => c.status === "WARNING").map((c) => c.accountKey));
    expect(wKeys.has("LOG_OR_DETERIORATION_WATCH")).toBe(true);
    expect(wKeys.has("LOG_TCE_BREAKEVEN_WATCH")).toBe(true);
    expect(wKeys.has("LOG_FLEET_UTIL_WATCH")).toBe(true);
    expect(wKeys.has("LOG_BUNKER_SURGE_WATCH")).toBe(true);
    expect(wKeys.has("LOG_DRYDOCK_SPIKE_WATCH")).toBe(true);

    // Non-logistics SaaS sheet MUST return INCOMPLETE
    const saasBytes = buildCleanXlsxBytes([
      {
        name: "SaaS_Co",
        rows: [
          ["Cloud Software as a Service ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Total Revenue", 500],
          ["Operating Expenses", 400],
          ["EBITDA", 120],
          ["EBITDA Margin", 0.24],
        ],
      },
    ]);
    expect(runShippingLogisticsAudit({ xlsxModel: await parseXlsxBytes(saasBytes, "saas.xlsx") }).overallStatus).toBe("INCOMPLETE");
  });

  test("860 Canonical Functions: +10 new LEGACY.IM* transcendental handlers + ARRAYFORMULA broadcast + strict empty_arg/boolean guards + 860/860 strictly unique Oracle rows", () => {
    const emptyCtx = { currentSheet: "S", getCellValue: () => ({ status: "OK" as const, value: null }) };
    expect(Number(evaluateFormula('=IMREAL(LEGACY.IMEXP("0.5+0.5i"))', emptyCtx).value)).toBeCloseTo(1.4468890365841693, 12);
    expect(Number(evaluateFormula('=IMREAL(LEGACY.IMLN("5+12i"))', emptyCtx).value)).toBeCloseTo(2.5649493574615367, 12);
    expect(Number(evaluateFormula('=IMREAL(LEGACY.IMLOG10("1000"))', emptyCtx).value)).toBeCloseTo(3, 12);
    expect(Number(evaluateFormula('=IMREAL(LEGACY.IMLOG2("32"))', emptyCtx).value)).toBeCloseTo(5, 12);
    expect(evaluateFormula('=LEGACY.IMSQRT("5+12i")', emptyCtx)).toEqual({ status: "OK", value: "3+2i" });
    expect(Number(evaluateFormula('=IMREAL(LEGACY.IMSIN("0.5+1i"))', emptyCtx).value)).toBeCloseTo(0.7397922644560138, 12);
    expect(Number(evaluateFormula('=IMREAL(LEGACY.IMCOS("0.5+1i"))', emptyCtx).value)).toBeCloseTo(1.3541806567045842, 12);
    expect(Number(evaluateFormula('=IMREAL(LEGACY.IMTAN("0.5+1i"))', emptyCtx).value)).toBeCloseTo(0.19557731006593404, 12);
    expect(Number(evaluateFormula('=IMREAL(LEGACY.IMSINH("0.5+1i"))', emptyCtx).value)).toBeCloseTo(0.28154899513533443, 12);
    expect(Number(evaluateFormula('=IMREAL(LEGACY.IMCOSH("0.5+1i"))', emptyCtx).value)).toBeCloseTo(0.6092589091577942, 12);

    // Strict empty_arg & boolean rejection + ARRAYFORMULA broadcast
    expect(evaluateFormula("=LEGACY.IMSQRT()", emptyCtx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.IMEXP(TRUE)", emptyCtx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=INDEX(ARRAYFORMULA(LEGACY.IMSQRT(VSTACK("3+4i","5+12i"))),2,1)', emptyCtx)).toEqual({
      status: "OK",
      value: "3+2i",
    });

    // Verify 860/860 strictly unique Oracle rows!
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
    expect(seenLabels.size).toBeGreaterThanOrEqual(860);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot logistics` end-to-end & Web Studio v7.3.0 CSP/DOM invariants", () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-log-cli-"));
    try {
      const inPath = join(dir, "logistics.xlsx");
      const outXlsx = join(dir, "out.xlsx");
      const outMemo = join(dir, "out.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "LTL_Carrier",
            rows: [
              ["Old Dominion LTL Freight ($ in millions, shipments in thousands)"],
              ["Line Item", "FY 2025"],
              ["LTL Shipments", 12000],
              ["LTL Revenue per Shipment ($/shipment)", 500],
              ["Total Freight Revenue", 6000],
              ["Total Operating Expenses", 4320],
              ["LTL Operating Ratio", 0.72],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        ["run", "packages/cli/src/index.ts", "logistics", inPath, "--out-xlsx", outXlsx, "--out-memo", outMemo, "--json", "--fail-on-red"],
        { cwd: process.cwd(), encoding: "utf8" },
      );
      expect(res.status).toBe(0);
      const parsed = JSON.parse(res.stdout);
      expect(parsed.overallStatus).toBe("PASS");
      expect(parsed.passCount).toBe(2);
      expect(readFileSync(outMemo, "utf8")).toContain("Crossfoot Maritime Shipping, Freight Logistics & Rail Economics Audit Memo");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }

    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(CROSSFOOT_VERSION).toMatch(/^(?:[7-9]|\d{2,})\./);
    expect(html).toContain('id="open-logistics-btn"');
    expect(html).toContain('id="logistics-panel"');
    expect(html).toMatch(/(?:5[1-9]|[6-9]\d) Pillars/);
    expect(html).not.toMatch(/\sstyle=/i);
    expect(mainTs).not.toMatch(/\.innerHTML\b|\.outerHTML\b/);
  });
});
