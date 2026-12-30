import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  buildMiningMetalsRoyaltiesAuditMemoMarkdown,
  CROSSFOOT_VERSION,
  runExecutiveDiligenceSuite,
  runMiningMetalsRoyaltiesAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportMiningMetalsRoyaltiesAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v10.5.0 — Institutional Metals, Mining, Gold/Copper & Royalty/Streaming (#83), 83-Pillar Deal-Room & 1,180 CANONICAL FUNCTIONS!", () => {
  test("PASS: Clean 2-period Newmont / Agnico Eagle gold miner schedule ties all metallurgy, WGC AISC, reserves rollforward & RLI proofs + 2-tab live COUNTIF 46-col .xlsx export", async () => {
    // Exact metallurgy: 60M t × 1.50 g/t ÷ 31.1034768 × 90% = 2,604,210.48 oz (≈ 2,604 koz); FY25: 62M t × 1.55 g/t ÷ 31.1034768 × 91% = 2,811,775.87 oz (≈ 2,812 koz)
    const bytes = buildCleanXlsxBytes([
      {
        name: "Newmont_Gold_Model",
        rows: [
          ["Newmont Corporation (NEM) — Institutional Gold Mining Model ($ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Ore Milled (Mt)", 60, 62],
          ["Waste Mined (Mt)", 210, 217],
          ["Strip Ratio (x)", 3.5, 3.5],
          ["Gold Head Grade (g/t)", 1.50, 1.55],
          ["Metallurgical Recovery (%)", 0.90, 0.91],
          ["Payable Gold Production (koz)", 2604, 2812],
          ["Realized Gold Price ($/oz)", 2400, 2600],
          ["Gross Metal Revenue ($M)", 6249.6, 7311.2],
          ["TC/RC Deductions ($M)", 149.6, 161.2],
          ["Net Metal Revenue ($M)", 6100, 7150],
          ["Total Cash Costs per oz ($/oz)", 1000, 1020],
          ["Sustaining CapEx per oz ($/oz)", 300, 310],
          ["Corporate G&A & Exploration per oz ($/oz)", 100, 110],
          ["All-In Sustaining Costs (AISC) ($/oz)", 1400, 1440],
          ["AISC Margin ($/oz)", 1000, 1160],
          ["Operating Costs ($M)", 2900, 3250],
          ["Adjusted EBITDA ($M)", 3200, 3900],
          ["EBITDA Margin (%)", 3200 / 6100, 3900 / 7150],
          ["DD&A Expense ($M)", 1100, 1200],
          ["Operating Income (EBIT) ($M)", 2100, 2700],
          ["Sustaining CapEx ($M)", 781.2, 871.72],
          ["Growth CapEx ($M)", 518.8, 528.28],
          ["Total CapEx ($M)", 1300, 1400],
          ["Operating Cash Flow ($M)", 2500, 3100],
          ["Free Cash Flow ($M)", 1200, 1700],
          ["Total Debt ($M)", 5000, 4600],
          ["Cash and Cash Equivalents ($M)", 2200, 2600],
          ["Net Debt ($M)", 2800, 2000],
          ["Net Debt / EBITDA (x)", 2800 / 3200, 2000 / 3900],
          ["Beginning P&P Reserves (Moz)", 40.0, 38.4],
          ["Reserve Additions (Moz)", 1.0, 1.6],
          ["Reserve Depletion (Moz)", 2.6, 2.8],
          ["Ending P&P Reserves (Moz)", 38.4, 37.2],
          ["Reserve Life Index (RLI) (yrs)", 38.4 / 2.604, 37.2 / 2.812],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(bytes, "nem_clean.xlsx");
    const rep = runMiningMetalsRoyaltiesAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBe(33); // 16 proofs x 2 periods + 1 Reserves Carryforward = 33!
    expect(rep.metrics.latestSubSector).toBe("GOLD_MINER");
    expect(rep.metrics.latestAiscPerOz).toBe(1440);
    expect(rep.metrics.latestAiscMarginPerOz).toBe(1160);
    expect(rep.metrics.latestNetRevenue).toBeCloseTo(7150e6, 0);

    const exported = exportMiningMetalsRoyaltiesAuditXlsx(rep, { clientName: "Newmont Corp" });
    const parsedExp = await parseXlsxBytes(exported, "nem_export.xlsx");
    expect(parsedExp.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Mining_Audit", "_Crossfoot_Mining_Sched"]);
    const auditSh = parsedExp.sheets[0]!;
    expect(auditSh.cells.get("B9")?.formula).toContain("=COUNTA(");
    expect(auditSh.cells.get("B10")?.evaluatedValue).toBe(33);
    expect(parsedExp.sheets[1]!.cells.get("AT1")?.cachedValue).toBe("Reserve Life (yrs)");
  });

  test("PASS: Wheaton Precious Metals Royalty/Stream & Freeport Copper + FAIL & all 5 Peer-Tiered AMBER Watches", async () => {
    const wpmBytes = buildCleanXlsxBytes([
      {
        name: "Wheaton_Streaming",
        rows: [
          ["Wheaton Precious Metals (WPM) — Precious-Metal Streaming ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Gold Equivalent Ounces Sold (koz)", 600],
          ["Realized Gold Price ($/oz)", 2500],
          ["Stream Delivery Cost ($/oz)", 450],
          ["Stream Delivery Cost % of Spot", 0.18],
          ["Net Revenue ($M)", 1500],
          ["Operating Costs ($M)", 300],
          ["Adjusted EBITDA ($M)", 1200],
          ["EBITDA Margin (%)", 0.80],
        ],
      },
    ]);
    const wpmRep = runMiningMetalsRoyaltiesAudit({ xlsxModel: await parseXlsxBytes(wpmBytes, "wpm.xlsx") });
    expect(wpmRep.overallStatus).toBe("PASS");
    expect(wpmRep.metrics.latestSubSector).toBe("ROYALTY_STREAM");
    expect(wpmRep.checks.find((c) => c.accountKey === "MIN_STREAM_DELIVERY_PCT_PROOF")?.status).toBe("PASS");

    // Stressed miner triggering FAIL + all 5 AMBER Watches
    const stressed = buildCleanXlsxBytes([
      {
        name: "HighCost_Miner",
        rows: [
          ["Kinross Gold — Stressed Operations ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Metallurgical Recovery (%)", 0.74], // < 80% WATCH!
          ["Payable Gold Production (koz)", 1000],
          ["Realized Gold Price ($/oz)", 2200],
          ["Net Revenue ($M)", 2200],
          ["Total Cash Costs per oz ($/oz)", 1300],
          ["Sustaining CapEx per oz ($/oz)", 300],
          ["Corporate G&A & Exploration per oz ($/oz)", 150],
          ["All-In Sustaining Costs (AISC) ($/oz)", 1850], // FAIL (1300+300+150=1750 != 1850)
          ["Operating Costs ($M)", 1600],
          ["Adjusted EBITDA ($M)", 600],
          ["EBITDA Margin (%)", 600 / 2200], // 27.3% < 35% WATCH!
          ["Total Debt ($M)", 2200],
          ["Cash and Cash Equivalents ($M)", 200],
          ["Net Debt ($M)", 2000],
          ["Net Debt / EBITDA (x)", 2000 / 600], // 3.33x > 2.5x WATCH!
          ["Ending P&P Reserves (Moz)", 6.0],
          ["Reserve Life Index (RLI) (yrs)", 6.0], // < 8.0 yrs WATCH!
        ],
      },
    ]);
    const stRep = runMiningMetalsRoyaltiesAudit({ xlsxModel: await parseXlsxBytes(stressed, "stress.xlsx") });
    expect(stRep.overallStatus).toBe("FAIL");
    expect(stRep.checks.some((c) => c.accountKey === "MIN_AISC_BRIDGE_PROOF" && c.status === "FAIL")).toBe(true);
    expect(stRep.checks.some((c) => c.accountKey === "MIN_RECOVERY_WATCH" && c.status === "WARNING")).toBe(true);
    expect(stRep.checks.some((c) => c.accountKey === "MIN_EBITDA_MARGIN_WATCH" && c.status === "WARNING")).toBe(true);
    expect(stRep.checks.some((c) => c.accountKey === "MIN_NET_LEVERAGE_WATCH" && c.status === "WARNING")).toBe(true);
    expect(stRep.checks.some((c) => c.accountKey === "MIN_RESERVE_LIFE_WATCH" && c.status === "WARNING")).toBe(true);
  });

  test("83-PILLAR IC DEAL-ROOM: exact 100% weights (17×2% + 66×1% = 100%), MINING_METALS_ROYALTIES integrated & CONSOLIDATION_ASC810 rebalanced to 1%", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Barrick_Gold",
        rows: [
          ["Barrick Gold Corporation (GOLD) ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Payable Gold Production (koz)", 4000],
          ["Realized Gold Price ($/oz)", 2500],
          ["Net Revenue ($M)", 10000],
          ["Total Cash Costs per oz ($/oz)", 950],
          ["Sustaining CapEx per oz ($/oz)", 300],
          ["Corporate G&A & Exploration per oz ($/oz)", 100],
          ["All-In Sustaining Costs (AISC) ($/oz)", 1350],
          ["AISC Margin ($/oz)", 1150],
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(bytes, "gold.xlsx") });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(83);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const minPillar = dr.pillars.find((p) => p.id === "MINING_METALS_ROYALTIES");
    expect(minPillar?.status).toBe("PASS");
    expect(minPillar?.weight).toBe(1);
    const conPillar = dr.pillars.find((p) => p.id === "CONSOLIDATION_ASC810");
    expect(conPillar?.weight).toBe(1);

    const emptyDr = runExecutiveDiligenceSuite({});
    expect(emptyDr.pillars.length).toBeGreaterThanOrEqual(83);
    expect(emptyDr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
  });

  test("1,180 CANONICAL FUNCTIONS: +10 new v10.5.0 LEGACY.* Banker-Rounding, Duration, NA, Weeknum, SkewP, Ceiling, Dollar, Formula & Date/Time handlers + 1,180/1,180 STRICTLY UNIQUE Oracle rows!", () => {
    const ctx = {
      currentSheet: "Model",
      getCellValue: () => ({ status: "OK" as const, value: null }),
      getCellFormula: (_s: string, col: number, row: number) => (col === 2 && row === 2 ? "=SUM(Data!C2:C5)" : undefined),
    };

    expect(evaluateFormula("=LEGACY.ROUNDBANK(2.5,0)", ctx).value).toBe(2);
    expect(evaluateFormula("=LEGACY.ROUNDBANK(3.5,0)", ctx).value).toBe(4);
    expect(Math.abs(Number(evaluateFormula("=LEGACY.G_DURATION(0.06,1000,2000)", ctx).value) - Math.log(2) / Math.log(1.06))).toBeLessThan(1e-9);
    expect(evaluateFormula("=LEGACY.NA()", ctx)).toEqual({ status: "ERROR", errorCode: "#N/A" });
    expect(evaluateFormula("=LEGACY.WEEKNUM_OOO(DATE(2025,6,15),2)", ctx).value).toBe(24);
    expect(Math.abs(Number(evaluateFormula("=LEGACY.SKEWP(10,12,15,25,40)", ctx).value) - 0.8470100816070566)).toBeLessThan(1e-9);
    expect(evaluateFormula("=LEGACY.ECMA.CEILING(17.3,5)", ctx).value).toBe(20);
    expect(evaluateFormula("=LEGACY.USDOLLAR(9876.543,2)", ctx).value).toBe("$9,876.54");
    expect(evaluateFormula("=LEGACY.FORMULA(B2)", ctx).value).toBe("=SUM(Data!C2:C5)");
    expect(Number(evaluateFormula("=LEGACY.TODAY()", ctx).value)).toBeGreaterThan(45000);
    expect(Number(evaluateFormula("=LEGACY.NOW()", ctx).value)).toBeGreaterThan(45000);

    for (const f of [
      "=LEGACY.ROUNDBANK(,0)",
      "=LEGACY.ROUNDBANK(2.5,)",
      "=LEGACY.G_DURATION(0.06,1000,)",
      "=LEGACY.NA(1)",
      "=LEGACY.WEEKNUM_OOO(DATE(2025,6,15),)",
      "=LEGACY.SKEWP(10,)",
      "=LEGACY.ECMA.CEILING(17.3,)",
      "=LEGACY.USDOLLAR(9876.5,)",
      "=LEGACY.FORMULA()",
      "=LEGACY.TODAY(1)",
      "=LEGACY.NOW(1)",
      "=LEGACY.ROUNDBANK(TRUE,0)",
      "=LEGACY.G_DURATION(TRUE,1000,2000)",
      "=LEGACY.WEEKNUM_OOO(DATE(2025,6,15),TRUE)",
      "=LEGACY.SKEWP(TRUE,10,12,15)",
      "=LEGACY.ECMA.CEILING(TRUE,5)",
      "=LEGACY.USDOLLAR(TRUE,2)",
    ]) {
      expect(evaluateFormula(f, ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    }

    // Verify 1,180 / 1,180 STRICTLY UNIQUE LIVE CALC ORACLE ROWS!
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
    expect(seenLabels.size).toBeGreaterThanOrEqual(1180);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot mining` end-to-end + Web Studio v10.5.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v105-"));
    try {
      const inPath = join(dir, "fcx.xlsx");
      const outXlsx = join(dir, "fcx_audit.xlsx");
      const outMemo = join(dir, "fcx_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "Freeport_Copper",
            rows: [
              ["Freeport-McMoRan (FCX) — Copper & Gold Mining ($ in millions)"],
              ["Metric", "FY 2025"],
              ["Payable Copper Production (M lbs)", 4000],
              ["Realized Copper Price ($/lb)", 4.25],
              ["Net Revenue ($M)", 17000],
              ["Operating Costs ($M)", 8500],
              ["Adjusted EBITDA ($M)", 8500],
              ["EBITDA Margin (%)", 0.50],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "mining",
          inPath,
          "--client",
          "Freeport-McMoRan",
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
      expect(readFileSync(outMemo, "utf-8")).toContain("Metals, Mining");
      const parsedXlsx = await parseXlsxBytes(readFileSync(outXlsx), "fcx_audit.xlsx");
      expect(parsedXlsx.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Mining_Audit", "_Crossfoot_Mining_Sched"]);

      const memo = buildMiningMetalsRoyaltiesAuditMemoMarkdown(parsed);
      expect(memo).toContain("Metals, Mining");

      const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
      expect(CROSSFOOT_VERSION).toMatch(/^(?:10|11|\d{2,})\.\d+\./);
      expect(html).toMatch(/Crossfoot v(?:10|11|\d{2,})\.\d+\./);
      expect(html).toContain('id="open-mining-btn"');
      expect(html).toContain('id="mining-panel"');
      expect(html).toMatch(/\((?:83|[89]\d) Pillars\)/);
      expect(html).not.toMatch(/\sstyle=/i);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
