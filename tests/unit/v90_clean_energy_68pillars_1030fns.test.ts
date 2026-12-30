import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  CROSSFOOT_VERSION,
  buildCleanEnergyAuditMemoMarkdown,
  runCleanEnergyAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportCleanEnergyAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v9.0.0 — LANDMARK Clean Energy, Renewables, BESS & IRA Tax Credits Engine (#68), 68-Pillar Deal-Room & 1,030 CANONICAL FUNCTIONS!", () => {
  test("PASS: Clean NextEra Energy Partners (NEP) / Clearway (CWEN) 2-period schedule ties all 13 proof types (25 PASS checks) + Carryforward + 2-tab live COUNTIF 34-col .xlsx export", async () => {
    // FY24: Beg 8000 MW + 1200 COD - 200 Retire = 9000 MW; Avg 8500 MW × 35% CF × 8760h = 26,061,000 MWh (26,061 GWh)
    // FY25: Beg 9000 MW + 1500 COD - 500 Retire = 10000 MW; Avg 9500 MW × 36% CF × 8760h = 29,959,200 MWh (29,959.2 GWh)
    const gen24 = 8500 * 0.35 * 8760; // 26,061,000 MWh
    const gen25 = 9500 * 0.36 * 8760; // 29,959,200 MWh
    const ppaRev24 = (gen24 * 50) / 1e6; // $1,303.05M
    const ppaRev25 = (gen25 * 52) / 1e6; // $1,557.8784M
    const totRev24 = ppaRev24 + 120 + 80; // $1,503.05M
    const totRev25 = ppaRev25 + 160 + 90; // $1,807.8784M
    const ptc24 = (10_000_000 * 27.5) / 1e6; // $275.0M
    const ptc25 = (12_000_000 * 28.0) / 1e6; // $336.0M
    const eb24 = totRev24 + ptc24 - 310 - 90; // $1,378.05M
    const eb25 = totRev25 + ptc25 - 350 - 100; // $1,693.8784M
    const cafd24 = eb24 - 450 - 80 - 150; // $698.05M
    const cafd25 = eb25 - 500 - 90 - 180; // $923.8784M
    const cfads24 = eb24 - 80 - 150; // $1,148.05M
    const cfads25 = eb25 - 90 - 180; // $1,423.8784M

    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "Clearway_CleanEnergy",
        rows: [
          ["Clearway Energy (CWEN) — Renewables, BESS & IRA Tax Credits ($ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Beginning Operating Capacity (MW)", 8000, 9000],
          ["New COD Additions (MW)", 1200, 1500],
          ["Capacity Retirements and Divestitures (MW)", 200, 500],
          ["Ending Operating Capacity (MW)", 9000, 10000],
          ["Fleet Capacity Factor (%)", 0.35, 0.36],
          ["Total Electricity Generation (GWh)", gen24 / 1000, gen25 / 1000],
          ["BESS Power Capacity (MW)", 500, 800],
          ["BESS Energy Capacity (MWh)", 2000, 3200],
          ["BESS Storage Duration (hrs)", 4.0, 4.0],
          ["Average Realized PPA Price ($/MWh)", 50.0, 52.0],
          ["PPA Energy Revenue ($M)", ppaRev24, ppaRev25],
          ["BESS and Capacity Revenue ($M)", 120, 160],
          ["REC and Carbon Credit Revenue ($M)", 80, 90],
          ["Total Clean Energy Revenue ($M)", totRev24, totRev25],
          ["PTC-Eligible Generation (GWh)", 10000, 12000],
          ["IRA PTC Rate ($/MWh)", 27.5, 28.0],
          ["IRA Production Tax Credits (PTC) ($M)", ptc24, ptc25],
          ["Plant O&M Expenses ($M)", 310, 350],
          ["SG&A Expenses ($M)", 90, 100],
          ["Adjusted EBITDA ($M)", eb24, eb25],
          ["Adjusted EBITDA Margin (%)", eb24 / totRev24, eb25 / totRev25],
          ["Project Debt Service ($M)", 450, 500],
          ["Maintenance CapEx ($M)", 80, 90],
          ["Tax Equity Distributions ($M)", 150, 180],
          ["CFADS ($M)", cfads24, cfads25],
          ["Cash Available for Distribution (CAFD) ($M)", cafd24, cafd25],
          ["Common Distributions Paid ($M)", 520, 680],
          ["CAFD Payout Ratio (%)", 520 / cafd24, 680 / cafd25],
          ["Project Finance DSCR (x)", cfads24 / 450, cfads25 / 500],
          ["Total Net Debt ($M)", 6890.25, 8469.392],
          ["Net Debt / Adjusted EBITDA (x)", 5.0, 5.0],
          ["Weighted Average Remaining PPA Term (yrs)", 13.5, 14.0],
        ],
      },
    ]);

    const rep = runCleanEnergyAudit({ xlsxModel: await parseXlsxBytes(xlsxBytes, "cwen_clean.xlsx") });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBe(25);
    expect(rep.metrics.latestCapacityMw).toBe(10000);
    expect(rep.metrics.latestBessDurationHours).toBeCloseTo(4.0, 4);
    expect(rep.metrics.latestPtcCredits).toBeCloseTo(336e6, -2);
    expect(rep.metrics.latestProjectDscr).toBeCloseTo(cfads25 / 500, 4);
    expect(rep.metrics.latestNetDebtToEbitda).toBeCloseTo(5.0, 4);

    // 2-tab live COUNTIF .xlsx export
    const outXlsx = exportCleanEnergyAuditXlsx(rep, { clientName: "Clearway Energy Inc." });
    const parsedOut = await parseXlsxBytes(outXlsx, "ce_audit.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_CE_Audit", "_Crossfoot_CE_Sched"]);
    expect(parsedOut.sheets[1]!.colCount).toBe(37);
    const passCell = Array.from(parsedOut.sheets[0]!.cells.values()).find((c) => c.formula?.includes("COUNTIF(") && c.formula.includes('"PASS"'));
    expect(passCell?.evaluatedValue).toBe(rep.passCount);
  });

  test("FAIL & 5 AMBER Watches: catches CAFD bridge break, CF < 20%, CAFD Payout > 90%, DSCR < 1.25x, Net Debt/EBITDA > 6.5x & PPA Term < 7y", async () => {
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "StressYieldCo",
        rows: [
          ["Stressed Renewables YieldCo ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Ending Operating Capacity (MW)", 4000],
          ["Fleet Capacity Factor (%)", 0.18], // < 20% AMBER
          ["Total Electricity Generation (GWh)", 4000 * 0.18 * 8.76],
          ["Total Clean Energy Revenue ($M)", 400],
          ["Plant O&M Expenses ($M)", 120],
          ["Adjusted EBITDA ($M)", 280],
          ["Project Debt Service ($M)", 220],
          ["Maintenance CapEx ($M)", 20],
          ["Cash Available for Distribution (CAFD) ($M)", 70], // Broken! Expected 280 - 220 - 20 = 40 -> FAIL
          ["Common Distributions Paid ($M)", 68], // 97.1% > 90% AMBER
          ["CAFD Payout Ratio (%)", 68 / 70],
          ["Project Finance DSCR (x)", 260 / 220], // 1.18x < 1.25x AMBER
          ["Total Net Debt ($M)", 2100], // 7.5x > 6.5x AMBER
          ["Net Debt / Adjusted EBITDA (x)", 7.5],
          ["Weighted Average Remaining PPA Term (yrs)", 5.5], // < 7.0y AMBER
        ],
      },
    ]);
    const rep = runCleanEnergyAudit({ xlsxModel: await parseXlsxBytes(xlsxBytes, "stress_ce.xlsx") });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.some((c) => c.accountKey === "CE_CAFD_BRIDGE_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "CE_WATCH_LOW_CAPACITY_FACTOR" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "CE_WATCH_HIGH_CAFD_PAYOUT" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "CE_WATCH_THIN_DSCR" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "CE_WATCH_HIGH_LEVERAGE" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "CE_WATCH_SHORT_PPA_TERM" && c.status === "WARNING")).toBe(true);
  });

  test("68-Pillar IC Deal-Room: exact 100% weights (32×2% + 36×1% = 100%), CLEAN_ENERGY_RENEWABLES integrated & EXTRACTIVE_ASC932 rebalanced to 1%", async () => {
    const ceBytes = buildCleanXlsxBytes([
      {
        name: "Brookfield_BEP",
        rows: [
          ["Brookfield Renewable Partners (BEP) — Clean Energy ($ in millions)"],
          ["Metric", "FY 2025"],
          ["BESS Power Capacity (MW)", 400],
          ["BESS Energy Capacity (MWh)", 1600],
          ["BESS Storage Duration (hrs)", 4.0],
          ["Total Clean Energy Revenue ($M)", 5000],
          ["Plant O&M Expenses ($M)", 1800],
          ["Adjusted EBITDA ($M)", 3200],
          ["Adjusted EBITDA Margin (%)", 0.64],
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(ceBytes, "bep.xlsx") });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(68);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const cePillar = dr.pillars.find((p) => p.id === "CLEAN_ENERGY_RENEWABLES");
    expect(cePillar?.status).toBe("PASS");
    expect(cePillar?.weight).toBe(1);
    const extPillar = dr.pillars.find((p) => p.id === "EXTRACTIVE_ASC932");
    expect(extPillar?.weight).toBe(1);

    const emptyDr = runExecutiveDiligenceSuite({});
    expect(emptyDr.pillars.length).toBeGreaterThanOrEqual(68);
    expect(emptyDr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
  });

  test("1,030 CANONICAL FUNCTIONS: +10 new v9.0.0 LEGACY.* Conditional Aggregation & Database handlers + strict empty_arg + 1,030/1,030 STRICTLY UNIQUE Oracle rows!", () => {
    const grid: Record<string, number | string | null> = {
      "1,1": "Dept", "2,1": "Region", "3,1": "Amount", "4,1": "Weight", "9,1": "Dept", "10,1": "Region", "11,1": "Dept", "12,1": "Region",
      "1,2": "Eng", "2,2": "US", "3,2": 1200, "4,2": 2, "9,2": "Eng", "10,2": null, "11,2": "Eng", "12,2": "US",
      "1,3": "Sales", "2,3": "US", "3,3": 850, "4,3": 3,
      "1,4": "Eng", "2,4": "EU", "3,4": 950, "4,4": 1,
      "1,5": "Ops", "2,5": "EU", "3,5": 400, "4,5": 4,
    };
    const ctx = {
      currentSheet: "Data",
      getCellValue: (_s: string, col: number, row: number) => ({ status: "OK" as const, value: grid[`${col},${row}`] ?? null }),
    };

    expect(evaluateFormula('=LEGACY.SUMIF(B2:B5,"EU",C2:C5)', ctx)).toEqual({ status: "OK", value: 1350 });
    expect(evaluateFormula('=LEGACY.SUMIFS(C2:C5,A2:A5,"Eng",B2:B5,"EU")', ctx)).toEqual({ status: "OK", value: 950 });
    expect(evaluateFormula('=LEGACY.COUNTIF(B2:B5,"EU")', ctx)).toEqual({ status: "OK", value: 2 });
    expect(evaluateFormula('=LEGACY.COUNTIFS(A2:A5,"Eng",B2:B5,"EU")', ctx)).toEqual({ status: "OK", value: 1 });
    expect(evaluateFormula('=LEGACY.AVERAGEIF(B2:B5,"EU",C2:C5)', ctx)).toEqual({ status: "OK", value: 675 });
    expect(evaluateFormula('=LEGACY.AVERAGEIFS(C2:C5,B2:B5,"US",D2:D5,">=2")', ctx)).toEqual({ status: "OK", value: 1025 });
    expect(evaluateFormula("=LEGACY.SUBTOTAL(9,D2:D5)", ctx)).toEqual({ status: "OK", value: 10 });
    expect(evaluateFormula("=LEGACY.SUBTOTAL(3,A2:A5)", ctx)).toEqual({ status: "OK", value: 4 });
    expect(evaluateFormula("=LEGACY.SUBTOTAL(6,D2:D5)", ctx)).toEqual({ status: "OK", value: 24 });
    expect(evaluateFormula('=LEGACY.DSUM(A1:D5,"Weight",I1:J2)', ctx)).toEqual({ status: "OK", value: 3 });
    expect(evaluateFormula('=LEGACY.DAVERAGE(A1:D5,"Weight",I1:J2)', ctx)).toEqual({ status: "OK", value: 1.5 });
    expect(evaluateFormula('=LEGACY.DCOUNT(A1:D5,"Weight",K1:L2)', ctx)).toEqual({ status: "OK", value: 1 });

    // Strict empty_arg guards across all 10 LEGACY.* handlers
    expect(evaluateFormula('=LEGACY.SUMIF(B2:B5,,C2:C5)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEGACY.SUMIFS(C2:C5,,B2:B5)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.COUNTIF(B2:B5,)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.COUNTIFS(A2:A5,)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.AVERAGEIF(B2:B5,)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.AVERAGEIFS(C2:C5,B2:B5,)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.SUBTOTAL(9,)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.DSUM(A1:D5,,I1:J2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.DAVERAGE(A1:D5,,I1:J2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.DCOUNT(A1:D5,,K1:L2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // Verify 1,030 / 1,030 STRICTLY UNIQUE LIVE CALC ORACLE ROWS!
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
    expect(seenLabels.size).toBeGreaterThanOrEqual(1030);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot cleanenergy` end-to-end + Web Studio v9.0.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v90-"));
    try {
      const inPath = join(dir, "nep.xlsx");
      const outXlsx = join(dir, "nep_audit.xlsx");
      const outMemo = join(dir, "nep_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "NextEra_NEP",
            rows: [
              ["NextEra Energy Partners (NEP) — Clean Energy ($ in millions)"],
              ["Metric", "FY 2025"],
              ["BESS Power Capacity (MW)", 300],
              ["BESS Energy Capacity (MWh)", 1200],
              ["BESS Storage Duration (hrs)", 4.0],
              ["Total Clean Energy Revenue ($M)", 1200],
              ["Plant O&M Expenses ($M)", 360],
              ["Adjusted EBITDA ($M)", 840],
              ["Adjusted EBITDA Margin (%)", 0.7],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "cleanenergy",
          inPath,
          "--client",
          "NextEra Energy Partners",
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
      expect(readFileSync(outMemo, "utf-8")).toContain("NextEra Energy Partners");
      const parsedXlsx = await parseXlsxBytes(readFileSync(outXlsx), "nep_audit.xlsx");
      expect(parsedXlsx.sheets.map((s) => s.name)).toEqual(["_Crossfoot_CE_Audit", "_Crossfoot_CE_Sched"]);

      const memo = buildCleanEnergyAuditMemoMarkdown(parsed, { clientName: "NextEra Energy Partners" });
      expect(memo).toContain("Clean Energy, Renewables, BESS Storage & IRA Tax Credits Audit Memo");

      // Web Studio v9.0.0 DOM & Strict CSP checks
      const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf-8");
      expect(CROSSFOOT_VERSION).toMatch(/^(?:9|\d{2,})\./);
      expect(html).toMatch(/Crossfoot v(?:9|\d{2,})\./);
      expect(html).toContain('id="open-cleanenergy-btn"');
      expect(html).toContain('id="cleanenergy-panel"');
      expect(html).toMatch(/\((?:6[89]|[7-9]\d) Pillars\)/);
      expect(html).not.toMatch(/\sstyle=/i);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
