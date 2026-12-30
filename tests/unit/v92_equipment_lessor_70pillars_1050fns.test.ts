import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  CROSSFOOT_VERSION,
  buildEquipmentLessorAuditMemoMarkdown,
  runEquipmentLessorAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportEquipmentLessorAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v9.2.0 — Aviation, Railcar & Container Equipment Lessors (#70), 70-PILLAR DEAL-ROOM MILESTONE & 1,050 CANONICAL FUNCTIONS!", () => {
  test("PASS: Clean AerCap / Air Lease 2-period schedule ties all 15 proofs (28 PASS checks) + NBV & Count Carryforwards + 2-tab live COUNTIF 37-col .xlsx export", async () => {
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "AerCap_FleetLessor",
        rows: [
          ["AerCap Holdings (AER) — Aviation & Engine Lessor Supplement ($ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Beginning Flight Equipment NBV ($M)", 58000, 60000],
          ["Flight Equipment Additions ($M)", 6500, 7000],
          ["Depreciation of Flight Equipment ($M)", 2500, 2600],
          ["NBV of Assets Sold ($M)", 2000, 2400],
          ["Ending Flight Equipment NBV ($M)", 60000, 62000],
          ["Beginning Owned Fleet Units", 1600, 1660],
          ["Aircraft Deliveries", 120, 130],
          ["Aircraft Disposals", 60, 70],
          ["Ending Owned Fleet Units", 1660, 1720],
          ["On-Lease Aircraft Units", 1640, 1700],
          ["Fleet Utilization (%)", 1640 / 1660, 1700 / 1720],
          ["Weighted-Average Remaining Lease Term (yrs)", 7.4, 7.6],
          ["Basic Lease Rents ($M)", 6490, 6771],
          ["Maintenance Reserve Revenue ($M)", 700, 750],
          ["Sales Proceeds ($M)", 2500, 3000],
          ["Net Gain on Sale of Assets ($M)", 500, 600],
          ["Gain-on-Sale Margin (%)", 500 / 2500, 600 / 3000],
          ["Other Lease Revenue ($M)", 210, 229],
          ["Total Leasing Revenue ($M)", 7900, 8350],
          ["Portfolio Lease Yield (%)", 6490 / 59000, 6771 / 61000],
          ["Interest Expense ($M)", 1800, 1890],
          ["Total Debt ($M)", 45000, 45000],
          ["Weighted-Average Cost of Debt (%)", 1800 / 45000, 1890 / 45000],
          ["Net Lease Spread (%)", 6490 / 59000 - 1800 / 45000, 6771 / 61000 - 1890 / 45000],
          ["SG&A and Leasing Expenses ($M)", 900, 960],
          ["Pre-Tax Income ($M)", 2700, 2900],
          ["Unencumbered Flight Assets ($M)", 42000, 44000],
          ["Unsecured Debt ($M)", 24000, 24000],
          ["Unencumbered Asset Coverage (x)", 42000 / 24000, 44000 / 24000],
          ["Total Shareholders' Equity ($M)", 17500, 18500],
          ["Debt-to-Equity Ratio (x)", 45000 / 17500, 45000 / 18500],
          ["EBITDA Interest Coverage (x)", (2700 + 1800 + 2500) / 1800, (2900 + 1890 + 2600) / 1890],
        ],
      },
    ]);

    const rep = runEquipmentLessorAudit({ xlsxModel: await parseXlsxBytes(xlsxBytes, "aercap_clean.xlsx") });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBe(28);
    expect(rep.metrics.latestEndFleetNbv).toBe(62000e6);
    expect(rep.metrics.latestFleetUtilPct).toBeCloseTo(1700 / 1720, 4);
    expect(rep.metrics.latestLeaseYieldPct).toBeCloseTo(6771 / 61000, 4);
    expect(rep.metrics.latestNetSpreadPct).toBeCloseTo(6771 / 61000 - 1890 / 45000, 4);
    expect(rep.metrics.latestDebtToEquity).toBeCloseTo(45000 / 18500, 4);

    // 2-tab live COUNTIF 37-col .xlsx export
    const outXlsx = exportEquipmentLessorAuditXlsx(rep, { clientName: "AerCap Holdings N.V." });
    const parsedOut = await parseXlsxBytes(outXlsx, "lessor_audit.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Lessor_Audit", "_Crossfoot_Lessor_Sched"]);
    expect(parsedOut.sheets[1]!.colCount).toBe(37);
    const passCell = Array.from(parsedOut.sheets[0]!.cells.values()).find((c) => c.formula?.includes("COUNTIF(") && c.formula.includes('"PASS"'));
    expect(passCell?.evaluatedValue).toBe(rep.passCount);
  });

  test("FAIL & 5 AMBER Watches: catches Fleet NBV break, Util < 95%, Spread < 4.5%, D/E > 3.5x, Rem Term < 4.0 yrs & Unencumbered < 1.5x", async () => {
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "StressLessor",
        rows: [
          ["Stressed Railcar & Aircraft Lessor ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Beginning Flight Equipment NBV ($M)", 10000],
          ["Flight Equipment Additions ($M)", 1000],
          ["Depreciation of Flight Equipment ($M)", 500],
          ["NBV of Assets Sold ($M)", 300],
          ["Ending Flight Equipment NBV ($M)", 10600], // Expected 10200 -> FAIL
          ["Ending Owned Fleet Units", 1000],
          ["On-Lease Aircraft Units", 920],
          ["Fleet Utilization (%)", 0.92], // < 95% AMBER
          ["Weighted-Average Remaining Lease Term (yrs)", 3.2], // < 4.0 yrs AMBER
          ["Portfolio Lease Yield (%)", 0.090],
          ["Weighted-Average Cost of Debt (%)", 0.055],
          ["Net Lease Spread (%)", 0.035], // < 4.5% AMBER
          ["Total Debt ($M)", 8000],
          ["Total Shareholders' Equity ($M)", 2000],
          ["Debt-to-Equity Ratio (x)", 4.0], // > 3.5x AMBER
          ["Unencumbered Flight Assets ($M)", 3900],
          ["Unsecured Debt ($M)", 3000],
          ["Unencumbered Asset Coverage (x)", 1.30], // < 1.5x AMBER
        ],
      },
    ]);
    const rep = runEquipmentLessorAudit({ xlsxModel: await parseXlsxBytes(xlsxBytes, "stress_lessor.xlsx") });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.some((c) => c.accountKey === "LESSOR_FLEET_NBV_ROLLFORWARD_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "LESSOR_WATCH_LOW_UTILIZATION" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "LESSOR_WATCH_SHORT_LEASE_TERM" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "LESSOR_WATCH_COMPRESSED_SPREAD" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "LESSOR_WATCH_HIGH_LEVERAGE" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "LESSOR_WATCH_THIN_UNENCUMBERED" && c.status === "WARNING")).toBe(true);
  });

  test("70-PILLAR IC DEAL-ROOM MILESTONE: exact 100% weights (30×2% + 40×1% = 100%), EQUIPMENT_LESSOR_FLEET integrated & INSURANCE_ASC944 rebalanced to 1%", async () => {
    const lsrBytes = buildCleanXlsxBytes([
      {
        name: "GATX_Railcar",
        rows: [
          ["GATX Corporation — Railcar Equipment Lessor ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Ending Owned Fleet Units", 110000],
          ["On-Lease Railcars", 108900],
          ["Fleet Utilization (%)", 0.99],
          ["Portfolio Lease Yield (%)", 0.115],
          ["Weighted-Average Cost of Debt (%)", 0.045],
          ["Net Lease Spread (%)", 0.070],
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(lsrBytes, "gatx.xlsx") });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(70);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const lsrPillar = dr.pillars.find((p) => p.id === "EQUIPMENT_LESSOR_FLEET");
    expect(lsrPillar?.status).toBe("PASS");
    expect(lsrPillar?.weight).toBe(1);
    const insPillar = dr.pillars.find((p) => p.id === "INSURANCE_ASC944");
    expect(insPillar?.weight).toBe(1);

    const emptyDr = runExecutiveDiligenceSuite({});
    expect(emptyDr.pillars.length).toBeGreaterThanOrEqual(70);
    expect(emptyDr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
  });

  test("1,050 CANONICAL FUNCTIONS: +10 new v9.2.0 LEGACY.* Matrix, Reference & Encoding handlers + strict empty_arg + 1,050/1,050 STRICTLY UNIQUE Oracle rows!", () => {
    const grid: Record<string, number | string | null> = {
      "1,1": "Dept", "2,1": "Region", "3,1": "Amount", "4,1": "Weight",
      "1,2": "Eng", "2,2": "US", "3,2": 1200, "4,2": 2,
      "1,3": "Sales", "2,3": "US", "3,3": 850, "4,3": 3,
      "1,4": "Eng", "2,4": "EU", "3,4": 950, "4,4": 1,
      "13,1": 4, "14,1": 7, "13,2": 2, "14,2": 6,
    };
    const ctx = {
      currentSheet: "Data",
      getCellValue: (_s: string, col: number, row: number) => ({ status: "OK" as const, value: grid[`${col},${row}`] ?? null }),
      isCellFormula: (_s: string, col: number, row: number) => col === 3 && row === 2,
    };

    expect(evaluateFormula("=LEGACY.MAXA(A2:A3,D2:D4)", ctx)).toEqual({ status: "OK", value: 3 });
    expect(evaluateFormula("=LEGACY.MINA(A2:A3,D2:D4)", ctx)).toEqual({ status: "OK", value: 0 });
    expect(evaluateFormula("=LEGACY.MDETERM(C2:D3)", ctx).value).toBeCloseTo(1900, 10);
    expect(evaluateFormula("=INDEX(LEGACY.MMULT(M1:N2,M1:N2),2,2)", ctx)).toEqual({ status: "OK", value: 50 });
    expect(evaluateFormula("=INDEX(LEGACY.MINVERSE(M1:N2),2,2)", ctx).value).toBeCloseTo(0.4, 10);
    expect(evaluateFormula('=LEGACY.ADDRESS(7,5,4,TRUE,"Lessor")', ctx)).toEqual({ status: "OK", value: "Lessor!E7" });
    expect(evaluateFormula("=LEGACY.AREAS(C2:D4)", ctx)).toEqual({ status: "OK", value: 1 });
    expect(evaluateFormula("=LEGACY.ERROR.TYPE(NA())", ctx)).toEqual({ status: "OK", value: 7 });
    expect(evaluateFormula("=LEGACY.ISFORMULA(C2)", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=LEGACY.UNICHAR(76)", ctx)).toEqual({ status: "OK", value: "L" });

    // Strict empty_arg guards across all 10 new LEGACY.* handlers
    for (const f of [
      "=LEGACY.MAXA(D2:D4,)",
      "=LEGACY.MINA(D2:D4,)",
      "=LEGACY.MDETERM()",
      "=LEGACY.MMULT(M1:N2,)",
      "=LEGACY.MINVERSE()",
      "=LEGACY.ADDRESS(,5)",
      "=LEGACY.AREAS()",
      "=LEGACY.ERROR.TYPE()",
      "=LEGACY.ISFORMULA()",
      "=LEGACY.UNICHAR()",
    ]) {
      expect(evaluateFormula(f, ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    }

    // Verify 1,050 / 1,050 STRICTLY UNIQUE LIVE CALC ORACLE ROWS!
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
    expect(seenLabels.size).toBeGreaterThanOrEqual(1050);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot lessor` end-to-end + Web Studio v9.2.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v92-"));
    try {
      const inPath = join(dir, "al.xlsx");
      const outXlsx = join(dir, "al_audit.xlsx");
      const outMemo = join(dir, "al_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "AirLease_Corp",
            rows: [
              ["Air Lease Corp (AL) — Commercial Aircraft Lessor ($ in millions)"],
              ["Metric", "FY 2025"],
              ["Ending Owned Fleet Units", 480],
              ["On-Lease Aircraft Units", 476],
              ["Fleet Utilization (%)", 476 / 480],
              ["Portfolio Lease Yield (%)", 0.105],
              ["Weighted-Average Cost of Debt (%)", 0.042],
              ["Net Lease Spread (%)", 0.063],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "lessor",
          inPath,
          "--client",
          "Air Lease Corporation",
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
      expect(readFileSync(outMemo, "utf-8")).toContain("Air Lease Corporation");
      const parsedXlsx = await parseXlsxBytes(readFileSync(outXlsx), "al_audit.xlsx");
      expect(parsedXlsx.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Lessor_Audit", "_Crossfoot_Lessor_Sched"]);

      const memo = buildEquipmentLessorAuditMemoMarkdown(parsed, { clientName: "Air Lease Corporation" });
      expect(memo).toContain("Aviation, Railcar & Container Equipment Lessor Audit Memo");

      const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf-8");
      expect(CROSSFOOT_VERSION).toMatch(/^(?:9\.[2-9]|\d{2,})\./);
      expect(html).toMatch(/Crossfoot v(?:9\.[2-9]|\d{2,})\./);
      expect(html).toContain('id="open-lessor-btn"');
      expect(html).toContain('id="lessor-panel"');
      expect(html).toMatch(/\((?:70|[7-9]\d) Pillars\)/);
      expect(html).not.toMatch(/\sstyle=/i);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
