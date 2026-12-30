import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  CROSSFOOT_VERSION,
  buildMedtechDevicesAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runMedtechDevicesAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportMedtechDevicesAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v10.1.0 — MedTech, Robotic Surgery & Medical Devices (#79), 79-Pillar Deal-Room & 1,140 CANONICAL FUNCTIONS!", () => {
  test("PASS: Clean Intuitive Surgical (ISRG) 2-period schedule ties all 21 proofs + Installed Base carryforward (43 PASS checks!) + 2-tab live COUNTIF 45-col .xlsx export", async () => {
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "ISRG_Robotic_MedTech",
        rows: [
          ["Intuitive Surgical Inc. (ISRG) — Robotic Surgery & MedTech ($ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Beginning Installed Base (systems)", 8600, 9600],
          ["Systems Placed (systems)", 1400, 1600],
          ["Systems Retired (systems)", 400, 400],
          ["Ending Installed Base (systems)", 9600, 10800],
          ["System ASP ($)", 1500000, 1550000],
          ["Procedures per System", 275, 290],
          ["da Vinci Procedures (in thousands)", 2502.5, 2958], // avgIB(9100)*275 = 2,502,500; avgIB(10200)*290 = 2,958,000
          ["Revenue per Procedure ($)", 2000, 2050],
          ["Systems Revenue ($M)", 2100, 2480],
          ["Instruments and Accessories Revenue ($M)", 5005, 6063.9],
          ["Services Revenue ($M)", 1295, 1456.1],
          ["Total Revenues ($M)", 8400, 10000],
          ["Recurring Revenue Mix (%)", (5005 + 1295) / 8400, (6063.9 + 1456.1) / 10000],
          ["Cost of Sales ($M)", 2688, 3100],
          ["Gross Profit ($M)", 5712, 6900],
          ["Gross Margin (%)", 5712 / 8400, 6900 / 10000],
          ["Research and Development Expense ($M)", 1092, 1250],
          ["R&D % of Revenue (%)", 1092 / 8400, 1250 / 10000],
          ["SG&A Expense ($M)", 2100, 2450],
          ["SG&A % of Revenue (%)", 2100 / 8400, 2450 / 10000],
          ["Depreciation and Amortization ($M)", 420, 480],
          ["Operating Income ($M)", 2520, 3200],
          ["Operating Margin (%)", 2520 / 8400, 3200 / 10000],
          ["Adjusted EBITDA ($M)", 2940, 3680],
          ["Adjusted EBITDA Margin (%)", 2940 / 8400, 3680 / 10000],
          ["Operating Cash Flow ($M)", 2600, 3300],
          ["Capital Expenditures ($M)", 500, 540],
          ["Free Cash Flow ($M)", 2100, 2760],
          ["FCF Margin (%)", 2100 / 8400, 2760 / 10000],
          ["FCF Conversion (%)", 2100 / 2940, 2760 / 3680],
          ["Inventory ($M)", 1050, 1150],
          ["Inventory Turnover (x)", 2688 / 1050, 3100 / 1100],
          ["Days Inventory Outstanding (days)", (1050 / 2688) * 365, (1100 / 3100) * 365],
          ["Total Debt ($M)", 1000, 1000],
          ["Cash and Cash Equivalents ($M)", 4000, 5500],
          ["Net Debt ($M)", -3000, -4500],
          ["Net Leverage (x)", -3000 / 2940, -4500 / 3680],
        ],
      },
    ]);

    const rep = runMedtechDevicesAudit({ xlsxModel: await parseXlsxBytes(xlsxBytes, "isrg_clean.xlsx") });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBe(43); // 21 period proofs × 2 + 1 Installed Base carryforward = 43!
    expect(rep.metrics.latestEndInstalledBase).toBe(10800);
    expect(rep.metrics.latestProcedures).toBe(2958000);
    expect(rep.metrics.latestRecurringMixPct).toBeCloseTo(0.752, 3);
    expect(rep.metrics.latestGrossMarginPct).toBeCloseTo(0.69, 4);

    // 2-tab live COUNTIF 45-col .xlsx export
    const outXlsx = exportMedtechDevicesAuditXlsx(rep, { clientName: "Intuitive Surgical Inc." });
    const parsedOut = await parseXlsxBytes(outXlsx, "medtech_audit.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_MedTech_Audit", "_Crossfoot_MedTech_Sched"]);
    expect(parsedOut.sheets[1]!.colCount).toBe(45);
    const passCell = Array.from(parsedOut.sheets[0]!.cells.values()).find((c) => c.formula?.includes("COUNTIF(") && c.formula.includes('"PASS"'));
    expect(passCell?.evaluatedValue).toBe(rep.passCount);
  });

  test("FAIL & 5 AMBER Watches: catches Installed Base break, Recurring Mix < 55%, GM < 60%, R&D > 18%, DIO > 180d & Net Lev > 3.5x", async () => {
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "StressMedTech",
        rows: [
          ["Stryker / Orthopedic MedTech ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Beginning Installed Base (systems)", 1000],
          ["Systems Placed (systems)", 200],
          ["Systems Retired (systems)", 50],
          ["Ending Installed Base (systems)", 1200], // FAIL: 1150 != 1200
          ["Capital Systems Revenue ($M)", 1000],
          ["Consumables Revenue ($M)", 800],
          ["Services Revenue ($M)", 200],
          ["Total Revenues ($M)", 2000],
          ["Recurring Revenue Mix (%)", 0.50], // < 55% AMBER
          ["Cost of Sales ($M)", 900],
          ["Gross Profit ($M)", 1100],
          ["Gross Margin (%)", 0.55], // < 60% AMBER
          ["Research and Development Expense ($M)", 420],
          ["R&D % of Revenue (%)", 0.21], // > 18% AMBER
          ["SG&A Expense ($M)", 480],
          ["Operating Income ($M)", 200],
          ["Adjusted EBITDA ($M)", 350],
          ["Inventory ($M)", 520],
          ["Days Inventory Outstanding (days)", (520 / 900) * 365], // 210.9d > 180d AMBER
          ["Total Debt ($M)", 1600],
          ["Cash and Cash Equivalents ($M)", 200],
          ["Net Debt ($M)", 1400],
          ["Net Leverage (x)", 4.0], // > 3.5x AMBER
        ],
      },
    ]);
    const rep = runMedtechDevicesAudit({ xlsxModel: await parseXlsxBytes(xlsxBytes, "stress_medt.xlsx") });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.some((c) => c.accountKey === "MEDT_INSTALLED_BASE_ROLLFORWARD" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "MEDT_WATCH_LOW_RECURRING_MIX" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "MEDT_WATCH_LOW_GROSS_MARGIN" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "MEDT_WATCH_RD_INTENSITY" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "MEDT_WATCH_HIGH_DIO" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "MEDT_WATCH_HIGH_NET_LEVERAGE" && c.status === "WARNING")).toBe(true);
  });

  test("79-PILLAR IC DEAL-ROOM: exact 100% weights (21×2% + 58×1% = 100%), MEDTECH_DEVICES_DIAG integrated & DEBT_AMORT_ASC835 rebalanced to 1%", async () => {
    const sykBytes = buildCleanXlsxBytes([
      {
        name: "BostonSci_MedTech",
        rows: [
          ["Boston Scientific (BSX) — Medical Devices ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Capital Systems Revenue ($M)", 4000],
          ["Consumables Revenue ($M)", 10000],
          ["Services Revenue ($M)", 2000],
          ["Total Revenues ($M)", 16000],
          ["Recurring Revenue Mix (%)", 12000 / 16000],
          ["Cost of Sales ($M)", 4800],
          ["Gross Profit ($M)", 11200],
          ["Gross Margin (%)", 11200 / 16000],
          ["Research and Development Expense ($M)", 1600],
          ["R&D % of Revenue (%)", 0.10],
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(sykBytes, "bsx.xlsx") });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(79);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const medtPillar = dr.pillars.find((p) => p.id === "MEDTECH_DEVICES_DIAG");
    expect(medtPillar?.status).toBe("PASS");
    expect(medtPillar?.weight).toBe(1);
    const eirPillar = dr.pillars.find((p) => p.id === "DEBT_AMORT_ASC835");
    expect(eirPillar?.weight).toBe(1);

    const emptyDr = runExecutiveDiligenceSuite({});
    expect(emptyDr.pillars.length).toBeGreaterThanOrEqual(79);
    expect(emptyDr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
  });

  test("1,140 CANONICAL FUNCTIONS: +10 new v10.1.0 LEGACY.* F.TEST, Gamma, Hypgeom, Lognorm, NegBinom & Normal handlers + strict empty_arg + 1,140/1,140 STRICTLY UNIQUE Oracle rows!", () => {
    const colS = [1, 2, 3, 4];
    const colD = [2, 3, 1, 4];
    const ctx = {
      currentSheet: "Model",
      getCellValue: (_sheet: string, col: number, row: number) => ({
        status: "OK" as const,
        value: col === 1 ? (colS[row - 1] ?? null) : col === 2 ? (colD[row - 1] ?? null) : null,
      }),
    };

    expect(Math.abs(Number(evaluateFormula("=LEGACY.F.TEST(A1:A4,B1:B4)", ctx).value) - 1)).toBeLessThan(1e-9);
    expect(Math.abs(Number(evaluateFormula("=LEGACY.GAMMA.DIST(6,3,2,TRUE)", ctx).value) - 0.5768099188731556)).toBeLessThan(1e-9);
    expect(Math.abs(Number(evaluateFormula("=LEGACY.GAMMA.INV(0.75,3,2)", ctx).value) - 7.840804120585138)).toBeLessThan(1e-7);
    expect(Math.abs(Number(evaluateFormula("=LEGACY.HYPGEOM.DIST(2,5,8,20,FALSE)", ctx).value) - 0.3973168214654273)).toBeLessThan(1e-9);
    expect(Math.abs(Number(evaluateFormula("=LEGACY.LOGNORM.DIST(5,1.2,0.5,TRUE)", ctx).value) - 0.79357136796013)).toBeLessThan(1e-9);
    expect(Math.abs(Number(evaluateFormula("=LEGACY.LOGNORM.INV(0.8,1.2,0.5)", ctx).value) - 5.05718809703839)).toBeLessThan(1e-7);
    expect(Math.abs(Number(evaluateFormula("=LEGACY.NEGBINOM.DIST(4,3,0.4,FALSE)", ctx).value) - 0.124416)).toBeLessThan(1e-9);
    expect(Math.abs(Number(evaluateFormula("=LEGACY.NORM.DIST(82,75,10,TRUE)", ctx).value) - 0.7580363477769269)).toBeLessThan(1e-9);
    expect(Math.abs(Number(evaluateFormula("=LEGACY.NORM.INV(0.9,75,10)", ctx).value) - 87.815515655446)).toBeLessThan(1e-7);
    expect(Math.abs(Number(evaluateFormula("=LEGACY.NORM.S.DIST(1.645,TRUE)", ctx).value) - 0.9500150944608786)).toBeLessThan(1e-9);

    for (const f of [
      "=LEGACY.F.TEST(A1:A4,)",
      "=LEGACY.GAMMA.DIST(6,3,2,)",
      "=LEGACY.GAMMA.INV(0.75,3,)",
      "=LEGACY.HYPGEOM.DIST(2,5,8,20,)",
      "=LEGACY.LOGNORM.DIST(5,1.2,0.5,)",
      "=LEGACY.LOGNORM.INV(0.8,1.2,)",
      "=LEGACY.NEGBINOM.DIST(4,3,0.4,)",
      "=LEGACY.NORM.DIST(82,75,10,)",
      "=LEGACY.NORM.INV(0.9,75,)",
      "=LEGACY.NORM.S.DIST(1.645,)",
      "=LEGACY.F.TEST(TRUE,1)",
      "=LEGACY.GAMMA.DIST(TRUE,3,2,TRUE)",
      "=LEGACY.GAMMA.INV(TRUE,3,2)",
      "=LEGACY.HYPGEOM.DIST(TRUE,5,8,20,FALSE)",
      "=LEGACY.LOGNORM.DIST(TRUE,1.2,0.5,TRUE)",
      "=LEGACY.LOGNORM.INV(TRUE,1.2,0.5)",
      "=LEGACY.NEGBINOM.DIST(TRUE,3,0.4,FALSE)",
      "=LEGACY.NORM.DIST(TRUE,75,10,TRUE)",
      "=LEGACY.NORM.INV(TRUE,75,10)",
      "=LEGACY.NORM.S.DIST(TRUE,TRUE)",
    ]) {
      expect(evaluateFormula(f, ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    }

    // Verify 1,140 / 1,140 STRICTLY UNIQUE LIVE CALC ORACLE ROWS!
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
    expect(seenLabels.size).toBeGreaterThanOrEqual(1140);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot medtech` end-to-end + Web Studio v10.1.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v101-"));
    try {
      const inPath = join(dir, "mdt.xlsx");
      const outXlsx = join(dir, "mdt_audit.xlsx");
      const outMemo = join(dir, "mdt_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "Medtronic_MedTech",
            rows: [
              ["Medtronic plc (MDT) — Medical Devices ($ in millions)"],
              ["Metric", "FY 2025"],
              ["Capital Systems Revenue ($M)", 8000],
              ["Consumables Revenue ($M)", 20000],
              ["Services Revenue ($M)", 4000],
              ["Total Revenues ($M)", 32000],
              ["Recurring Revenue Mix (%)", 24000 / 32000],
              ["Cost of Sales ($M)", 11200],
              ["Gross Profit ($M)", 20800],
              ["Gross Margin (%)", 20800 / 32000],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "medtech",
          inPath,
          "--client",
          "Medtronic plc",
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
      expect(readFileSync(outMemo, "utf-8")).toContain("Medtronic plc");
      const parsedXlsx = await parseXlsxBytes(readFileSync(outXlsx), "mdt_audit.xlsx");
      expect(parsedXlsx.sheets.map((s) => s.name)).toEqual(["_Crossfoot_MedTech_Audit", "_Crossfoot_MedTech_Sched"]);

      const memo = buildMedtechDevicesAuditMemoMarkdown(parsed, { clientName: "Medtronic plc" });
      expect(memo).toContain("MedTech, Robotic Surgery");

      const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
      expect(CROSSFOOT_VERSION).toMatch(/^(?:10|11|\d{2,})\.\d+\./);
      expect(html).toMatch(/Crossfoot v(?:10|11|\d{2,})\.\d+\./);
      expect(html).toContain('id="open-medtech-btn"');
      expect(html).toContain('id="medtech-panel"');
      expect(html).toMatch(/\((?:79|[89]\d) Pillars\)/);
      expect(html).not.toMatch(/\sstyle=/i);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
