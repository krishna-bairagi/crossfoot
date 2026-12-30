import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  buildTransportInfraConcessionsAuditMemoMarkdown,
  CROSSFOOT_VERSION,
  runExecutiveDiligenceSuite,
  runTransportInfraConcessionsAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportTransportInfraConcessionsAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v10.4.0 — Regulated Transport Infrastructure, Toll Roads, Airports & Container Ports (#82), 82-Pillar Deal-Room & 1,170 CANONICAL FUNCTIONS!", () => {
  test("PASS: Clean 2-period Aena / Vinci Airports & Toll Concessions schedule ties all proofs + Concession Life runoff + 2-tab live COUNTIF 46-col .xlsx export", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Aena_Airport_Concession",
        rows: [
          ["Aena S.M.E., S.A. — Regulated Airport Concession Model (€ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Passengers (M PAX)", 300, 320],
          ["Aeronautical Revenue per PAX (€/PAX)", 10.0, 10.5],
          ["Aeronautical Revenue (€M)", 3000, 3360],
          ["Commercial Spend per PAX (€/PAX)", 6.0, 6.25],
          ["Commercial Revenue (€M)", 1800, 2000],
          ["Other Concession Revenue (€M)", 200, 240],
          ["IFRIC 12 Construction Revenue (€M)", 400, 450],
          ["IFRIC 12 Construction Costs (€M)", 400, 450],
          ["Total Operating Revenue Excl. IFRIC 12 (€M)", 5000, 5600],
          ["Non-Aeronautical Share (%)", 1800 / 5000, 2000 / 5600],
          ["Operating Expenses Excl. D&A (€M)", 1400, 1512],
          ["Operating Expense Ratio (%)", 0.28, 0.27],
          ["Concession Fees (€M)", 300, 336],
          ["Concession Fee Rate (%)", 0.06, 0.06],
          ["Concession EBITDA (€M)", 3300, 3752],
          ["Concession EBITDA Margin (%)", 0.66, 0.67],
          ["Concession Amortization & Depreciation (€M)", 800, 852],
          ["Operating Income (EBIT) (€M)", 2500, 2900],
          ["Maintenance CapEx (€M)", 400, 450],
          ["Expansion CapEx (€M)", 500, 550],
          ["Total CapEx (€M)", 900, 1000],
          ["Operating Cash Flow (€M)", 2700, 3100],
          ["Free Cash Flow / FCAD (€M)", 2300, 2650],
          ["Distributions Paid (€M)", 1500, 1700],
          ["Distribution Coverage Ratio (x)", 2300 / 1500, 2650 / 1700],
          ["CFADS (€M)", 2400, 2750],
          ["Debt Service (€M)", 1200, 1250],
          ["Project DSCR (x)", 2.0, 2.2],
          ["Total Debt (€M)", 7800, 8000],
          ["Unrestricted Cash (€M)", 1200, 1500],
          ["Net Debt (€M)", 6600, 6500],
          ["Net Debt / EBITDA (x)", 6600 / 3300, 6500 / 3752],
          ["Remaining Weighted-Average Concession Life (yrs)", 28.0, 27.0],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(bytes, "aena_clean.xlsx");
    const rep = runTransportInfraConcessionsAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBe(33); // 16 per-period proofs x 2 + 1 Concession Life runoff continuity = 33
    expect(rep.metrics.latestCurrency).toBe("EUR");
    expect(rep.metrics.latestSubSector).toBe("AIRPORT");
    expect(rep.metrics.latestPassengersPax).toBeCloseTo(320e6, 0);
    expect(rep.metrics.latestTotalRevenue).toBeCloseTo(5600e6, 0);
    expect(rep.metrics.latestEbitda).toBeCloseTo(3752e6, 0);
    expect(rep.metrics.latestEbitdaMarginPct).toBeCloseTo(0.67, 4);
    expect(rep.metrics.latestDscrX).toBeCloseTo(2.2, 4);
    expect(rep.metrics.latestConcessionLifeYrs).toBeCloseTo(27.0, 2);

    const exported = exportTransportInfraConcessionsAuditXlsx(rep, { clientName: "Aena S.M.E." });
    const parsedExp = await parseXlsxBytes(exported, "aena_export.xlsx");
    expect(parsedExp.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Infra_Audit", "_Crossfoot_Infra_Sched"]);
    const auditSh = parsedExp.sheets[0]!;
    expect(auditSh.cells.get("B9")?.formula).toContain("=COUNTA(");
    expect(auditSh.cells.get("B10")?.formula).toContain('=COUNTIF(G15:G');
    expect(auditSh.cells.get("B10")?.evaluatedValue).toBe(33);
    const schedSh = parsedExp.sheets[1]!;
    expect(schedSh.cells.get("AT1")?.cachedValue).toBe("Rem. Concession Life (yrs)");
  });

  test("PASS: Toll Road (Transurban) & Container Port (DP World/ICTSI) proofs + FAIL & all 5 Peer-Tiered AMBER Watches", async () => {
    const cleanTollPort = buildCleanXlsxBytes([
      {
        name: "Transurban_Toll_Port",
        rows: [
          ["Transurban / DP World Transport Infrastructure ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Toll Traffic (M trips)", 900],
          ["Average Toll Rate ($/trip)", 4.0],
          ["Toll Revenue ($M)", 3600],
          ["Container Throughput (M TEUs)", 10],
          ["Port Revenue per TEU ($/TEU)", 140],
          ["Port Revenue ($M)", 1400],
          ["Total Concession Revenue ($M)", 5000],
          ["Operating Expenses Excl. D&A ($M)", 1200],
          ["Concession EBITDA ($M)", 3800],
          ["Concession EBITDA Margin (%)", 0.76],
        ],
      },
    ]);
    const cleanRep = runTransportInfraConcessionsAudit({ xlsxModel: await parseXlsxBytes(cleanTollPort, "tcl.xlsx") });
    expect(cleanRep.overallStatus).toBe("PASS");
    expect(cleanRep.checks.find((c) => c.accountKey === "INFRA_TOLL_REV_PROOF")?.status).toBe("PASS");
    expect(cleanRep.checks.find((c) => c.accountKey === "INFRA_PORT_REV_PROOF")?.status).toBe("PASS");

    // Stressed Toll Road triggering FAIL + all 5 AMBER Watches
    const stressed = buildCleanXlsxBytes([
      {
        name: "Stressed_TollRoad",
        rows: [
          ["Atlas Arteria Toll Road Concession ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Toll Traffic (M trips)", 200],
          ["Average Toll Rate ($/trip)", 5.0],
          ["Toll Revenue ($M)", 1000],
          ["Other Concession Revenue ($M)", 100],
          ["Total Concession Revenue ($M)", 1250], // FAIL: Rev Mix break (1000+100 != 1250)
          ["Operating Expenses Excl. D&A ($M)", 650],
          ["Concession EBITDA ($M)", 600],
          ["Concession EBITDA Margin (%)", 600 / 1250], // 48% < 55% Toll Road WATCH!
          ["Operating Cash Flow ($M)", 450],
          ["Maintenance CapEx ($M)", 100],
          ["Free Cash Flow / FCAD ($M)", 350],
          ["Distributions Paid ($M)", 420],
          ["Distribution Coverage Ratio (x)", 350 / 420], // 0.83x < 1.0x WATCH!
          ["CFADS ($M)", 420],
          ["Debt Service ($M)", 350],
          ["Project DSCR (x)", 420 / 350], // 1.20x < 1.35x WATCH!
          ["Total Debt ($M)", 4800],
          ["Unrestricted Cash ($M)", 300],
          ["Net Debt ($M)", 4500],
          ["Net Debt / EBITDA (x)", 4500 / 600], // 7.50x > 7.0x Toll Road WATCH!
          ["Remaining Weighted-Average Concession Life (yrs)", 7.5], // < 10y Handback Cliff WATCH!
        ],
      },
    ]);
    const stressRep = runTransportInfraConcessionsAudit({ xlsxModel: await parseXlsxBytes(stressed, "stress.xlsx") });
    expect(stressRep.overallStatus).toBe("FAIL");
    expect(stressRep.checks.some((c) => c.accountKey === "INFRA_REV_MIX_PROOF" && c.status === "FAIL")).toBe(true);
    expect(stressRep.checks.some((c) => c.accountKey === "INFRA_EBITDA_MARGIN_WATCH" && c.status === "WARNING")).toBe(true);
    expect(stressRep.checks.some((c) => c.accountKey === "INFRA_DSCR_WATCH" && c.status === "WARNING")).toBe(true);
    expect(stressRep.checks.some((c) => c.accountKey === "INFRA_DIST_COVERAGE_WATCH" && c.status === "WARNING")).toBe(true);
    expect(stressRep.checks.some((c) => c.accountKey === "INFRA_NET_LEVERAGE_WATCH" && c.status === "WARNING")).toBe(true);
    expect(stressRep.checks.some((c) => c.accountKey === "INFRA_CONCESSION_CLIFF_WATCH" && c.status === "WARNING")).toBe(true);
  });

  test("82-PILLAR IC DEAL-ROOM: exact 100% weights (18×2% + 64×1% = 100%), AIRPORTS_TOLLROADS_INFRA integrated & CASHFLOW_ASC230 rebalanced to 1%", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Fraport_Concession",
        rows: [
          ["Fraport AG — Regulated Airport Concession (€ in millions)"],
          ["Metric", "FY 2025"],
          ["Passengers (M PAX)", 65],
          ["Aeronautical Revenue per PAX (€/PAX)", 18.0],
          ["Aeronautical Revenue (€M)", 1170],
          ["Commercial Spend per PAX (€/PAX)", 10.0],
          ["Commercial Revenue (€M)", 650],
          ["Total Concession Revenue (€M)", 1820],
          ["Operating Expenses Excl. D&A (€M)", 820],
          ["Concession EBITDA (€M)", 1000],
          ["Concession EBITDA Margin (%)", 1000 / 1820],
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(bytes, "fra.xlsx") });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(82);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const infraPillar = dr.pillars.find((p) => p.id === "AIRPORTS_TOLLROADS_INFRA");
    expect(infraPillar?.status).toBe("PASS");
    expect(infraPillar?.weight).toBe(1);
    const cfPillar = dr.pillars.find((p) => p.id === "CASHFLOW_ASC230");
    expect(cfPillar?.weight).toBe(1);

    const emptyDr = runExecutiveDiligenceSuite({});
    expect(emptyDr.pillars.length).toBeGreaterThanOrEqual(82);
    expect(emptyDr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
  });

  test("1,170 CANONICAL FUNCTIONS: +10 new v10.4.0 LEGACY.* ChiSq, Effective, Calendar-Span, Mode & GammaLn handlers + 1,170/1,170 STRICTLY UNIQUE Oracle rows!", () => {
    const ctx = {
      currentSheet: "Model",
      getCellValue: () => ({ status: "OK" as const, value: null }),
    };

    expect(Math.abs(Number(evaluateFormula("=LEGACY.CHISQDIST(5.99146454710798,2,TRUE)", ctx).value) - 0.95)).toBeLessThan(1e-7);
    expect(Math.abs(Number(evaluateFormula("=LEGACY.CHISQINV(0.95,4)", ctx).value) - 9.487729036781154)).toBeLessThan(1e-7);
    expect(Math.abs(Number(evaluateFormula("=LEGACY.EFFECTIVE(0.08,12)", ctx).value) - (Math.pow(1 + 0.08 / 12, 12) - 1))).toBeLessThan(1e-9);
    expect(evaluateFormula("=LEGACY.EASTERSUNDAY(2025)", ctx).value).toBe(45767);
    expect(evaluateFormula("=LEGACY.ISLEAPYEAR(DATE(2028,5,1))", ctx).value).toBe(true);
    expect(evaluateFormula("=LEGACY.ISLEAPYEAR(DATE(2025,5,1))", ctx).value).toBe(false);
    expect(evaluateFormula("=LEGACY.WEEKS(DATE(2025,1,1),DATE(2025,12,31),0)", ctx).value).toBe(52);
    expect(evaluateFormula("=LEGACY.MONTHS(DATE(2024,3,15),DATE(2025,9,20),0)", ctx).value).toBe(18);
    expect(evaluateFormula("=LEGACY.YEARS(DATE(2019,6,1),DATE(2025,8,15),0)", ctx).value).toBe(6);
    const mm = evaluateFormula("=LEGACY.MODE.MULT(14,22,14,30,22)", ctx);
    expect(mm.status).toBe("OK");
    expect(mm.matrix).toEqual([[14], [22]]);
    expect(Math.abs(Number(evaluateFormula("=LEGACY.GAMMA.LN(9)", ctx).value) - Math.log(40320))).toBeLessThan(1e-9);

    for (const f of [
      "=LEGACY.CHISQDIST(5.99,)",
      "=LEGACY.CHISQINV(0.95,)",
      "=LEGACY.EFFECTIVE(0.08,)",
      "=LEGACY.EASTERSUNDAY()",
      "=LEGACY.ISLEAPYEAR()",
      "=LEGACY.WEEKS(DATE(2025,1,1),DATE(2025,12,31),)",
      "=LEGACY.MONTHS(DATE(2024,3,15),,0)",
      "=LEGACY.YEARS(,DATE(2025,8,15),0)",
      "=LEGACY.MODE.MULT(14,)",
      "=LEGACY.GAMMA.LN()",
      "=LEGACY.CHISQDIST(TRUE,2,TRUE)",
      "=LEGACY.CHISQINV(TRUE,4)",
      "=LEGACY.EFFECTIVE(TRUE,12)",
      "=LEGACY.EASTERSUNDAY(TRUE)",
      "=LEGACY.ISLEAPYEAR(TRUE)",
      "=LEGACY.WEEKS(TRUE,DATE(2025,12,31),0)",
      "=LEGACY.MONTHS(DATE(2024,3,15),TRUE,0)",
      "=LEGACY.YEARS(DATE(2019,6,1),DATE(2025,8,15),TRUE)",
      "=LEGACY.GAMMA.LN(TRUE)",
    ]) {
      expect(evaluateFormula(f, ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    }

    // Verify 1,170 / 1,170 STRICTLY UNIQUE LIVE CALC ORACLE ROWS!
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
    expect(seenLabels.size).toBeGreaterThanOrEqual(1170);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot infra` end-to-end + Web Studio v10.4.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v104-"));
    try {
      const inPath = join(dir, "adp.xlsx");
      const outXlsx = join(dir, "adp_audit.xlsx");
      const outMemo = join(dir, "adp_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "GroupeADP",
            rows: [
              ["Groupe ADP — Regulated Airport Concession (€ in millions)"],
              ["Metric", "FY 2025"],
              ["Passengers (M PAX)", 100],
              ["Aeronautical Revenue per PAX (€/PAX)", 20],
              ["Aeronautical Revenue (€M)", 2000],
              ["Commercial Spend per PAX (€/PAX)", 12],
              ["Commercial Revenue (€M)", 1200],
              ["Total Concession Revenue (€M)", 3200],
              ["Operating Expenses Excl. D&A (€M)", 1200],
              ["Concession EBITDA (€M)", 2000],
              ["Concession EBITDA Margin (%)", 2000 / 3200],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "infra",
          inPath,
          "--client",
          "Groupe ADP",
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
      expect(readFileSync(outMemo, "utf-8")).toContain("Transport Infrastructure");
      const parsedXlsx = await parseXlsxBytes(readFileSync(outXlsx), "adp_audit.xlsx");
      expect(parsedXlsx.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Infra_Audit", "_Crossfoot_Infra_Sched"]);

      const memo = buildTransportInfraConcessionsAuditMemoMarkdown(parsed);
      expect(memo).toContain("Transport Infrastructure");

      const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
      expect(CROSSFOOT_VERSION).toMatch(/^(?:10|11|\d{2,})\.\d+\./);
      expect(html).toMatch(/Crossfoot v(?:10|11|\d{2,})\.\d+\./);
      expect(html).toContain('id="open-infra-btn"');
      expect(html).toContain('id="infra-panel"');
      expect(html).toMatch(/\((?:82|[89]\d) Pillars\)/);
      expect(html).not.toMatch(/\sstyle=/i);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
