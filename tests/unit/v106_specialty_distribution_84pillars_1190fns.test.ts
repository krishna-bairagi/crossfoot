import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  CROSSFOOT_VERSION,
  runExecutiveDiligenceSuite,
  runSpecialtyDistributionAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportSpecialtyDistributionAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v10.6.0 — Institutional Specialty & Wholesale Distribution (#84), 84-Pillar Deal-Room & 1,190 CANONICAL FUNCTIONS!", () => {
  test("PASS: Clean 2-period Fastenal / Grainger industrial MRO schedule ties all Daily Sales, Mix, Margin, Branch Rollforward/Carryforward, CCC/DSO/DIO/DPO, Inv Turns, ROIC, FCF & Leverage proofs + 2-tab live COUNTIF 42-col .xlsx export", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Fastenal_Distribution",
        rows: [
          ["Fastenal Company (FAST) — Institutional Industrial & MRO Distribution ($ in millions, except per day/branch)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Net Sales", 7560.0, 8192.0],
          ["Selling Days", 252, 256],
          ["Average Daily Sales ($M)", 30.0, 32.0],
          ["Private Label Sales", 2268.0, 2621.44],
          ["Private Label Mix (%)", 0.30, 0.32],
          ["Digital / eCommerce Sales", 4158.0, 4751.36],
          ["Digital / eCommerce Mix (%)", 0.55, 0.58],
          ["Cost of Goods Sold (COGS)", 4158.0, 4423.68],
          ["Gross Profit", 3402.0, 3768.32],
          ["Gross Margin (%)", 0.45, 0.46],
          ["Operating Expenses (SG&A)", 1890.0, 1966.08],
          ["SG&A % of Sales (%)", 0.25, 0.24],
          ["Operating Income (EBIT)", 1512.0, 1802.24],
          ["Depreciation & Amortization", 188.0, 204.8],
          ["Adjusted EBITDA", 1700.0, 2007.04],
          ["Adjusted EBITDA Margin (%)", 1700 / 7560, 2007.04 / 8192],
          ["Beginning Branches", 1580, 1600],
          ["Branches Opened / Acquired", 40, 50],
          ["Branches Closed", 20, 10],
          ["Ending Branches", 1600, 1640],
          ["Sales per Branch ($M)", 7560 / 1590, 8192 / 1620],
          ["Accounts Receivable", 932.05, 1009.97],
          ["Inventory", 1025.26, 1090.77],
          ["Accounts Payable", 455.67, 484.79],
          ["Net Working Capital", 1501.64, 1615.95],
          ["NWC % of Sales (%)", 1501.64 / 7560, 1615.95 / 8192],
          ["Days Sales Outstanding (DSO)", 45.0, 45.0],
          ["Days Inventory Outstanding (DIO)", 90.0, 90.0],
          ["Days Payable Outstanding (DPO)", 40.0, 40.0],
          ["Cash Conversion Cycle (CCC)", 95.0, 95.0],
          ["Inventory Turnover (x)", 4158 / 1025.26, 4423.68 / 1090.77],
          ["NOPAT", 1134.0, 1351.68],
          ["Invested Capital", 4536.0, 5006.22],
          ["ROIC (%)", 0.25, 0.27],
          ["Operating Cash Flow (OCF)", 1350.0, 1600.0],
          ["Capital Expenditures (CapEx)", 220.0, 240.0],
          ["Free Cash Flow (FCF)", 1130.0, 1360.0],
          ["FCF Conversion (%)", 1130 / 1700, 1360 / 2007.04],
          ["Total Debt", 400.0, 350.0],
          ["Cash & Equivalents", 250.0, 300.0],
          ["Net Debt", 150.0, 50.0],
          ["Net Debt / EBITDA (x)", 150 / 1700, 50 / 2007.04],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(bytes, "fast_clean.xlsx");
    const rep = runSpecialtyDistributionAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBe(47); // 23 proofs x 2 periods + 1 Branch Carryforward = 47!
    expect(rep.metrics.subsector).toBe("INDUSTRIAL_MRO");
    expect(rep.metrics.latestNetSales).toBeCloseTo(8192e6, 0);
    expect(rep.metrics.latestAverageDailySales).toBeCloseTo(32e6, 0);
    expect(rep.metrics.latestCccDays).toBeCloseTo(95.0, 1);

    const exported = exportSpecialtyDistributionAuditXlsx(rep, { clientName: "Fastenal Co" });
    const parsedExp = await parseXlsxBytes(exported, "fast_export.xlsx");
    expect(parsedExp.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Dist_Audit", "_Crossfoot_Dist_Sched"]);
    const auditSh = parsedExp.sheets[0]!;
    expect(auditSh.cells.get("B10")?.formula).toContain("=COUNTA(");
    expect(auditSh.cells.get("B11")?.evaluatedValue).toBe(47);
    expect(parsedExp.sheets[1]!.cells.get("AV1")?.cachedValue).toBe("Net Leverage (x)");
  });

  test("PASS: Sysco Foodservice sub-sector + FAIL & all 5 Peer-Tiered AMBER Watches + Non-Distribution Rejection", async () => {
    const syscoBytes = buildCleanXlsxBytes([
      {
        name: "Sysco_Foodservice",
        rows: [
          ["Sysco Corporation (SYY) — Broadline Foodservice Distribution ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Net Sales", 78000],
          ["Selling Days", 260],
          ["Average Daily Sales ($M)", 300],
          ["Cost of Goods Sold (COGS)", 63960],
          ["Gross Profit", 14040],
          ["Gross Margin (%)", 0.18], // >= 16% Foodservice floor -> PASS!
          ["Operating Expenses (SG&A)", 10140],
          ["Operating Income (EBIT)", 3900],
          ["Depreciation & Amortization", 780],
          ["Adjusted EBITDA", 4680],
          ["Adjusted EBITDA Margin (%)", 0.06], // >= 4.5% Foodservice floor -> PASS!
          ["DSO", 28],
          ["DIO", 24],
          ["DPO", 32],
          ["Cash Conversion Cycle (CCC)", 20], // <= 35d Foodservice cap -> PASS!
        ],
      },
    ]);
    const syscoRep = runSpecialtyDistributionAudit({ xlsxModel: await parseXlsxBytes(syscoBytes, "syy.xlsx") });
    expect(syscoRep.overallStatus).toBe("PASS");
    expect(syscoRep.metrics.subsector).toBe("FOODSERVICE_DIST");

    // Stressed distributor triggering FAIL + all 5 AMBER Watches
    const stressBytes = buildCleanXlsxBytes([
      {
        name: "Stressed_Distributor",
        rows: [
          ["Wesco / Industrial MRO Distribution — Stressed Model ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Net Sales", 10000],
          ["Selling Days", 250],
          ["Average Daily Sales ($M)", 45.0], // FAIL: 10000 / 250 = 40 != 45
          ["Cost of Goods Sold (COGS)", 7400],
          ["Gross Profit", 2600],
          ["Gross Margin (%)", 0.26], // < 30% Industrial MRO WATCH!
          ["Adjusted EBITDA", 900],
          ["Adjusted EBITDA Margin (%)", 0.09], // < 12% Industrial MRO WATCH!
          ["DSO", 60],
          ["DIO", 90],
          ["DPO", 35],
          ["Cash Conversion Cycle (CCC)", 115], // > 95d WATCH!
          ["Operating Cash Flow (OCF)", 500],
          ["Capital Expenditures (CapEx)", 200],
          ["Free Cash Flow (FCF)", 300],
          ["FCF Conversion (%)", 300 / 900], // 33.3% < 50% WATCH!
          ["Total Debt", 4000],
          ["Cash & Equivalents", 400],
          ["Net Debt", 3600],
          ["Net Debt / EBITDA (x)", 4.0], // > 3.5x WATCH!
        ],
      },
    ]);
    const stRep = runSpecialtyDistributionAudit({ xlsxModel: await parseXlsxBytes(stressBytes, "stress.xlsx") });
    expect(stRep.overallStatus).toBe("FAIL");
    expect(stRep.checks.some((c) => c.kind === "DIST_DAILY_SALES_PROOF" && c.status === "FAIL")).toBe(true);
    expect(stRep.checks.some((c) => c.kind === "DIST_GM_COMPRESSION_WATCH" && c.status === "WARNING")).toBe(true);
    expect(stRep.checks.some((c) => c.kind === "DIST_EBITDA_MARGIN_WATCH" && c.status === "WARNING")).toBe(true);
    expect(stRep.checks.some((c) => c.kind === "DIST_CCC_BLOAT_WATCH" && c.status === "WARNING")).toBe(true);
    expect(stRep.checks.some((c) => c.kind === "DIST_FCF_CONVERSION_WATCH" && c.status === "WARNING")).toBe(true);
    expect(stRep.checks.some((c) => c.kind === "DIST_LEVERAGE_WATCH" && c.status === "WARNING")).toBe(true);

    // Pure SaaS sheet rejected cleanly (NOT_DETECTED)
    const saasBytes = buildCleanXlsxBytes([
      {
        name: "SaaS_Model",
        rows: [
          ["Cloud Software ARR Model ($M)"],
          ["Metric", "FY 2025"],
          ["Annual Recurring Revenue (ARR)", 500],
          ["Net Dollar Retention (%)", 1.18],
          ["Gross Margin (%)", 0.80],
        ],
      },
    ]);
    const saasRep = runSpecialtyDistributionAudit({ xlsxModel: await parseXlsxBytes(saasBytes, "saas.xlsx") });
    expect(saasRep.overallStatus).toBe("NOT_DETECTED");
  });

  test("84-PILLAR IC DEAL-ROOM: exact 100% weights (16×2% + 68×1% = 100%), SPECIALTY_DISTRIBUTION_WHOLESALE integrated & PROVISIONS_ASC410 rebalanced to 1%", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Ferguson_HVAC",
        rows: [
          ["Ferguson Enterprises (FERG) — Plumbing & HVAC Distribution ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Net Sales", 30000],
          ["Selling Days", 250],
          ["Average Daily Sales ($M)", 120],
          ["Cost of Goods Sold (COGS)", 20700],
          ["Gross Profit", 9300],
          ["Gross Margin (%)", 0.31],
          ["Operating Expenses (SG&A)", 6300],
          ["Operating Income (EBIT)", 3000],
          ["Depreciation & Amortization", 300],
          ["Adjusted EBITDA", 3300],
          ["Adjusted EBITDA Margin (%)", 0.11],
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(bytes, "ferg.xlsx") });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(84);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const distPillar = dr.pillars.find((p) => p.id === "SPECIALTY_DISTRIBUTION_WHOLESALE");
    expect(distPillar?.status).toBe("PASS");
    expect(distPillar?.weight).toBe(1);
    const provPillar = dr.pillars.find((p) => p.id === "PROVISIONS_ASC410");
    expect(provPillar?.weight).toBe(1);

    const emptyDr = runExecutiveDiligenceSuite({});
    expect(emptyDr.pillars.length).toBeGreaterThanOrEqual(84);
    expect(emptyDr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
  });

  test("1,190 CANONICAL FUNCTIONS: +10 new v10.6.0 LEGACY.* Dynamic-Array & Text handlers (FILTER, UNIQUE, SORT, SORTBY, TEXTBEFORE, TEXTAFTER, TEXTSPLIT, VALUETOTEXT, ARRAYTOTEXT, SEQUENCE) + 1,190/1,190 STRICTLY UNIQUE Oracle rows!", () => {
    const data: Record<string, number | string> = {
      "A1": "Eng", "B1": 1200, "C1": 2,
      "A2": "Sales", "B2": 850, "C2": 3,
      "A3": "Eng", "B3": 950, "C3": 1,
      "A4": "Ops", "B4": 400, "C4": 4,
    };
    const ctx = {
      currentSheet: "Model",
      getCellValue: (_s: string, col: number, row: number) => {
        const key = `${String.fromCharCode(64 + col)}${row}`;
        return { status: "OK" as const, value: data[key] ?? null };
      },
    };

    const fRes = evaluateFormula("=LEGACY.FILTER(B1:B4,B1:B4>850)", ctx);
    expect(fRes.status).toBe("OK");
    expect(fRes.matrix).toEqual([[1200], [950]]);

    const uRes = evaluateFormula("=LEGACY.UNIQUE(A1:A4)", ctx);
    expect(uRes.status).toBe("OK");
    expect(uRes.matrix).toEqual([["Eng"], ["Sales"], ["Ops"]]);

    const sRes = evaluateFormula("=LEGACY.SORT(B1:B4)", ctx);
    expect(sRes.status).toBe("OK");
    expect(sRes.matrix).toEqual([[400], [850], [950], [1200]]);

    const sbRes = evaluateFormula("=LEGACY.SORTBY(B1:B4,C1:C4,1)", ctx);
    expect(sbRes.status).toBe("OK");
    expect(sbRes.matrix).toEqual([[950], [1200], [850], [400]]);

    expect(evaluateFormula('=LEGACY.TEXTBEFORE("FAST-MRO-2025","-")', ctx).value).toBe("FAST");
    expect(evaluateFormula('=LEGACY.TEXTAFTER("FAST-MRO-2025","-")', ctx).value).toBe("MRO-2025");

    const tsRes = evaluateFormula('=LEGACY.TEXTSPLIT("A,B,C",",")', ctx);
    expect(tsRes.status).toBe("OK");
    expect(tsRes.matrix).toEqual([["A", "B", "C"]]);

    expect(evaluateFormula('=LEGACY.VALUETOTEXT("Fastenal",1)', ctx).value).toBe('"Fastenal"');
    expect(evaluateFormula("=LEGACY.ARRAYTOTEXT(A1:A4,0)", ctx).value).toBe("Eng, Sales, Eng, Ops");

    const seqRes = evaluateFormula("=LEGACY.SEQUENCE(1,4,2,2)", ctx);
    expect(seqRes.status).toBe("OK");
    expect(seqRes.matrix).toEqual([[2, 4, 6, 8]]);

    // Verify 1,190 / 1,190 STRICTLY UNIQUE LIVE CALC ORACLE ROWS!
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
    expect(seenLabels.size).toBeGreaterThanOrEqual(1190);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot dist` end-to-end + Web Studio v10.6.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v106-"));
    try {
      const inPath = join(dir, "gww.xlsx");
      const outXlsx = join(dir, "gww_audit.xlsx");
      const outMemo = join(dir, "gww_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "Grainger_MRO",
            rows: [
              ["W.W. Grainger (GWW) — Industrial MRO Distribution ($ in millions)"],
              ["Metric", "FY 2025"],
              ["Net Sales", 17200],
              ["Selling Days", 250],
              ["Average Daily Sales ($M)", 68.8],
              ["Cost of Goods Sold (COGS)", 10492],
              ["Gross Profit", 6708],
              ["Gross Margin (%)", 0.39],
              ["Operating Expenses (SG&A)", 4042],
              ["Operating Income (EBIT)", 2666],
              ["Depreciation & Amortization", 258],
              ["Adjusted EBITDA", 2924],
              ["Adjusted EBITDA Margin (%)", 0.17],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "dist",
          inPath,
          "--client",
          "W.W. Grainger",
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
      expect(readFileSync(outMemo, "utf-8")).toContain("Specialty & Wholesale Distribution");
      const parsedXlsx = await parseXlsxBytes(readFileSync(outXlsx), "gww_audit.xlsx");
      expect(parsedXlsx.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Dist_Audit", "_Crossfoot_Dist_Sched"]);

      const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
      expect(CROSSFOOT_VERSION).toMatch(/^(?:10|11|\d{2,})\.\d+\./);
      expect(html).toMatch(/Crossfoot v(?:10|11|\d{2,})\.\d+\./);
      expect(html).toContain('id="open-dist-btn"');
      expect(html).toContain('id="dist-panel"');
      expect(html).toMatch(/\((?:84|[89]\d) Pillars\)/);
      expect(html).not.toMatch(/\sstyle=/i);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
