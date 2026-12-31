import { describe, expect, test } from "bun:test";
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { unzipSync, strFromU8 } from "fflate";
import {
  runExecutiveDiligenceSuite,
  runRailcarIntermodalTerminalsAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportRailcarIntermodalTerminalsAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";

describe("Red-Team Round 110 Regression Suite — RT110-01..RT110-18 (MEGA MILESTONE Crossfoot v12.0.0)", () => {
  test("RT110-01 & RT110-15: Exported _Crossfoot_Rail_Sched uses strictly valid OOXML styleIdx (0..9, 4=pct, 5=dec, 8=int) even on EUR/GBP/JPY, zero out-of-bounds styleIdx 13/14, and neutralizes whitespace+formula injection", async () => {
    const rawBytes = buildCleanXlsxBytes([
      {
        name: "VTG_EUR_2025",
        rows: [
          ["VTG Rail — European Railcar Leasing (€ in millions)"],
          ["Metric", "FY 2025"],
          ["Railcar Lease Revenue", 850],
          ["Maintenance & Repair Revenue", 150],
          ["Total Revenue", 1000],
          ["Lease Revenue Mix %", "85.0%"],
        ],
      },
    ]);
    const rep = runRailcarIntermodalTerminalsAudit({ xlsxModel: await parseXlsxBytes(rawBytes, "vtg.xlsx") });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.currency).toBe("EUR");

    const outBytes = exportRailcarIntermodalTerminalsAuditXlsx(rep, { clientName: "  =CMD|'/C calc'!A0\nLine2" });
    const zip = unzipSync(outBytes);
    const stylesXml = strFromU8(zip["xl/styles.xml"]!);
    const countMatch = stylesXml.match(/cellXfs\s+count="(\d+)"/);
    const maxStyleCount = Number(countMatch?.[1] ?? 0);
    expect(maxStyleCount).toBeGreaterThanOrEqual(9);

    const sheet2Xml = strFromU8(zip["xl/worksheets/sheet2.xml"]!);
    const usedStyles = [...sheet2Xml.matchAll(/\bs="(\d+)"/g)].map((m) => Number(m[1]));
    expect(usedStyles.length).toBeGreaterThan(0);
    for (const sIdx of usedStyles) {
      expect(sIdx).toBeGreaterThanOrEqual(0);
      expect(sIdx).toBeLessThan(maxStyleCount);
    }
    // Percentage cell (K2 = Core Mix %) MUST use styleIdx 4 (0.00%), NOT 7 (USD)!
    expect(sheet2Xml).toMatch(/<c r="K2" s="4"><v>0\.85<\/v><\/c>/);
    expect(sheet2Xml).not.toMatch(/\bs="(?:13|14)"/);

    // Formula injection with leading spaces + newline must be neutralized with leading single quote (XML-escaped as &apos;)
    const sheet1Xml = strFromU8(zip["xl/worksheets/sheet1.xml"]!);
    expect(sheet1Xml).toContain("&apos;  =CMD");
  });

  test("RT110-02, RT110-03, RT110-08, RT110-09, RT110-10, RT110-11, RT110-12: Backlog (units) rejected, pre-header count-only banner scale isolated, Net Fleet Additions rejected, EBITDA Adjustments no double-count, 10-K labels, FY25A & duplicate period dedup, Maint Cost Ratio total-rev fallback", async () => {
    // 1. Trinity with Ending Backlog (units) + Backlog Value ($M), Net vs Gross Additions, EBITDA Adjustments + component adj, Maintenance & Repair + Marine Operating Rev, Railcar Operating Expenses, Fleet Sales Proceeds, FY25A & duplicate 1H25/2025H1
    const rawBytes = buildCleanXlsxBytes([
      {
        name: "Trinity_10K",
        rows: [
          ["Trinity Industries — Railcar Leasing & Manufacturing ($ in millions)"],
          ["Metric", "1H25", "2025H1", "FY25A"],
          ["Railcar Lease Revenue", 400, 400, 800],
          ["Maintenance & Repair Revenue", 150, 150, 300],
          ["Marine Operating Revenue", 50, 50, 100],
          ["Total Revenue", 600, 600, 1200],
          ["Beginning Railcar Fleet", 140000, 140000, 140000],
          ["Net Fleet Additions", 1000, 1000, 2500], // Must NOT hijack FLEET_ADDED!
          ["Gross Fleet Additions", 2000, 2000, 4000],
          ["Fleet Disposals", 1000, 1000, 1500],
          ["Ending Railcar Fleet", 141000, 141000, 142500],
          ["Beginning Backlog", 1500, 1500, 1500],
          ["New Orders", 250, 250, 500],
          ["Manufacturing Deliveries Revenue", 200, 200, 400],
          ["Ending Backlog (units)", 12500, 12500, 12500], // Must NOT hijack dollar END_BACKLOG!
          ["Backlog Value ($M)", 1550, 1550, 1600],
          ["Railcar Operating Expenses", 240, 240, 480],
          ["Fleet Maintenance Expense", 80, 80, 160],
          ["Fleet Maintenance Cost Ratio %", "13.33%", "13.33%", "13.33%"], // Total Revenue basis (160/1200 = 13.33%)!
          ["Gross Profit", 360, 360, 720],
          ["Operating Income", 200, 200, 400],
          ["Depreciation & Amortization", 175, 175, 350],
          ["Gain on Asset Dispositions Adj", 25, 25, 50],
          ["EBITDA Adjustments", 25, 25, 50], // Priority 5 non-additive -> must NOT double-count to 100!
          ["Adj. EBITDA", 400, 400, 800],
          ["Total Gross CapEx", 300, 300, 600],
          ["Fleet Sales Proceeds", 75, 75, 150],
          ["Net CapEx", 225, 225, 450],
        ],
      },
    ]);
    const rep = runRailcarIntermodalTerminalsAudit({ xlsxModel: await parseXlsxBytes(rawBytes, "trinity_10k.xlsx") });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    // Deduplicated 1H25 / 2025H1 -> exact 2 periods (H1 2025 & FY 2025), and FY25A parsed cleanly!
    expect(rep.schedule.map((s) => s.period)).toEqual(["H1 2025", "FY 2025"]);
    const fy = rep.schedule.find((s) => s.period === "FY 2025")!;
    expect(fy.endBacklog).toBe(1600e6);
    expect(fy.fleetAdded).toBe(4000);
    expect(fy.ebitdaAdj).toBe(50e6);
    expect(fy.dispositionProceeds).toBe(150e6);

    // 2. RT110-03: Count-only title "(thousands)" above periodRow must NOT leak into moneyScale when "Terminal Revenue" appears below periodRow!
    const cntBannerBytes = buildCleanXlsxBytes([
      {
        name: "DPWorld_TEU",
        rows: [
          ["DP World — Terminal TEU Throughput (thousands)"],
          ["Metric", "FY 2025"],
          ["TEU Throughput", 10000], // 10,000 thousand = 10,000,000 TEUs!
          ["Revenue per TEU ($)", 200],
          ["Terminal Revenue ($M)", 2000], // 10,000,000 * $200 = $2,000M = $2B!
        ],
      },
    ]);
    const dpRep = runRailcarIntermodalTerminalsAudit({ xlsxModel: await parseXlsxBytes(cntBannerBytes, "dp_cnt.xlsx") });
    expect(dpRep.overallStatus).toBe("PASS");
    expect(dpRep.schedule[0]?.teuThroughput).toBe(10_000_000);
    expect(dpRep.schedule[0]?.coreLeaseTerminalRev).toBe(2_000_000_000);
  });

  test("RT110-04 & RT110-05: FCF typo never silently flips Gross->Net CapEx; Pillar 91 deduplicates ALL 5 single-typo roots (New Orders, Mfg Rev, Core Rev -> Maint Ratio, Total Debt w/o Net Debt, Total Debt w/o Cash) to score=75", async () => {
    const baseRows: (string | number)[][] = [
      ["GATX Corporation — Railcar Leasing & OEM ($ in millions)"],
      ["Metric", "FY 2025"],
      ["Railcar Lease Revenue", 800],
      ["Manufacturing Revenue", 300],
      ["Other Rail Revenue", 100],
      ["Total Revenue", 1200],
      ["Beginning Railcar Backlog", 1000],
      ["New Railcar Orders", 450],
      ["Ending Railcar Backlog", 1150],
      ["Book-to-Bill Ratio", 1.5],
      ["Fleet Maintenance Expense", 160],
      ["Fleet Maintenance Cost Ratio %", "20.0%"], // 160 / 800 = 20%
      ["Adj. EBITDA", 600],
      ["Total Gross CapEx", 400],
      ["Proceeds from Asset Dispositions", 150],
      ["Net CapEx", 250],
      ["Operating Cash Flow", 700],
      ["Free Cash Flow", 300], // 700 - 400 Gross CapEx = 300
      ["FCF Conversion %", "50.0%"], // 300 / 600 = 50%
      ["Fleet Net Book Value (NBV)", 4500],
      ["Total Debt", 3000],
      ["Fleet LTV %", "66.67%"],
      ["Total Equity", 1500],
      ["Total Debt / Equity", 2.0],
      ["Unrestricted Cash", 300],
      ["Net Debt / Adj. EBITDA", 4.5], // (3000 - 300) / 600 = 4.5x (note: NO explicit Net Debt row!)
    ];

    const runWithMutation = async (mutator: (rows: (string | number)[][]) => void) => {
      const cloned = baseRows.map((r) => [...r]);
      mutator(cloned);
      const wb = await parseXlsxBytes(buildCleanXlsxBytes([{ name: "GATX", rows: cloned }]), "gatx_mut.xlsx");
      const dr = runExecutiveDiligenceSuite({ xlsxModel: wb });
      return dr.pillars.find((p) => p.id === "RAILCAR_INTERMODAL_TERMINALS")!;
    };

    // Baseline clean = 100
    expect((await runWithMutation(() => {})).score).toBe(100);
    // 1. RT110-04: FCF typo 300 -> 420 must stay anchored to Gross CapEx (300) AND dedupe FCF Conversion % -> score = 75!
    const pFcf = await runWithMutation((rows) => { rows.find((r) => r[0] === "Free Cash Flow")![1] = 420; });
    expect(pFcf.failCount).toBe(2);
    expect(pFcf.score).toBe(75);
    // 2. New Orders typo 450 -> 600 -> score = 75!
    const pOrd = await runWithMutation((rows) => { rows.find((r) => r[0] === "New Railcar Orders")![1] = 600; });
    expect(pOrd.failCount).toBe(2);
    expect(pOrd.score).toBe(75);
    // 3. Manufacturing Revenue typo 300 -> 450 -> breaks Rev Mix + Backlog + B2B -> score = 75!
    const pMfg = await runWithMutation((rows) => { rows.find((r) => r[0] === "Manufacturing Revenue")![1] = 450; });
    expect(pMfg.failCount).toBe(3);
    expect(pMfg.score).toBe(75);
    // 4. Core Lease Rev typo 800 -> 950 -> breaks Rev Mix + Maint Ratio -> score = 75!
    const pCore = await runWithMutation((rows) => { rows.find((r) => r[0] === "Railcar Lease Revenue")![1] = 950; });
    expect(pCore.failCount).toBe(2);
    expect(pCore.score).toBe(75);
    // 5. Total Debt typo 3000 -> 3600 (NO Net Debt row!) -> breaks LTV + Debt/Equity + Net Leverage -> score = 75!
    const pDebtNoNd = await runWithMutation((rows) => { rows.find((r) => r[0] === "Total Debt")![1] = 3600; });
    expect(pDebtNoNd.failCount).toBe(3);
    expect(pDebtNoNd.score).toBe(75);
    // 6. Total Debt typo 3000 -> 3600 (NO Cash row!) -> breaks LTV + Debt/Equity -> score = 75!
    const pDebtNoCash = await runWithMutation((rows) => {
      rows.find((r) => r[0] === "Total Debt")![1] = 3600;
      const idx = rows.findIndex((r) => r[0] === "Unrestricted Cash");
      if (idx >= 0) rows.splice(idx, 1);
    });
    expect(pDebtNoCash.failCount).toBe(2);
    expect(pDebtNoCash.score).toBe(75);
  });

  test("RT110-06 & RT110-07: Rejects Ryder / Penske / COSCO Shipping Holdings / Hertz; detects HK$/A$/NZ$/MX$/R$ currencies accurately", async () => {
    for (const title of [
      "Ryder System — Fleet Management Solutions ($ in millions)",
      "Penske Truck Leasing — Fleet Operations ($ in millions)",
      "COSCO Shipping Holdings — Ocean Liner ($ in millions)",
      "Hertz Global Holdings — Rental Fleet ($ in millions)",
    ]) {
      const b = buildCleanXlsxBytes([
        {
          name: "NonRail",
          rows: [
            [title],
            ["Metric", "FY 2025"],
            ["Lease Revenue", 5000],
            ["Beginning Fleet", 200000],
            ["Ending Fleet", 210000],
            ["Fleet Utilization %", "88.0%"],
          ],
        },
      ]);
      const rep = runRailcarIntermodalTerminalsAudit({ xlsxModel: await parseXlsxBytes(b, "non_rail.xlsx") });
      expect(rep.overallStatus).toBe("INCOMPLETE");
    }

    // HKEX-listed COSCO Shipping Ports (HK$) & NZX-listed Port of Tauranga (NZ$) recognized with exact currency & subsector!
    const hkBytes = buildCleanXlsxBytes([
      {
        name: "COSCO_Ports_HKD",
        rows: [
          ["COSCO Shipping Ports — Marine Port Terminals (HK$ in millions)"],
          ["Metric", "FY 2025"],
          ["TEU Throughput (millions)", 10.0],
          ["Revenue per TEU (HK$)", 150.0],
          ["Terminal Revenue", 1500],
        ],
      },
    ]);
    const hkRep = runRailcarIntermodalTerminalsAudit({ xlsxModel: await parseXlsxBytes(hkBytes, "cosco_ports.xlsx") });
    expect(hkRep.overallStatus).toBe("PASS");
    expect(hkRep.metrics.currency).toBe("HKD");
    expect(hkRep.metrics.subsector).toBe("MARINE_PORT_TERMINALS");

    const nzBytes = buildCleanXlsxBytes([
      {
        name: "Tauranga_NZD",
        rows: [
          ["Port of Tauranga — Container Terminals (NZ$ in millions)"],
          ["Metric", "FY 2025"],
          ["TEU Throughput (millions)", 1.2],
          ["Revenue per TEU (NZ$)", 300.0],
          ["Terminal Revenue", 360],
        ],
      },
    ]);
    const nzRep = runRailcarIntermodalTerminalsAudit({ xlsxModel: await parseXlsxBytes(nzBytes, "tauranga.xlsx") });
    expect(nzRep.overallStatus).toBe("PASS");
    expect(nzRep.metrics.currency).toBe("NZD");
    expect(nzRep.metrics.subsector).toBe("MARINE_PORT_TERMINALS");
  });

  test("RT110-13, RT110-14, RT110-16, RT110-17: DBCS_ADD/ASC_ADD/JIS_ADD Yen/Pound/Cent/Won round-trip, MUNIT_ADD cap & truncation, single-period negative LPI, Web Studio jumpToWorkbookCell", () => {
    const ctx: EvalContext = { currentSheet: "S1", getCellValue: () => ({ status: "OK", value: null }) };
    expect(evaluateFormula('=DBCS_ADD("¥100 £50 ¢25")', ctx).value).toBe("￥１００　￡５０　￠２５");
    expect(evaluateFormula('=ASC_ADD("￥１００　￡５０　￠２５")', ctx).value).toBe("¥100 £50 ¢25");
    expect(evaluateFormula('=JIS_ADD("₩500")', ctx).value).toBe("￦５００");
    expect(evaluateFormula('=ASC_ADD("￦５００")', ctx).value).toBe("₩500");

    // MUNIT_ADD 64x64 evaluator cap & truncation parity
    expect(evaluateFormula("=MUNIT_ADD(65)", ctx).status).toBe("UNSUPPORTED");
    expect(evaluateFormula("=SUM(MUNIT_ADD(2.9))", ctx).value).toBe(2);
    expect(evaluateFormula("=INDEX(MUNIT_ADD(7),1,1)", ctx).value).toBe(1);

    // Web Studio #rail-panel uses jumpToWorkbookCell (never blindly mutates activeSheetName on PDFs!)
    const mainSrc = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf-8");
    const railSection = mainSrc.slice(mainSrc.indexOf("function recomputeAndRenderRailPanel()"));
    expect(railSection).toContain("jumpToWorkbookCell(r.sheet, r.address)");
    expect(railSection).toContain("else if (state.xlsxModel)");
  });
});
