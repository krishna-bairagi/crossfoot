import { describe, expect, test } from "bun:test";
import {
  buildLuxuryApparelAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runLuxuryApparelAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportLuxuryApparelAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

async function mkWb(sheetName: string, rows: Array<Array<string | number | null>>, fileName = "rt85.xlsx") {
  const bytes = buildCleanXlsxBytes([{ name: sheetName, rows }]);
  return parseXlsxBytes(bytes, fileName);
}

describe("Round 85 Red-Team Regression Suite (RT85-01 .. RT85-24)", () => {
  test("RT85-01: Rejects QSR, Big-Box, Department Store, Auto Dealership & Marketplace sheets; rescues LVMH with supermarket concessions mention", async () => {
    const qsr = runLuxuryApparelAudit({
      xlsxModel: await mkWb("McDonald's QSR KPIs", [
        ["McDonald's Corporation — Global QSR & Franchise Metrics ($M)", "FY2024"],
        ["Beginning Stores", 41800],
        ["Store Openings", 1600],
        ["Store Closures", 400],
        ["Ending Stores", 43000],
        ["Systemwide Sales ($M)", 130000],
        ["Average Unit Volume ($M)", 3.8],
        ["Total Revenue ($M)", 25900],
      ]),
    });
    expect(qsr.checks.length).toBe(0);

    const bigBox = runLuxuryApparelAudit({
      xlsxModel: await mkWb("Costco Warehouse Club", [
        ["Costco Wholesale — Warehouse Club & Membership Model ($M)", "FY2024"],
        ["Beginning Stores", 861],
        ["Ending Stores", 890],
        ["Membership Fee Income ($M)", 4828],
        ["Wholesale Revenue ($M)", 249625],
        ["Total Revenue ($M)", 254453],
      ]),
    });
    expect(bigBox.checks.length).toBe(0);

    const deptStore = runLuxuryApparelAudit({
      xlsxModel: await mkWb("Macy's Department Store", [
        ["Macy's Inc. — Department Store Retail ($M)", "FY2024"],
        ["Beginning Stores", 718],
        ["Ending Stores", 680],
        ["Total Retail Square Footage (M sq ft)", 95],
        ["Sales per Sq Ft", 240],
        ["Total Revenue ($M)", 22800],
      ]),
    });
    expect(deptStore.checks.length).toBe(0);

    const autoDealer = runLuxuryApparelAudit({
      xlsxModel: await mkWb("AutoNation Retail", [
        ["AutoNation Inc. — Auto Dealership Group ($M)", "FY2024"],
        ["Ending Stores", 340],
        ["New Vehicles Retailed", 250000],
        ["Total Revenue ($M)", 26900],
      ]),
    });
    expect(autoDealer.checks.length).toBe(0);

    const marketplace = runLuxuryApparelAudit({
      xlsxModel: await mkWb("Marketplace Model", [
        ["Global Online Marketplace — GMV & Take Rate ($M)", "FY2024"],
        ["Gross Merchandise Value (GMV) ($M)", 74000],
        ["Take Rate (%)", 13.5],
        ["Total Revenue ($M)", 9990],
      ]),
    });
    expect(marketplace.checks.length).toBe(0);

    // LVMH explicit banner should NOT be rejected by incidental "supermarket concessions" note in banner
    const lvmhRescue = runLuxuryApparelAudit({
      xlsxModel: await mkWb("LVMH Brand Group", [
        ["LVMH Moet Hennessy Louis Vuitton (excludes supermarket concessions) (EUR in millions)", "FY2024"],
        ["DTC Revenue (€M)", 65000],
        ["Wholesale Revenue (€M)", 19683],
        ["Total Revenue (€M)", 84683],
        ["DTC Penetration (%)", 76.76],
      ]),
    });
    expect(lvmhRescue.overallStatus).toBe("PASS");
    expect(lvmhRescue.passCount).toBeGreaterThanOrEqual(2);
  });

  test("RT85-02, RT85-03, RT85-04, RT85-18, RT85-19, RT85-20: LEGACY.XLOOKUP, LEGACY.CELL & DBCS strict Calc parity", () => {
    const grid: Record<string, number | string | boolean | null | { err: string }> = {
      "Model!A1": "Alpha*",
      "Model!A2": "10",
      "Model!A3": "Beta",
      "Model!A4": { err: "#DIV/0!" },
      "Model!A5": "Gamma",
      "Model!B1": 100,
      "Model!B2": 200,
      "Model!B3": 300,
      "Model!B4": 400,
      "Model!B5": 500,
      "Model!C1": 1000,
      "Model!C2": 2000,
      "Model!C3": 3000,
      "Model!C4": 4000,
      "Model!C5": 5000,
    };
    const ctx = {
      currentSheet: "Model",
      getCellValue: (sh: string, col: number, row: number) => {
        const colL = String.fromCharCode(64 + col);
        const v = grid[`${sh}!${colL}${row}`];
        if (v && typeof v === "object" && "err" in v) return { status: "ERROR" as const, errorCode: v.err };
        return { status: "OK" as const, value: (v as number | string | boolean | null) ?? null };
      },
      getCellFormula: () => undefined,
      getSheetIndex: (sh: string) => (sh === "Model" ? 1 : undefined),
      getSheetCount: () => 1,
    };

    // RT85-02: exact match_mode=0 must NOT treat "*" as wildcard or coerce "10" == 10
    expect(evaluateFormula('=LEGACY.XLOOKUP("Alpha*", A1:A5, B1:B5)', ctx)).toEqual({ status: "OK", value: 100 });
    expect(evaluateFormula('=LEGACY.XLOOKUP("AlphaXYZ", A1:A5, B1:B5, "MISS")', ctx)).toEqual({ status: "OK", value: "MISS" });
    expect(evaluateFormula('=LEGACY.XLOOKUP(10, A1:A5, B1:B5, "NO_COERCE")', ctx)).toEqual({ status: "OK", value: "NO_COERCE" });
    // RT85-03: non-matching #DIV/0! at A4 skipped when searching for "Gamma" at A5
    expect(evaluateFormula('=LEGACY.XLOOKUP("Gamma", A1:A5, B1:B5)', ctx)).toEqual({ status: "OK", value: 500 });
    // RT85-04: 2D multi-column return array B1:C5 summed via SUM
    expect(evaluateFormula('=SUM(LEGACY.XLOOKUP("Beta", A1:A5, B1:C5))', ctx)).toEqual({ status: "OK", value: 3300 });
    // RT85-18: invalid match_mode=5 & search_mode=9 -> #VALUE!
    expect(evaluateFormula('=LEGACY.XLOOKUP("Beta", A1:A5, B1:B5, 0, 5)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEGACY.XLOOKUP("Beta", A1:A5, B1:B5, 0, 0, 9)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // RT85-19: LEGACY.CELL error cell type -> "v" and #REF! propagation from INDIRECT
    expect(evaluateFormula('=LEGACY.CELL("type", A4)', ctx)).toEqual({ status: "OK", value: "v" });
    expect(evaluateFormula('=LEGACY.CELL("row", INDIRECT("BAD!REF!"))', ctx)).toEqual({ status: "ERROR", errorCode: "#REF!" });

    // RT85-20: LEGACY DBCS boolean rejection
    expect(evaluateFormula('=LEGACY.LEFTB("ABCDEF", TRUE)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEGACY.RIGHTB("ABCDEF", FALSE)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEGACY.MIDB("ABCDEF", TRUE, 2)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEGACY.FINDB("C", "ABCDEF", TRUE)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEGACY.SEARCHB("c", "ABCDEF", FALSE)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEGACY.REPLACEB("ABCDEF", TRUE, 2, "X")', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
  });

  test("RT85-05: Deal-Room Pillar 66 deduplicates cascading Total Revenue, Gross Profit & Store Rollforward failures", async () => {
    const wb = await mkWb("Lululemon Brand Audit", [
      ["Lululemon Athletica — Brand & Boutique Schedule ($ in millions)", "FY2024"],
      ["Beginning Directly Operated Stores", 700],
      ["New Store Openings", 50],
      ["Store Closures", 10],
      ["Ending Directly Operated Stores", 800], // Tampered (should be 740) -> cascades to Sales/Store
      ["Retail Store Revenue ($M)", 5000],
      ["E-Commerce Revenue ($M)", 3000],
      ["DTC Revenue ($M)", 8000],
      ["Wholesale Revenue ($M)", 2000],
      ["Total Brand Revenue ($M)", 12000], // Tampered (should be 10000) -> cascades to Geo, GP, GM%, Mkt%, SGA%, EBIT%
      ["Americas Revenue ($M)", 6000],
      ["EMEA Revenue ($M)", 2000],
      ["APAC Revenue ($M)", 2000],
      ["Cost of Goods Sold ($M)", 4000],
      ["Gross Profit ($M)", 6000],
      ["Gross Margin (%)", 60.0],
      ["Marketing Expense ($M)", 1000],
      ["Marketing Intensity (%)", 10.0],
      ["SG&A Expense ($M)", 3000],
      ["SG&A % of Revenue", 30.0],
      ["Operating Income ($M)", 2000],
      ["Operating Margin (%)", 20.0],
      ["Sales per Store ($ actuals)", 6756757],
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: wb });
    const p66 = dr.pillars.find((p) => p.id === "LUXURY_APPAREL_BRANDS");
    expect(p66).toBeDefined();
    expect(p66!.status).toBe("FAIL");
    const luxFlags = dr.redFlags.filter((f) => f.pillar === "LUXURY_APPAREL_BRANDS");
    const criticalLux = luxFlags.filter((f) => f.priority === "CRITICAL");
    const highLux = luxFlags.filter((f) => f.priority === "HIGH");
    // Exactly 2 independent CRITICAL root causes (Channel Mix + Store Rollforward); all 7 downstream breaks demoted to HIGH!
    expect(criticalLux.length).toBe(2);
    expect(highLux.length).toBeGreaterThanOrEqual(7);

    // Single-root-cause Store Rollforward break -> score stays healthy (100 - 25 - 8 = 67), not 50!
    const storeOnlyWb = await mkWb("Lululemon Store Only", [
      ["Lululemon Athletica — Boutique Schedule ($ in millions)", "FY2024"],
      ["Beginning Directly Operated Stores", 700],
      ["New Store Openings", 50],
      ["Store Closures", 10],
      ["Ending Directly Operated Stores", 800], // Tampered (should be 740)
      ["Retail Store Revenue ($M)", 5000],
      ["DTC Revenue ($M)", 8000],
      ["Total Brand Revenue ($M)", 10000],
      ["Sales per Store ($ actuals)", 6756757], // 5000M / 740 -> derived from Store Rollforward break!
    ]);
    const drStore = runExecutiveDiligenceSuite({ xlsxModel: storeOnlyWb });
    const p66Store = drStore.pillars.find((p) => p.id === "LUXURY_APPAREL_BRANDS");
    expect(p66Store!.score).toBe(67);
  });

  test("RT85-06, RT85-07, RT85-08, RT85-09: SALES_PER_STORE scale isolation, European m²/sqm & EU dot-thousands, and scaled store/sqft rows", async () => {
    const wb = await mkWb("Hermes Paris", [
      ["Hermès International — European Luxury House (EUR in millions)", "2024/25"],
      ["Beginning Boutiques", "300"],
      ["New Boutique Openings", "15"],
      ["Boutique Closures", "5"],
      ["Ending Boutiques", "310"],
      ["Total Selling Space (in thousands m²)", "120"],
      ["Retail Store Sales (€M)", "12.000"],
      ["E-Commerce Sales (€M)", "2.000"],
      ["DTC Revenue (€M)", "14.000"],
      ["Wholesale Revenue (€M)", "1.000"],
      ["Total Revenue (€M)", "15.000"],
      ["Retail Store Sales per Sq M (€)", "100.000"],
      ["Average Sales per Boutique (€)", "38.709.677"],
    ]);
    const rep = runLuxuryApparelAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.latestPeriod).toBe("2024/25");
    expect(rep.metrics.latestAreaUnit).toBe("SQM");
    expect(rep.metrics.latestSalesPerSqFt).toBeCloseTo(100000, -1);
    const memo = buildLuxuryApparelAuditMemoMarkdown(rep);
    expect(memo).toContain("/sqm");
    expect(memo).toContain("m²");
  });

  test("RT85-10, RT85-11, RT85-14, RT85-15, RT85-17, RT85-22: Real LVMH/Nike/Inditex/Burberry labels, distinct Greater China/APAC, D&A/Restructuring EBIT, Store Transfers & IFRS dates", async () => {
    const wb = await mkWb("Nike LVMH Hybrid", [
      ["NIKE / Global Brand House Institutional Schedule ($ in millions)", "As at March 31, 2024", "12M 2025"],
      ["Beginning Directly Operated Stores", 1000, 1045],
      ["New Store Openings", 60, 50],
      ["Store Opening Costs ($M)", 45, 40],
      ["Store Closures", 20, 15],
      ["Store Acquisitions / Transfers", 5, -5],
      ["Ending Directly Operated Stores", 1045, 1075],
      ["NIKE Direct ($M)", 22000, 24000],
      ["Wholesale ($M)", 26000, 26000],
      ["Global Brand Divisions ($M)", 2000, 2000],
      ["Total Revenue ($M)", 50000, 52000],
      ["United States ($M)", 20000, 21000],
      ["EMEIA ($M)", 13000, 13500],
      ["Greater China ($M)", 8000, 8200],
      ["Asia Pacific & Latin America ($M)", 7000, 7200],
      ["Japan ($M)", 2000, 2100],
      ["Cost of Sales ($M)", 27500, 28600],
      ["Gross Margin ($M)", 22500, 23400],
      ["Retail Gross Margin (%)", 55.0, 56.0],
      ["Gross Margin (%)", 45.0, 45.0],
      ["Demand Creation Expense ($M)", 4500, 4600],
      ["Selling and Administrative Expense ($M)", 10500, 10800],
      ["Store Depreciation ($M)", 800, 850],
      ["Restructuring Charges ($M)", 200, 150],
      ["Profit from Recurring Operations ($M)", 6500, 7000],
      ["Adjusted Operating Income ($M)", 6900, 7400],
      ["Operating Margin (%)", 13.0, 13.46],
    ]);
    const rep = runLuxuryApparelAudit({ xlsxModel: wb });
    expect(rep.failCount).toBe(0);
    expect(rep.schedule.length).toBe(2);
    expect(rep.checks.some((c) => c.accountKey === "LUX_GEO_MIX_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "LUX_EBIT_BRIDGE_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "LUX_STORE_ROLLFORWARD" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "LUX_STORE_CARRYFORWARD" && c.status === "PASS")).toBe(true);
    // RT85-16: Nike wholesale-heavy athletic (GM 45% >= 40% athletic threshold) must NOT trigger luxury 50% GM watch!
    expect(rep.checks.some((c) => c.accountKey === "LUX_WATCH_LOW_GROSS_MARGIN")).toBe(false);
  });

  test("RT85-12, RT85-13 & RT85-16: E-com stripping + Avg SqFt + Blended Warning; Avg Inventory + 360-day DIO; Watch & Jewelry 365d DIO threshold", async () => {
    const wb = await mkWb("Richemont Watches & Jewelry", [
      ["Compagnie Financière Richemont — High Jewelry & Watches (EUR in millions)", "FY2023", "FY2024"],
      ["DTC Revenue (€M)", 12000, 13000],
      ["E-Commerce Revenue (€M)", 2000, 2500],
      ["Total Retail Square Footage (M sq ft)", 4.0, 4.4],
      ["Sales per Sq Ft (€)", 2500, 2500],
      ["Total Revenue (€M)", 15000, 16000],
      ["Cost of Sales (€M)", 5000, 5400],
      ["Ending Inventory (€M)", 3600, 4500],
      ["Inventory Turnover (x)", 1.39, 1.33],
      ["Days Inventory Outstanding (Days)", 259.2, 270.0],
    ]);
    const rep = runLuxuryApparelAudit({ xlsxModel: wb });
    expect(rep.failCount).toBe(0);
    expect(rep.checks.filter((c) => c.accountKey === "LUX_SALES_PER_SQFT_PROOF").every((c) => c.status === "PASS")).toBe(true);
    expect(rep.checks.filter((c) => c.accountKey === "LUX_DIO_PROOF").every((c) => c.status === "PASS")).toBe(true);
    // RT85-16: Watch & Jewelry house at 270 days DIO (<= 365d threshold) must NOT fire generic 150d DIO watch!
    expect(rep.checks.some((c) => c.accountKey === "LUX_WATCH_HIGH_DIO")).toBe(false);

    // RT85-12: Blended DTC numerator (no E-Com row) mismatch should emit WARNING, not hard FAIL
    const blendedWb = await mkWb("Blended DTC Brand", [
      ["Luxury Brand House ($M)", "FY2024"],
      ["DTC Revenue ($M)", 5000],
      ["Total Retail Square Footage (M sq ft)", 2.0],
      ["Sales per Sq Ft ($)", 1800],
      ["Total Revenue ($M)", 6000],
    ]);
    const blendedRep = runLuxuryApparelAudit({ xlsxModel: blendedWb });
    const sqCheck = blendedRep.checks.find((c) => c.accountKey === "LUX_SALES_PER_SQFT_PROOF");
    expect(sqCheck?.status).toBe("WARNING");
  });

  test("RT85-24: Control chars, zero-width & bidi overrides stripped in Luxury memo & .xlsx exporter", async () => {
    const wb = await mkWb("Luxury Brand\u202E", [
      ["LVMH Brand House ($M)", "FY2024"],
      ["DTC Revenue ($M)", 8000],
      ["Wholesale Revenue ($M)", 2000],
      ["Total Revenue ($M)", 10000],
      ["DTC Penetration (%)", 80.0],
    ], "Brand\u200B\x07House.xlsx");
    const rep = runLuxuryApparelAudit({ xlsxModel: wb });
    const memo = buildLuxuryApparelAuditMemoMarkdown(rep, { clientName: "Evil\u202E\x07Brand" });
    expect(memo).not.toContain("\u202E");
    expect(memo).not.toContain("\x07");

    const exportedBytes = exportLuxuryApparelAuditXlsx(rep, { clientName: "\u200B=HYPERLINK(\"http://evil\")" });
    const parsed = await parseXlsxBytes(exportedBytes, "lux_rt85.xlsx");
    const auditSheet = parsed.sheets.find((s) => s.name === "_Crossfoot_Lux_Audit");
    expect(auditSheet).toBeDefined();
    let sawBidi = false;
    let sawUnsafeFormula = false;
    for (const [, cell] of auditSheet!.cells) {
      const sv = String(cell.cachedValue ?? "");
      if (/[\u200B-\u200F\u202A-\u202E\uFEFF]/.test(sv)) sawBidi = true;
      if (cell.formula && /HYPERLINK/i.test(cell.formula)) sawUnsafeFormula = true;
    }
    expect(sawBidi).toBe(false);
    expect(sawUnsafeFormula).toBe(false);
  });
});
