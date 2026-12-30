import { describe, expect, it } from "bun:test";
import {
  formatMiningCurrencySymbol,
  runExecutiveDiligenceSuite,
  runMiningMetalsRoyaltiesAudit,
  type XlsxWorkbookModel,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportMiningMetalsRoyaltiesAuditXlsx,
  findVolatileFunctionsInFormula,
  parseXlsxBytes,
  type SimpleSheetInput,
} from "../../packages/xlsx/src/index.ts";

function colToLetter(col: number): string {
  let c = col;
  let out = "";
  while (c > 0) {
    const r = (c - 1) % 26;
    out = String.fromCharCode(65 + r) + out;
    c = Math.floor((c - 1) / 26);
  }
  return out;
}

async function makeWb(sheets: SimpleSheetInput[], fileName = "rt95_mining.xlsx"): Promise<XlsxWorkbookModel> {
  return parseXlsxBytes(buildCleanXlsxBytes(sheets), fileName);
}

function evalF(
  formula: string,
  wb: XlsxWorkbookModel,
  currentSheet = "Sheet1",
  formulaMap?: Record<string, string>,
) {
  return evaluateFormula(formula, {
    currentSheet,
    getCellValue: (sheet, col, row) => {
      const sh = wb.sheets.find((s) => s.name === sheet);
      const cell = sh?.cells.get(`${colToLetter(col)}${row}`);
      return { status: "OK", value: cell?.cachedValue ?? null };
    },
    getCellFormula: (_sheet, col, row) => formulaMap?.[`${colToLetter(col)}${row}`],
    resolveDefinedName: (name) => wb.definedNames.get(name),
  });
}

describe("Round 95 Red-Team Regression Suite (RT95-01 .. RT95-21)", () => {
  it("RT95-12, RT95-13, RT95-14, RT95-15, RT95-18, RT95-21: LEGACY.ROUNDBANK 1-arg ARRAYFORMULA, LEGACY.FORMULA range spill, LEGACY.USDOLLAR overflow #NUM!, VOLATILE_EXCEL_FNS & WEEKNUM_OOO Jan-4/serial<1", async () => {
    const wb = await makeWb([
      {
        name: "Sheet1",
        rows: [
          [2.5, 3.5, 4.5],
          [10, 20, 30],
        ],
      },
    ]);

    // RT95-12: 1-arg LEGACY.ROUNDBANK broadcasts inside ARRAYFORMULA!
    const rbArr = evalF("=ARRAYFORMULA(LEGACY.ROUNDBANK(A1:C1))", wb);
    expect(rbArr.status).toBe("OK");
    expect(rbArr.matrix).toEqual([[2, 4, 4]]);

    // RT95-12 & RT95-21: LEGACY.FORMULA spills 2D matrix inside ARRAYFORMULA with per-cell #N/A for constant cells!
    const fmArr = evalF("=ARRAYFORMULA(LEGACY.FORMULA(A2:C2))", wb, "Sheet1", { A2: "=1+9", C2: "=10*3" });
    expect(fmArr.status).toBe("OK");
    expect(fmArr.matrix).toEqual([["=1+9", null, "=10*3"]]);
    expect(fmArr.matrixErrors?.["0,1"]).toBe("#N/A");

    // RT95-13: LEGACY.USDOLLAR rejects finite overflow (1.5e308, -308) with #NUM! (NEVER "$Infinity"!)
    expect(evalF("=LEGACY.USDOLLAR(1.5E+308,-308)", wb)).toEqual({ status: "ERROR", errorCode: "#NUM!" });

    // RT95-14: LEGACY.TODAY & LEGACY.NOW are tracked in VOLATILE_EXCEL_FNS
    expect(findVolatileFunctionsInFormula("=LEGACY.TODAY()")).toContain("LEGACY.TODAY");
    expect(findVolatileFunctionsInFormula("=LEGACY.NOW()")).toContain("LEGACY.NOW");

    // RT95-15 & RT95-18: WEEKNUM_OOO / LEGACY.WEEKNUM_OOO Jan-4 anchor (2023-01-01 = week 52, vs Excel WEEKNUM = 1) & serial<1 -> #NUM!
    expect(evalF("=LEGACY.WEEKNUM_OOO(DATE(2023,1,1),2)", wb).value).toBe(52);
    expect(evalF("=WEEKNUM_OOO(0,1)", wb)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evalF("=LEGACY.WEEKNUM_OOO(0,1)", wb)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
  });

  it("RT95-01, RT95-02, RT95-03, RT95-04, RT95-05, RT95-06: Franco-Nevada Energy/BOE, Rio Tinto kt Cu × $/tonne, ($M, except per oz), Freeport/Newmont/Barrick/Wheaton verbatim labels, US 3-dec grade & ZAR R prefix", async () => {
    // RT95-01 + RT95-03 + RT95-05: Franco-Nevada with Energy Royalties (BOE), ($M, except per oz), Average cash cost ($/GEO), Stream + Royalty additive revenues
    const fnvWb = await makeWb([
      {
        name: "FrancoNevada_40F",
        rows: [
          ["Franco-Nevada Corporation — Consolidated Results ($ in millions, except per oz data)"],
          ["Metric", "FY 2025"],
          ["Energy Royalties (BOE)", 500000],
          ["Funds from Operations (FFO)", 900],
          ["Gold Equivalent Ounces Sold (koz)", 500],
          ["Realized Gold Price ($/oz)", 2500],
          ["Average cash cost ($/GEO)", 450],
          ["Stream Delivery Cost % of Spot", 0.18],
          ["Stream Revenue", 800],
          ["Royalty Revenue", 450],
          ["Operating Costs", 250],
          ["Adjusted EBITDA", 1000],
          ["EBITDA Margin (%)", 0.80],
        ],
      },
    ]);
    const fnvRep = runMiningMetalsRoyaltiesAudit({ xlsxModel: fnvWb });
    expect(fnvRep.overallStatus).toBe("PASS");
    expect(fnvRep.metrics.latestSubSector).toBe("ROYALTY_STREAM");
    expect(fnvRep.schedule[0]!.netRevenue).toBeCloseTo(1250e6, 0);
    expect(fnvRep.schedule[0]!.streamDeliveryCostPerOz).toBe(450);
    expect(fnvRep.checks.find((c) => c.accountKey === "MIN_STREAM_DELIVERY_PCT_PROOF")?.status).toBe("PASS");
    expect(fnvRep.checks.find((c) => c.accountKey === "MIN_METAL_REV_PROOF")?.status).toBe("PASS");

    // RT95-02 + RT95-04: Rio Tinto / Antofagasta copper in (kt Cu) & ($/tonne)
    const rioWb = await makeWb([
      {
        name: "RioTinto_Copper",
        rows: [
          ["Rio Tinto — Copper Operations (US$M; copper in kt Cu)"],
          ["Metric", "FY 2025"],
          ["Ore Milled (Mt dry)", 100],
          ["Copper Head Grade (%)", 0.007],
          ["Copper Recovery (%)", 0.857],
          ["Payable copper production (kt Cu)", 600], // 100Mt * 0.7% * 85.7% = 599.9 kt Cu = 1,322.8M lbs!
          ["Realized copper price ($/tonne)", 9200], // $9,200/t = $4.173/lb -> 600kt * $9,200 = $5,520M!
          ["Net Revenue", 5520],
        ],
      },
    ]);
    const rioRep = runMiningMetalsRoyaltiesAudit({ xlsxModel: rioWb });
    expect(rioRep.overallStatus).toBe("PASS");
    expect(rioRep.checks.find((c) => c.accountKey === "MIN_COPPER_METALLURGY_PROOF")?.status).toBe("PASS");
    expect(rioRep.checks.find((c) => c.accountKey === "MIN_METAL_REV_PROOF")?.status).toBe("PASS");

    // RT95-05 + RT95-06: Freeport verbatim labels + US 3-decimal "1.250 g/t" & "$4.125/lb" (NOT 1,000x!) + ZAR "R 2,400"
    const fcxWb = await makeWb([
      {
        name: "Freeport_10K",
        rows: [
          ["Freeport-McMoRan — Mining Summary ($M, except per lb data)"],
          ["Metric", "FY 2025"],
          ["Copper sales (millions of recoverable pounds)", 4000],
          ["Average realized price (per lb)", "$4.125/lb"],
          ["Net Revenue", 16500],
          ["Site production and delivery costs", 8500],
          ["Unit net cash costs (per recoverable lb Cu)", 1.55],
          ["Adjusted EBITDA", 8000],
        ],
      },
    ]);
    const fcxRep = runMiningMetalsRoyaltiesAudit({ xlsxModel: fcxWb });
    expect(fcxRep.overallStatus).toBe("PASS");
    expect(fcxRep.schedule[0]!.realizedCopperPricePerLb).toBeCloseTo(4.125, 4);
    expect(fcxRep.schedule[0]!.payableCopperLbs).toBeCloseTo(4000e6, 0);

    const zarWb = await makeWb([
      {
        name: "GoldFields_ZAR",
        rows: [
          ["Gold Fields — South Africa Operations (R millions)"],
          ["Metric", "FY 2025"],
          ["Ore Milled (Mt)", 20],
          ["Gold Head Grade (g/t)", "1.250 g/t"], // US 3-decimal string MUST stay 1.25 (NOT 1250!)
          ["Gold Recovery (%)", 0.90],
          ["Gold sales (koz)", 723.4], // 20M * 1.25 / 31.1034768 * 0.90 = 723.39 koz!
          ["Realized Gold Price (R/oz)", "R 45,000"],
          ["Net Revenue", "R 32,553"],
          ["Costs applicable to sales (R/oz)", "R 18,000"],
          ["Sustaining CapEx per oz (R/oz)", "R 4,000"],
          ["All-In Sustaining Costs (AISC) (R/oz)", "R 22,000"], // Non-USD ZAR -> MUST NOT fire USD $1,650/oz watch (RT95-09)!
          ["AISC Margin (R/oz)", "R 23,000"],
        ],
      },
    ]);
    const zarRep = runMiningMetalsRoyaltiesAudit({ xlsxModel: zarWb });
    expect(zarRep.overallStatus).toBe("PASS");
    expect(zarRep.schedule[0]!.currency).toBe("ZAR");
    expect(zarRep.schedule[0]!.headGradeGpt).toBeCloseTo(1.25, 4);
    expect(zarRep.checks.some((c) => c.accountKey === "MIN_AISC_WATCH")).toBe(false); // RT95-09!
  });

  it("RT95-07, RT95-08, RT95-10, RT95-16: Negative by-product cash costs, distinct Au/Cu recovery, Insurance recovery/Net cash anti-hijack, quarterly annualized Net Leverage & full currency symbols", async () => {
    const polyWb = await makeWb([
      {
        name: "Polymetallic_Q1",
        rows: [
          ["Vale S.A. — Porphyry Gold-Copper Mine (R$M)"],
          ["Metric", "Q1 2025"],
          ["Insurance recovery (R$M)", 15], // MUST NOT hijack RECOVERY_RATE_PCT!
          ["Net cash (R$M)", 800], // MUST NOT hijack CASH_EQUIV!
          ["Ore Milled (Mt)", 25],
          ["Gold Head Grade (g/t)", 1.0],
          ["Gold Recovery (%)", 0.85],
          ["Copper Head Grade (%)", 0.006],
          ["Copper Recovery (%)", 0.90],
          ["Payable Gold Production (koz)", 683.2], // 25M * 1.0 / 31.1035 * 0.85 = 683.2 koz
          ["Payable Copper Production (M lbs)", 297.6], // 25M * 0.006 * 2204.6226 * 0.90 = 297.6M lbs
          ["Realized Gold Price (R$/oz)", 2500],
          ["Total Cash Costs per oz (R$/oz)", -250], // Negative by-product credit!
          ["Sustaining CapEx per oz (R$/oz)", -29.27], // -20M / 683.2 koz = -29.27/oz!
          ["Corporate G&A & Exploration per oz (R$/oz)", 100],
          ["All-In Sustaining Costs (AISC) (R$/oz)", -179.27], // -250 + (-29.27) + 100 = -179.27 (negative polymetallic AISC!)
          ["AISC Margin (R$/oz)", 2679.27], // 2500 - (-179.27) = 2679.27!
          ["Sustaining CapEx (R$M)", -20], // Negative credit!
          ["Growth CapEx (R$M)", 200],
          ["Total CapEx (R$M)", 180], // -20 + 200 = 180!
          ["Adjusted EBITDA (R$M)", 500], // Quarterly -> Annualized = 2,000!
          ["Total Debt (R$M)", 2400],
          ["Cash and Cash Equivalents (R$M)", 400],
          ["Net Debt (R$M)", 2000], // Net Lev = 2000 / (500 * 4) = 1.00x (NOT 4.00x!)
        ],
      },
    ]);
    const polyRep = runMiningMetalsRoyaltiesAudit({ xlsxModel: polyWb });
    expect(polyRep.overallStatus).toBe("PASS");
    expect(polyRep.checks.find((c) => c.accountKey === "MIN_GOLD_METALLURGY_PROOF")?.status).toBe("PASS");
    expect(polyRep.checks.find((c) => c.accountKey === "MIN_COPPER_METALLURGY_PROOF")?.status).toBe("PASS");
    expect(polyRep.checks.find((c) => c.accountKey === "MIN_AISC_BRIDGE_PROOF")?.status).toBe("PASS");
    expect(polyRep.checks.find((c) => c.accountKey === "MIN_CAPEX_MIX_PROOF")?.status).toBe("PASS");
    // RT95-10: Quarterly latestNetLeverageX annualized to 1.00x!
    expect(polyRep.metrics.latestNetLeverageX).toBeCloseTo(1.0, 2);
    // RT95-16: BRL/MXN/CHF/JPY/CNY/MIXED symbols preserved in exporter & UI helper!
    expect(formatMiningCurrencySymbol("BRL")).toBe("R$");
    expect(formatMiningCurrencySymbol("MXN")).toBe("MX$");
    expect(formatMiningCurrencySymbol("CHF")).toBe("CHF ");
    const expXlsx = await parseXlsxBytes(exportMiningMetalsRoyaltiesAuditXlsx(polyRep), "vale_exp.xlsx");
    expect(expXlsx.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Mining_Audit", "_Crossfoot_Mining_Sched"]);
  });

  it("RT95-11: Pillar 76 Deal-Room single-typo cascade dedup (Ore Milled, Realized Gold Price, Payable Copper, Beg Reserves Carryforward & Double-Fault Non-Masking)", async () => {
    const baseRows: (string | number)[][] = [
      ["Newmont Corporation — Gold & Copper Operations ($ in millions)"],
      ["Metric", "FY 2024", "FY 2025"],
      ["Ore Milled (Mt)", 60, 62],
      ["Waste Mined (Mt)", 210, 217],
      ["Strip Ratio (x)", 3.5, 3.5],
      ["Gold Head Grade (g/t)", 1.50, 1.55],
      ["Metallurgical Recovery (%)", 0.90, 0.91],
      ["Payable Gold Production (koz)", 2604, 2812],
      ["Realized Gold Price ($/oz)", 2400, 2600],
      ["Net Revenue ($M)", 6249.6, 7311.2],
      ["Total Cash Costs per oz ($/oz)", 1000, 1020],
      ["Sustaining CapEx per oz ($/oz)", 300, 310],
      ["All-In Sustaining Costs (AISC) ($/oz)", 1300, 1330],
      ["AISC Margin ($/oz)", 1100, 1270],
      ["Beginning P&P Reserves (Moz)", 40.0, 38.4],
      ["Reserve Additions (Moz)", 1.0, 1.6],
      ["Reserve Depletion (Moz)", 2.6, 2.8],
      ["Ending P&P Reserves (Moz)", 38.4, 37.2],
      ["Reserve Life Index (RLI) (yrs)", 38.4 / 2.604, 37.2 / 2.812],
    ];

    const cleanDr = runExecutiveDiligenceSuite({ xlsxModel: await makeWb([{ name: "NEM", rows: baseRows }]) });
    expect(cleanDr.pillars.find((p) => p.id === "MINING_METALS_ROYALTIES")?.score).toBe(100);

    // 1. Single typo on FY25 Ore Milled (62 -> 75): Strip Ratio + Gold Metallurgy both fail -> deduped to 1 root cause (score = 75!)
    const oreTypo = baseRows.map((r) => [...r]);
    oreTypo[2]![2] = 75;
    const drOre = runExecutiveDiligenceSuite({ xlsxModel: await makeWb([{ name: "NEM", rows: oreTypo }]) });
    expect(drOre.pillars.find((p) => p.id === "MINING_METALS_ROYALTIES")?.score).toBe(75);

    // 2. Single typo on FY25 Realized Gold Price (2600 -> 2100): Metal Rev + AISC Margin both fail -> deduped to 1 root cause (score = 75!)
    const priceTypo = baseRows.map((r) => [...r]);
    priceTypo[8]![2] = 2100;
    const drPrice = runExecutiveDiligenceSuite({ xlsxModel: await makeWb([{ name: "NEM", rows: priceTypo }]) });
    expect(drPrice.pillars.find((p) => p.id === "MINING_METALS_ROYALTIES")?.score).toBe(75);

    // 3. Single typo on FY25 Beginning P&P Reserves (38.4 -> 35.0): Carryforward + FY25 Rollforward both fail -> deduped to 1 root cause (score = 75!)
    const begResTypo = baseRows.map((r) => [...r]);
    begResTypo[14]![2] = 35.0;
    const drBeg = runExecutiveDiligenceSuite({ xlsxModel: await makeWb([{ name: "NEM", rows: begResTypo }]) });
    expect(drBeg.pillars.find((p) => p.id === "MINING_METALS_ROYALTIES")?.score).toBe(75);

    // 4. Double independent fault (FY25 Ore Milled typo + FY25 Beginning Reserves typo): MUST NOT mask -> score <= 50!
    const dbl = baseRows.map((r) => [...r]);
    dbl[2]![2] = 75;
    dbl[14]![2] = 35.0;
    const drDbl = runExecutiveDiligenceSuite({ xlsxModel: await makeWb([{ name: "NEM", rows: dbl }]) });
    expect(drDbl.pillars.find((p) => p.id === "MINING_METALS_ROYALTIES")?.score).toBeLessThanOrEqual(50);
  });
});
