import { describe, expect, it } from "bun:test";
import {
  buildInsuranceBrokersMgaAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runInsuranceBrokersMgaAudit,
  type XlsxWorkbookModel,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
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

async function makeWb(sheets: SimpleSheetInput[], fileName = "rt93_broker.xlsx"): Promise<XlsxWorkbookModel> {
  return parseXlsxBytes(buildCleanXlsxBytes(sheets), fileName);
}

function evalF(formula: string, wb: XlsxWorkbookModel, currentSheet = "Sheet1") {
  return evaluateFormula(formula, {
    currentSheet,
    getCellValue: (sheet, col, row) => {
      const sh = wb.sheets.find((s) => s.name === sheet);
      const cell = sh?.cells.get(`${colToLetter(col)}${row}`);
      return { status: "OK", value: cell?.cachedValue ?? null };
    },
    resolveDefinedName: (name) => wb.definedNames.get(name),
  });
}

describe("Round 93 Red-Team Regression Suite (RT93-01 .. RT93-15)", () => {
  it("RT93-10, RT93-11, RT93-12: LEGACY.FORECAST.LINEAR array boolean guard, LEGACY.RAWSUBTRACT 8-arg array broadcast, LEGACY.ROUNDSIG near-halfway epsilon", async () => {
    const wb = await makeWb([
      {
        name: "Sheet1",
        rows: [
          [10, 20, 30, 1, 2, 3, 1, 1],
          [100, 10, 5, 4, 3, 2, 1, 1],
          [200, 20, 10, 8, 6, 4, 2, 2],
          [true, 4],
        ],
      },
    ]);

    // RT93-10: Boolean inside ARRAYFORMULA broadcast for FORECAST.LINEAR / LEGACY.FORECAST.LINEAR returns #VALUE!
    const flBool = evalF("=ARRAYFORMULA(LEGACY.FORECAST.LINEAR(A4:B4,A1:C1,D1:F1))", wb);
    expect(flBool.status).toBe("ERROR");
    expect(flBool.matrixErrors?.["0,0"]).toBe("#VALUE!");
    expect(Math.abs(Number(flBool.matrix?.[0]?.[1]) - 40)).toBeLessThan(1e-9);

    // Direct scalar boolean still returns #VALUE!
    expect(evalF("=LEGACY.FORECAST.LINEAR(TRUE,A1:C1,D1:F1)", wb)).toEqual({
      status: "ERROR",
      errorCode: "#VALUE!",
    });

    // RT93-11: RAWSUBTRACT / LEGACY.RAWSUBTRACT supports >4 args inside ARRAYFORMULA broadcast
    const raw8 = evalF("=ARRAYFORMULA(LEGACY.RAWSUBTRACT(A2:A3,B2:B3,C2:C3,D2:D3,E2:E3,F2:F3,G2:G3,H2:H3))", wb);
    expect(raw8.status).toBe("OK");
    expect(raw8.matrix).toEqual([[74], [148]]);

    const raw8Plain = evalF("=ARRAYFORMULA(RAWSUBTRACT(A2:A3,B2:B3,C2:C3,D2:D3,E2:E3,F2:F3,G2:G3,H2:H3))", wb);
    expect(raw8Plain.status).toBe("OK");
    expect(raw8Plain.matrix).toEqual([[74], [148]]);

    // RT93-12: ROUNDSIG / LEGACY.ROUNDSIG does NOT falsely round 1.499999999999 up to 2 (only genuine binary-float halfway rounds up)
    const rsNear = evalF("=LEGACY.ROUNDSIG(1.499999999999,1)", wb);
    expect(rsNear.status).toBe("OK");
    expect(rsNear.value).toBe(1);

    const rsHalf = evalF("=LEGACY.ROUNDSIG(1.5,1)", wb);
    expect(rsHalf.status).toBe("OK");
    expect(rsHalf.value).toBe(2);

    const rsBinaryHalf = evalF("=LEGACY.ROUNDSIG(1.005,3)", wb);
    expect(rsBinaryHalf.status).toBe("OK");
    expect(rsBinaryHalf.value).toBe(1.01);
  });

  it("RT93-01, RT93-02, RT93-05, RT93-06, RT93-08: Header-first banner isolation, Interest income on fiduciary funds, Verbatim 10-K broker labels, Fiduciary CF anti-hijack & negative Other OpEx", async () => {
    const wb = await makeWb([
      {
        name: "Marsh_Aon_10K",
        rows: [
          ["Marsh McLennan / Aon Institutional Broker Model ($ in millions, except per producer)"],
          ["Line Item", "FY2024", "FY2025"],
          ["FX Translation Footnote (EUR € in billions — memo only)", 1.08, 1.05],
          ["Placed Premiums", 85000, 92000],
          ["Fees", 6800, 7360],
          ["Contingent commissions", 400, 440],
          ["Interest income on fiduciary funds", 320, 360],
          ["Consulting & Advisory Revenue", 1480, 1640],
          ["Total Revenue", 9000, 9800],
          ["Organic Revenue Growth", 0.068, 0.065],
          ["Acquisitions / divestitures", 0.020, 0.022],
          ["Foreign currency translation", -0.005, 0.002],
          ["Revenue growth", 0.083, 0.089],
          ["Renewal retention", 0.945, 0.950],
          ["Compensation & Benefits", 5040, 5488],
          ["Other Operating Expenses", -100, -120],
          ["Depreciation & Amortization", 360, 392],
          ["Change in fair value of contingent consideration", 80, 88],
          ["Operating Income (EBIT)", 3620, 3952],
          ["Adjusted EBITDAC", 4060, 4432],
          ["Compensation Ratio", 0.560, 0.560],
          ["Other OpEx Ratio", -0.0111, -0.0122],
          ["Adjusted EBITDAC Margin", 0.4511, 0.4522],
          ["Cash and cash equivalents held in a fiduciary capacity", 8000, 9000],
          ["Change in funds held for clients (operating cash flow)", 450, 520],
          ["Premiums payable to insurance companies", 8000, 9000],
          ["Fiduciary Investment Yield", 0.040, 0.040],
          ["Fiduciary Parity Ratio", 1.0, 1.0],
          ["Operating Cash Flow", 2600, 2900],
          ["Capital Expenditures", 200, 220],
          ["Free Cash Flow", 2400, 2680],
          ["FCF Margin", 0.2667, 0.2735],
          ["Corporate Cash & Equivalents", 1200, 1500],
          ["Corporate Debt", 6200, 6500],
          ["Corporate Net Debt", 5000, 5000],
          ["Corporate Net Debt / EBITDAC", 1.23, 1.13],
        ],
      },
    ]);

    const res = runInsuranceBrokersMgaAudit({ xlsxModel: wb });
    expect(res.schedule.length).toBe(2);
    // RT93-01: Row 3 data line containing "EUR € in billions" MUST NOT hijack USD/$M sheet banner!
    expect(res.schedule[0]!.currency).toBe("USD");
    expect(res.schedule[0]!.totalRevenue).toBe(9000e6);
    // RT93-02: "Interest income on fiduciary funds" MUST be extracted (not blocked by isNonRevGuard)!
    expect(res.schedule[0]!.fiduciaryInvIncome).toBe(320e6);
    expect(res.schedule[1]!.fiduciaryInvIncome).toBe(360e6);
    // RT93-05: "Change in funds held for clients (operating cash flow)" MUST NOT hijack FIDUCIARY_ASSETS!
    expect(res.schedule[0]!.fiduciaryAssets).toBe(8000e6);
    expect(res.schedule[1]!.fiduciaryAssets).toBe(9000e6);
    // RT93-06: Verbatim 10-K labels extracted accurately
    expect(res.schedule[0]!.coreCommissionsFees).toBe(6800e6);
    expect(res.schedule[0]!.fiduciaryLiabilities).toBe(8000e6);
    expect(res.schedule[0]!.earnoutChange).toBe(80e6);
    expect(res.schedule[0]!.maGrowthPct).toBeCloseTo(0.02, 4);
    expect(res.schedule[0]!.fxGrowthPct).toBeCloseTo(-0.005, 4);
    expect(res.schedule[0]!.totalRevGrowthPct).toBeCloseTo(0.083, 4);
    expect(res.schedule[0]!.clientRetentionPct).toBeCloseTo(0.945, 4);
    // RT93-08: Negative Other OpEx credit preserves signed ratio in BRK_OPEX_RATIO_PROOF
    expect(res.failCount).toBe(0);
    expect(res.checks.find((c) => c.accountKey === "BRK_OPEX_RATIO_PROOF")?.status).toBe("PASS");
    expect(res.checks.find((c) => c.accountKey === "BRK_FIDUCIARY_YIELD_PROOF")?.status).toBe("PASS");
  });

  it("RT93-04 & RT93-09: keyUsesWholePct rejects 1.55 decimal-mode retention domain error & EU comma-percent never flips US thousands money", async () => {
    const wb = await makeWb([
      {
        name: "AJG_Pct_Locale",
        rows: [
          ["Arthur J. Gallagher Broker Schedule ($ in thousands)"],
          ["Metric", "FY2024", "FY2025"],
          ["Core Commissions & Fees", "8,000", "9,000"],
          ["Contingent & Override Commissions", "500", "600"],
          ["Fiduciary Investment Income", "400", "400"],
          ["Total Revenue", "8,900", "10,000"],
          ["Client Retention Rate", "0.94", "1.55"],
          ["Organic Revenue Growth", "5,125%", "6,250%"],
          ["Compensation & Benefits", "4,450", "5,000"],
          ["Operating Income (EBIT)", "2,500", "2,800"],
          ["Depreciation & Amortization", "500", "600"],
          ["Adjusted EBITDAC", "3,000", "3,400"],
          ["Fiduciary Assets", "10,000", "10,000"],
          ["Fiduciary Liabilities", "10,000", "10,000"],
        ],
      },
    ]);

    const res = runInsuranceBrokersMgaAudit({ xlsxModel: wb });
    expect(res.schedule.length).toBe(2);
    // RT93-09: US money strings "8,000" stay 8,000 (x1,000 = $8M) despite EU comma-percent "5,125%"
    expect(res.schedule[0]!.coreCommissionsFees).toBe(8_000_000);
    expect(res.schedule[1]!.totalRevenue).toBe(10_000_000);
    // EU 3-decimal comma-percent "5,125%" parses as 5.125% = 0.05125
    expect(res.schedule[0]!.organicGrowthPct).toBeCloseTo(0.05125, 5);
    // RT93-04: "1.55" in a decimal-mode retention row MUST trigger BRK_RETENTION_DOMAIN_ERR FAIL (NOT silently /100 to 1.55%)
    const retFail = res.checks.find((c) => c.accountKey === "BRK_RETENTION_DOMAIN_ERR" && c.period === "FY2025");
    expect(retFail?.status).toBe("FAIL");
  });

  it("RT93-07: Non-broker gating allows MMC OCIO AUM & Aon Loss Ratio Analytics with explicit banner while rejecting P&C Carriers, CRE Brokerages, Wealth Managers & Staffing Firms", async () => {
    const mmcOcio = await makeWb([
      {
        name: "MMC_Mercer_OCIO",
        rows: [
          ["Marsh McLennan — Insurance Brokerage & Mercer Advisory ($M)"],
          ["Metric", "FY2025"],
          ["Assets Under Management (Mercer OCIO memo)", 490000],
          ["Core Commissions & Fees", 13000],
          ["Contingent Commissions", 600],
          ["Fiduciary Investment Income", 400],
          ["Consulting & Advisory Revenue", 9000],
          ["Total Revenue", 23000],
          ["Fiduciary Assets", 10000],
          ["Fiduciary Liabilities", 10000],
        ],
      },
    ]);
    expect(runInsuranceBrokersMgaAudit({ xlsxModel: mmcOcio }).schedule.length).toBe(1);

    // P&C Carrier (Kinsale / Markel) must be rejected
    const carrier = await makeWb([
      {
        name: "Kinsale_PC_Carrier",
        rows: [
          ["Kinsale Capital Group — Specialty P&C Insurance Carrier ($M)"],
          ["Metric", "FY2025"],
          ["Gross Written Premium", 1900],
          ["Net Earned Premiums", 1600],
          ["Losses and Loss Adjustment Expenses", 960],
          ["Combined Ratio", 0.76],
          ["Total Revenue", 1750],
          ["Fiduciary Assets", 120],
        ],
      },
    ]);
    expect(runInsuranceBrokersMgaAudit({ xlsxModel: carrier }).schedule.length).toBe(0);

    // Commercial Real Estate Brokerage (CBRE / JLL) must be rejected
    const cre = await makeWb([
      {
        name: "CBRE_Leasing",
        rows: [
          ["CBRE Group — Commercial Real Estate Brokerage ($M)"],
          ["Metric", "FY2025"],
          ["Leasing Commissions & Fees", 4200],
          ["Capital Markets Brokerage", 2100],
          ["Property Management & Square Footage Services", 12000],
          ["Total Revenue", 18300],
          ["Fiduciary Assets", 500],
        ],
      },
    ]);
    expect(runInsuranceBrokersMgaAudit({ xlsxModel: cre }).schedule.length).toBe(0);

    // Retail Wealth / Securities Brokerage (Morgan Stanley / Schwab) must be rejected
    const wealth = await makeWb([
      {
        name: "Schwab_Wealth",
        rows: [
          ["Charles Schwab — Retail Securities Brokerage ($M)"],
          ["Metric", "FY2025"],
          ["Client Assets Under Custody", 9800000],
          ["Net Interest Revenue & Margin Loans", 9200],
          ["Trading Commissions & Order Flow", 3400],
          ["Total Revenue", 19500],
          ["Fiduciary Assets", 40000],
        ],
      },
    ]);
    expect(runInsuranceBrokersMgaAudit({ xlsxModel: wealth }).schedule.length).toBe(0);

    // Staffing firm (Robert Half) with bare fiduciary/escrow must be rejected
    const staffing = await makeWb([
      {
        name: "RobertHalf_Staffing",
        rows: [
          ["Robert Half — Talent Solutions & Staffing Agency ($M)"],
          ["Metric", "FY2025"],
          ["Temp Staffing Placement Fees", 4100],
          ["Permanent Placement Commissions", 600],
          ["Total Revenue", 5800],
          ["Fiduciary Assets", 120],
        ],
      },
    ]);
    expect(runInsuranceBrokersMgaAudit({ xlsxModel: staffing }).schedule.length).toBe(0);
  });

  it("RT93-15: Mixed-currency period guard ('MIXED') & priority-3 COMP_BENEFITS sign-conflict check", async () => {
    const wb = await makeWb([
      {
        name: "Broker_Mixed_Ccy",
        rows: [
          ["Howden Global Broker Schedule (in millions)"],
          ["Metric", "FY2025"],
          ["Core Commissions & Fees", "$800"],
          ["Contingent Commissions", "€100"],
          ["Fiduciary Investment Income", "$50"],
          ["Total Revenue", "$950"],
          ["Producer Compensation", -400],
          ["Salaries, Wages & Benefits", 100],
          ["Other Operating Expenses", 150],
          ["Operating Income (EBIT)", 300],
          ["Fiduciary Assets", "$2,000"],
          ["Fiduciary Liabilities", "$2,000"],
        ],
      },
    ]);

    const res = runInsuranceBrokersMgaAudit({ xlsxModel: wb });
    expect(res.schedule.length).toBe(1);
    expect(res.schedule[0]!.currency).toBe("MIXED");
    const ccyFail = res.checks.find((c) => c.accountKey === "BRK_CURRENCY_MISMATCH");
    expect(ccyFail?.status).toBe("FAIL");
    const signFail = res.checks.find((c) => c.accountKey === "BRK_COMP_SIGN_ERR");
    expect(signFail?.status).toBe("FAIL");
    const md = buildInsuranceBrokersMgaAuditMemoMarkdown(res);
    expect(md).toContain("MIXED");
  });

  it("RT93-03: Pillar 74 Deal-Room single-typo cascade dedup (EBITDAC -15%, EBIT +50%, Howden negative-expense sign convention, cross-period avgFidVal & double-fault non-masking)", async () => {
    // Base clean 2-period Howden-style negative-expense broker model
    const baseRows: (string | number)[][] = [
      ["Howden Group — Institutional P&C Insurance Broker ($ in millions)"],
      ["Line Item", "FY2024", "FY2025"],
      ["Placed Premiums", 50000, 55000],
      ["Core Commissions & Fees", 5000, 5500],
      ["Average Commission Rate", 0.10, 0.10],
      ["Contingent & Override Commissions", 300, 330],
      ["Fiduciary Investment Income", 200, 220],
      ["Consulting & Advisory Revenue", 500, 550],
      ["Total Revenue", 6000, 6600],
      ["Contingent Revenue Share", 0.05, 0.05],
      ["Compensation & Benefits", -3300, -3630],
      ["Other Operating Expenses", -900, -990],
      ["Depreciation & Amortization", -240, -264],
      ["Change in Earnout Liability", -60, -66],
      ["Operating Income (EBIT)", 1500, 1650],
      ["Adjusted EBITDAC", 1800, 1980],
      ["Compensation Ratio", 0.55, 0.55],
      ["Other OpEx Ratio", 0.15, 0.15],
      ["Adjusted EBITDAC Margin", 0.30, 0.30],
      ["Fiduciary Assets", 5000, 6000],
      ["Fiduciary Liabilities", 5000, 6000],
      ["Fiduciary Investment Yield", 0.04, 0.04],
      ["Fiduciary Parity Ratio", 1.0, 1.0],
      ["Operating Cash Flow", 1300, 1430],
      ["Capital Expenditures", -100, -110],
      ["Free Cash Flow", 1200, 1320],
      ["FCF Margin", 0.20, 0.20],
      ["Corporate Cash & Equivalents", 400, 500],
      ["Corporate Debt", 4000, 4460],
      ["Corporate Net Debt", 3600, 3960],
      ["Corporate Net Debt / EBITDAC", 2.0, 2.0],
    ];

    // 1. Clean baseline -> 100/100 on Pillar 74
    const cleanSuite = runExecutiveDiligenceSuite({ xlsxModel: await makeWb([{ name: "Howden", rows: baseRows }]) });
    const cleanPillar = cleanSuite.pillars.find((p) => p.id === "INSURANCE_BROKERS_MGA")!;
    expect(cleanPillar.status).toBe("PASS");
    expect(cleanPillar.score).toBe(100);

    // 2. Single typo on FY2025 Adjusted EBITDAC (-15%: 1980 -> 1683): EBITDAC_BRIDGE + EBITDAC_MARGIN + LEVERAGE all fail, deduped to EXACTLY 1 root-cause failure (score = 75)
    const ebitdacTypoRows = baseRows.map((r) => [...r]);
    ebitdacTypoRows[15]![2] = 1683;
    const suiteEbitdac = runExecutiveDiligenceSuite({ xlsxModel: await makeWb([{ name: "Howden", rows: ebitdacTypoRows }]) });
    const pEbitdac = suiteEbitdac.pillars.find((p) => p.id === "INSURANCE_BROKERS_MGA")!;
    expect(pEbitdac.score).toBe(75);

    // 3. Single typo on FY2025 Operating Income (EBIT +50%: 1650 -> 2475): EBIT_BRIDGE + EBITDAC_BRIDGE both fail, deduped to 1 root-cause failure (score = 75)
    const ebitTypoRows = baseRows.map((r) => [...r]);
    ebitTypoRows[14]![2] = 2475;
    const suiteEbit = runExecutiveDiligenceSuite({ xlsxModel: await makeWb([{ name: "Howden", rows: ebitTypoRows }]) });
    const pEbit = suiteEbit.pillars.find((p) => p.id === "INSURANCE_BROKERS_MGA")!;
    expect(pEbit.score).toBe(75);

    // 4. Single typo on FY2025 Fiduciary Assets (6000 -> 4500) where FY2025 yield uses cross-period avg (5000+6000)/2 = 5500 (220/5500 = 4.0%): FIDUCIARY_PARITY + FIDUCIARY_YIELD deduped to 1 root cause (score = 75)
    const fidTypoRows = baseRows.map((r) => [...r]);
    fidTypoRows[19]![2] = 4500;
    const suiteFid = runExecutiveDiligenceSuite({ xlsxModel: await makeWb([{ name: "Howden", rows: fidTypoRows }]) });
    const pFid = suiteFid.pillars.find((p) => p.id === "INSURANCE_BROKERS_MGA")!;
    expect(pFid.score).toBe(75);

    // 5. Double independent fault (EBITDAC typo + Corporate Net Debt typo): MUST NOT mask -> 2 root-cause failures (score = 50)
    const doubleFaultRows = baseRows.map((r) => [...r]);
    doubleFaultRows[15]![2] = 1683;
    doubleFaultRows[29]![2] = 5200;
    const suiteDouble = runExecutiveDiligenceSuite({ xlsxModel: await makeWb([{ name: "Howden", rows: doubleFaultRows }]) });
    const pDouble = suiteDouble.pillars.find((p) => p.id === "INSURANCE_BROKERS_MGA")!;
    expect(pDouble.score).toBeLessThanOrEqual(50);
  });
});
