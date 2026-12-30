import { describe, expect, test } from "bun:test";
import {
  runExecutiveDiligenceSuite,
  runSaleLeasebackAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot Round 49 Red-Team Regression Suite (RT49-01 .. RT49-12)", () => {
  test("RT49-01, RT49-02, RT49-07, RT49-08, RT49-12: IFRS 16 Initial Lease Liability non-double-deduct, no silent IFRS->GAAP fallback, Zero-FV domain fail, Deal-Room FV/PV cascade & PV>FV / missing off-market / dual-std watches", async () => {
    // RT49-01: IFRS 16.100(a) Example 24 using "Initial Lease Liability" (already net of €20M Additional Financing Liability!)
    const bIfrsLiab = buildCleanXlsxBytes([
      {
        name: "IFRS16_InitLiab",
        rows: [
          ["IFRS 16.100 Sale-Leaseback Transaction (EUR in millions)", "FY 2025"],
          ["Sale Price", 200],
          ["Fair Value of Asset Sold", 180],
          ["Carrying Amount of Asset Sold", 100],
          ["Initial Lease Liability", 125.92],
          ["Additional Financing Liability", 20],
          ["Initial ROU Asset", 69.9556],
          ["Recognized Gain/(Loss) on Sale-Leaseback", 24.0356],
        ],
      },
    ]);
    const rIfrsLiab = runSaleLeasebackAudit({ xlsxModel: await parseXlsxBytes(bIfrsLiab, "ifrs_liab.xlsx") });
    expect(rIfrsLiab.failCount).toBe(0);
    expect(rIfrsLiab.checks.some((c) => c.accountKey === "SLB_RECOGNIZED_GAIN_LOSS" && c.status === "PASS")).toBe(true);
    expect(rIfrsLiab.checks.some((c) => c.accountKey === "SLB_IFRS_INITIAL_ROU" && c.status === "PASS")).toBe(true);

    // RT49-02: Missing PV/Lease Liability under IFRS 16 MUST NOT silently pass full gain as ASC 842-40!
    const bNoPv = buildCleanXlsxBytes([
      {
        name: "IFRS16_MissingPV",
        rows: [
          ["IFRS 16.100 Sale-Leaseback (EUR in millions)", "FY 2025"],
          ["Sale Price", 180],
          ["Fair Value of Asset Sold", 180],
          ["Carrying Amount of Asset Sold", 100],
          ["Recognized Gain/(Loss) on Sale-Leaseback", 80],
        ],
      },
    ]);
    const rNoPv = runSaleLeasebackAudit({ xlsxModel: await parseXlsxBytes(bNoPv, "nopv.xlsx") });
    expect(rNoPv.overallStatus).toBe("WARNING");
    expect(rNoPv.checks.some((c) => c.accountKey === "SLB_IFRS_MISSING_RETAINED_INPUTS" && c.status === "WARNING")).toBe(true);

    // RT49-07: Fair Value = 0 with positive Sale Price triggers explicit RED domain failure!
    const bZeroFv = buildCleanXlsxBytes([
      {
        name: "ZeroFV",
        rows: [
          ["ASC 842-40 Sale-Leaseback (USD in millions)", "FY 2025"],
          ["Sale Price", 100],
          ["Fair Value of Asset Sold", 0],
          ["Carrying Amount of Asset Sold", 70],
          ["Recognized Gain/(Loss) on Sale-Leaseback", -70],
        ],
      },
    ]);
    const rZeroFv = runSaleLeasebackAudit({ xlsxModel: await parseXlsxBytes(bZeroFv, "zerofv.xlsx") });
    expect(rZeroFv.overallStatus).toBe("FAIL");
    expect(rZeroFv.checks.some((c) => c.accountKey === "SLB_ZERO_FAIR_VALUE_DOMAIN" && c.status === "FAIL")).toBe(true);

    // RT49-08: Single FV typo in IFRS 16 schedule cascades to 1x CRITICAL (76/100 before warning, NOT 20/100)!
    const bFvTypo = buildCleanXlsxBytes([
      {
        name: "IFRS16_FVTypo",
        rows: [
          ["IFRS 16.100 Sale-Leaseback (EUR in millions)", "FY 2025"],
          ["Sale Price", 200],
          ["Fair Value of Asset Sold", 150], // Typo (true 180)
          ["Carrying Amount of Asset Sold", 100],
          ["PV of Leaseback Payments", 145.92],
          ["Additional Financing Liability", 20],
          ["Initial ROU Asset", 69.9556],
          ["Recognized Gain/(Loss) on Sale-Leaseback", 24.0356],
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(bFvTypo, "fvtypo.xlsx") });
    const slbPillar = dr.pillars.find((p) => p.id === "SALE_LEASEBACK_ASC842")!;
    expect(slbPillar.status).toBe("FAIL");
    expect(slbPillar.score).toBe(68); // 100 - 1*24 - 1*8 = 68 (NOT 20!)

    // RT49-12: PV > FV warning, missing off-market adjustment watch, dual-standard banner warning & SLB gain masking operating loss!
    const bEdge = buildCleanXlsxBytes([
      {
        name: "IFRS16_PVOverFV",
        rows: [
          ["IFRS 16.100 Sale-Leaseback (EUR in millions)", "FY 2025"],
          ["Sale Price", 108],
          ["Fair Value of Asset Sold", 100], // +8% off-market with NO financing row!
          ["Carrying Amount of Asset Sold", 80],
          ["PV of Leaseback Payments", 140], // adj = 132 > 100 FV!
          ["Initial ROU Asset", 80],
          ["Recognized Gain/(Loss) on Sale-Leaseback", 0],
        ],
      },
      {
        name: "DualStd_OpLoss",
        rows: [
          ["ASC 842-40 / IFRS 16 Comparison (USD in millions)", "FY 2025"],
          ["Sale Price", 100],
          ["Fair Value of Asset Sold", 100],
          ["Carrying Amount of Asset Sold", 70],
          ["Recognized Gain/(Loss) on Sale-Leaseback", 30],
          ["Operating Income", -10],
        ],
      },
    ]);
    const rEdge = runSaleLeasebackAudit({ xlsxModel: await parseXlsxBytes(bEdge, "edge.xlsx") });
    expect(rEdge.checks.some((c) => c.accountKey === "SLB_PV_EXCEEDS_FV_WATCH" && c.status === "WARNING")).toBe(true);
    expect(rEdge.checks.some((c) => c.accountKey === "SLB_MISSING_OFF_MARKET_ADJ_WATCH" && c.status === "WARNING")).toBe(true);
    expect(rEdge.checks.some((c) => c.accountKey === "SLB_GAIN_OPINC_QUALITY_WATCH" && c.status === "WARNING")).toBe(true);
    expect(rEdge.warnings.some((w) => w.includes("both US GAAP"))).toBe(true);
  });

  test("RT49-03, RT49-04, RT49-05, RT49-06, RT49-11: ASC 845 FV Surrendered primary basis, Deferred Gain exclusion, section hygiene, negative domain bounds, indented col B, ISO/Year-Ended dates, $(20) & real 10-K labels", async () => {
    // RT49-03: Standalone ASC 845-10-30-1 primary basis (FV of Asset Surrendered - Carrying Surrendered = Gain)
    const bNme = buildCleanXlsxBytes([
      {
        name: "ASC845_Primary",
        rows: [
          ["ASC 845 Non-Monetary Exchange (USD in millions)", "2025-12-31"],
          ["Fair Value of Asset Surrendered", 50],
          ["Carrying Amount of Asset Surrendered", 35],
          ["Gain/(Loss) on Non-Monetary Exchange", 15],
        ],
      },
    ]);
    const rNme = runSaleLeasebackAudit({ xlsxModel: await parseXlsxBytes(bNme, "nme.xlsx") });
    expect(rNme.overallStatus).toBe("PASS");
    expect(rNme.checks.some((c) => c.accountKey === "NME_EXCHANGE_GAIN_PROOF" && c.status === "PASS")).toBe(true);

    // RT49-04 + RT49-05 + RT49-11: Deferred Gain excluded, NME doesn't hijack SLB Gain, Failed SLB ignores Other Operating Expenses, indented col B, Year Ended date, $(20) & unsigned Loss on Sale-Leaseback!
    const bReal = buildCleanXlsxBytes([
      {
        name: "REIT_10K_Indented",
        rows: [
          [null, "ASC 842-40 Sale-Leaseback & Financing (USD in millions)", "Year Ended December 31, 2025"],
          [null, "ASC 845 Non-Monetary Exchange", null],
          [null, "Fair Value of Asset Received", 40],
          [null, "Cash Paid (Boot)", 5],
          [null, "Book Value of Assets Surrendered", 30],
          [null, "Gain on Non-Monetary Exchange", 5],
          [null, null, null], // Blank separator clears NME section
          [null, "Deferred Gain on Sale-Leaseback", 15], // MUST be excluded!
          [null, "Proceeds from Sale-Leaseback", 80],
          [null, "Fair Value of Assets Sold", 80],
          [null, "Carrying Value of Properties Sold", 100],
          [null, "Loss on Sale-Leaseback", 20], // Unsigned positive 20 on loss-only label -> -20 PASS!
          [null, null, null],
          [null, "Beginning Lease Financing Obligation", 100],
          [null, "Interest Accretion", 8],
          [null, "Lease Payments Made", "$(18)"], // Currency-prefixed parens -> -18!
          [null, "Ending Lease Financing Obligation", 90],
          [null, "Other Operating Expenses", 50], // MUST NOT pollute FAILED_SLB_FX_OTHER!
        ],
      },
    ]);
    const rReal = runSaleLeasebackAudit({ xlsxModel: await parseXlsxBytes(bReal, "reit.xlsx") });
    expect(rReal.failCount).toBe(0);
    expect(rReal.checks.some((c) => c.accountKey === "NME_EXCHANGE_GAIN_PROOF" && c.status === "PASS")).toBe(true);
    expect(rReal.checks.some((c) => c.accountKey === "SLB_RECOGNIZED_GAIN_LOSS" && c.status === "PASS")).toBe(true);
    expect(rReal.checks.some((c) => c.accountKey === "FAILED_SLB_ROLLFORWARD" && c.status === "PASS")).toBe(true);

    // RT49-06: Negative Additional Financing Liability & Negative Interest Accretion MUST fail domain guards!
    const bNeg = buildCleanXlsxBytes([
      {
        name: "NegDomain",
        rows: [
          ["ASC 842-40 Sale-Leaseback (USD in millions)", "FY 2025"],
          ["Sale Price", 120],
          ["Fair Value of Asset Sold", 100],
          ["Additional Financing Liability", -20],
          ["Beginning Failed Sale-Leaseback Financing Obligation", 100],
          ["Interest Accretion", -8],
          ["Ending Failed Sale-Leaseback Financing Obligation", 108],
        ],
      },
    ]);
    const rNeg = runSaleLeasebackAudit({ xlsxModel: await parseXlsxBytes(bNeg, "neg.xlsx") });
    expect(rNeg.checks.some((c) => c.accountKey === "SLB_OFFMKT_FINANCING_DOMAIN" && c.status === "FAIL")).toBe(true);
    expect(rNeg.checks.some((c) => c.accountKey === "FAILED_SLB_INTEREST_DOMAIN" && c.status === "FAIL")).toBe(true);
  });

  test("RT49-10: DECIMAL_ADD enforces pre-trim raw length <= 255 & < 2^53 precision ceiling", () => {
    const evalF = (f: string) =>
      evaluateFormula(f, {
        currentSheet: "RT49",
        getCellValue: () => ({ status: "OK" as const, value: null }),
      });

    expect(evalF('=DECIMAL_ADD("10000000000000000", 16)').errorCode).toBe("#NUM!");
    expect(evalF('=DECIMAL_ADD(" " & REPT("1", 254) & " ", 2)').errorCode).toBe("#VALUE!");
    expect(Number(evalF('=DECIMAL_ADD("1FFFFFFFFFFFFF", 16)').value)).toBe(9007199254740991);
  });
});
