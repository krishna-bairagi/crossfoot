import { describe, expect, test } from "bun:test";
import {
  auditColdStorageInfra,
  formatColdStorageInfraMarkdown,
  parseFinancialNumber,
} from "../../packages/core/src/index.ts";
import type { PdfExtractionResult } from "../../packages/core/src/types.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  parseCsvWorkbook,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

function evalF(formula: string) {
  return evaluateFormula(formula, {
    currentSheet: "Sheet1",
    getCellValue: () => ({ status: "OK", value: null }),
  });
}

describe("Round 196 Red-Team Regression Lock (Crossfoot v20.9.0 — 84 Super-Engines & 2,190 Canonical Functions)", () => {
  test("RT196-01: CSV [$USD]#,##0.00 keeps USD despite later EUR footnote, and [$¥-804] detects CNY", async () => {
    const csv = [
      "Lineage Logistics Cold Storage CMBS,FY2026",
      "Total Pallet Positions,250000",
      "Storage Revenue,$73920000",
      "Footnote,EU tenant uses EUR pricing",
      "Economic Occupancy (%),88.0%",
    ].join("\n");
    const wbCsv = await parseCsvWorkbook(csv, "lineage.csv");
    expect(auditColdStorageInfra(wbCsv).currency).toBe("USD");

    const wbCny = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "ColdStorage",
          rows: [
            ["Cold Storage Warehouse", "[$¥-804] #,##0"],
            ["Total Pallet Positions", 100_000],
            ["Economic Occupancy (%)", 86.0],
          ],
        },
      ]),
      "cny_cold.xlsx",
    );
    expect(auditColdStorageInfra(wbCny).currency).toBe("CNY");
  });

  test("RT196-02: Dry warehouses & negated cold-storage clauses return INCOMPLETE; underscore cold anchors match", async () => {
    for (const banner of [
      "This portfolio has no cold storage or blast freeze exposure.",
      "No cold storage, blast freeze, or refrigerated warehouse exposure.",
      "Excludes cold-storage facilities, blast freeze chambers",
      "Dry logistics REIT with zero cold storage exposure",
      "No cold_storage or ammonia refrigeration",
      "Does not include cold storage assets",
    ]) {
      const wb = await parseXlsxBytes(
        buildCleanXlsxBytes([
          {
            name: "Summary",
            rows: [
              [banner, "FY2026"],
              ["Total Pallet Positions", 100_000],
              ["Storage Revenue ($)", 50_000_000],
            ],
          },
        ]),
        "dry_neg.xlsx",
      );
      expect(auditColdStorageInfra(wb).overallStatus).toBe("INCOMPLETE");
    }

    for (const anchor of ["temperature_controlled_warehouse", "deep_freeze_warehouse", "automated_cold_bay"]) {
      const wb = await parseXlsxBytes(
        buildCleanXlsxBytes([
          {
            name: anchor,
            rows: [
              [anchor, "FY2026"],
              ["Total Pallet Positions", 100_000],
              ["Economic Occupancy (%)", 86.0],
            ],
          },
        ]),
        `${anchor}.xlsx`,
      );
      expect(auditColdStorageInfra(wb).overallStatus).toBe("PASS");
    }
  });

  test("RT196-03, RT196-04, RT196-05 & RT196-15: Tenant normalization (US Foods, Nestlé, United Foods vs United Logistics), trailing KPI preservation, 1-based PDF colIndex & exact COLD-NEG cell refs", async () => {
    const wbTen = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "ColdStorage",
          rows: [
            ["Americold Cold-Storage CMBS", "FY2026"],
            ["Tenant", "Credit Rating", "Pallet Positions", "Monthly Rent ($/pallet/mo)", "Share (%)"],
            ["US Foods Inc.", "BB", 14_000, 28, 14.0],
            ["US Foods Holding Corp.", "BB", 13_000, 28, 13.0], // Merged = 27% -> FAIL!
            ["Nestlé USA", "AA-", 8_000, 30, 8.0],
            ["Nestle North America", "AA-", 7_000, 30, 7.0], // Merged = 15%
            ["United Foods Inc.", "BBB", 10_000, 27, 10.0],
            ["United Logistics LLC", "BBB", 10_000, 27, 10.0], // Must NOT merge to 20%
            ["Total Pallet Positions", "", 100_000, "", ""],
            ["Economic Occupancy (%)", "", "", "", 88.0],
          ],
        },
      ]),
      "rt196_tenants.xlsx",
    );
    const rep = auditColdStorageInfra(wbTen);
    expect(rep.metrics.totalPalletPositions).toBe(100_000);
    expect(rep.metrics.economicOccupancyPct).toBe(88);
    expect(rep.tenants[0]?.tenantGroup).toBe("us foods");
    expect(rep.tenants[1]?.tenantGroup).toBe("us foods");
    expect(rep.tenants[2]?.tenantGroup).toBe("nestle");
    expect(rep.tenants[3]?.tenantGroup).toBe("nestle");
    expect(rep.tenants[4]?.tenantGroup).not.toBe(rep.tenants[5]?.tenantGroup);
    expect(rep.metrics.maxTenantSharePct).toBeCloseTo(27.0, 1);

    // RT196-15: COLD-NEG uses exact per-column cell refs for negative tenant fields
    const wbNeg = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "ColdStorage",
          rows: [
            ["Cold Storage CMBS", "FY2026"],
            ["Tenant", "Credit Rating", "Pallet Positions", "Monthly Rent ($/pallet/mo)", "Share (%)"],
            ["Tyson Foods", "BBB", -5000, -10, -5],
          ],
        },
      ]),
      "rt196_neg.xlsx",
    );
    const negCheck = auditColdStorageInfra(wbNeg).checks.find((c) => c.id === "COLD-NEG");
    expect(negCheck?.status).toBe("FAIL");
    expect(negCheck?.refs.map((r) => r.address)).toEqual(["C3", "D3", "E3"]);

    // RT196-04 & RT196-05: 1-based PDF colIndex without colHeader + trailing KPI after tenant rows
    const mkP = (raw: string) => parseFinancialNumber(raw) ?? parseFinancialNumber("0")!;
    const mkC = (colIndex: number, rowIndex: number, rowLabel: string, rawText: string) => ({
      id: `r${rowIndex}c${colIndex}`,
      page: 1,
      rowIndex,
      colIndex,
      rowLabel,
      colHeader: "",
      rawText,
      parsed: mkP(rawText),
      bbox: { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 },
      appliedScale: 1n,
      scaleSource: "none" as const,
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      extractionConfidence: "EXACT" as const,
    });
    const pdf: PdfExtractionResult = {
      fileName: "cs_pdf.pdf",
      sha256Hex: "0".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      allNumericCells: [],
      narrativeClaims: [],
      warnings: [],
      tables: [
        {
          id: "t1",
          page: 1,
          title: "Cold Storage Top Tenants",
          headers: ["Tenant", "Pallets", "Monthly Rent ($/pallet/mo)", "Share (%)"],
          bannerScale: 1n,
          rows: [
            {
              rowIndex: 0,
              label: "Tyson Foods",
              isTotal: false,
              isSubtotal: false,
              underlineKind: "none",
              cells: [
                mkC(1, 0, "Tyson Foods", "20,000"),
                mkC(2, 0, "Tyson Foods", "$28.00"),
                mkC(3, 0, "Tyson Foods", "20%"),
              ],
            },
            {
              rowIndex: 1,
              label: "Economic Occupancy (%)",
              isTotal: false,
              isSubtotal: false,
              underlineKind: "none",
              cells: [mkC(1, 1, "Economic Occupancy (%)", "88%")],
            },
          ],
        },
      ],
    };
    const repPdf = auditColdStorageInfra(pdf);
    expect(repPdf.tenants[0]?.palletPositions).toBe(20_000);
    expect(repPdf.tenants[0]?.monthlyRentPerPallet).toBe(28);
    expect(repPdf.tenants[0]?.sharePct).toBe(20);
    expect(repPdf.metrics.economicOccupancyPct).toBe(88);
  });

  test("RT196-06, RT196-07, RT196-08, RT196-09, RT196-10, RT196-11 & RT196-16: Precedence, CLI threshold bounds, reconciliation gaps, unit conversions, prose scale & JPY markdown", async () => {
    // RT196-06 & RT196-09: Precedence + MWh/pallet-yr + WALT months + Annual rent/pallet/yr + kWh/pallet/yr unit cell
    const wbPrec = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "ColdStorage",
          rows: [
            ["Cold Storage Portfolio (2.5 million pallets, $ in millions)", 2026],
            ["Total Pallet Positions", 250_000],
            ["Economic Occupancy Cost ($)", 1], // ignored!
            ["Economic Occupancy (%)", 88.0],
            ["Total Revenue Growth (%)", 5.0], // ignored!
            ["Avg Annual Rent ($/pallet/yr)", 336], // -> $28/mo!
            ["Storage Rent Revenue ($)", 73.92],
            ["Handling & Warehouse Services Revenue ($)", 46.08],
            ["Cold Storage Revenue ($)", 120.0], // totalRevenue = $120M
            ["Refrigeration Maintenance Expense ($)", 8.0], // facilityMaintExpense, NOT power!
            ["Refrigeration Power Expense ($)", 14.0],
            ["Power Intensity (MWh/pallet-yr)", "kWh/pallet/yr", 0.34], // MWh -> 340 kWh/pallet-yr!
            ["DSRA Coverage Ratio (x)", 8.0], // ignored as dsraMonths!
            ["Customer Contract WALT (months)", 54], // -> 4.5 yrs!
          ],
        },
      ]),
      "rt196_prec.xlsx",
    );
    const rPrec = auditColdStorageInfra(wbPrec);
    expect(rPrec.metrics.economicOccupancyPct).toBe(88);
    expect(rPrec.metrics.avgMonthlyRentPerPallet).toBeCloseTo(28, 2);
    expect(rPrec.metrics.storageRevenue).toBeCloseTo(73_920_000, 0);
    expect(rPrec.metrics.totalRevenue).toBeCloseTo(120_000_000, 0);
    expect(rPrec.metrics.facilityMaintExpense).toBeCloseTo(8_000_000, 0);
    expect(rPrec.metrics.refrigerationPowerCost).toBeCloseTo(14_000_000, 0);
    expect(rPrec.metrics.powerIntensityKwhPerPallet).toBeCloseTo(340, 1);
    expect(rPrec.metrics.dsraMonths).toBeUndefined();
    expect(rPrec.metrics.contractWaltYrs).toBeCloseTo(4.5, 2);

    // RT196-07: User-configured CLI limits must never be contradicted by hardcoded fail floors
    const wbCustom = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "ColdStorage",
          rows: [
            ["Cold Storage CMBS", "FY2026"],
            ["Total Pallet Positions", 100_000],
            ["Appraised Property Value ($)", 100_000_000],
            ["Total CMBS Debt ($)", 93_000_000], // 93% LTV
            ["Net Operating Income (NOI) ($)", 3_500_000], // 3.76% DY
            ["DSRA Months", 0.5],
          ],
        },
      ]),
      "rt196_cli_bounds.xlsx",
    );
    const rCustom = auditColdStorageInfra(wbCustom, {
      maxLtvPct: 95,
      minDebtYieldPct: 3,
      minDsraMonths: 0,
    });
    expect(rCustom.overallStatus).toBe("PASS");

    // RT196-08: Storage > Total Rev, single OpEx > Total OpEx, AFFO understatement, DSRA balance mismatch
    const wbRecon = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "ColdStorage",
          rows: [
            ["Cold Storage CMBS", "FY2026"],
            ["Storage Revenue ($)", 60_000_000],
            ["Total Cold Storage Revenue ($)", 50_000_000], // Storage > Total -> FAIL!
            ["Refrigeration Power Expense ($)", 60_000_000],
            ["Total Operating Expenses ($)", 50_000_000], // Power > Total OpEx -> FAIL!
            ["Net Operating Income (NOI) ($)", 40_000_000],
            ["Maintenance CapEx ($)", 5_000_000],
            ["AFFO ($)", 10_000_000], // $25M AFFO mismatch -> FAIL!
            ["Annual Debt Service ($)", 12_000_000],
            ["DSRA Balance ($)", 6_000_000], // 6.0 mos
            ["DSRA Months", 10.0], // 4.0 mos overstated -> FAIL!
          ],
        },
      ]),
      "rt196_recon.xlsx",
    );
    const rRecon = auditColdStorageInfra(wbRecon);
    expect(rRecon.checks.find((c) => c.id === "COLD-01B")?.status).toBe("FAIL");
    expect(rRecon.checks.find((c) => c.id === "COLD-02A")?.status).toBe("FAIL");
    expect(rRecon.checks.find((c) => c.id === "COLD-03B")?.status).toBe("FAIL");

    // RT196-10: Prose banner must NOT scale $75M -> $75T
    const wbProse = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "ColdStorage",
          rows: [
            ["Lineage Cold Storage - invested in USD millions of upgrades"],
            ["Storage Revenue ($)", 75_000_000],
          ],
        },
      ]),
      "rt196_prose.xlsx",
    );
    expect(auditColdStorageInfra(wbProse).metrics.storageRevenue).toBe(75_000_000);

    // RT196-16: JPY tenant rent zero-decimal & undefined monthly rent without "—/mo"
    const wbJpy = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "ColdStorage",
          rows: [
            ["Nichirei Cold Storage (JPY)", "FY2026"],
            ["Total Pallet Positions", 50_000],
            ["Tenant", "Credit Rating", "Pallet Positions", "Monthly Rent (JPY/pallet/mo)", "Share (%)"],
            ["Nippon Suisan", "A-", 5_000, 3150.7, 10.0],
          ],
        },
      ]),
      "rt196_jpy.xlsx",
    );
    const mdJpy = formatColdStorageInfraMarkdown(auditColdStorageInfra(wbJpy));
    expect(mdJpy).toContain("¥3,151");
    expect(mdJpy).not.toContain("—/mo");
  });

  test("RT196-12 & RT196-13: Native WEIBULL(0,1,1e-320,FALSE) returns #NUM! and COM.MICROSOFT.BETADIST/BETAINV preserve argument-order error precedence", () => {
    const wNat = evalF("=WEIBULL(0,1,1e-320,FALSE)");
    expect(wNat.status).toBe("ERROR");
    expect(wNat.errorCode).toBe("#NUM!");

    const wCom = evalF("=COM.MICROSOFT.WEIBULL(0,1,1e-320,FALSE)");
    expect(wCom.status).toBe("ERROR");
    expect(wCom.errorCode).toBe("#NUM!");

    const bd = evalF('=COM.MICROSOFT.BETADIST("abc",2,3,0,"1e309")');
    expect(bd.status).toBe("ERROR");
    expect(bd.errorCode).toBe("#VALUE!");

    const bi = evalF('=COM.MICROSOFT.BETAINV("abc",2,3,0,"1e309")');
    expect(bi.status).toBe("ERROR");
    expect(bi.errorCode).toBe("#VALUE!");
  });
});
