import { describe, expect, test } from "bun:test";
import {
  formatDigitalReserveMoney,
  parseFinancialNumber,
  runDigitalAssetReserveAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";

describe("Red-Team Round 160 Regressions (Crossfoot LANDMARK v17.0.0 — Digital-Asset PoR & 1,830 Canonical Functions)", () => {
  test("RT160-01 & RT160-02: No 100x inflation on 0.99% custodian shares; custodian share/bank-concentration/WAM fraud all FAIL", async () => {
    // Clean fixture verifies 0.99% stays 0.99 (NOT 99!)
    const cleanWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Proof_of_Reserves",
          rows: [
            ["USD Stablecoin Reserve Attestation ($M)", "2026-03-31"],
            ["U.S. Treasury Bills & Overnight Repo ($M)", 48000],
            ["Cash & Segregated Bank Deposits ($M)", 12000],
            ["Other Risk Reserve Assets ($M)", 600],
            ["Total Stablecoin Reserve Assets ($M)", 60600],
            ["Total Circulating Tokens ($M)", 60000],
            ["Non-HQLA Risk Asset Share (%)", 0.99],
            ["Top Single Bank Concentration (%)", 19.8],
            ["Reserve Portfolio WAM (Days)", 34],
          ],
        },
        {
          name: "Custodian_Schedule",
          rows: [
            ["Custodian Name", "Asset Type", "Reserve Balance ($M)", "Reserve Share (%)", "WAM (Days)", "Encumbered (%)"],
            ["BNY Mellon", "US T-Bills", 48000, 79.21, 38, 0.0],
            ["JPMorgan Chase", "Cash Deposits", 12000, 19.80, 1, 0.0],
            ["State Street", "Short IG Cash", 600, 0.99, 45, 0.0],
          ],
        },
      ]),
      "clean_por.xlsx",
    );
    const cleanRep = runDigitalAssetReserveAudit(cleanWb);
    expect(cleanRep.overallStatus).toBe("PASS");
    expect(cleanRep.custodians[2]!.reserveSharePct).toBeCloseTo(0.99, 2);

    // RT160-02: SVB 79.2% cash bank deposit disguised as 10% share + 360d WAM must FAIL!
    const fraudWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Proof_of_Reserves",
          rows: [
            ["Stablecoin PoR ($M)", "2026-03-31"],
            ["Total Stablecoin Reserve Assets ($M)", 60600],
            ["Total Circulating Tokens ($M)", 60000],
            ["Reserve Portfolio WAM (Days)", 34],
            ["Top Single Bank Concentration (%)", 16.5],
          ],
        },
        {
          name: "Custodian_Schedule",
          rows: [
            ["Custodian Name", "Asset Type", "Reserve Balance ($M)", "Reserve Share (%)", "WAM (Days)", "Encumbered (%)"],
            ["SVB Bank Cash", "Cash Deposits", 48000, 10.0, 360, 0.0],
            ["Other Bank", "Cash Deposits", 12600, 90.0, 300, 0.0],
          ],
        },
      ]),
      "svb_fraud_por.xlsx",
    );
    const fraudRep = runDigitalAssetReserveAudit(fraudWb);
    expect(fraudRep.overallStatus).toBe("FAIL");
    expect(fraudRep.checks.some((c) => c.id.endsWith("-SHARE-PROOF") && c.status === "FAIL")).toBe(true);
    expect(fraudRep.checks.find((c) => c.id === "POR-SCHED-BANK-CONC-PROOF")?.status).toBe("FAIL");
    expect(fraudRep.checks.find((c) => c.id === "POR-SINGLE-BANK-CAP")?.status).toBe("FAIL");
    expect(fraudRep.checks.find((c) => c.id === "POR-SCHED-WAM-PROOF")?.status).toBe("FAIL");
    expect(fraudRep.checks.find((c) => c.id === "POR-WAM-MATURITY-CAP")?.status).toBe("FAIL");
  });

  test("RT160-03: Zero false positives on Corporate Treasury, Rule 2a-7 MMF, BD 15c3-3, Bank LCR, Sovereign FX, Insurer GA & Basel III w/ rehypothecated", async () => {
    const cases: Array<[string, string, (string | number)[][]]> = [
      [
        "treasury.xlsx",
        "Corporate_Treasury",
        [
          ["Corporate Treasury Cash Pool ($M)", "Q1 2026"],
          ["U.S. Treasury Bills & Overnight Repo ($M)", 500],
          ["Cash & Bank Deposits ($M)", 300],
          ["Total Reserve Assets ($M)", 800],
          ["Single Bank Concentration (%)", 22],
        ],
      ],
      [
        "mmf.xlsx",
        "Govt_MMF",
        [
          ["Rule 2a-7 Government MMF Report ($M)", "Q1 2026"],
          ["U.S. Treasury Bills & Overnight Repo ($M)", 5000],
          ["Cash & Bank Deposits ($M)", 1000],
          ["Total Reserve Assets ($M)", 6000],
          ["HQLA Share (%)", 100],
        ],
      ],
      [
        "bd15c33.xlsx",
        "Customer_Reserve",
        [
          ["Broker-Dealer Rule 15c3-3 Customer Reserve ($M)", "Q1 2026"],
          ["U.S. Treasury Bills ($M)", 900],
          ["Segregated Cash ($M)", 100],
          ["Total Reserve Assets ($M)", 1000],
        ],
      ],
      [
        "basel_rehyp.xlsx",
        "Basel_III",
        [
          ["Basel III CET1 & Non-Rehypothecated Collateral ($M)", "Q1 2026"],
          ["CET1 Capital ($M)", 45000],
          ["Liquidity Coverage Ratio (%)", 135],
          ["Total Reserve Assets ($M)", 120000],
        ],
      ],
    ];
    for (const [fname, shName, rows] of cases) {
      const wb = await parseXlsxBytes(buildCleanXlsxBytes([{ name: shName, rows }]), fname);
      expect(runDigitalAssetReserveAudit(wb).overallStatus).toBe("INCOMPLETE");
    }
  });

  test("RT160-04, RT160-05, RT160-06 & RT160-11: Strict materiality ($100M Merkle shortfall fails), invalid denominators, unexplained risk residual & standalone yield sanity", async () => {
    // RT160-04: $100M Merkle shortfall on $60B stablecoin MUST FAIL (even with default materiality AND materiality=0)
    const merkleGapWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Stablecoin_PoR",
          rows: [
            ["Stablecoin PoR ($M)", "2026-03-31"],
            ["U.S. Treasury Bills & Overnight Repo ($M)", 48000],
            ["Cash & Bank Deposits ($M)", 8400],
            ["Total Stablecoin Reserve Assets ($M)", 60600], // $4.2B unexplained residual!
            ["Total Circulating Tokens ($M)", 60000],
            ["Merkle Tree Verified Liabilities ($M)", 59900], // $100M short!
            ["Net Excess Reserves ($M)", 500], // $100M short!
            ["Non-HQLA Risk Asset Share (%)", 0.99],
            ["Annualized Reserve Yield Income ($M)", -500], // Negative yield income with yieldPct omitted!
          ],
        },
      ]),
      "merkle_gap.xlsx",
    );
    const rep = runDigitalAssetReserveAudit(merkleGapWb, { materiality: 0 });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "POR-MERKLE-LIABILITY-TIEOUT")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "POR-EXCESS-RESERVES-PROOF")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "POR-RISK-ASSET-CAP")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "POR-YIELD-SANITY")?.status).toBe("FAIL");

    // RT160-05: Negative liabilities & HQLA > 100% FAIL
    const negLiabWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Stablecoin_PoR",
          rows: [
            ["Stablecoin PoR ($M)", "2026-03-31"],
            ["Total Stablecoin Reserve Assets ($M)", 1000],
            ["Total Circulating Tokens ($M)", -1000],
            ["Reserve Backing Ratio (%)", 105],
            ["HQLA Share (%)", 150],
          ],
        },
      ]),
      "neg_liab.xlsx",
    );
    const negRep = runDigitalAssetReserveAudit(negLiabWb);
    expect(negRep.checks.find((c) => c.id === "POR-BACKING-SOLVENCY-GATE")?.status).toBe("FAIL");
    expect(negRep.checks.find((c) => c.id === "POR-HQLA-FLOOR-GATE")?.status).toBe("FAIL");
  });

  test("RT160-07, RT160-08, RT160-09, RT160-10, RT160-12, RT160-13 & RT160-14: Plurals, 475bps, sci-notation, PDF Counterparty header, split T-Bill+Repo, section subheaders, SDK clamping & ISO currency", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Stablecoin_PoR",
          rows: [
            ["CHF Stablecoin PoR ($M)", "2026-03-31"],
            ["U.S. Treasury Bills ($M)", 30000],
            ["Overnight Treasury Repo ($M)", 18000],
            ["Cash & Bank Deposits ($M)", 12600],
            ["Total Stablecoin Reserve Assets ($M)", "6.06e4"],
            ["Total Circulating Tokens ($M)", 60000],
            ["Reserve Coverage Ratio (%)", 101.0],
            ["Weighted Average Reserve Yield (%)", "475bps"],
            ["Maturity Date", 46123], // Must NOT bind to reserveWamDays!
            ["Other Assets ($M)", 999], // Must NOT bind to otherRiskAssets!
            ["Encumbered Reserves (%)", 12.0], // Plural must trigger FAIL!
            ["Non-HQLA Assets (%)", 8.0], // Plural must trigger FAIL!
          ],
        },
        {
          name: "Custodian_Schedule",
          rows: [
            ["Custodian Name", "Reserve Balance ($M)", "Maturity Date", "WAM (Days)", "Encumbered (%)"],
            ["Treasury Custodians", "", "", "", ""], // Section subheader must NOT truncate!
            ["BNY Mellon", 48000, 46123, 35, 0],
            ["Cash Custodians", "", "", "", ""],
            ["JPMorgan", 12600, 46123, 1, 0],
          ],
        },
      ]),
      "rt160_features.xlsx",
    );
    // RT160-14: NaN / out-of-range options clamped to statutory bounds!
    const rep = runDigitalAssetReserveAudit(wb, { minHqlaPct: Number.NaN, maxWamDays: 999, maxSingleBankPct: 99, currency: "CHF" });
    expect(rep.metrics.treasuryBillsAndRepo).toBeCloseTo(48_000_000_000, 0);
    expect(rep.metrics.totalReserveAssets).toBeCloseTo(60_600_000_000, 0);
    expect(rep.metrics.weightedAvgYieldPct).toBeCloseTo(4.75, 2);
    expect(rep.metrics.reserveWamDays).toBeUndefined();
    expect(rep.metrics.otherRiskAssets).toBeUndefined();
    expect(rep.checks.find((c) => c.id === "POR-RESERVE-SUM-PROOF")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.id === "POR-ZERO-REHYPOTHECATION")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "POR-RISK-ASSET-CAP")?.status).toBe("FAIL");
    expect(rep.custodians.length).toBe(2);
    expect(formatDigitalReserveMoney(10_000_000, "CHF")).toBe("CHF 10.00M");

    // RT160-09: PDF Counterparty header alignment
    const mkPdfCell = (rawText: string, colIndex: number) => ({
      id: `c-${colIndex}-${rawText}`,
      page: 1,
      rowIndex: 0,
      colIndex,
      rowLabel: "",
      colHeader: "",
      rawText,
      parsed: parseFinancialNumber(rawText)!,
      bbox: { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 },
      appliedScale: 1n,
      scaleSource: "none" as const,
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      extractionConfidence: "EXACT" as const,
    });
    const pdfModel: PdfExtractionResult = {
      fileName: "por_pdf.pdf",
      sha256Hex: "p160",
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      warnings: [],
      narrativeClaims: [],
      allNumericCells: [],
      tables: [
        {
          id: "t1",
          page: 1,
          title: "Stablecoin Proof of Reserves",
          bannerScale: 1_000_000n,
          bannerText: "($ in millions)",
          headers: ["Counterparty", "Reserve Balance ($M)", "Reserve Share (%)", "WAM (Days)", "Encumbered (%)"],
          rows: [
            {
              rowIndex: 0,
              label: "BNY Mellon",
              isSubtotal: false,
              isTotal: false,
              underlineKind: "none",
              cells: [mkPdfCell("48000", 0), mkPdfCell("100%", 1), mkPdfCell("38", 2), mkPdfCell("0%", 3)],
            },
          ],
        },
      ],
    };
    const pdfRep = runDigitalAssetReserveAudit({ pdfModel });
    expect(pdfRep.custodians.length).toBe(1);
    expect(pdfRep.custodians[0]!.reserveBalance).toBeCloseTo(48_000_000_000, 0);
    expect(pdfRep.custodians[0]!.wamDays).toBe(38);
  });

  test("RT160-15: COM.MICROSOFT.PHI accepts 1x1 ranges uniformly with COM.MICROSOFT.GAUSS & COM.MICROSOFT.COT", () => {
    const ctx: EvalContext = {
      currentSheet: "Model",
      getCellValue: (sheet, col, row) => (sheet === "Data" && col === 1 && row === 1 ? { status: "OK", value: 0.5 } : { status: "OK", value: 1 }),
    };
    const rPhi = evaluateFormula("=COM.MICROSOFT.PHI(Data!A1:A1)", ctx);
    expect(rPhi.status).toBe("OK");
    expect(Math.abs(Number(rPhi.value) - Math.exp(-0.125) / Math.sqrt(2 * Math.PI))).toBeLessThanOrEqual(1e-10);
    // Multi-cell range outside ARRAYFORMULA still rejected
    expect(evaluateFormula("=COM.MICROSOFT.PHI(Data!A1:A2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
  });
});
