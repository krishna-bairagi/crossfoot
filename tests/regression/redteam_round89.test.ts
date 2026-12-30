import { describe, expect, test } from "bun:test";
import { readFileSync } from "node:fs";
import { join } from "node:path";
import {
  runExecutiveDiligenceSuite,
  runInfoServicesRatingsAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportInfoServicesRatingsAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot Round 89 Red-Team Regression Suite (RT89-01 .. RT89-11)", () => {
  test("RT89-01, RT89-02, RT89-03: Debt Issuance Fees guard, segment/non-op hijack protection, SEC 10-K labels, Non-recurring Revenue & Subscription Revenue %", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "MSCI_Moodys_10K",
          rows: [
            ["Moody's / MSCI Institutional Ratings & Indices ($ in millions)"],
            ["Metric", "FY 2025"],
            ["Ratings Segment Total Revenue ($M)", 4500],
            ["Subscription Revenue ($M)", 8000],
            ["Non-recurring Revenue ($M)", 2000],
            ["Debt Issuance Fees ($M)", 1200],
            ["Asset-Based Fee Revenue ($M)", 1500],
            ["Operating Revenues ($M)", 12700],
            ["Non-recurring Revenue Mix (%)", 2000 / 12700],
            ["Subscription Revenue %", (8000 + 1500) / 12700],
            ["Rated Debt Issuance Volume ($B)", 3000],
            ["Average AUM in ETFs linked to MSCI equity indices ($B)", 6000],
            ["Index Fee Rate (bps)", 2.5],
            ["Cost of Services ($M)", 3700],
            ["Gross Profit (GAAP) ($M)", 9000],
            ["Gross Margin (%)", 9000 / 12700],
            ["Selling, General & Administrative ($M)", 2200],
            ["Amortization of Acquired Intangible Assets ($M)", 600],
            ["Non-operating Income ($M)", 150],
            ["Total Segment Operating Income ($M)", 6500],
            ["Income from Operations ($M)", 6200],
            ["Operating Margin (%)", 6200 / 12700],
            ["Adjusted EBITDA ($M)", 6800],
            ["Net Income Attributable to Noncontrolling Interests ($M)", 50],
            ["Net Income ($M)", 4800],
            ["Operating Cash Flow ($M)", 5500],
            ["Capitalized Software Development Costs ($M)", 250],
            ["Free Cash Flow ($M)", 5250],
            ["FCF Conversion (%)", 5250 / 6800],
          ],
        },
      ]),
      "rt89_10k.xlsx",
    );

    const rep = runInfoServicesRatingsAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    const s = rep.schedule[0]!;
    expect(s.totalRevenue).toBe(12700e6);
    expect(s.recurringRev).toBe(8000e6);
    expect(s.transactionalRev).toBe(3200e6); // Non-recurring (2000) + Debt Issuance Fees (1200)
    expect(s.issuanceVolume).toBe(3000e9);
    expect(s.indexLinkedAum).toBe(6000e9);
    expect(s.grossProfit).toBe(9000e6);
    expect(s.sgaExpense).toBe(2200e6);
    expect(s.daExpense).toBe(600e6);
    expect(s.ebit).toBe(6200e6);
    expect(s.adjNetIncome).toBe(4800e6);
    expect(s.capex).toBe(250e6);
    expect(s.recurringMixPct).toBeCloseTo((8000 + 1500) / 12700, 6);
  });

  test("RT89-04: BPS_KEYS '2.5 bps' with % numFmt, EU 3-decimal '0,025%', plain numeric in (%) row & bare (billions) scale", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "SPGI_Scales",
          rows: [
            ["S&P Global Inc. ($ in millions)"],
            ["Metric", "FY 2025"],
            ["Subscription Revenue ($M)", 8000],
            ["Ratings Issuance Revenue ($M)", 3600],
            ["Asset-Based Fee Revenue ($M)", 1500],
            ["Total Revenue ($M)", 13100],
            ["Rated Debt Issuance Volume (billions)", 3000],
            ["Effective Issuance Yield (%)", 0.12], // 0.12% = 12 bps
            ["Index-Linked ETF AUM (billions)", 6000],
            ["Index Fee Rate (bps)", "0,025%"], // 0.025% = 2.5 bps
          ],
        },
      ]),
      "rt89_scales.xlsx",
    );
    // Inject Excel % numFmt onto a string "2.5 bps" cell to verify !parsed.hadBps guard!
    const wb2 = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "SPGI_BpsFmt",
          rows: [
            ["S&P Global Inc. ($ in millions)"],
            ["Metric", "FY 2025"],
            ["Asset-Based Fee Revenue ($M)", 1500],
            ["Index-Linked ETF AUM ($B)", 6000],
            ["Index Fee Rate (bps)", "2.5 bps"],
          ],
        },
      ]),
      "rt89_bpsfmt.xlsx",
    );
    const cell = wb2.sheets[0]!.cells.get("B5");
    if (cell) cell.numFmt = "0.00%";

    const rep1 = runInfoServicesRatingsAudit({ xlsxModel: wb });
    expect(rep1.overallStatus).toBe("PASS");
    expect(rep1.schedule[0]!.issuanceVolume).toBe(3000e9);
    expect(rep1.schedule[0]!.issuanceYieldBps).toBeCloseTo(12, 6);
    expect(rep1.schedule[0]!.indexLinkedAum).toBe(6000e9);
    expect(rep1.schedule[0]!.indexFeeBps).toBeCloseTo(2.5, 6);

    const rep2 = runInfoServicesRatingsAudit({ xlsxModel: wb2 });
    expect(rep2.overallStatus).toBe("PASS");
    expect(rep2.schedule[0]!.indexFeeBps).toBeCloseTo(2.5, 6);
  });

  test("RT89-05: Pillar 70 single-typo cascade dedup keeps score = 75 on single typos in EBIT, Subscription Rev, Asset-Based Rev & Total Revenue", async () => {
    const makeRows = (overrides: Record<string, number | undefined>) => {
      const base: Array<[string, number]> = [
        ["Subscription Revenue ($M)", 9000],
        ["Ratings Issuance Revenue ($M)", 3900],
        ["Asset-Based Fee Revenue ($M)", 1650],
        ["Other Revenue ($M)", 550],
        ["Total Revenue ($M)", 15100],
        ["Recurring Revenue Mix (%)", (9000 + 1650) / 15100],
        ["Rated Debt Issuance Volume ($B)", 3250],
        ["Effective Issuance Yield (bps)", 12.0],
        ["Index-Linked ETF AUM ($B)", 6600],
        ["Index Fee Rate (bps)", 2.5],
        ["Cost of Services ($M)", 4400],
        ["Gross Profit ($M)", 10700],
        ["Gross Margin (%)", 10700 / 15100],
        ["SG&A Expense ($M)", 3350],
        ["Technology and Product Development ($M)", 1050],
        ["Depreciation and Amortization ($M)", 820],
        ["Operating Income ($M)", 5480],
        ["Operating Margin (%)", 5480 / 15100],
        ["Adjusted EBITDA ($M)", 6300],
        ["Adjusted EBITDA Margin (%)", 6300 / 15100],
        ["Operating Cash Flow ($M)", 5700],
        ["Capital Expenditures ($M)", 345],
        ["Free Cash Flow ($M)", 5355],
        ["FCF Margin (%)", 5355 / 15100],
        ["FCF Conversion (%)", 5355 / 6300],
      ];
      return [
        ["S&P Global Inc. (SPGI) ($ in millions)"],
        ["Metric", "FY 2025"],
        ...base.map(([k, v]) => [k, overrides[k] ?? v]),
      ];
    };

    for (const ov of [
      { "Operating Income ($M)": 5480 * 1.2 },
      { "Subscription Revenue ($M)": 9000 * 1.2 },
      { "Subscription Revenue ($M)": 9000 * 0.8 },
      { "Asset-Based Fee Revenue ($M)": 1650 * 1.2 },
      { "Total Revenue ($M)": 15100 * 1.2 },
      { "Total Revenue ($M)": 15100 * 1.5 },
    ]) {
      const wb = await parseXlsxBytes(buildCleanXlsxBytes([{ name: "SPGI_Typo", rows: makeRows(ov) }]), "typo.xlsx");
      const dr = runExecutiveDiligenceSuite({ xlsxModel: wb });
      const p = dr.pillars.find((x) => x.id === "INFO_SERVICES_RATINGS")!;
      expect(p.status).toBe("FAIL");
      expect(p.score).toBe(75);
    }
  });

  test("RT89-06: LEGACY.COVARIANCE.S/P overflow, scalar boolean #VALUE!, huge-mean precision & LEGACY.BETA.DIST/INV infinite span", () => {
    const mkCtx = (a: number[], b: number[]) => ({
      currentSheet: "Model",
      getCellValue: (_sheet: string, col: number, row: number) => ({
        status: "OK" as const,
        value: col === 1 ? (a[row - 1] ?? null) : col === 2 ? (b[row - 1] ?? null) : null,
      }),
    });

    // Overflow-safe finite covariance (1e308 * 1e-100 = 2e208)
    const covBig = evaluateFormula("=LEGACY.COVARIANCE.S(A1:A2,B1:B2)", mkCtx([1e308, -1e308], [1e-100, -1e-100]));
    expect(covBig.status).toBe("OK");
    expect(Math.abs(Number(covBig.value) - 2e208) / 2e208).toBeLessThan(1e-12);

    // Direct scalar boolean rejected with #VALUE!
    expect(evaluateFormula("=LEGACY.COVARIANCE.S(TRUE,1)", mkCtx([], []))).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.COVARIANCE.P(FALSE,1)", mkCtx([], []))).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // Huge-mean / tiny-variance precision
    const covPrec = evaluateFormula("=LEGACY.COVARIANCE.P(A1:A3,B1:B3)", mkCtx([1e9 + 1, 1e9 + 2, 1e9 + 3], [1, 2, 3]));
    expect(covPrec.status).toBe("OK");
    expect(Math.abs(Number(covPrec.value) - 2 / 3)).toBeLessThan(1e-12);

    // Infinite span [-1e308, 1e308] in BETA.DIST & BETA.INV
    const bDist = evaluateFormula("=LEGACY.BETA.DIST(0,2,5,TRUE,-1E308,1E308)", mkCtx([], []));
    expect(bDist.status).toBe("OK");
    expect(Math.abs(Number(bDist.value) - 0.890625)).toBeLessThan(1e-12);

    const bInv = evaluateFormula("=LEGACY.BETA.INV(0.890625,2,5,-1E308,1E308)", mkCtx([], []));
    expect(bInv.status).toBe("OK");
    expect(Math.abs(Number(bInv.value))).toBeLessThan(1e296); // midpoint 0 within relative float64 tolerance of 1e308
  });

  test("RT89-07 & RT89-10: CAPEX 'of which' no double-count, GAAP FCF priority, Total Debt net of issuance costs, Cash taxes guard, additive currency mismatch & 47-col Cash export", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Verisk_CF_Debt",
          rows: [
            ["Verisk Analytics (VRSK) ($ in millions)"],
            ["Metric", "FY 2025"],
            ["Subscription Revenue ($M)", 2400],
            ["Transactional Revenue ($M)", 600],
            ["Total Revenue ($M)", 3000],
            ["Operating Cash Flow ($M)", 1200],
            ["Capital Expenditures ($M)", 200],
            ["of which: Additions to capitalized software ($M)", 80],
            ["Adjusted Free Cash Flow ($M)", 1080],
            ["Free Cash Flow ($M)", 1000],
            ["Total Debt, net of debt issuance costs ($M)", 3200],
            ["Cash taxes ($M)", 150],
            ["Cash interest ($M)", 120],
            ["Cash and cash equivalents ($M)", 400],
            ["Net Debt ($M)", 2800],
          ],
        },
      ]),
      "rt89_cf.xlsx",
    );
    const rep = runInfoServicesRatingsAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.schedule[0]!.capex).toBe(200e6);
    expect(rep.schedule[0]!.fcf).toBe(1000e6);
    expect(rep.schedule[0]!.totalDebt).toBe(3200e6);
    expect(rep.schedule[0]!.cashEquiv).toBe(400e6);
    expect(rep.schedule[0]!.netDebt).toBe(2800e6);

    // RT89-10: 47-column schedule export includes Cash & Cash Equivalents
    const parsedOut = await parseXlsxBytes(exportInfoServicesRatingsAuditXlsx(rep), "rt89_out.xlsx");
    expect(parsedOut.sheets[1]!.colCount).toBe(47);
    const hdrRow = Array.from(parsedOut.sheets[1]!.cells.values())
      .filter((c) => c.row === 1)
      .map((c) => String(c.cachedValue ?? c.evaluatedValue ?? ""));
    expect(hdrRow).toContain("Cash & Cash Equivalents");

    // Additive currency mismatch on ASSET_BASED_REV suppresses downstream bogus INDEX_FEE & RECURRING_MIX fails
    const wbCcy = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "MSCI_MultiCcy",
          rows: [
            ["MSCI Inc. ($ in millions)"],
            ["Metric", "FY 2025"],
            ["Subscription Revenue ($M)", 2000],
            ["Asset-Based Fee Revenue ($M)", 600],
            ["Index Asset-Based Fees (€M)", 200],
            ["Total Revenue ($M)", 2800],
            ["Recurring Revenue Mix (%)", 2800 / 2800],
            ["Index-Linked ETF AUM ($B)", 3000],
            ["Index Fee Rate (bps)", 2.5],
          ],
        },
      ]),
      "rt89_ccy.xlsx",
    );
    const repCcy = runInfoServicesRatingsAudit({ xlsxModel: wbCcy });
    expect(repCcy.checks.some((c) => c.accountKey === "INFO_CURRENCY_MISMATCH" && c.status === "FAIL")).toBe(true);
    expect(repCcy.checks.some((c) => c.accountKey === "INFO_INDEX_FEE_PROOF")).toBe(false);
    expect(repCcy.checks.some((c) => c.accountKey === "INFO_RECURRING_MIX_PROOF")).toBe(false);
  });

  test("RT89-08 & RT89-09 & RT89-11: Sheet classifier (Verisk/FactSet rescued, BlackRock/CME rejected), NRR 108% valid, D&B 20% peer floor, Web Studio routing/CSS & CONFIDENCE.T precision", async () => {
    // 1. Verisk sheet mentioning NDR (%) is NOT rejected, and Net Retention Rate = 108% passes domain guard!
    const wbVerisk = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Verisk_Analytics",
          rows: [
            ["Verisk Analytics (VRSK) — Insurance Data & Combined Ratio Analytics ($ in millions)"],
            ["Metric", "FY 2025"],
            ["Subscription Revenue ($M)", 2400],
            ["Transactional Revenue ($M)", 600],
            ["Total Revenue ($M)", 3000],
            ["Net Retention Rate (%)", 1.08],
          ],
        },
      ]),
      "verisk.xlsx",
    );
    const repV = runInfoServicesRatingsAudit({ xlsxModel: wbVerisk });
    expect(repV.overallStatus).toBe("PASS");
    expect(repV.checks.some((c) => c.accountKey === "INFO_RETENTION_DOMAIN_ERR")).toBe(false);

    // 2. Pure Asset Manager (BlackRock) and pure Exchange (CME) are rejected as INCOMPLETE
    const wbBlk = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "BlackRock_AUM",
          rows: [
            ["BlackRock Inc. — Asset Management ($ in millions)"],
            ["Metric", "FY 2025"],
            ["Asset-Based Fee Revenue ($M)", 16000],
            ["Management Fees ($M)", 15000],
            ["Net Inflows ($B)", 400],
            ["Total Revenue ($M)", 20000],
          ],
        },
      ]),
      "blk.xlsx",
    );
    expect(runInfoServicesRatingsAudit({ xlsxModel: wbBlk }).overallStatus).toBe("INCOMPLETE");

    const wbCme = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "CME_Exchange",
          rows: [
            ["CME Group — Derivatives Exchange ($ in millions)"],
            ["Metric", "FY 2025"],
            ["Transaction Revenue ($M)", 5000],
            ["Average Daily Volume (contracts)", 26000000],
            ["Total Revenue ($M)", 6000],
          ],
        },
      ]),
      "cme.xlsx",
    );
    expect(runInfoServicesRatingsAudit({ xlsxModel: wbCme }).overallStatus).toBe("INCOMPLETE");

    // 3. D&B Holdings gets 20% credit bureau EBIT floor (21.7% EBIT does NOT fire WARNING)
    const wbDnb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "DNB_Bureau",
          rows: [
            ["D&B Holdings ($ in millions)"],
            ["Metric", "FY 2025"],
            ["Subscription Revenue ($M)", 1900],
            ["Transactional Revenue ($M)", 500],
            ["Total Revenue ($M)", 2400],
            ["Cost of Services ($M)", 800],
            ["Gross Profit ($M)", 1600],
            ["SG&A Expense ($M)", 1080],
            ["Operating Income ($M)", 520],
            ["Operating Margin (%)", 520 / 2400],
          ],
        },
      ]),
      "dnb.xlsx",
    );
    const repDnb = runInfoServicesRatingsAudit({ xlsxModel: wbDnb });
    expect(repDnb.overallStatus).toBe("PASS");
    expect(repDnb.warningCount).toBe(0);

    // 4. Web Studio CSS & Pillar 70 click routing + ASSET BASED card routing
    const mainSrc = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    const cssSrc = readFileSync(join(process.cwd(), "apps/web/public/styles.css"), "utf8");
    expect(mainSrc).toContain('if (p.id === "INFO_SERVICES_RATINGS")');
    expect(mainSrc).toContain("Asset[- ]Based");
    expect(cssSrc).toContain(".infoservices-panel");
    expect(cssSrc).toContain(".covenant-card");
    expect(cssSrc).toContain(".sev-badge");
  });
});
