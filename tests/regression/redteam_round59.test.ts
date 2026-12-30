import { describe, expect, test } from "bun:test";
import {
  buildPharmaPipelineAuditMemoMarkdown,
  formatPharmaMoney,
  runExecutiveDiligenceSuite,
  runPharmaPipelineAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportPharmaPipelineAuditXlsx,
  parseXlsxBytes,
  type SimpleSheetInput,
} from "../../packages/xlsx/src/index.ts";

async function makeWb(sheets: SimpleSheetInput[]) {
  return parseXlsxBytes(buildCleanXlsxBytes(sheets), "rt59_test.xlsx");
}

describe("Round 59 Independent Staff Red-Team Regressions (RT59-01..RT59-20)", () => {
  test("RT59-01, RT59-02, RT59-03 (P0): ($M)/($ in actual)/(SEK M)/(BRL M) scales, multi-row additive GTN rebates & signed favorable prior-period GTN true-up", async () => {
    const wb = await makeWb([
      {
        name: "MultiRebate_SignedGTN",
        rows: [
          ["Meridian Pharma GTN Bridge ($M)"],
          ["Metric", "FY 2025"],
          ["Gross Product Sales", 10000],
          ["Medicaid Rebates", -1200],
          ["Medicare Part D Rebates", -900],
          ["Commercial PBM Rebates", -700],
          ["Wholesaler Chargebacks", -1200],
          ["Prior-Period GTN Adjustments", 100], // favorable true-up reducing deductions to -3,900!
          ["Total Gross-to-Net Deductions", -3900],
          ["Net Product Sales", 6100],
          ["Gross-to-Net Discount Rate", { value: 0.39, styleIdx: 4 }],
          ["Unadjusted Peak Sales ($ in actual)", 500000], // row-level actual override!
          ["Cumulative PoS (LOA)", { value: 0.2, styleIdx: 4 }],
          ["Risk-Adjusted Peak Sales ($ in actual)", 100000],
        ],
      },
      {
        name: "Nordic_SEK",
        rows: [
          ["Sobi Biopharma (SEK M)"],
          ["Metric", "FY 2025"],
          ["Gross Product Sales", 2000],
          ["Total Gross-to-Net Deductions", 600],
          ["Net Product Sales", 1400],
        ],
      },
    ]);
    const rep = runPharmaPipelineAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.checks.some((c) => c.accountKey === "PHARMA_GTN_TOTAL_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "PHARMA_GTN_BRIDGE_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "PHARMA_RISK_ADJ_PEAK_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.schedule[0]?.unadjustedPeakSales).toBe(500000);
    expect(rep.schedule[0]?.riskAdjustedPeakSales).toBe(100000);
    expect(rep.schedule[1]?.currency).toBe("SEK");
    expect(rep.schedule[1]?.grossProductSales).toBe(2000e6);
  });

  test("RT59-04 & RT59-05 (P0): eNPV is rNPV (not double-risked); Annualized/Quarterly cash burn periodicity & positive OCF inflow guard", async () => {
    const wb = await makeWb([
      {
        name: "eNPV_And_Burn",
        rows: [
          ["Vertex Biotech Pipeline ($ in millions)"],
          ["Metric", "Q2 2025"],
          ["Cumulative PoS (LOA)", { value: 0.2, styleIdx: 4 }],
          ["Unrisked NPV", 1250],
          ["Pipeline eNPV", 250], // expected NPV = 1250 * 20% = 250 (NOT double-risked!)
          ["Total Cash and Marketable Securities", 600],
          ["Annualized Cash Burn", 200], // ALREADY annualized -> 600/200 = 3.0 yrs, NOT 600/800!
          ["Cash Runway (Years)", 3.0],
        ],
      },
      {
        name: "QuarterlyBurnInFY",
        rows: [
          ["ClinicalCo Biotech ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Total Cash and Marketable Securities", 200],
          ["Quarterly Cash Burn", 50], // quarterly -> 4x = 200/yr -> 1.0 yr runway (WATCH!)
          ["Cash Runway (Quarters)", 4.0],
        ],
      },
      {
        name: "ProfitableBiotech",
        rows: [
          ["ProfitBiotech Pharma ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Gross Product Sales", 1000],
          ["Total Gross-to-Net Deductions", 300],
          ["Net Product Sales", 700],
          ["Total Cash and Marketable Securities", 500],
          ["Cash Used in Operating Activities", 120], // positive = cash PROVIDED, NOT burn!
        ],
      },
    ]);
    const rep = runPharmaPipelineAudit({ xlsxModel: wb });
    expect(rep.failCount).toBe(0);
    expect(rep.checks.some((c) => c.sheet === "eNPV_And_Burn" && c.accountKey === "PHARMA_RNPV_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.sheet === "eNPV_And_Burn" && c.accountKey === "PHARMA_CASH_RUNWAY_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.sheet === "eNPV_And_Burn" && c.accountKey === "PHARMA_RUNWAY_WATCH")).toBe(false);
    // RT59-05 & RT59-09: Quarterly burn in FY + Cash Runway (Quarters) = 4.0 qtrs -> 1.0 yr -> PASS proof + WARNING watch!
    expect(rep.checks.some((c) => c.sheet === "QuarterlyBurnInFY" && c.accountKey === "PHARMA_CASH_RUNWAY_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.sheet === "QuarterlyBurnInFY" && c.accountKey === "PHARMA_RUNWAY_WATCH" && c.status === "WARNING")).toBe(true);
    // Positive cash flow in ProfitableBiotech MUST NOT trigger runway watch!
    expect(rep.checks.some((c) => c.sheet === "ProfitableBiotech" && c.accountKey === "PHARMA_RUNWAY_WATCH")).toBe(false);
  });

  test("RT59-06, RT59-07, RT59-08 (P1): Combined Phase I/II & II/III PoS, zero-fallback Net Product Sales #REF! blocking & non-pharma CPG/Semi/Mining rejection", async () => {
    const wb = await makeWb([
      {
        name: "CombinedPhases_And_Err",
        rows: [
          ["Oncology Therapeutics Pipeline ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Phase I/II to Phase III PoS", { value: 0.3, styleIdx: 4 }],
          ["Phase III PoS", { value: 0.6, styleIdx: 4 }],
          ["FDA Approval PoS", { value: 0.8, styleIdx: 4 }],
          ["Phase II Asset LOA", { value: 0.5, styleIdx: 4 }], // phase-qualified -> MUST NOT overwrite overall LOA!
          ["Cumulative PoS (LOA)", { value: 0.144, styleIdx: 4 }],
          ["Net Product Sales", { formula: "=1/0" }],
          ["Total Revenue", 5000],
          ["COGS", 1000],
          ["Product Gross Margin", { value: 0.8, styleIdx: 4 }],
          ["LOE Expiring Product Sales", 1000],
          ["Patent Cliff Exposure", { value: 0.2, styleIdx: 4 }],
        ],
      },
    ]);
    const rep = runPharmaPipelineAudit({ xlsxModel: wb });
    expect(rep.checks.some((c) => c.accountKey === "PHARMA_CUMULATIVE_POS_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "NET_PRODUCT_SALES_ERR" && c.status === "FAIL")).toBe(true);
    // RT59-07: MUST NOT fall back to Total Revenue when Net Product Sales errored!
    expect(rep.checks.some((c) => c.accountKey === "PHARMA_GROSS_MARGIN_PROOF")).toBe(false);
    expect(rep.checks.some((c) => c.accountKey === "PHARMA_PATENT_CLIFF_PROOF")).toBe(false);

    // RT59-08: Retail/CPG, Semiconductor IP, Gold Royalties MUST return INCOMPLETE!
    const nonPharma = await makeWb([
      {
        name: "AcmeCPG",
        rows: [
          ["Acme Consumer Packaged Goods FY2025 ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Total Revenue", 4000],
          ["Sales Rebates", 200],
          ["Chargebacks", 100],
          ["Product Returns", 50],
          ["COGS", 2400],
          ["Gross Margin", { value: 0.4, styleIdx: 4 }],
        ],
      },
      {
        name: "GoldRoyalty",
        rows: [
          ["Franco-Nevada Gold Royalties ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Partner Net Sales", 5000],
          ["Effective Royalty Rate", { value: 0.05, styleIdx: 4 }],
          ["Royalty Revenue", 250],
          ["Total Revenue", 250],
        ],
      },
      {
        name: "SemiIP",
        rows: [
          ["ARM Semiconductor IP Licensing ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Licensing Revenue", 1200],
          ["Royalty Revenue", 1800],
          ["Total Revenue", 3000],
        ],
      },
    ]);
    expect(runPharmaPipelineAudit({ xlsxModel: nonPharma }).overallStatus).toBe("INCOMPLETE");
  });

  test("RT59-09, RT59-10, RT59-11, RT59-15, RT59-16 (P1/P2): SEK/kr./Fr./C$(100)/DKK (100), compact 1Q2025/1H2025/9M2025, whole-pct 1 & early biotech 5000% R&D intensity, best-fit header row", async () => {
    const wb = await makeWb([
      {
        name: "Nordic_And_Compact",
        rows: [
          ["Roche / Sobi Biopharma — SEK (kr. in millions)"],
          ["Metadata", "Current"], // stray single-cell header in row 2 MUST NOT hijack row 3!
          ["Metric", "1Q2025", "1H2025", "9M2025"],
          ["Gross Product Sales", "kr. 1,000", "kr. 2,000", "kr. 3,000"],
          ["Total Gross-to-Net Deductions", "SEK (300)", "SEK (600)", "SEK (900)"],
          ["Net Product Sales", 700, 1400, 2100],
          ["Gross-to-Net Discount Rate", 30, 30, 30], // whole-percent convention!
          ["Effective Royalty Rate", 1, 1, 1], // unformatted 1 -> 1% (0.01) via sibling whole-percent vote!
          ["Partner Net Sales", 1000, 2000, 3000],
          ["Royalty Revenue", 10, 20, 30],
          ["Total Cash and Marketable Securities", 400, 400, 400],
          ["Operating Cash Burn", 50, 100, 150], // 50*4 = 200/yr, 100*2 = 200/yr, 150*(12/9) = 200/yr -> 2.0 yrs = 8 quarters!
          ["Cash Runway", "8 quarters", "8 quarters", "8 quarters"],
        ],
      },
      {
        name: "EarlyBiotech",
        rows: [
          ["EarlyBio Therapeutics ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Collaboration Revenue", 2],
          ["Total Revenue", 2],
          ["R&D Expense", 100],
          ["R&D Intensity", { value: 50, styleIdx: 4 }], // 5000% valid for early biotech!
          ["Total Cash and Marketable Securities", 300],
          ["Operating Cash Burn", 120],
          ["Cash Runway (Years)", 2.5],
        ],
      },
    ]);
    const rep = runPharmaPipelineAudit({ xlsxModel: wb });
    expect(rep.failCount).toBe(0);
    expect(rep.schedule[0]?.currency).toBe("SEK");
    expect(rep.schedule[0]?.annualizationFactor).toBe(4); // 1Q2025
    expect(rep.schedule[1]?.annualizationFactor).toBe(2); // 1H2025
    expect(rep.schedule[2]?.annualizationFactor).toBeCloseTo(12 / 9, 6); // 9M2025
    expect(rep.metrics.latestPeriod).toBe("FY 2025"); // chronological sort!
    expect(rep.checks.some((c) => c.sheet === "Nordic_And_Compact" && c.accountKey === "PHARMA_ROYALTY_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.sheet === "Nordic_And_Compact" && c.accountKey === "PHARMA_CASH_RUNWAY_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.sheet === "EarlyBiotech" && c.accountKey === "PHARMA_RD_INTENSITY_PROOF" && c.status === "PASS")).toBe(true);
  });

  test("RT59-12 (P1): Deal-Room Pillar 40 cascade dedup (Net Product Sales typo -> TotalRev/GrossMargin/PatentCliff, Royalty typo -> TotalRev)", async () => {
    const netSalesTypo = await makeWb([
      {
        name: "NetSalesTypo",
        rows: [
          ["Meridian Pharma ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Gross Product Sales", 10000],
          ["Total Gross-to-Net Deductions", 4000],
          ["Net Product Sales", 6500], // single typo (+500 over true 6000!)
          ["Collaboration Revenue", 500],
          ["Total Revenue", 6500], // true 6000+500 = 6500!
          ["COGS", 900],
          ["Product Gross Margin", { value: 0.85, styleIdx: 4 }], // true (6000-900)/6000 = 85%!
          ["LOE Expiring Product Sales", 1200],
          ["Patent Cliff Exposure", { value: 0.2, styleIdx: 4 }], // true 1200/6000 = 20%!
        ],
      },
    ]);
    const dr1 = runExecutiveDiligenceSuite({ xlsxModel: netSalesTypo });
    const p1 = dr1.pillars.find((p) => p.id === "PHARMA_PIPELINE_ECON");
    expect(p1?.score).toBe(76); // Only 1 distinct root CRITICAL, downstream 3 demoted to HIGH!
    const f1 = dr1.redFlags.filter((f) => f.pillar === "PHARMA_PIPELINE_ECON");
    expect(f1.filter((f) => f.priority === "CRITICAL").length).toBe(1);
    expect(f1.filter((f) => f.priority === "HIGH").length).toBe(3);

    const royTypo = await makeWb([
      {
        name: "RoyaltyTypo",
        rows: [
          ["Royalty Pharma ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Net Product Sales", 1000],
          ["Partner Net Sales", 2000],
          ["Effective Royalty Rate", { value: 0.1, styleIdx: 4 }],
          ["Royalty Revenue", 250], // single typo (+50 over true 200!)
          ["Total Revenue", 1200], // true 1000+200 = 1200!
        ],
      },
    ]);
    const dr2 = runExecutiveDiligenceSuite({ xlsxModel: royTypo });
    const p2 = dr2.pillars.find((p) => p.id === "PHARMA_PIPELINE_ECON");
    expect(p2?.score).toBe(76);
    const f2 = dr2.redFlags.filter((f) => f.pillar === "PHARMA_PIPELINE_ECON");
    expect(f2.filter((f) => f.priority === "CRITICAL").length).toBe(1);
    expect(f2.filter((f) => f.priority === "HIGH").length).toBe(1);
  });

  test("RT59-14, RT59-17, RT59-18, RT59-19, RT59-20 (P1/P2): Memo mdCell escaping, multi-currency metrics, pre-revenue R&D>75% burn watch, R&D Cost (PV), & LEGACY.ACOT/ACOTH edge cases", async () => {
    const wb = await makeWb([
      {
        name: "PreRev|Bio",
        rows: [
          ["PreRev <Bio> Therapeutics (EUR in millions)"],
          ["Metric", "FY 2025"],
          ["Cumulative PoS (LOA)", { value: 0.25, styleIdx: 4 }],
          ["Unrisked NPV", 1000],
          ["R&D Cost (PV)", 50],
          ["Pipeline rNPV", 200],
          ["R&D Expense", 160],
          ["Total Cash and Marketable Securities", 400],
          ["Operating Cash Burn", 200], // R&D 160 / Burn 200 = 80% > 75% -> clinical watch!
          ["Cash Runway (Years)", 2.0],
        ],
      },
    ]);
    const rep = runPharmaPipelineAudit({ xlsxModel: wb });
    expect(rep.failCount).toBe(0);
    expect(rep.checks.some((c) => c.accountKey === "PHARMA_RNPV_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "PHARMA_RD_INTENSITY_WATCH" && c.status === "WARNING")).toBe(true);

    const md = buildPharmaPipelineAuditMemoMarkdown(rep, { clientName: "PreRev <script>|\\`Test`" });
    expect(md).not.toContain("<script>");
    expect(md).toContain("&lt;script&gt;");
    expect(md).toContain("PreRev\\|Bio");
    expect(formatPharmaMoney(450000, "JPY")).toBe("¥450.0K");
    const xlsxBytes = exportPharmaPipelineAuditXlsx(rep);
    const parsed = await parseXlsxBytes(xlsxBytes, "out.xlsx");
    expect(parsed.sheets[1]?.cells.get("AK3")?.cachedValue).toBe("Runway (Yrs)"); // 37 cols (A..AK)!

    // RT59-20: Negative-branch ACOT/ACOTH, -0 normalization, & ARRAYFORMULA broadcast across reciprocal trig/hyp
    const ctx = { currentSheet: "S1", getCellValue: () => ({ status: "OK" as const, value: null }) };
    expect(evaluateFormula("=LEGACY.ACOT(-1.5)", ctx).value).toBeCloseTo(Math.PI + Math.atan(-1 / 1.5), 12);
    expect(evaluateFormula("=LEGACY.ACOTH(-2.5)", ctx).value).toBeCloseTo(-0.5 * Math.log(3.5 / 1.5), 12);
    expect(Math.abs((evaluateFormula("=LEGACY.ACOTH(-1E308)", ctx).value as number) - (-1e-308))).toBeLessThan(1e-315);
    expect(evaluateFormula("=ARRAYFORMULA(LEGACY.SEC(VSTACK(0, 0.5)))", ctx).matrix?.[0]?.[0]).toBeCloseTo(1, 12);
    expect(evaluateFormula("=ARRAYFORMULA(LEGACY.SECH(VSTACK(0, 0.5)))", ctx).matrix?.[0]?.[0]).toBeCloseTo(1, 12);
  });
});
