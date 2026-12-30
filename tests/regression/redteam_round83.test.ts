import { describe, expect, test } from "bun:test";
import {
  runExecutiveDiligenceSuite,
  runPackagingContainersAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportPackagingContainersAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot Round 83 Red-Team Regression Suite (RT83-01 .. RT83-16)", () => {
  test("RT83-01, RT83-02, RT83-03: Surge mill rate 1.005 (100.5%) NOT divided by 100, '10.5 t' metric tonnes NOT 1e12, EU decimal-comma '12,5%' & '2.500,75'", async () => {
    const xlsxBytes = buildCleanXlsxBytes([
      {
        name: "PKG_Surge_EU_Tonnes",
        rows: [
          ["Smurfit Westrock — Corrugated Packaging Mill Supplement (EUR in millions)"],
          ["Metric", "FY 2025"],
          ["Mill Production Volume", "10.05M tons"],
          ["Mill Nameplate Capacity", "10.0M tons"],
          ["Mill Operating Rate (%)", 1.005], // unformatted decimal surge 100.5% -> MUST NOT become 1.005%!
          ["Internal Box Plant Consumption", "8.5425M tons"],
          ["Vertical Integration Rate (%)", 0.85],
          ["Corrugated Packaging Revenue (€M)", "2.500,75"], // EU decimal comma
          ["Raw Material Cost (%)", "42,5%"], // EU decimal comma %
        ],
      },
    ]);
    const rep = runPackagingContainersAudit({ xlsxModel: await parseXlsxBytes(xlsxBytes, "rt83_01.xlsx") });
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.metrics.latestMillOperRatePct).toBeCloseTo(1.005, 4);
    expect(rep.schedule[0]?.corrugatedRev).toBeCloseTo(2500.75e6, 0);
    expect(rep.schedule[0]?.rawMatCostPct).toBeCloseTo(0.425, 4);

    // RT83-02: "10.5 t" bare metric tonne MUST NOT parse as 10.5 trillion!
    const tBytes = buildCleanXlsxBytes([
      {
        name: "SpecialtyCarton",
        rows: [
          ["Corrugated Packaging Specialty Mill"],
          ["Metric", "FY 2025"],
          ["Mill Production Volume", "10.5 t"],
          ["Mill Nameplate Capacity", "12 t"],
          ["Mill Operating Rate (%)", 10.5 / 12],
          ["Corrugated Packaging Revenue ($M)", 1],
        ],
      },
    ]);
    const tRep = runPackagingContainersAudit({ xlsxModel: await parseXlsxBytes(tBytes, "rt83_02.xlsx") });
    expect(tRep.failCount).toBe(0);
    expect(tRep.schedule[0]?.millProdTons).toBeCloseTo(10.5, 4);
    expect(tRep.schedule[0]?.millCapTons).toBeCloseTo(12, 4);
  });

  test("RT83-04 & RT83-05: Plural '(millions of tons)', MMSF×$/MSF unit-family matching & incompatible guard, Steel Mill rejected, Amcor EVOH/Ethylene-Vinyl resin accepted", async () => {
    const unitBytes = buildCleanXlsxBytes([
      {
        name: "PKG_Units_MMSF",
        rows: [
          ["Packaging Corp of America — Box & Containerboard Supplement (Dollars in Millions)"],
          ["Metric", "FY 2025"],
          ["Corrugated Box Shipments (MMSF)", 50], // 50 MMSF = 50,000 MSF
          ["Average Realized Price ($/MSF)", 200], // 50,000 * $200 = $10M
          ["Corrugated Packaging Revenue ($M)", 10],
          ["Mill Production Volume (millions of tons)", 10.2],
          ["Mill Nameplate Capacity (millions of tons)", 11.0],
          ["Mill Operating Rate (%)", 10.2 / 11.0],
        ],
      },
    ]);
    const uRep = runPackagingContainersAudit({ xlsxModel: await parseXlsxBytes(unitBytes, "rt83_04.xlsx") });
    expect(uRep.overallStatus).toBe("PASS");
    expect(uRep.schedule[0]?.millProdTons).toBeCloseTo(10.2e6, 0);
    expect(uRep.schedule[0]?.shipmentsTons).toBeCloseTo(50_000, 0);

    // Incompatible unit family (MMSF shipments vs $/ton price) skips cleanly with methodology warning instead of false FAIL
    const mismatchBytes = buildCleanXlsxBytes([
      {
        name: "PKG_UnitMismatch",
        rows: [
          ["Corrugated Packaging Supplement ($M)"],
          ["Metric", "FY 2025"],
          ["Corrugated Box Shipments (MMSF)", 50],
          ["Realized Containerboard Price ($/ton)", 900],
          ["Corrugated Packaging Revenue ($M)", 9000],
          ["Mill Production Volume (M tons)", 10],
          ["Mill Nameplate Capacity (M tons)", 11],
          ["Mill Operating Rate (%)", 10 / 11],
        ],
      },
    ]);
    const mmRep = runPackagingContainersAudit({ xlsxModel: await parseXlsxBytes(mismatchBytes, "rt83_04b.xlsx") });
    expect(mmRep.failCount).toBe(0);
    expect(mmRep.warnings.some((w) => /incompatible unit families/i.test(w))).toBe(true);

    // RT83-05: Steel Mill MUST be rejected!
    const steelBytes = buildCleanXlsxBytes([
      {
        name: "ArcelorMittal_Steel",
        rows: [
          ["ArcelorMittal — Steel Mill Operations ($M)"],
          ["Metric", "FY 2025"],
          ["Mill Production Volume (M tons)", 58],
          ["Mill Nameplate Capacity (M tons)", 70],
          ["Mill Operating Rate (%)", 58 / 70],
          ["Adjusted EBITDA ($M)", 7000],
        ],
      },
    ]);
    const steelRep = runPackagingContainersAudit({ xlsxModel: await parseXlsxBytes(steelBytes, "steel.xlsx") });
    expect(steelRep.overallStatus).toBe("INCOMPLETE");
    expect(steelRep.checks.length).toBe(0);

    // RT83-05: Amcor Flexible Plastics with "Ethylene Vinyl Resin Cost" MUST NOT be falsely rejected!
    const amcorBytes = buildCleanXlsxBytes([
      {
        name: "Amcor_Flexibles",
        rows: [
          ["Amcor plc — Flexible & Rigid Packaging ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Flexible Plastics Packaging Revenue ($M)", 10000],
          ["Beverage Can Revenue ($M)", 3500],
          ["Total Packaging Revenue ($M)", 13500],
          ["Ethylene Vinyl Resin Cost ($M)", 5400],
          ["Raw Material Cost (%)", 5400 / 13500],
        ],
      },
    ]);
    const amcorRep = runPackagingContainersAudit({ xlsxModel: await parseXlsxBytes(amcorBytes, "amcor.xlsx") });
    expect(amcorRep.overallStatus).toBe("PASS");
    expect(amcorRep.passCount).toBeGreaterThanOrEqual(2);
  });

  test("RT83-06, RT83-07, RT83-08, RT83-09, RT83-10, RT83-12: Mixed-sign SG&A, negative Cash overdraft FAIL, Pro Forma/seg COGS/CFS Cash priority, 10-K labels, multiplicative organic growth & multi-segment Unit EBITDA", async () => {
    const mixedBytes = buildCleanXlsxBytes([
      {
        name: "IP_Ball_10K",
        rows: [
          ["International Paper & Ball Corp Packaging (Dollars in Millions)"],
          ["Metric", "2024 (Audited)", "FY24/25"],
          ["Pro Forma Adjusted EBITDA ($M)", 9999, 9999], // MUST lose to real Adjusted EBITDA!
          ["Cost of sales - Corrugated ($M)", 4000, 4200], // segment COGS MUST lose to consolidated COGS!
          ["Cash and cash equivalents, beginning of period ($M)", 500, 600], // CFS beginning MUST NOT match CASH_EQUIV!
          ["Containerboard Shipments (M tons)", 10, 10],
          ["Corrugated Packaging Revenue ($M)", 9000, 9000],
          ["Metal Beverage Packaging Net Sales ($M)", 6000, 6000],
          ["Total Net Sales and Other Revenue ($M)", 15000, 15000],
          ["Price/Mix Growth (%)", 0.15, 0.15],
          ["Volume Growth (%)", 0.10, 0.10],
          ["Organic Revenue Growth (%)", 0.265, 0.265], // multiplicative (1.15 * 1.10 - 1 = 0.265)!
          ["Cost of goods sold ($M)", 10500, 10500],
          ["Gross Profit ($M)", 4500, 4500],
          ["SG&A Expenses ($M)", -2000, -2000], // mixed sign: COGS positive, SG&A negative!
          ["Depreciation, amortization and cost of timber harvested ($M)", 500, 500],
          ["Adjusted EBITDA ($M)", 3000, 3000],
          ["Adjusted EBITDA Margin (%)", 0.20, 0.20],
          ["Unit Adjusted EBITDA ($/ton)", 200, 200], // segment-scoped $200/ton vs $300/ton consolidated -> WARNING, not FAIL!
          ["Net cash provided by operations ($M)", 2400, 2400],
          ["Purchases of property, plant and equipment ($M)", 800, 800],
          ["Free Cash Flow ($M)", 1600, 1600],
          ["Total Debt and Finance Lease Obligations ($M)", 7000, 7000],
          ["Cash and cash equivalents ($M)", 1000, 1000],
          ["Net Debt ($M)", 6000, 6000],
          ["Net Debt / LTM EBITDA (x)", 2.0, 2.0],
        ],
      },
    ]);
    const rep = runPackagingContainersAudit({ xlsxModel: await parseXlsxBytes(mixedBytes, "rt83_06_10.xlsx") });
    expect(rep.failCount).toBe(0);
    expect(rep.schedule.length).toBe(2);
    expect(rep.metrics.latestAdjEbitda).toBe(3000e6);
    expect(rep.checks.some((c) => c.accountKey === "PKG_ORGANIC_GROWTH_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "PKG_EBITDA_BRIDGE_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "PKG_FCF_BRIDGE_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "PKG_NET_DEBT_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "PKG_EBITDA_PER_TON_PROOF" && c.status === "WARNING")).toBe(true);

    // RT83-06: Negative Cash / Bank Overdraft MUST emit PKG_CASH_DOMAIN_ERR FAIL (not silently Math.abs!)
    const odBytes = buildCleanXlsxBytes([
      {
        name: "OverdraftPkg",
        rows: [
          ["Corrugated Packaging Supplement ($M)"],
          ["Metric", "FY 2025"],
          ["Corrugated Packaging Revenue ($M)", 5000],
          ["Total Debt ($M)", 5000],
          ["Cash and Cash Equivalents ($M)", -1000],
          ["Net Debt ($M)", 4000],
        ],
      },
    ]);
    const odRep = runPackagingContainersAudit({ xlsxModel: await parseXlsxBytes(odBytes, "od.xlsx") });
    expect(odRep.checks.some((c) => c.accountKey === "PKG_CASH_DOMAIN_ERR" && c.status === "FAIL")).toBe(true);
  });

  test("RT83-11 & RT83-14: Pillar 64 cascade dedup single broken Total Revenue without GP row + exporter leading \\n= formula neutralization", async () => {
    const cascBytes = buildCleanXlsxBytes([
      {
        name: "PkgCascade",
        rows: [
          ["Packaging Corp — Corrugated & Containerboard ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Packaging Shipments (M tons)", 10],
          ["Realized Price ($/ton)", 1000],
          ["Corrugated Packaging Revenue ($M)", 7000],
          ["Beverage Can Revenue ($M)", 3000],
          ["Total Packaging Revenue ($M)", 10500], // Single broken cell! True sum = 10,000
          ["Cost of Revenues ($M)", 7500],
          // No Gross Profit row -> EBITDA bridge uses Total Revenue directly!
          ["SG&A Expenses ($M)", 1000],
          ["Depreciation and Amortization ($M)", 500],
          ["Adjusted EBITDA ($M)", 2000], // 10000 - 7500 - 1000 + 500 = 2000 (consistent with true sum!)
          ["Adjusted EBITDA Margin (%)", 0.20], // 2000 / 10000 = 20%
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(cascBytes, "casc.xlsx") });
    const pkgPillar = dr.pillars.find((p) => p.id === "PACKAGING_PAPER_CONTAINERS");
    expect(pkgPillar).toBeDefined();
    // Only 1 independent FAIL (PKG_REV_MIX_PROOF); PKG_SHIPMENTS_REV_PROOF, PKG_EBITDA_BRIDGE_PROOF, PKG_EBITDA_MARGIN_PROOF are all derived (-25 - 3*8 = 51)!
    expect(pkgPillar!.score).toBe(51);

    // RT83-14: Leading \n=HYPERLINK(...) neutralized in exporter
    const cleanRep = runPackagingContainersAudit({ xlsxModel: await parseXlsxBytes(cascBytes, "casc.xlsx") });
    cleanRep.checks[0]!.label = '\n=HYPERLINK("http://evil.example")';
    const outXlsx = exportPackagingContainersAuditXlsx(cleanRep);
    const parsedOut = await parseXlsxBytes(outXlsx, "inj.xlsx");
    const labelCell = Array.from(parsedOut.sheets[0]!.cells.values()).find((c) =>
      String(c.cachedValue ?? c.evaluatedValue ?? "").includes("HYPERLINK"),
    );
    expect(labelCell).toBeDefined();
    expect(String(labelCell?.cachedValue ?? labelCell?.evaluatedValue ?? "")).toMatch(/^'/);
  });

  test("RT83-13: NUMBERVALUE rejects '1,,000', SHEET/SHEETS 3D refs 'Data:S3!A1', and LINEST/TREND 1e160 scale-invariance & collinear F=#NUM!", () => {
    const sheets = ["Summary", "Data", "S2", "S3"];
    const cells: Record<string, number> = {
      "Data!A1": 1e160, "Data!A2": 2e160, "Data!A3": 3e160,
      "Data!B1": 2e160, "Data!B2": 4e160, "Data!B3": 6e160,
      "Data!C1": 1, "Data!C2": 2, "Data!C3": 3,
      "Data!D1": 0.3, "Data!D2": 0.6, "Data!D3": 0.9,
    };
    const ctx = {
      currentSheet: "Summary",
      getCellValue: (sh: string, col: number, row: number) => {
        const colL = String.fromCharCode(64 + col);
        const v = cells[`${sh}!${colL}${row}`];
        return { status: "OK" as const, value: v ?? null };
      },
      getSheetIndex: (sh: string) => {
        const idx = sheets.indexOf(sh);
        return idx >= 0 ? idx + 1 : undefined;
      },
      getSheetCount: () => sheets.length,
    };

    // NUMBERVALUE repeated / leading / trailing group separators -> #VALUE!
    expect(evaluateFormula('=LEGACY.NUMBERVALUE("1,,000")', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEGACY.NUMBERVALUE(",100")', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEGACY.NUMBERVALUE("100,")', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // SHEET & SHEETS with 3D sheet spans
    expect(evaluateFormula("=LEGACY.SHEET(Data:S3!A1)", ctx)).toEqual({ status: "OK", value: 2 });
    expect(evaluateFormula("=LEGACY.SHEETS(Data:S3!A1)", ctx)).toEqual({ status: "OK", value: 3 });
    expect(evaluateFormula("=LEGACY.SHEETS(Data:Missing!A1)", ctx)).toEqual({ status: "ERROR", errorCode: "#REF!" });
    expect(evaluateFormula("=SUM(Data:S3!A1)", ctx).status).toBe("UNSUPPORTED");

    // Scale-invariant LINEST/TREND at 1e160 (no Overflow/Infinity!)
    const bigSlope = evaluateFormula("=LEGACY.LINEST(Data!B1:B3,Data!A1:A3)", ctx);
    expect(bigSlope.status).toBe("OK");
    expect(Number(bigSlope.value)).toBeCloseTo(2, 9);

    // Exact collinear floating-point line (0.3, 0.6, 0.9) cleanly yields F=#NUM! (no 1e-32 residual noise!)
    expect(evaluateFormula("=INDEX(LEGACY.LINEST(Data!D1:D3,Data!C1:C3,TRUE,TRUE),4,1)", ctx)).toEqual({
      status: "ERROR",
      errorCode: "#NUM!",
    });
  });
});
