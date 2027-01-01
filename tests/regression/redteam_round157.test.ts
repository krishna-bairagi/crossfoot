import { describe, expect, test } from "bun:test";
import { runGpuCloudSpvDebtAudit } from "../../packages/core/src/index.ts";
import { buildCleanXlsxBytes, evaluateFormula, parseXlsxBytes } from "../../packages/xlsx/src/index.ts";

describe("Red-Team Round 157 Regressions (Crossfoot LANDMARK v16.7.0 — GPU SPV Debt & HISTORIC 1,800 Canonical Functions)", () => {
  test("RT157-01: Generic Data-Center REIT & CRE Debt tables without GPU columns are rejected as INCOMPLETE", async () => {
    const reitWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Data_Center_REIT",
          rows: [
            ["Equinix-Style Colocation REIT ($M)", "Q4 2026"],
            ["Facility", "Power (MW)", "Capex ($M)", "Debt ($M)", "Annual Revenue ($M)"],
            ["SV1 Santa Clara", 25, 200, 100, 45],
            ["Total Portfolio", 25, 200, 100, 45],
          ],
        },
      ]),
      "reit.xlsx",
    );
    expect(runGpuCloudSpvDebtAudit({ xlsxModel: reitWb }).overallStatus).toBe("INCOMPLETE");

    const creWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "CRE_Debt",
          rows: [
            ["Multifamily CRE Debt ($M)", "Q4 2026"],
            ["Facility", "Capex ($M)", "Debt ($M)", "Annual Revenue ($M)"],
            ["Oak Apartments", 120, 80, 12],
            ["Total Portfolio", 120, 80, 12],
          ],
        },
      ]),
      "cre.xlsx",
    );
    expect(runGpuCloudSpvDebtAudit({ xlsxModel: creWb }).overallStatus).toBe("INCOMPLETE");
  });

  test("RT157-02, RT157-03, RT157-08, RT157-09 & RT157-11: Schedule MW headline check, per-cluster bounds, multi-table non-double-count, PUE<1 power check & phrasing aliases", async () => {
    // RT157-02: Schedule sums to 100 MW while Headline claims 40 MW -> FAIL
    const wb02 = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "GPU_SPV_Summary",
          rows: [
            ["Hyperion GPU SPV ($M)", "Q4 2026"],
            ["Total H100 GPUs", 16_000],
            ["Total GPU Hardware Cost ($M)", 600.0],
            ["GPU-Backed SPV Debt ($M)", 420.0],
            ["Total Critical IT Power (MW)", 40.0],
            ["Terminal Residual Value (% of Hardware Cost)", 15.0],
            ["Annual Power Cost ($/MWh)", 65.0],
          ],
        },
        {
          name: "GPU_Cluster_Schedule",
          rows: [
            ["Cluster Name", "GPU Count", "IT Power (MW)", "Hardware Cost ($M)", "Allocated Debt ($M)"],
            ["Pod A", 8_000, 50.0, 300.0, 210.0],
            ["Pod B", 8_000, 50.0, 300.0, 210.0],
            ["Total GPU Fleet", 16_000, 100.0, 600.0, 420.0],
          ],
        },
      ]),
      "rt157_02.xlsx",
    );
    const rep02 = runGpuCloudSpvDebtAudit({ xlsxModel: wb02 });
    expect(rep02.metrics.totalGpuCount).toBe(16_000);
    expect(rep02.metrics.residualValuePct).toBeCloseTo(15.0, 2);
    expect(rep02.metrics.powerRatePerMwh).toBeCloseTo(65.0, 2);
    expect(rep02.checks.find((c) => c.id === "GPU-SCHED-HEADLINE-MW")?.status).toBe("FAIL");
    expect(rep02.overallStatus).toBe("FAIL");

    // RT157-03: Negative IT Power MW, negative $/GPU-Hr & >100% Utilization FAIL
    const wb03 = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "GPU_Cluster_Schedule",
          rows: [
            ["Cluster Name", "GPU Count", "IT Power (MW)", "Hardware Cost ($M)", "Allocated Debt ($M)", "LTV (%)", "$/GPU-Hr", "Utilization (%)", "Annual Revenue ($M)"],
            ["Broken Pod", 1000, -50.0, 40.0, 28.0, 180.0, -2.5, 150.0, 10.0],
          ],
        },
      ]),
      "rt157_03.xlsx",
    );
    const rep03 = runGpuCloudSpvDebtAudit({ xlsxModel: wb03 });
    expect(rep03.overallStatus).toBe("FAIL");
    expect(rep03.checks.some((c) => c.id.startsWith("GPU-SCHED-NONPOS-MW-") && c.status === "FAIL")).toBe(true);
    expect(rep03.checks.some((c) => c.id.startsWith("GPU-SCHED-NONPOS-RATE-") && c.status === "FAIL")).toBe(true);
    expect(rep03.checks.some((c) => c.id.startsWith("GPU-SCHED-UTIL-RANGE-") && c.status === "FAIL")).toBe(true);
    expect(rep03.checks.some((c) => c.id.startsWith("GPU-SCHED-LTV-RANGE-") && c.status === "FAIL")).toBe(true);

    // RT157-08: Stacked multi-table schedules do not double-count against headline
    const wb08 = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "GPU_SPV_Summary",
          rows: [
            ["Hyperion GPU SPV ($M)", "Q4 2026"],
            ["Total Deployed GPU Count", 16_000],
            ["Total GPU Hardware Cost ($M)", 500.0],
            ["GPU-Backed SPV Debt ($M)", 350.0],
          ],
        },
        {
          name: "GPU_Cluster_Schedule",
          rows: [
            ["Cluster Name", "GPU Count", "Hardware Cost ($M)", "Allocated Debt ($M)"],
            ["Base Pod", 16_000, 500.0, 350.0],
            ["Total GPU Fleet", 16_000, 500.0, 350.0],
            [],
            ["Cluster Name", "GPU Count", "Hardware Cost ($M)", "Allocated Debt ($M)"],
            ["Stress Pod", 16_000, 500.0, 350.0],
            ["Total GPU Fleet", 16_000, 500.0, 350.0],
          ],
        },
      ]),
      "rt157_08.xlsx",
    );
    const rep08 = runGpuCloudSpvDebtAudit({ xlsxModel: wb08 });
    expect(rep08.overallStatus).toBe("PASS");
    expect(rep08.warnings.some((w) => w.includes("primary schedule #1"))).toBe(true);

    // RT157-09: PUE < 1.0 STILL runs GPU-POWER-COST-PROOF as FAIL
    const wb09 = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "GPU_SPV_Summary",
          rows: [
            ["Bad PUE SPV ($M)", "Q4 2026"],
            ["Total GPU Hardware Cost ($M)", 500.0],
            ["GPU-Backed SPV Debt ($M)", 350.0],
            ["Total Critical IT Power (MW)", 40.0],
            ["Data-Center PUE", 0.85],
            ["Power Rate ($/MWh)", 65.0],
            ["Annual Power Cost ($M)", 999.0],
          ],
        },
      ]),
      "rt157_09.xlsx",
    );
    const rep09 = runGpuCloudSpvDebtAudit({ xlsxModel: wb09 });
    expect(rep09.checks.find((c) => c.id === "GPU-PUE-GATE")?.status).toBe("FAIL");
    expect(rep09.checks.find((c) => c.id === "GPU-POWER-COST-PROOF")?.status).toBe("FAIL");
  });

  test("RT157-04, RT157-05, RT157-06, RT157-07 & RT157-10: NUMBERVALUE non-dot decSep, COM.MICROSOFT.* array broadcast, quantified \\p{L}+, PIVOTBY col-2 sort & REGEXREPLACE $10", () => {
    const cells: Record<string, string | number> = {
      "1,1": "B", "2,1": "Alpha", "3,1": "US", "4,1": 100,
      "1,2": "A", "2,2": "Zebra", "3,2": "US", "4,2": 200,
      "1,3": "A", "2,3": "Beta", "3,3": "US", "4,3": 300,
    };
    const ctx = {
      currentSheet: "Data",
      _arrayContext: true,
      getCellValue: (s: string, col: number, row: number) => {
        if (s.toLowerCase() === "data") {
          const v = cells[`${col},${row}`];
          if (v !== undefined) return { status: "OK" as const, value: v };
        }
        return { status: "OK" as const, value: null };
      },
    };
    // RT157-04
    expect(evaluateFormula('=COM.MICROSOFT.NUMBERVALUE("1.234",",","")', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=COM.MICROSOFT.NUMBERVALUE("1,000.5"," ",",")', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=COM.MICROSOFT.NUMBERVALUE("1.234,50",",",".")', ctx)).toEqual({ status: "OK", value: 1234.5 });
    // RT157-05: Elementwise array broadcast
    expect(evaluateFormula('=COM.MICROSOFT.REGEXTEST(Data!B1:B2,"a$")', ctx)).toEqual({
      status: "OK",
      value: true,
      matrix: [[true], [true]],
    });
    expect(evaluateFormula("=COM.MICROSOFT.NUMBERVALUE(Data!D1:D2)", ctx)).toEqual({
      status: "OK",
      value: 100,
      matrix: [[100], [200]],
    });
    // RT157-06: Quantified Unicode property escape + escaped literal \\p{L}
    expect(evaluateFormula('=COM.MICROSOFT.REGEXTEST("abc","\\p{L}+")', ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula('=COM.MICROSOFT.REGEXTEST("\\p{L}","\\\\p\\{L\\}")', ctx)).toEqual({ status: "OK", value: true });
    // RT157-07: PIVOTBY sort by 2nd row-key column (rowSortOrder = 2 -> Alpha, Beta, Zebra)
    expect(evaluateFormula("=INDEX(COM.MICROSOFT.PIVOTBY(Data!A1:B3,Data!C1:C3,Data!D1:D3,SUM,0,0,2,0),2,2)", ctx)).toEqual({
      status: "OK",
      value: "Alpha",
    });
    expect(evaluateFormula("=INDEX(COM.MICROSOFT.PIVOTBY(Data!A1:B3,Data!C1:C3,Data!D1:D3,SUM,0,0,2,0),4,2)", ctx)).toEqual({
      status: "OK",
      value: "Zebra",
    });
    // RT157-10: REGEXREPLACE $10 with <10 groups expands group 1 + literal "0"
    expect(evaluateFormula('=COM.MICROSOFT.REGEXREPLACE("foo1bar","(foo)([0-9])","$10")', ctx)).toEqual({
      status: "OK",
      value: "foo0bar",
    });
  });
});
