import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  renderGpuCloudSpvDebtMarkdown,
  runGpuCloudSpvDebtAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportGpuCloudSpvDebtAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot LANDMARK v16.7.0 — Enterprise Super-Engine #45 (Institutional AI Data-Center & NeoCloud GPU-Backed SPV Debt) + HISTORIC 1,800 Canonical Functions", () => {
  const buildCleanGpuSpvXlsx = () =>
    buildCleanXlsxBytes([
      {
        name: "GPU_SPV_Summary",
        rows: [
          ["Hyperion AI Compute SPV I LLC — 32,000 H100/B200 GPU-Backed Credit Facility (USD in millions)", "Q4 2026"],
          ["Total Deployed GPU Count", 32_000],
          ["All-In Cost per GPU ($/GPU)", 37_500],
          ["Total GPU Hardware Cost ($M)", 1200.0],
          ["GPU-Backed SPV Debt ($M)", 840.0],
          ["GPU SPV Advance Rate (%)", 70.0],
          ["GPU Useful Life (yrs)", 4.5],
          ["Terminal Residual Value (%)", 15.0],
          ["Terminal Residual Value ($M)", 180.0],
          ["Effective Compute Rate ($/GPU-Hr)", 2.50],
          ["Cluster Utilization (%)", 92.0],
          ["Take-or-Pay Contracted Coverage (%)", 88.0],
          ["Annual Compute Revenue ($M)", 644.736],
          ["Total Critical IT Power (MW)", 40.0],
          ["Data-Center PUE", 1.25],
          ["Power Rate ($/MWh)", 65.0],
          ["Annual Power Cost ($M)", 28.47],
          ["Annual Colocation & Ops Expense ($M)", 66.266],
          ["Annual GPU Cluster EBITDA ($M)", 550.0],
          ["Annual GPU SPV Debt Service ($M)", 330.0],
          ["GPU SPV DSCR (x)", 1.6667],
          ["SPV Debt Tenor (yrs)", 3.5],
          ["Take-or-Pay Contract Term (yrs)", 4.0],
          ["Largest Offtaker Concentration (%)", 42.0],
        ],
      },
      {
        name: "GPU_Cluster_Schedule",
        rows: [
          ["Cluster Name", "GPU Model", "GPU Count", "IT Power (MW)", "Hardware Cost ($M)", "Allocated Debt ($M)", "LTV (%)", "$/GPU-Hr", "Utilization (%)", "Annual Revenue ($M)"],
          ["US-East Pod 01 (Ashburn)", "NVIDIA B200", 16_000, 22.0, 640.0, 448.0, 70.0, 2.75, 92.0, 354.6048],
          ["US-West Pod 02 (Reno)", "NVIDIA H100", 16_000, 18.0, 560.0, 392.0, 70.0, 2.25, 92.0, 290.1312],
          ["Total GPU Fleet", "", 32_000, 40.0, 1200.0, 840.0, "", "", "", 644.736],
        ],
      },
    ]);

  test("1. Clean Institutional $1.2B / 32,000-GPU SPV Credit Facility scores 100/100 (A+) PASS with 2-tab live-formula .xlsx export", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    const wb = await parseXlsxBytes(buildCleanGpuSpvXlsx(), "hyperion_gpu_spv_q4_26.xlsx");
    const rep = runGpuCloudSpvDebtAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.gpuSpvScore).toBe(100);
    expect(rep.metrics.gpuSpvGrade).toBe("A+");
    expect(rep.passCount).toBeGreaterThanOrEqual(25);
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.metrics.currency).toBe("USD");
    expect(rep.clusters.length).toBe(2);
    expect(rep.metrics.gpuSpvDscrX).toBeCloseTo(1.6667, 2);

    const outBytes = exportGpuCloudSpvDebtAuditXlsx(rep, {
      clientName: "Hyperion AI Compute SPV I LLC",
      engagementPeriod: "Q4 2026",
      preparedBy: "KB",
      reviewer: "IC",
    });
    const outWb = await parseXlsxBytes(outBytes, "gpuspv_out.xlsx");
    expect(outWb.sheets.map((s) => s.name)).toEqual(["_Crossfoot_GPU_SPV_Audit", "_Crossfoot_GPU_Clusters"]);
    const s1 = outWb.sheets[0]!;
    expect(s1.cells.get("B10")?.evaluatedValue).toBe(rep.checks.length);
    expect(s1.cells.get("B11")?.evaluatedValue).toBe(rep.passCount);
    expect(s1.cells.get("B14")?.evaluatedValue).toBe("PASS");
    expect(s1.cells.get("B10")?.staleCheckStatus).toBe("OK");
    const s2 = outWb.sheets[1]!;
    expect(s2.cells.get("E4")?.formula).toBe("=SUM(E2:E3)");
    expect(s2.cells.get("F4")?.formula).toBe("=SUM(F2:F3)");
    expect(s2.cells.get("E4")?.staleCheckStatus).toBe("OK");
    expect(Number(s2.cells.get("E4")?.evaluatedValue)).toBeCloseTo(1_200_000_000, -3);

    const md = renderGpuCloudSpvDebtMarkdown(rep, {
      clientName: "Hyperion AI Compute SPV I LLC",
      engagementPeriod: "Q4 2026",
      preparedBy: "KB",
      reviewer: "IC",
    });
    expect(md).toContain(`Crossfoot v${CROSSFOOT_VERSION}`);
    expect(md).toContain("- **Prepared By:** KB");
    expect(md).toContain("- **Reviewer:** IC");
  });

  test("2. Detects >85% GPU LTV, >6yr Useful Life Manipulation, >35% Inflated Residual, <70% Utilization, <60% Take-or-Pay, PUE>1.55, DSCR<1.10x, Debt>Contract Cliff & >75% Offtaker Concentration", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "GPU_SPV_Distress",
          rows: [
            ["Aggressive NeoCloud GPU SPV ($M)", "Q4 2026"],
            ["Total GPU Hardware Cost ($M)", 500.0],
            ["GPU-Backed SPV Debt ($M)", 460.0], // 92% > 85% FAIL!
            ["GPU Useful Life (yrs)", 8.0], // > 6.0 yrs FAIL!
            ["Terminal Residual Value (%)", 45.0], // > 35% FAIL!
            ["Cluster Utilization (%)", 58.0], // < 70% FAIL!
            ["Take-or-Pay Contracted Coverage (%)", 40.0], // < 60% FAIL!
            ["Data-Center PUE", 1.72], // > 1.55 FAIL!
            ["Annual GPU Cluster EBITDA ($M)", 120.0],
            ["Annual GPU SPV Debt Service ($M)", 130.0], // 0.92x < 1.10x FAIL!
            ["SPV Debt Tenor (yrs)", 5.0],
            ["Take-or-Pay Contract Term (yrs)", 3.0], // 2yr re-contracting cliff > 1yr FAIL!
            ["Largest Offtaker Concentration (%)", 85.0], // > 75% FAIL!
          ],
        },
      ]),
      "gpuspv_distress.xlsx",
    );
    const rep = runGpuCloudSpvDebtAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "GPU-ADVANCE-LTV-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "GPU-USEFUL-LIFE-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "GPU-RESIDUAL-FLOOR-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "GPU-UTILIZATION-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "GPU-TOP-CONTRACT-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "GPU-PUE-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "GPU-DSCR-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "GPU-MATURITY-MISMATCH-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "GPU-CONCENTRATION-GATE")?.status).toBe("FAIL");
    expect(rep.metrics.gpuSpvScore).toBeLessThanOrEqual(55);
  });

  test("3. Rejects unrelated SaaS P&L & Tax-Equity Flip workbooks as INCOMPLETE (zero false positives)", async () => {
    const saasWb = await parseXlsxBytes(
      buildCleanXlsxBytes([{ name: "Income_Statement", rows: [["Acme SaaS ($M)", "FY2026"], ["ARR", 200], ["EBITDA", 45]] }]),
      "saas.xlsx",
    );
    expect(runGpuCloudSpvDebtAudit({ xlsxModel: saasWb }).overallStatus).toBe("INCOMPLETE");

    const taxEqWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        { name: "Tax_Equity_Flip", rows: [["SunMesa Solar ($M)", "Q4 2026"], ["TE Pre-Flip Tax Allocation (%)", 99], ["Total ITC Amount ($M)", 192]] },
      ]),
      "taxeq.xlsx",
    );
    expect(runGpuCloudSpvDebtAudit({ xlsxModel: taxEqWb }).overallStatus).toBe("INCOMPLETE");
  });

  test("4. CLI `crossfoot gpuspv` runs end-to-end with --out-xlsx, --out-memo, --json & strict flag isolation", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v167-cli-"));
    try {
      const inPath = join(dir, "gpuspv.xlsx");
      const outXlsx = join(dir, "gpuspv_audit.xlsx");
      const outMemo = join(dir, "gpuspv_memo.md");
      writeFileSync(inPath, buildCleanGpuSpvXlsx());
      const rc = await runCli([
        "gpuspv",
        inPath,
        "--max-gpu-ltv",
        "75%",
        "--max-useful-life",
        "5y",
        "--max-residual-pct",
        "20%",
        "--min-utilization",
        "85%",
        "--min-take-or-pay",
        "80%",
        "--max-pue",
        "1.30",
        "--min-dscr",
        "1.40x",
        "--max-offtaker-pct",
        "50%",
        "--client",
        "Hyperion AI Compute SPV I LLC",
        "--period",
        "Q4 2026",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--json",
        "--fail-on-red",
      ]);
      expect(rc).toBe(0);
      expect(readFileSync(outMemo, "utf-8")).toContain("Hyperion AI Compute SPV I LLC");
      const parsedOut = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "out.xlsx");
      expect(parsedOut.sheets[0]!.name).toBe("_Crossfoot_GPU_SPV_Audit");
      expect(parsedOut.sheets[0]!.cells.get("B14")?.evaluatedValue).toBe("PASS");

      // Strict flag isolation
      expect(await runCli(["gpuspv", inPath, "--max-dro-pct", "25"])).toBe(1);
      expect(await runCli(["taxeq", inPath, "--max-gpu-ltv", "75"])).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("5. All 10 new v16.7.0 OASIS OpenFormula COM.MICROSOFT.* handlers (HISTORIC 1,800 Canonical Functions!!) evaluate cleanly", () => {
    const data: Record<string, string | number> = {
      "1,2": "Eng", "2,2": "US", "3,2": 1200, "4,2": 2,
      "1,3": "Sales", "2,3": "US", "3,3": 850, "4,3": 3,
      "1,4": "Eng", "2,4": "EU", "3,4": 950, "4,4": 1,
      "1,5": "Ops", "2,5": "EU", "3,5": 400, "4,5": 4,
    };
    const ctx = {
      currentSheet: "Data",
      getCellValue: (s: string, col: number, row: number) => {
        if (s.toLowerCase() === "data") {
          const v = data[`${col},${row}`];
          if (v !== undefined) return { status: "OK" as const, value: v };
        }
        return { status: "OK" as const, value: null };
      },
    };
    expect(evaluateFormula("=INDEX(COM.MICROSOFT.PIVOTBY(Data!A2:A5,Data!B2:B5,Data!C2:C5,SUM,0,0,0,0),2,3)", ctx)).toEqual({ status: "OK", value: 1200 });
    expect(Number(evaluateFormula("=COM.MICROSOFT.PERCENTOF(Data!C2:C3,Data!C2:C5)", ctx).value)).toBeCloseTo(2050 / 3400, 10);
    expect(evaluateFormula('=COM.MICROSOFT.REGEXTEST("NVDA-H100-SXM5-80GB","H100-SXM[0-9]")', ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula('=COM.MICROSOFT.REGEXEXTRACT("NVDA-B200-SPV-2026","B[0-9]{3}")', ctx)).toEqual({ status: "OK", value: "B200" });
    expect(evaluateFormula('=COM.MICROSOFT.REGEXREPLACE("GPU-H100-CLUSTER","H[0-9]{3}","GB200")', ctx)).toEqual({ status: "OK", value: "GPU-GB200-CLUSTER" });
    expect(evaluateFormula("=COM.MICROSOFT.VALUETOTEXT(1800)", ctx)).toEqual({ status: "OK", value: "1800" });
    expect(evaluateFormula("=COM.MICROSOFT.ARRAYTOTEXT(Data!B2:B4)", ctx)).toEqual({ status: "OK", value: "US, US, EU" });
    expect(evaluateFormula('=COM.MICROSOFT.NUMBERVALUE("7.420,50",",",".")', ctx)).toEqual({ status: "OK", value: 7420.5 });
    expect(Number(evaluateFormula("=COM.MICROSOFT.PDURATION(0.08,10000,18000)", ctx).value)).toBeCloseTo(Math.log(1.8) / Math.log(1.08), 10);
    expect(Number(evaluateFormula("=COM.MICROSOFT.RRI(5,10000,18000)", ctx).value)).toBeCloseTo(Math.pow(1.8, 0.2) - 1, 10);
    // Strict guards
    expect(evaluateFormula("=COM.MICROSOFT.PDURATION(0.08,Data!C2:C3,18000)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.RRI(5,Data!C2:C3,18000)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
  });
});
