import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import { unzipSync, strFromU8 } from "fflate";
import {
  renderNuclearPowerStorageAuditMarkdown,
  runExecutiveDiligenceSuite,
  runNuclearPowerStorageAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportNuclearPowerStorageAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";

describe("Red-Team Round 112 Regression Suite — RT112-01..RT112-19 (ALL-TIME HISTORIC 100-PILLAR Crossfoot v12.2.0)", () => {
  test("RT112-01: Deal-Room Pillar 93 NEVER suppresses independent CRITICAL breaks (NDT/ARO, GWh×$/kWh vs B2B, Core Mix %) while still deduping genuine mathematical cascades", async () => {
    const rawBytes = buildCleanXlsxBytes([
      {
        name: "Hybrid_Independent_Fails",
        rows: [
          ["Constellation Energy — Nuclear & BESS ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Nuclear Generation Revenue", 8000],
          ["Grid BESS Storage Revenue", 2000],
          ["Other Power Revenue", 1000],
          ["Total Revenue", 12000], // Rev Mix FAIL #1 (exp 11,000)
          ["Core Nuclear Mix %", "10.0%"], // Independent FAIL #2 (even with clean 11,000 rev, 10,000/11,000 = 90.91%, NOT 10%!)
          ["BESS Deployed (GWh)", 10.0],
          ["BESS Price ($/kWh)", 250.0], // Exp 2,500 vs 2,000 -> FAIL #3
          ["Beginning BESS Backlog", 3000],
          ["New BESS Orders", 2400],
          ["Ending BESS Backlog", 3400],
          ["Book-to-Bill Ratio", 9.99], // Independent FAIL #4 (must NOT be suppressed by GWh×$/kWh fail!)
          ["Nuclear Decommissioning Trust Fair Value", 10000],
          ["Nuclear Decommissioning ARO Liability", 15000],
          ["NDT Coverage Ratio %", "50.0%"], // Independent FAIL #5 (exp 66.67%)
          ["Net Underfunded ARO", 0], // Independent FAIL #6 (exp 5,000 — must NOT be suppressed by NDT Coverage %!)
        ],
      },
    ]);
    const wb = await parseXlsxBytes(rawBytes, "hybrid_indep.xlsx");
    const dr = runExecutiveDiligenceSuite({ xlsxModel: wb });
    const p93 = dr.pillars.find((p) => p.id === "NUCLEAR_POWER_STORAGE")!;
    expect(p93.failCount).toBe(6);
    expect(p93.score).toBe(0); // All 6 are independent CRITICAL breaks -> score MUST be 0 (not 17!)
    const nucFlags = dr.redFlags.filter((f) => f.pillar === "NUCLEAR_POWER_STORAGE" && f.priority === "CRITICAL");
    expect(nucFlags.length).toBe(6);
  });

  test("RT112-02, RT112-03, RT112-04, RT112-05, RT112-09, RT112-11, RT112-12, RT112-13: 'except per MWh'/(M$) scale, small raw pcts, PDF table-qualified rowIndex, hybrid Power Backlog, leap-year 365-day warning, ex. scale preservation, (kW)/(kWh), pure SWU & billions tol", async () => {
    // 1. RT112-02: "($ millions except per MWh)" & "(M$)" preserve 1e6 scale!
    const exPerBytes = buildCleanXlsxBytes([
      {
        name: "Constellation_ExPer",
        rows: [
          ["Constellation Energy — Nuclear Fleet ($ millions except per MWh)"],
          ["Metric", "FY 2025"],
          ["Installed Nuclear Capacity (kW)", 10000000], // RT112-11: 10,000,000 kW = 10,000 MW!
          ["Nuclear Fleet Capacity Factor %", "90.0%"],
          ["Net Nuclear Generation (TWh)", 78.84],
          ["Realized Power Price ($/MWh)", 50.0],
          ["Nuclear Generation Revenue", 3942.0],
        ],
      },
    ]);
    const exPerRep = runNuclearPowerStorageAudit({ xlsxModel: await parseXlsxBytes(exPerBytes, "ceg_exper.xlsx") });
    expect(exPerRep.overallStatus).toBe("PASS");
    expect(exPerRep.schedule[0]?.installedCapacityMw).toBeCloseTo(10000, 2);

    // 2. RT112-03a: Small raw percentage-point values (0.8, 0.5 meaning 0.8%, 0.5%) NOT multiplied by 100!
    const smallPctBytes = buildCleanXlsxBytes([
      {
        name: "Fluence_SmallPct",
        rows: [
          ["Fluence Energy — Grid BESS (M$)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["BESS Deployed (kWh)", 4000000, 5000000], // RT112-11: 4M kWh = 4 GWh, 5M kWh = 5 GWh!
          ["BESS Price ($/kWh)", 250, 200],
          ["Grid BESS Storage Revenue", 1000, 1000],
          ["Total Revenue", 1000, 1000],
          ["Adj. EBITDA", 8, 5],
          ["Adj. EBITDA Margin %", 0.8, 0.5],
        ],
      },
    ]);
    const spRep = runNuclearPowerStorageAudit({ xlsxModel: await parseXlsxBytes(smallPctBytes, "fluence_small.xlsx") });
    expect(spRep.failCount).toBe(0);
    expect(spRep.schedule[0]?.adjEbitdaMarginPct).toBeCloseTo(0.8, 4);
    expect(spRep.schedule[1]?.adjEbitdaMarginPct).toBeCloseTo(0.5, 4);

    // 3. RT112-04: Hybrid Vistra with "Power Backlog" binds to Total Revenue (10,000), NOT BESS-only (2,000)!
    const vistraBytes = buildCleanXlsxBytes([
      {
        name: "Vistra_Hybrid",
        rows: [
          ["Vistra Nuclear — Power & Storage ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Nuclear Generation Revenue", 8000],
          ["Grid BESS Storage Revenue", 2000],
          ["Total Revenue", 10000],
          ["Beginning Power Backlog", 5000],
          ["New Power Orders", 12000],
          ["Ending Power Backlog", 7000],
          ["Book-to-Bill Ratio", 1.2],
        ],
      },
    ]);
    const vRep = runNuclearPowerStorageAudit({ xlsxModel: await parseXlsxBytes(vistraBytes, "vistra.xlsx") });
    expect(vRep.overallStatus).toBe("PASS");
    expect(vRep.failCount).toBe(0);

    // 4. RT112-05: Leap-year FY 2024 using 8,760 hrs emits WARNING with honest 8,760 hrs equation!
    const leapBytes = buildCleanXlsxBytes([
      {
        name: "Leap_365",
        rows: [
          ["Constellation Energy — Nuclear Fleet ($ in millions)"],
          ["Metric", "FY 2024"],
          ["Installed Nuclear Capacity (MW)", 22000],
          ["Nuclear Fleet Capacity Factor %", "94.0%"],
          ["Net Nuclear Generation (TWh)", 181.1568], // 22000 * 8760 * 0.94
        ],
      },
    ]);
    const leapRep = runNuclearPowerStorageAudit({ xlsxModel: await parseXlsxBytes(leapBytes, "leap365.xlsx") });
    const genChk = leapRep.checks.find((c) => c.kind === "NUC_FLEET_GEN_PROOF")!;
    expect(genChk.status).toBe("WARNING");
    expect(genChk.detail).toContain("8,760 hrs");

    // 5. RT112-09 & RT112-12 & RT112-13: "Cameco — ex. Inkai JV C$ in millions", pure SWU revBasis, & EDF € in billions 500M catch!
    const camecoExBytes = buildCleanXlsxBytes([
      {
        name: "Cameco_ExInkai",
        rows: [
          ["Cameco — ex. Inkai JV C$ in millions"],
          ["Metric", "FY 2025"],
          ["Uranium Volume Sold (M lbs)", 10.0],
          ["Realized Uranium Price (C$/lb)", 80.0],
          ["Uranium Fuel Revenue", 800.0],
        ],
      },
    ]);
    const camRep = runNuclearPowerStorageAudit({ xlsxModel: await parseXlsxBytes(camecoExBytes, "cameco_ex.xlsx") });
    expect(camRep.overallStatus).toBe("PASS");
    expect(camRep.metrics.currency).toBe("CAD");

    const centrusSwuBytes = buildCleanXlsxBytes([
      {
        name: "Centrus_SWU",
        rows: [
          ["Centrus Energy — SWU Enrichment ($ in millions)"],
          ["Metric", "FY 2025"],
          ["SWU Volume (M SWU)", 3.0],
          ["Realized SWU Price ($/SWU)", 150.0],
          ["SWU Enrichment Revenue", 450.0],
          ["Cost of Nuclear Fuel", 270.0], // RT112-07
          ["Gross Profit", 180.0],
          ["Gross Margin %", "40.0%"],
        ],
      },
    ]);
    const swuRep = runNuclearPowerStorageAudit({ xlsxModel: await parseXlsxBytes(centrusSwuBytes, "centrus.xlsx") });
    expect(swuRep.overallStatus).toBe("PASS");
    expect(swuRep.metrics.latestTotalRevenue).toBe(450e6);
    expect(swuRep.checks.some((c) => c.kind === "NUC_GROSS_MARGIN_PROOF" && c.unit === "PCT" && c.status === "PASS")).toBe(true);

    // RT112-13: EDF € in billions with €500M revenue misstatement MUST FAIL!
    const edfBillionsBytes = buildCleanXlsxBytes([
      {
        name: "EDF_Billions",
        rows: [
          ["EDF Nuclear — Generation Fleet (€ in billions)"],
          ["Metric", "FY 2025"],
          ["Nuclear Generation Revenue", 40.0],
          ["Other Power Revenue", 10.0],
          ["Total Revenue", 50.5], // €500M misstatement!
        ],
      },
    ]);
    const edfRep = runNuclearPowerStorageAudit({ xlsxModel: await parseXlsxBytes(edfBillionsBytes, "edf.xlsx") });
    expect(edfRep.overallStatus).toBe("FAIL");
  });

  test("RT112-03b, RT112-07, RT112-08, RT112-10: PDF table-qualified rowIndex + companion pdfDoc fallback, PTC $/MWh & Backlog Coverage guards, Sustainability-Linked Bond (SLB) not rejected", async () => {
    // 1. RT112-07 & RT112-08: SLB Green Bond not rejected; "Nuclear PTC ($/MWh)" & "Backlog Coverage (Years)" & "Nuclear Fuel & Enrichment Revenue" guarded!
    const slbBytes = buildCleanXlsxBytes([
      {
        name: "Financial_Model",
        rows: [
          ["Apex Power Holdings ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Installed Nuclear Capacity (MW)", 10000],
          ["Nuclear Fleet Capacity Factor %", "90.0%"],
          ["Net Nuclear Generation (TWh)", 78.84],
          ["Realized Power Price ($/MWh)", 50.0],
          ["Nuclear PTC ($/MWh)", 15.0], // Must NOT be misclassified as $15M PTC_ZEC_CREDITS!
          ["Nuclear Generation Revenue", 3942.0],
          ["Nuclear Fuel & Enrichment Revenue", 500.0], // Must NOT hijack SWU_REV!
          ["Backlog Coverage (Years)", 2.33], // Must NOT hijack END_BACKLOG!
          ["Nuclear Decommissioning Trust Fair Value", 5000],
          ["Nuclear Decommissioning ARO Liability", 5000],
          ["2029 Senior Notes (SLB Green Bond)", 1500], // Must NOT trigger Schlumberger oilfield rejection!
        ],
      },
    ]);
    const slbRep = runNuclearPowerStorageAudit({ xlsxModel: await parseXlsxBytes(slbBytes, "apex_slb.xlsx") });
    expect(slbRep.overallStatus).toBe("PASS");
    expect(slbRep.failCount).toBe(0);

    // 2. RT112-03b & RT112-10: Companion pdfDoc fallback when xlsxModel has 0 nuclear sheets + multi-table PDF rowIndex isolation!
    const nonNucWb = await parseXlsxBytes(
      buildCleanXlsxBytes([{ name: "SaaS", rows: [["Acme SaaS"], ["Metric", "FY 2025"], ["ARR", 100]] }]),
      "saas.xlsx",
    );
    const multiTblPdf = {
      fileName: "constellation_10k.pdf",
      pageCount: 2,
      detectedLocale: "US" as const,
      tables: [
        {
          id: "t1",
          page: 1,
          title: "Constellation Energy — Fleet Metrics",
          bannerText: "",
          headers: ["Metric", "FY 2025"],
          rows: [
            { label: "Installed Nuclear Capacity (MW)", cells: [{ rawText: "10,000", value: 10000, page: 1 }] },
            { label: "Net Nuclear Generation (TWh)", cells: [{ rawText: "82.344", value: 82.344, page: 1 }] },
            { label: "Nuclear Fleet Capacity Factor %", cells: [{ rawText: "94.0", value: 94.0, page: 1 }] }, // row 3 = points!
          ],
        },
        {
          id: "t2",
          page: 2,
          title: "Constellation Energy — Income Statement ($ in millions)",
          bannerText: "$ in millions",
          headers: ["Metric", "FY 2025"],
          rows: [
            { label: "Total Revenue", cells: [{ rawText: "10,000", value: 10000, page: 2 }] },
            { label: "Gross Profit", cells: [{ rawText: "4,200", value: 4200, page: 2 }] },
            { label: "Gross Margin %", cells: [{ rawText: "0.42", value: 0.42, page: 2 }] }, // row 3 = decimal!
          ],
        },
      ],
      rawLines: [],
      warnings: [],
    };
    const compRep = runNuclearPowerStorageAudit({
      xlsxModel: nonNucWb,
      pdfDoc: multiTblPdf as unknown as Parameters<typeof runNuclearPowerStorageAudit>[0]["pdfDoc"],
    });
    expect(compRep.overallStatus).toBe("PASS");
    expect(compRep.failCount).toBe(0);
    expect(compRep.schedule[0]?.grossMarginPct).toBeCloseTo(42.0, 2);
  });

  test("RT112-06, RT112-14, RT112-15, RT112-16, RT112-17, RT112-18, RT112-19: CLI overwrite/collision/UTF-8 guards, whitespace #VALUE! across all 9 *_ADD fns, clean negative variance in exporter, Markdown escaping, Web Studio materiality/N/A badge/100-Pillar tooltip", async () => {
    // 1. RT112-14: Whitespace-only string " " returns #VALUE! across ALL 9 single-arg v12.2.0 *_ADD functions!
    const ctx: EvalContext = { currentSheet: "S1", getCellValue: () => ({ status: "OK", value: null }) };
    for (const fn of ["ABS_ADD", "SQRT_ADD", "DEGREES_ADD", "RADIANS_ADD", "SIN_ADD", "COS_ADD", "TAN_ADD", "ASIN_ADD", "ACOS_ADD"]) {
      expect(evaluateFormula(`=${fn}(" ")`, ctx).errorCode).toBe("#VALUE!");
    }

    // 2. RT112-15 & RT112-17: Clean negative variance in exported XLSX (no leading &apos;) + Markdown pipe/newline escaping!
    const stressBytes = buildCleanXlsxBytes([
      {
        name: "Stress",
        rows: [
          ["Talen Energy — Nuclear Fleet ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Installed Nuclear Capacity (MW)", 2500],
          ["Nuclear Fleet Capacity Factor %", "82.0%"], // -6.00% variance vs 88% watch!
          ["Net Nuclear Generation (TWh)", 17.958],
        ],
      },
    ]);
    const rep = runNuclearPowerStorageAudit({ xlsxModel: await parseXlsxBytes(stressBytes, "stress.xlsx") });
    const outXlsx = exportNuclearPowerStorageAuditXlsx(rep, { clientName: "Talen" });
    const sheet1Xml = strFromU8(unzipSync(outXlsx)["xl/worksheets/sheet1.xml"]!);
    expect(sheet1Xml).toContain("<t>-6.00%</t>");
    expect(sheet1Xml).not.toContain("&apos;-6.00%");

    const md = renderNuclearPowerStorageAuditMarkdown(rep, { clientName: "Acme\n| Forged Row |" });
    expect(md).not.toContain("\n| Forged Row |");
    expect(md).toContain("Acme \\| Forged Row \\|");

    // 3. RT112-06: CLI blocks overwriting input, blocks out-xlsx === out-memo collision, rejects invalid UTF-8 CSV!
    const dir = mkdtempSync(join(tmpdir(), "cf-rt112-cli-"));
    try {
      const inPath = join(dir, "in.xlsx");
      writeFileSync(inPath, stressBytes);
      const r1 = spawnSync("bun", ["run", "packages/cli/src/index.ts", "nuclear", inPath, "--out-xlsx", inPath], {
        cwd: process.cwd(),
        encoding: "utf-8",
      });
      expect(r1.status).not.toBe(0);

      const sameOut = join(dir, "same.out");
      const r2 = spawnSync(
        "bun",
        ["run", "packages/cli/src/index.ts", "nuclear", inPath, "--out-xlsx", sameOut, "--out-memo", sameOut],
        { cwd: process.cwd(), encoding: "utf-8" },
      );
      expect(r2.status).not.toBe(0);

      const badCsv = join(dir, "bad.csv");
      writeFileSync(badCsv, new Uint8Array([0xff, 0xfe, 0x80, 0x81]));
      const r3 = spawnSync("bun", ["run", "packages/cli/src/index.ts", "nuclear", badCsv], {
        cwd: process.cwd(),
        encoding: "utf-8",
      });
      expect(r3.status).not.toBe(0);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }

    // 4. RT112-16, RT112-18, RT112-19: Web Studio #nuc-panel syncs materiality & PDF overrides, renders N/A on 0-check cards, and has 100-Pillar tooltip!
    const mainSrc = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf-8");
    const nucSection = mainSrc.slice(mainSrc.indexOf("function recomputeAndRenderNucPanel()"));
    expect(nucSection).toContain("applyTableScaleOverrides");
    expect(nucSection).toContain("state.materialityMicro");
    expect(nucSection).toContain('list.length === 0 ? "N/A"');

    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf-8");
    expect(html).toContain("Run Unified 100-Pillar Institutional IC Deal-Room Diligence Suite");
  }, 15_000);
});
