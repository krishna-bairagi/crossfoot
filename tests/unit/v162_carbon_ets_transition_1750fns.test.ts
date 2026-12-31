import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  renderCarbonEtsTransitionMarkdown,
  runCarbonEtsTransitionAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportCarbonEtsTransitionAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("HISTORIC DOUBLE MILESTONE Crossfoot v16.2.0 — Enterprise Super-Engine #40 (Carbon Credits, EU/UK ETS & SBTi Transition) + 1,750 Canonical Functions", () => {
  const buildCleanCarbonXlsx = () =>
    buildCleanXlsxBytes([
      {
        name: "Carbon_ETS_Summary",
        rows: [
          ["Nordic Steel Group — EU ETS, CBAM & SBTi Transition Report (EUR in millions)", "FY2026"],
          ["Scope 1 Direct Emissions (tCO2e)", 1_000_000],
          ["Scope 2 Market-Based Emissions (tCO2e)", 200_000],
          ["Scope 1+2 Operational Emissions (tCO2e)", 1_200_000],
          ["Scope 3 Value-Chain Emissions (tCO2e)", 800_000],
          ["Total GHG Footprint (tCO2e)", 2_000_000],
          ["Prior Year Emissions (tCO2e)", 2_120_000],
          ["YoY Emissions Reduction (%)", 5.66],
          ["Consolidated Revenue (€M)", 4000],
          ["Carbon Intensity (tCO2e/€M)", 300.0],
          ["Verified EU ETS Emissions (tCO2e)", 1_000_000],
          ["Free EU ETS Allocation (tCO2e)", 500_000],
          ["Banked Carryover Allowances (tCO2e)", 100_000],
          ["Net Allowance Deficit (tCO2e)", 400_000],
          ["Free Allocation Coverage (%)", 50.0],
          ["Compliance Carbon Price (€/t)", 80.0],
          ["ETS Cash Compliance Liability (€M)", 32.0],
          ["Hedged Allowances (tCO2e)", 320_000],
          ["ETS Hedge Coverage (%)", 80.0],
          ["Accrued Carbon Liability Provision (€M)", 32.0],
          ["CBAM Covered Import Emissions (tCO2e)", 100_000],
          ["CBAM Origin Carbon Price (€/t)", 20.0],
          ["CBAM Border Tax Liability (€M)", 6.0],
          ["Consolidated EBITDA (€M)", 950.0],
          ["Carbon Cost % EBITDA (%)", 4.0],
          ["Retired High-Integrity Offsets (tCO2e)", 120_000],
          ["Net Reported GHG Emissions (tCO2e)", 1_880_000],
          ["Offset Reliance (%)", 6.0],
          ["Carbon Removal Share (%)", 30.0],
          ["VCM Registry Verification Rate (%)", 98.0],
        ],
      },
      {
        name: "Facility_ETS_Schedule",
        rows: [
          ["Facility", "ETS Scheme", "Verified Emissions (tCO2e)", "Free Allocation (tCO2e)", "Net Deficit (tCO2e)", "Carbon Price (€/t)", "Compliance Cost (€M)", "Hedged (%)"],
          ["Gothenburg Mill", "EU ETS", 600_000, 350_000, 250_000, 80.0, 20.0, 80.0],
          ["Rotterdam Foundry", "EU ETS", 400_000, 250_000, 150_000, 80.0, 12.0, 80.0],
          ["Total Facilities", "", 1_000_000, 600_000, 400_000, "", 32.0, ""],
        ],
      },
    ]);

  test("1. Clean Institutional EU ETS + CBAM + SBTi Workbook scores 100/100 (A+) PASS with 2-tab live-formula .xlsx export", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    const wb = await parseXlsxBytes(buildCleanCarbonXlsx(), "nordic_steel_ets_fy26.xlsx");
    const rep = runCarbonEtsTransitionAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.carbonScore).toBe(100);
    expect(rep.metrics.carbonGrade).toBe("A+");
    expect(rep.passCount).toBeGreaterThanOrEqual(24);
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.metrics.currency).toBe("EUR");
    expect(rep.facilities.length).toBe(2);
    expect(rep.metrics.etsComplianceLiability).toBe(32_000_000);
    expect(rep.metrics.cbamBorderLiability).toBe(6_000_000);

    const outBytes = exportCarbonEtsTransitionAuditXlsx(rep, {
      clientName: "Nordic Steel Group",
      engagementPeriod: "FY2026",
      preparedBy: "KB",
      reviewer: "IC",
    });
    const outWb = await parseXlsxBytes(outBytes, "carbon_out.xlsx");
    expect(outWb.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Carbon_ETS_Audit", "_Crossfoot_Carbon_Facilities"]);
    const s1 = outWb.sheets[0]!;
    expect(s1.cells.get("B10")?.evaluatedValue).toBe(rep.checks.length);
    expect(s1.cells.get("B11")?.evaluatedValue).toBe(rep.passCount);
    expect(s1.cells.get("B14")?.evaluatedValue).toBe("PASS");
    const s2 = outWb.sheets[1]!;
    expect(s2.cells.get("C4")?.formula).toBe("=SUM(C2:C3)");
    expect(s2.cells.get("G4")?.formula).toBe("=SUM(G2:G3)");
    expect(Number(s2.cells.get("G4")?.evaluatedValue)).toBeCloseTo(32_000_000, -3);

    const md = renderCarbonEtsTransitionMarkdown(rep, { clientName: "Nordic Steel Group", engagementPeriod: "FY2026", preparedBy: "KB", reviewer: "IC" });
    expect(md).toContain(`Crossfoot v${CROSSFOOT_VERSION}`);
    expect(md).toContain("- **Prepared By:** KB");
    expect(md).toContain("- **Reviewer:** IC");
  });

  test("2. Detects Emissions Growth (<0% SBTi Breach), Unhedged ETS (<25%), Under-Accrued IAS 37 Provision, >25% EBITDA Stress & >50% Greenwashing Offsets", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Carbon_Distress",
          rows: [
            ["High-Carbon Cement Co (EUR in millions)", "FY2026"],
            ["Scope 1 Direct Emissions (tCO2e)", 1_500_000],
            ["Scope 2 Market-Based Emissions (tCO2e)", 500_000],
            ["Scope 1+2 Operational Emissions (tCO2e)", 2_000_000],
            ["Total GHG Footprint (tCO2e)", 2_000_000],
            ["Prior Year Emissions (tCO2e)", 1_800_000], // Emissions GREW -> -11.11% reduction!
            ["Verified EU ETS Emissions (tCO2e)", 1_500_000],
            ["Free EU ETS Allocation (tCO2e)", 300_000],
            ["Net Allowance Deficit (tCO2e)", 1_200_000],
            ["Compliance Carbon Price (€/t)", 90.0],
            ["ETS Cash Compliance Liability (€M)", 108.0],
            ["Hedged Allowances (tCO2e)", 180_000], // 15% hedged < 25% FAIL!
            ["Accrued Carbon Liability Provision (€M)", 50.0], // Under-accrued by €58M -> FAIL!
            ["Consolidated EBITDA (€M)", 350.0], // 30.86% EBITDA burden > 25% FAIL!
            ["Retired High-Integrity Offsets (tCO2e)", 1_100_000], // 55% offset reliance > 50% Greenwashing FAIL!
            ["Carbon Removal Share (%)", 2.0], // < 5% FAIL!
            ["VCM Registry Verification Rate (%)", 65.0], // < 80% FAIL!
          ],
        },
      ]),
      "carbon_distress.xlsx",
    );
    const rep = runCarbonEtsTransitionAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "CARBON-SBTI-PACE-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "CARBON-HEDGE-COV-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "CARBON-IAS37-PROVISION-PROOF")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "CARBON-EBITDA-IMPACT-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "CARBON-OFFSET-RELIANCE-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "CARBON-REMOVAL-QUALITY-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "CARBON-REGISTRY-VERIFICATION-GATE")?.status).toBe("FAIL");
    expect(rep.metrics.carbonScore).toBeLessThanOrEqual(55);
  });

  test("3. Rejects unrelated SaaS P&L & Fund Finance Sub-Line workbooks as INCOMPLETE (zero false positives)", async () => {
    const saasWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        { name: "Income_Statement", rows: [["Acme SaaS ($M)", "FY2026"], ["ARR", 200], ["EBITDA", 45]] },
      ]),
      "saas.xlsx",
    );
    expect(runCarbonEtsTransitionAudit({ xlsxModel: saasWb }).overallStatus).toBe("INCOMPLETE");

    const subWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        { name: "SubLine_BBC", rows: [["Fund IV Sub-Line ($M)", "FY2026"], ["Uncalled Capital Commitments", 1200], ["Net Borrowing Base", 920]] },
      ]),
      "subline.xlsx",
    );
    expect(runCarbonEtsTransitionAudit({ xlsxModel: subWb }).overallStatus).toBe("INCOMPLETE");
  });

  test("4. CLI `crossfoot carbon` runs end-to-end with --out-xlsx, --out-memo, --json & strict flag isolation", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v162-cli-"));
    try {
      const inPath = join(dir, "carbon.xlsx");
      const outXlsx = join(dir, "carbon_audit.xlsx");
      const outMemo = join(dir, "carbon_memo.md");
      writeFileSync(inPath, buildCleanCarbonXlsx());
      const rc = await runCli([
        "carbon",
        inPath,
        "--min-sbti-reduction",
        "4.2",
        "--min-hedge-coverage",
        "70",
        "--max-offset-reliance",
        "10",
        "--max-carbon-ebitda",
        "5",
        "--client",
        "Nordic Steel Group",
        "--period",
        "FY2026",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--json",
        "--fail-on-red",
      ]);
      expect(rc).toBe(0);
      expect(readFileSync(outMemo, "utf-8")).toContain("Nordic Steel Group");
      const parsedOut = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "out.xlsx");
      expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Carbon_ETS_Audit", "_Crossfoot_Carbon_Facilities"]);

      const badRc = await runCli(["subline", inPath, "--min-sbti-reduction", "4.2"]);
      expect(badRc).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("5. HISTORIC 1,750 Canonical Functions: All +10 v16.2.0 Excel 365 *_ADD handlers + strict 3D/empty/non-integer/LAMBDA guards", () => {
    const ctx = {
      currentSheet: "Sheet1",
      getCellValue: (sh: string, col: number, row: number) => {
        if (sh.toLowerCase() === "sheet1" && col === 1 && row === 1) return { status: "OK" as const, value: "Eng" };
        if (sh.toLowerCase() === "sheet1" && col === 1 && row === 2) return { status: "OK" as const, value: "Sales" };
        if (sh.toLowerCase() === "sheet1" && col === 1 && row === 3) return { status: "OK" as const, value: "Eng" };
        if (sh.toLowerCase() === "sheet1" && col === 1 && row === 4) return { status: "OK" as const, value: "Ops" };
        if (sh.toLowerCase() === "sheet1" && col === 2 && row === 1) return { status: "OK" as const, value: "US" };
        if (sh.toLowerCase() === "sheet1" && col === 2 && row === 2) return { status: "OK" as const, value: "US" };
        if (sh.toLowerCase() === "sheet1" && col === 2 && row === 3) return { status: "OK" as const, value: "EU" };
        if (sh.toLowerCase() === "sheet1" && col === 2 && row === 4) return { status: "OK" as const, value: "EU" };
        if (sh.toLowerCase() === "sheet1" && col === 3 && row === 1) return { status: "OK" as const, value: 1200 };
        if (sh.toLowerCase() === "sheet1" && col === 3 && row === 2) return { status: "OK" as const, value: 850 };
        if (sh.toLowerCase() === "sheet1" && col === 3 && row === 3) return { status: "OK" as const, value: 950 };
        if (sh.toLowerCase() === "sheet1" && col === 3 && row === 4) return { status: "OK" as const, value: 400 };
        return { status: "OK" as const, value: null };
      },
    };

    expect(evaluateFormula("=LET_ADD(a,85,b,15,(a+b)*10)", ctx)).toEqual({ status: "OK", value: 1000 });
    expect(evaluateFormula('=TEXTBEFORE_ADD("EU-ETS-2026-EUA","-",2)', ctx)).toEqual({ status: "OK", value: "EU-ETS" });
    expect(evaluateFormula('=TEXTAFTER_ADD("EU-ETS-2026-EUA","-",2)', ctx)).toEqual({ status: "OK", value: "2026-EUA" });
    expect(evaluateFormula('=INDEX(TEXTSPLIT_ADD("EUA;UKA;CCA",";"),1,2)', ctx)).toEqual({ status: "OK", value: "UKA" });
    expect(evaluateFormula("=SUM(SEQUENCE_ADD(4,1,10,5))", ctx)).toEqual({ status: "OK", value: 70 });
    expect(evaluateFormula("=LAMBDA(x,ISOMITTED_ADD(x))()", ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=SUM(TRIMRANGE_ADD(C1:C6))", ctx)).toEqual({ status: "OK", value: 3400 });
    expect(evaluateFormula("=SINGLE_ADD(C2:C2)", ctx)).toEqual({ status: "OK", value: 850 });
    expect(evaluateFormula("=INDEX(GROUPBY_ADD(A1:A4,C1:C4,SUM,0,0),1,2)", ctx)).toEqual({ status: "OK", value: 2150 });
    expect(evaluateFormula("=INDEX(PIVOTBY_ADD(A1:A4,B1:B4,C1:C4,SUM,0,0,0,0),2,3)", ctx)).toEqual({ status: "OK", value: 1200 });

    // Strict guards
    expect(evaluateFormula('=TEXTBEFORE_ADD("EU-ETS","-",1.5)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=SEQUENCE_ADD(2.5,1)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=TRIMRANGE_ADD(C1:C4,1.5)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=SINGLE_ADD(C1:C4)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=TEXTSPLIT_ADD("A;B",";",,,,LAMBDA(x,x))', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LET_ADD(x,Sheet1:Sheet2!A1,x)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
  });
});
