import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  renderPharmaRoyaltyRnpvMarkdown,
  runPharmaRoyaltyRnpvAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportPharmaRoyaltyRnpvAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v16.5.0 — Enterprise Super-Engine #43 (Institutional Pharma & Biotech Royalty Financing, Drug Pipeline rNPV & Patent Cliff LOE) + 1,780 Canonical Functions", () => {
  const buildCleanRoyaltyXlsx = () =>
    buildCleanXlsxBytes([
      {
        name: "Pharma_Royalty_Summary",
        rows: [
          ["Helix Oncology Therapeutics — Synthetic Royalty Financing & Pipeline rNPV Certificate (USD in millions)", "Q3 2026"],
          ["Net Product Sales ($M)", 800.0],
          ["Royalty Rate (%)", 7.5],
          ["Annual Royalty Payment ($M)", 60.0],
          ["Upfront Purchase Price ($M)", 375.0],
          ["Royalty Cap Multiple (x)", 2.0],
          ["Cumulative Royalty Cap ($M)", 750.0],
          ["Cumulative Royalties Paid ($M)", 150.0],
          ["Remaining Cap Headroom ($M)", 600.0],
          ["Royalty Cash Yield (%)", 16.0],
          ["Annual Royalty Debt Service ($M)", 30.0],
          ["Royalty DSCR (x)", 2.0],
          ["Phase I PoS (%)", 60.0],
          ["Phase II PoS (%)", 50.0],
          ["Phase III PoS (%)", 70.0],
          ["NDA / BLA Approval PoS (%)", 90.0],
          ["Cumulative PoS (%)", 18.9],
          ["Unadjusted Peak Sales ($M)", 2000.0],
          ["Risk-Adjusted Peak Sales ($M)", 378.0],
          ["Unadjusted Commercial NPV ($M)", 3600.0],
          ["Risk-Adjusted R&D Cost ($M)", 60.4],
          ["Pipeline rNPV ($M)", 620.0],
          ["rNPV-to-Upfront Coverage (x)", 1.6533],
          ["Remaining Patent Exclusivity (yrs)", 10.5],
          ["Post-LOE Erosion (%)", 55.0],
          ["Biotech Unrestricted Cash ($M)", 240.0],
          ["Monthly Cash Burn ($M)", 8.0],
          ["Cash Runway (months)", 30.0],
        ],
      },
      {
        name: "Drug_Pipeline_Schedule",
        rows: [
          ["Drug Asset", "Clinical Stage", "Unadjusted Peak Sales ($M)", "PoS (%)", "Risk-Adjusted Peak Sales ($M)", "Royalty Rate (%)", "Annual Royalty ($M)", "Asset rNPV ($M)", "LOE (yrs)"],
          ["HLX-101 (Oncology)", "Approved", 1000.0, 100.0, 1000.0, 4.0, 40.0, 350.0, 11.0],
          ["HLX-204 (Immunology)", "Phase III", 600.0, 50.0, 300.0, 5.0, 15.0, 180.0, 10.0],
          ["HLX-309 (Rare Disease)", "Phase II", 400.0, 25.0, 100.0, 5.0, 5.0, 90.0, 12.5],
          ["Total Pipeline", "", 2000.0, "", 1400.0, "", 60.0, 620.0, ""],
        ],
      },
    ]);

  test("1. Clean Institutional $375M Pharma Synthetic Royalty & Pipeline rNPV Model scores 100/100 (A+) PASS with 2-tab live-formula .xlsx export", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    const wb = await parseXlsxBytes(buildCleanRoyaltyXlsx(), "helix_oncology_royalty_q3_26.xlsx");
    const rep = runPharmaRoyaltyRnpvAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.royaltyScore).toBe(100);
    expect(rep.metrics.royaltyGrade).toBe("A+");
    expect(rep.passCount).toBeGreaterThanOrEqual(24);
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.metrics.currency).toBe("USD");
    expect(rep.drugs.length).toBe(3);
    expect(rep.metrics.cumulativePosPct).toBeCloseTo(18.9, 1);

    const outBytes = exportPharmaRoyaltyRnpvAuditXlsx(rep, {
      clientName: "Helix Oncology Therapeutics",
      engagementPeriod: "Q3 2026",
      preparedBy: "KB",
      reviewer: "IC",
    });
    const outWb = await parseXlsxBytes(outBytes, "royalty_out.xlsx");
    expect(outWb.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Pharma_Royalty_Audit", "_Crossfoot_Drug_Pipeline"]);
    const s1 = outWb.sheets[0]!;
    expect(s1.cells.get("B10")?.evaluatedValue).toBe(rep.checks.length);
    expect(s1.cells.get("B11")?.evaluatedValue).toBe(rep.passCount);
    expect(s1.cells.get("B14")?.evaluatedValue).toBe("PASS");
    expect(s1.cells.get("B10")?.staleCheckStatus).toBe("OK");
    const s2 = outWb.sheets[1]!;
    expect(s2.cells.get("G5")?.formula).toBe("=SUM(G2:G4)");
    expect(s2.cells.get("H5")?.formula).toBe("=SUM(H2:H4)");
    expect(s2.cells.get("H5")?.staleCheckStatus).toBe("OK");
    expect(Number(s2.cells.get("H5")?.evaluatedValue)).toBeCloseTo(620_000_000, -3);

    const md = renderPharmaRoyaltyRnpvMarkdown(rep, {
      clientName: "Helix Oncology Therapeutics",
      engagementPeriod: "Q3 2026",
      preparedBy: "KB",
      reviewer: "IC",
    });
    expect(md).toContain(`Crossfoot v${CROSSFOOT_VERSION}`);
    expect(md).toContain("- **Prepared By:** KB");
    expect(md).toContain("- **Reviewer:** IC");
  });

  test("2. Detects Sub-Floor Royalty Yield (<6%), RDSCR Breach (<1.10x), Underwater rNPV Coverage (<1.00x), Imminent Patent Cliff (<3 yrs), >85% LOE Erosion & <12 mo Biotech Runway", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Royalty_Distress",
          rows: [
            ["Distressed Biotech Royalty Trust ($M)", "Q3 2026"],
            ["Net Product Sales ($M)", 200.0],
            ["Royalty Rate (%)", 5.0],
            ["Annual Royalty Payment ($M)", 10.0],
            ["Upfront Purchase Price ($M)", 250.0], // 4.0% cash yield < 6.0% FAIL!
            ["Annual Royalty Debt Service ($M)", 12.0], // 0.83x RDSCR < 1.10x FAIL!
            ["Pipeline rNPV ($M)", 180.0], // 0.72x rNPV coverage < 1.00x FAIL!
            ["Remaining Patent Exclusivity (yrs)", 2.0], // < 3.0 yrs FAIL!
            ["Post-LOE Erosion (%)", 92.0], // > 85.0% FAIL!
            ["Biotech Unrestricted Cash ($M)", 48.0],
            ["Monthly Cash Burn ($M)", 6.0], // 8.0 mos < 12.0 mos FAIL!
          ],
        },
      ]),
      "royalty_distress.xlsx",
    );
    const rep = runPharmaRoyaltyRnpvAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "PHARMA-YIELD-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "PHARMA-RDSCR-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "PHARMA-RNPV-COV-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "PHARMA-LOE-RUNWAY-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "PHARMA-LOE-EROSION-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "PHARMA-RUNWAY-GATE")?.status).toBe("FAIL");
    expect(rep.metrics.royaltyScore).toBeLessThanOrEqual(55);
  });

  test("3. Rejects unrelated SaaS P&L & Maritime Shipping workbooks as INCOMPLETE (zero false positives)", async () => {
    const saasWb = await parseXlsxBytes(
      buildCleanXlsxBytes([{ name: "Income_Statement", rows: [["Acme SaaS ($M)", "FY2026"], ["ARR", 200], ["EBITDA", 45]] }]),
      "saas.xlsx",
    );
    expect(runPharmaRoyaltyRnpvAudit({ xlsxModel: saasWb }).overallStatus).toBe("INCOMPLETE");

    const shipWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        { name: "Fleet_Debt_Summary", rows: [["Nordic Tankers ($M)", "Q3 2026"], ["Fleet Market Value ($M)", 240], ["Total Ship Mortgage Debt ($M)", 144]] },
      ]),
      "ship.xlsx",
    );
    expect(runPharmaRoyaltyRnpvAudit({ xlsxModel: shipWb }).overallStatus).toBe("INCOMPLETE");
  });

  test("4. CLI `crossfoot royalty` runs end-to-end with --out-xlsx, --out-memo, --json & strict flag isolation", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v165-cli-"));
    try {
      const inPath = join(dir, "royalty.xlsx");
      const outXlsx = join(dir, "royalty_audit.xlsx");
      const outMemo = join(dir, "royalty_memo.md");
      writeFileSync(inPath, buildCleanRoyaltyXlsx());
      const rc = await runCli([
        "royalty",
        inPath,
        "--min-royalty-yield",
        "12",
        "--min-rdscr",
        "1.6",
        "--min-rnpv-coverage",
        "1.4",
        "--min-loe-years",
        "8",
        "--min-runway-months",
        "24",
        "--client",
        "Helix Oncology Therapeutics",
        "--period",
        "Q3 2026",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--json",
        "--fail-on-red",
      ]);
      expect(rc).toBe(0);
      expect(readFileSync(outMemo, "utf-8")).toContain("Helix Oncology Therapeutics");
      const parsedOut = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "out.xlsx");
      expect(parsedOut.sheets[0]!.name).toBe("_Crossfoot_Pharma_Royalty_Audit");
      expect(parsedOut.sheets[0]!.cells.get("B14")?.evaluatedValue).toBe("PASS");

      // Strict flag isolation: shipping-only flag rejected on royalty, royalty-only flag rejected on shipping
      expect(await runCli(["royalty", inPath, "--min-acr", "130"])).toBe(1);
      expect(await runCli(["shipping", inPath, "--min-rnpv-coverage", "1.4"])).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("5. All 10 new v16.5.0 OASIS OpenFormula COM.MICROSOFT.* Excel 365 handlers (1,780 Canonical Functions!) evaluate cleanly", () => {
    const data: Record<string, string | number> = {
      "1,2": "Eng", "2,2": "US", "3,2": 1200, "4,2": 2,
      "1,3": "Sales", "2,3": "US", "3,3": 850, "4,3": 3,
      "1,4": "Eng", "2,4": "EU", "3,4": 950, "4,4": 1,
      "1,5": "Ops", "2,5": "US", "3,5": 400, "4,5": 4,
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
    expect(evaluateFormula('=SUM(COM.MICROSOFT.FILTER(Data!C2:C5,Data!B2:B5="US"))', ctx)).toEqual({ status: "OK", value: 2450 });
    expect(evaluateFormula("=COUNTA(COM.MICROSOFT.UNIQUE(Data!A2:A5))", ctx)).toEqual({ status: "OK", value: 3 });
    expect(evaluateFormula("=INDEX(COM.MICROSOFT.SORT(Data!C2:C5),3,1)", ctx)).toEqual({ status: "OK", value: 950 });
    expect(evaluateFormula("=COM.MICROSOFT.LET(a,120,b,45,(a+b)*12)", ctx)).toEqual({ status: "OK", value: 1980 });
    expect(evaluateFormula('=COM.MICROSOFT.TEXTBEFORE("FDA-BLA-2026-RNPV","-2026")', ctx)).toEqual({ status: "OK", value: "FDA-BLA" });
    expect(evaluateFormula('=COM.MICROSOFT.TEXTAFTER("FDA-BLA-2026-RNPV","BLA-")', ctx)).toEqual({ status: "OK", value: "2026-RNPV" });
    expect(evaluateFormula('=INDEX(COM.MICROSOFT.TEXTSPLIT("PH1|PH2|PH3|NDA","|"),1,3)', ctx)).toEqual({ status: "OK", value: "PH3" });
    expect(evaluateFormula("=SUM(COM.MICROSOFT.SEQUENCE(5,1,12,4))", ctx)).toEqual({ status: "OK", value: 100 });
    expect(evaluateFormula("=SUM(COM.MICROSOFT.EXPAND(Data!D2:D3,3,2,9))", ctx)).toEqual({ status: "OK", value: 41 });
    expect(evaluateFormula("=INDEX(COM.MICROSOFT.SORTBY(Data!C2:C5,Data!D2:D5,1),1,1)", ctx)).toEqual({ status: "OK", value: 950 });
    // Strict guards
    expect(evaluateFormula("=COM.MICROSOFT.EXPAND(Data!D2:D3,3,2,Data!D2:D3)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.SEQUENCE(0,1)", ctx)).toEqual({ status: "ERROR", errorCode: "#CALC!" });
  });
});
