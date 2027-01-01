import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  renderShippingFleetDebtMarkdown,
  runShippingFleetDebtAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportShippingFleetDebtAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v16.4.0 — Enterprise Super-Engine #42 (Institutional Maritime Shipping, Fleet Mortgage LTV/ACR, TCE & Poseidon Principles) + 1,770 Canonical Functions", () => {
  const buildCleanShippingXlsx = () =>
    buildCleanXlsxBytes([
      {
        name: "Fleet_Debt_Summary",
        rows: [
          ["Nordic Tankers ASA — Syndicated Ship Mortgage Compliance Certificate (USD in millions)", "Q3 2026"],
          ["Number of Mortgaged Vessels", 4],
          ["Fleet Charter-Free Market Value ($M)", 240.0],
          ["Total Ship Mortgage Debt ($M)", 144.0],
          ["Fleet LTV (%)", 60.0],
          ["Asset Cover Ratio (%)", 166.67],
          ["Total Fleet LDT", 80_000],
          ["Steel Scrap Price ($/LDT)", 500],
          ["Fleet Scrap Value ($M)", 40.0],
          ["Fleet Weighted Average Age (yrs)", 7.5],
          ["Gross Voyage Revenue ($M)", 72.0],
          ["Voyage Expenses ($M)", 20.9],
          ["Fleet Operating Days", 1460],
          ["Fleet TCE Rate ($/day)", 35_000],
          ["Daily Vessel OPEX ($/day)", 8_000],
          ["Daily G&A ($/day)", 1_500],
          ["Daily Debt Service ($/day)", 12_500],
          ["Daily Drydock Reserve ($/day)", 1_000],
          ["Daily Cash Breakeven ($/day)", 23_000],
          ["Contracted Charter Coverage (%)", 65.0],
          ["Fleet Adjusted EBITDA ($M)", 36.0],
          ["Annual Ship Debt Service ($M)", 20.0],
          ["Fleet DSCR (x)", 1.80],
          ["Unrestricted Liquidity ($M)", 12.0],
          ["Free Liquidity per Vessel ($M)", 3.0],
          ["Actual Fleet AER", 3.80],
          ["IMO Trajectory AER", 4.00],
          ["Poseidon Alignment Delta (%)", -5.0],
          ["Fleet Utilization Rate (%)", 97.5],
        ],
      },
      {
        name: "Vessel_Schedule",
        rows: [
          ["Vessel Name", "Vessel Type", "Age (yrs)", "LDT", "Market Value ($M)", "Allocated Debt ($M)", "LTV (%)", "ACR (%)", "TCE ($/day)"],
          ["M/T Bergen Star", "VLCC", 6.0, 22_000, 70.0, 42.0, 60.0, 166.67, 37_000],
          ["M/T Oslo Pride", "VLCC", 7.0, 22_000, 66.0, 39.6, 60.0, 166.67, 36_000],
          ["M/T Stavanger Wave", "Suezmax", 8.0, 18_000, 54.0, 32.4, 60.0, 166.67, 34_000],
          ["M/T Trondheim Bay", "Suezmax", 9.0, 18_000, 50.0, 30.0, 60.0, 166.67, 33_000],
          ["Total Fleet", "", "", 80_000, 240.0, 144.0, "", "", ""],
        ],
      },
    ]);

  test("1. Clean Institutional $240M Maritime Ship Mortgage Facility scores 100/100 (A+) PASS with 2-tab live-formula .xlsx export", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    const wb = await parseXlsxBytes(buildCleanShippingXlsx(), "nordic_tankers_q3_26.xlsx");
    const rep = runShippingFleetDebtAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.shipDebtScore).toBe(100);
    expect(rep.metrics.shipDebtGrade).toBe("A+");
    expect(rep.passCount).toBeGreaterThanOrEqual(28);
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.metrics.currency).toBe("USD");
    expect(rep.vessels.length).toBe(4);
    expect(rep.metrics.assetCoverRatioPct).toBeCloseTo(166.67, 1);

    const outBytes = exportShippingFleetDebtAuditXlsx(rep, {
      clientName: "Nordic Tankers ASA",
      engagementPeriod: "Q3 2026",
      preparedBy: "KB",
      reviewer: "IC",
    });
    const outWb = await parseXlsxBytes(outBytes, "ship_out.xlsx");
    expect(outWb.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Ship_Debt_Audit", "_Crossfoot_Vessel_Schedule"]);
    const s1 = outWb.sheets[0]!;
    expect(s1.cells.get("B10")?.evaluatedValue).toBe(rep.checks.length);
    expect(s1.cells.get("B11")?.evaluatedValue).toBe(rep.passCount);
    expect(s1.cells.get("B14")?.evaluatedValue).toBe("PASS");
    const s2 = outWb.sheets[1]!;
    expect(s2.cells.get("E6")?.formula).toBe("=SUM(E2:E5)");
    expect(s2.cells.get("F6")?.formula).toBe("=SUM(F2:F5)");
    expect(Number(s2.cells.get("E6")?.evaluatedValue)).toBeCloseTo(240_000_000, -3);

    const md = renderShippingFleetDebtMarkdown(rep, {
      clientName: "Nordic Tankers ASA",
      engagementPeriod: "Q3 2026",
      preparedBy: "KB",
      reviewer: "IC",
    });
    expect(md).toContain(`Crossfoot v${CROSSFOOT_VERSION}`);
    expect(md).toContain("- **Prepared By:** KB");
    expect(md).toContain("- **Reviewer:** IC");
  });

  test("2. Detects VMC Collateral Breach (ACR < 115%), >80% LTV, TCE Below Cash Breakeven, <1.00x DSCR, <$0.5M/vessel Liquidity, >20yr Obsolescence & +18% Poseidon Breach", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Fleet_Distress",
          rows: [
            ["Distressed Bulk Carriers ($M)", "Q3 2026"],
            ["Number of Mortgaged Vessels", 4],
            ["Fleet Charter-Free Market Value ($M)", 100.0],
            ["Total Ship Mortgage Debt ($M)", 92.0], // 92% LTV > 80% FAIL & 108.7% ACR < 115% VMC FAIL!
            ["Fleet Weighted Average Age (yrs)", 22.0], // > 20 yrs FAIL!
            ["Fleet TCE Rate ($/day)", 14_000],
            ["Daily Cash Breakeven ($/day)", 19_000], // Cash burn FAIL!
            ["Contracted Charter Coverage (%)", 10.0], // < 15% FAIL!
            ["Fleet Adjusted EBITDA ($M)", 12.0],
            ["Annual Ship Debt Service ($M)", 16.0], // 0.75x DSCR < 1.00x FAIL!
            ["Unrestricted Liquidity ($M)", 1.2], // $0.3M/vessel < $0.5M FAIL!
            ["Actual Fleet AER", 5.90],
            ["IMO Trajectory AER", 5.00], // +18% Poseidon > +15% FAIL!
            ["Fleet Utilization Rate (%)", 80.0], // < 85% FAIL!
          ],
        },
      ]),
      "ship_distress.xlsx",
    );
    const rep = runShippingFleetDebtAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "SHIP-LTV-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "SHIP-ACR-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "SHIP-FLEET-AGE-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "SHIP-TCE-BREAKEVEN-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "SHIP-CHARTER-COV-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "SHIP-DSCR-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "SHIP-MIN-LIQ-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "SHIP-POSEIDON-GATE")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "SHIP-UTILIZATION-GATE")?.status).toBe("FAIL");
    expect(rep.metrics.shipDebtScore).toBeLessThanOrEqual(55);
  });

  test("3. Rejects unrelated SaaS P&L & CRE Debt workbooks as INCOMPLETE (zero false positives)", async () => {
    const saasWb = await parseXlsxBytes(
      buildCleanXlsxBytes([{ name: "Income_Statement", rows: [["Acme SaaS ($M)", "FY2026"], ["ARR", 200], ["EBITDA", 45]] }]),
      "saas.xlsx",
    );
    expect(runShippingFleetDebtAudit({ xlsxModel: saasWb }).overallStatus).toBe("INCOMPLETE");

    const creWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        { name: "CRE_Debt_Summary", rows: [["Hudson Tower ($M)", "Q3 2026"], ["Total Project Cost ($M)", 200], ["Senior Construction Loan ($M)", 120]] },
      ]),
      "cre.xlsx",
    );
    expect(runShippingFleetDebtAudit({ xlsxModel: creWb }).overallStatus).toBe("INCOMPLETE");
  });

  test("4. CLI `crossfoot shipping` runs end-to-end with --out-xlsx, --out-memo, --json & strict flag isolation", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v164-cli-"));
    try {
      const inPath = join(dir, "shipping.xlsx");
      const outXlsx = join(dir, "shipping_audit.xlsx");
      const outMemo = join(dir, "shipping_memo.md");
      writeFileSync(inPath, buildCleanShippingXlsx());
      const rc = await runCli([
        "shipping",
        inPath,
        "--max-ltv",
        "65",
        "--min-acr",
        "135",
        "--min-dscr",
        "1.25",
        "--min-liq-per-vessel",
        "1.0",
        "--max-fleet-age",
        "12",
        "--max-poseidon-delta",
        "0",
        "--client",
        "Nordic Tankers ASA",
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
      expect(readFileSync(outMemo, "utf-8")).toContain("Nordic Tankers ASA");
      const parsedOut = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "out.xlsx");
      expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Ship_Debt_Audit", "_Crossfoot_Vessel_Schedule"]);

      const badRc = await runCli(["credebt", inPath, "--min-acr", "135"]);
      expect(badRc).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("5. 1,770 Canonical Functions: All +10 v16.4.0 OASIS OpenFormula COM.MICROSOFT.* Dynamic-Array handlers + strict 3D/empty/non-integer/LAMBDA guards", () => {
    const ctx = {
      currentSheet: "Sheet1",
      getCellValue: (sh: string, col: number, row: number) => {
        if (sh.toLowerCase() === "sheet1" && col === 1 && row === 1) return { status: "OK" as const, value: 1200 };
        if (sh.toLowerCase() === "sheet1" && col === 1 && row === 2) return { status: "OK" as const, value: 850 };
        if (sh.toLowerCase() === "sheet1" && col === 1 && row === 3) return { status: "OK" as const, value: 950 };
        if (sh.toLowerCase() === "sheet1" && col === 1 && row === 4) return { status: "OK" as const, value: 400 };
        if (sh.toLowerCase() === "sheet1" && col === 2 && row === 1) return { status: "OK" as const, value: 2 };
        if (sh.toLowerCase() === "sheet1" && col === 2 && row === 2) return { status: "OK" as const, value: 3 };
        if (sh.toLowerCase() === "sheet1" && col === 2 && row === 3) return { status: "OK" as const, value: 1 };
        if (sh.toLowerCase() === "sheet1" && col === 2 && row === 4) return { status: "OK" as const, value: 4 };
        return { status: "OK" as const, value: null };
      },
    };

    expect(evaluateFormula("=SUM(COM.MICROSOFT.VSTACK(A1:A2,A3:A4))", ctx)).toEqual({ status: "OK", value: 3400 });
    expect(evaluateFormula("=SUM(COM.MICROSOFT.HSTACK(A1:A2,B1:B2))", ctx)).toEqual({ status: "OK", value: 2055 });
    expect(evaluateFormula("=SUM(COM.MICROSOFT.TAKE(A1:A4,2))", ctx)).toEqual({ status: "OK", value: 2050 });
    expect(evaluateFormula("=SUM(COM.MICROSOFT.DROP(A1:A4,2))", ctx)).toEqual({ status: "OK", value: 1350 });
    expect(evaluateFormula("=SUM(COM.MICROSOFT.CHOOSEROWS(A1:A4,1,4))", ctx)).toEqual({ status: "OK", value: 1600 });
    expect(evaluateFormula("=SUM(COM.MICROSOFT.CHOOSECOLS(A1:B4,2))", ctx)).toEqual({ status: "OK", value: 10 });
    expect(evaluateFormula("=SUM(COM.MICROSOFT.TOCOL(A1:B2))", ctx)).toEqual({ status: "OK", value: 2055 });
    expect(evaluateFormula("=SUM(COM.MICROSOFT.TOROW(A3:B4))", ctx)).toEqual({ status: "OK", value: 1355 });
    expect(evaluateFormula("=SUM(COM.MICROSOFT.WRAPROWS(A1:A4,3,11))", ctx)).toEqual({ status: "OK", value: 3422 });
    expect(evaluateFormula("=SUM(COM.MICROSOFT.WRAPCOLS(B1:B4,3,9))", ctx)).toEqual({ status: "OK", value: 28 });

    // Strict guards
    expect(evaluateFormula("=COM.MICROSOFT.TAKE(A1:A4,1.5)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.DROP(A1:A4,TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.CHOOSEROWS(A1:A4,1.5)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.WRAPROWS(A1:A4,2.5)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.VSTACK(Sheet1:Sheet2!A1,A1)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.WRAPCOLS(A1:A4,2,LAMBDA(x,x))", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
  });
});
