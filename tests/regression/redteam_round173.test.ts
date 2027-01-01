import { describe, expect, test } from "bun:test";
import {
  runEcaProjectBondAudit,
  detectRowScaleOverride,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  parseXlsxBytes,
  evaluateFormula,
  exportEcaProjectBondAuditXlsx,
} from "../../packages/xlsx/src/index.ts";

describe("Round 173 Red-Team Regression Suite (Crossfoot v18.6.0 — ECA Project-Bond #61 & 1,960 Fns)", () => {
  test("RT173-01..03: 'ECA Cover (%)' / 'Buyer Down Payment (%)' emit ECA-01B / ECA-02A, % Sovereign CDS converts to bps, and '(bps)' Commercial Margin converts to %", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "ECA Bond",
          rows: [
            ["US EXIM Export-Credit Facility ($M)", "FY2026"],
            ["Eligible Export Contract Value", 1000],
            ["Buyer Down Payment", 150],
            ["Buyer Down Payment (%)", { value: 0.99, styleIdx: 4 }], // Poisoned! Must FAIL ECA-02A!
            ["ECA Covered Tranche", 850],
            ["ECA Cover (%)", { value: 0.12, styleIdx: 4 }], // Poisoned! Must FAIL ECA-01B!
            ["CIRR Base Rate (%)", { value: 0.042, styleIdx: 4 }],
            ["Commercial Margin (bps)", 110], // 110 bps = 1.10%
            ["ECA Exposure Fee (%)", { value: 0.012, styleIdx: 4 }],
            ["All-In Funding Cost (%)", { value: 0.065, styleIdx: 4 }],
            ["Sovereign 5Y CDS", { value: 0.068, styleIdx: 4 }], // 6.80% = 680 bps -> FAIL!
          ],
        },
      ]),
      "rt173_poison.xlsx",
    );
    const rep = runEcaProjectBondAudit(wb);
    expect(rep.checks.find((c) => c.id === "ECA-01B")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "ECA-02A")?.status).toBe("FAIL");
    expect(rep.metrics.commercialMarginPct).toBeCloseTo(1.1, 2);
    expect(rep.checks.find((c) => c.id === "ECA-03A")?.status).toBe("PASS");
    expect(rep.metrics.sovereignCdsBps).toBeCloseTo(680, 0);
    expect(rep.checks.find((c) => c.id === "ECA-06B")?.status).toBe("FAIL");
  });

  test("RT173-04 & RT173-05: Bare dollar 'ECA Premium' / 'All-In Funding Cost' keep monetary scale (undefined) AND omitted exportContractValue does not cause false 100% ECA-01 breach", async () => {
    expect(detectRowScaleOverride("ECA Premium")).toBeUndefined();
    expect(detectRowScaleOverride("ECA Exposure Premium")).toBeUndefined();
    expect(detectRowScaleOverride("All-In Funding Cost")).toBeUndefined();
    expect(detectRowScaleOverride("Annualized ECA Premium (%)")).toBe(1n);
    expect(detectRowScaleOverride("All-In Funding Cost (%)")).toBe(1n);

    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "ECA Loan",
          rows: [
            ["Euler Hermes Export-Credit Facility ($M)", "FY2026"],
            ["ECA Covered Tranche", 850],
            ["Commercial Uncovered Tranche", 0],
            ["Total Export Facility", 850],
            ["ECA Cover (%)", { value: 0.85, styleIdx: 4 }],
            ["Political Risk Cover (%)", { value: 0.95, styleIdx: 4 }],
          ],
        },
      ]),
      "net_facility.xlsx",
    );
    const rep = runEcaProjectBondAudit(wb);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.checks.find((c) => c.id === "ECA-01")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.id === "ECA-01B")).toBeUndefined();
  });

  test("RT173-06, RT173-08 & RT173-09: 'Austin EDC Municipal Revenue Bond' rejected, hyphenated Sovereign Project-Bond accepted, 'Aggregate Total' skipped, Tenor (Mos) scaled & fractional BPS rounded cleanly in .xlsx", async () => {
    const muniWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Austin EDC Muni",
          rows: [
            ["Austin EDC Municipal Revenue Bond ($M)", "FY2026"],
            ["CFADS", 120],
            ["Annual Debt Service", 80],
            ["ADSCR (x)", 1.5],
          ],
        },
      ]),
      "austin_edc.xlsx",
    );
    expect(runEcaProjectBondAudit(muniWb).overallStatus).toBe("INCOMPLETE");

    const hypWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Sovereign Project Bond",
          rows: [
            ["Sovereign-Guaranteed Project Bond ($M)", "FY2026"],
            ["ECA-Covered Tranche", 850],
            ["Commercial Uncovered Tranche", 150],
            ["Total Export Facility", 1000],
            ["Buyer Cash Down Payment (%)", { value: 0.15, styleIdx: 4 }],
            ["ECA-Covered (%)", { value: 0.85, styleIdx: 4 }],
            ["Political-Risk Cover (%)", { value: 0.95, styleIdx: 4 }],
            ["Sovereign 5Y CDS (bps)", 250.8],
          ],
        },
        {
          name: "Syndicate",
          rows: [
            ["Tranche Name", "ECA", "Principal", "ECA Covered", "ECA Covered (%)", "Tenor (Mos)"],
            ["Tranche A", "SACE", 500, 450, { value: 0.9, styleIdx: 4 }, 144],
            ["Tranche B", "UKEF", 500, 400, { value: 0.8, styleIdx: 4 }, 120],
            ["Aggregate Total", "", 1000, 850, "", ""],
          ],
        },
      ]),
      "hyphen_eca.xlsx",
    );
    const rep = runEcaProjectBondAudit(hypWb);
    expect(rep.overallStatus).toBe("WARN"); // Only 250.8 bps > 250 bps WARN
    expect(rep.failCount).toBe(0);
    expect(rep.metrics.trancheCount).toBe(2);
    expect(rep.tranches[0]?.tenorYrs).toBeCloseTo(12, 2);
    expect(rep.tranches[0]?.coverPct).toBeCloseTo(90, 2);
    const expWb = await parseXlsxBytes(exportEcaProjectBondAuditXlsx(rep), "eca_out.xlsx");
    // Check that 250.8 rounds to 251 (not truncated to 250!) in E17 and in the ECA-06B row!
    expect(expWb.sheets[0]!.cells.get("E17")?.cachedValue).toBe(251);
  });

  test("RT173-07 & RT173-10: ARRAYFORMULA broadcasts COM.MICROSOFT.* base converters & negative DEC2BIN ignores non-finite places", () => {
    const ctx = {
      currentSheet: "Sheet1",
      getCellValue: (_sheet: string, col: number, row: number) => {
        if (row === 1 && col === 1) return { status: "OK" as const, value: "101" };
        if (row === 1 && col === 2) return { status: "OK" as const, value: "110" };
        if (row === 2 && col === 1) return { status: "OK" as const, value: 5 };
        if (row === 2 && col === 2) return { status: "OK" as const, value: 6 };
        if (row === 3 && col === 1) return { status: "OK" as const, value: Infinity };
        return { status: "OK" as const, value: null };
      },
    };
    const arr1 = evaluateFormula("=ARRAYFORMULA(COM.MICROSOFT.BIN2DEC(A1:B1))", ctx);
    expect(arr1.status).toBe("OK");
    expect(arr1.matrix).toEqual([[5, 6]]);
    const arr2 = evaluateFormula("=ARRAYFORMULA(COM.MICROSOFT.DEC2BIN(A2:B2,4))", ctx);
    expect(arr2.status).toBe("OK");
    expect(arr2.matrix).toEqual([["0101", "0110"]]);
    const negInf = evaluateFormula("=COM.MICROSOFT.DEC2BIN(-5,A3)", ctx);
    expect(negInf.status).toBe("OK");
    expect(negInf.value).toBe("1111111011");
  });
});
