/**
 * Regression Suite — Round 179 Independent Staff Red-Team Audit (Crossfoot v19.2.0)
 * Permanently locks ALL 9 findings (RT179-01..RT179-09) across BESS Storage Engine (#67),
 * detectRowScaleOverride, and exportBessStorageAuditXlsx!
 */
import { describe, expect, test } from "bun:test";
import {
  detectRowScaleOverride,
  renderBessStorageMarkdown,
  runBessStorageAudit,
  type XlsxWorkbookModel,
} from "../../packages/core/src/index.ts";
import { buildCleanXlsxBytes, exportBessStorageAuditXlsx, parseXlsxBytes } from "../../packages/xlsx/src/index.ts";

async function parseRows(
  sheets: Array<{ name: string; rows: Array<Array<string | number | { formula: string; value?: number | string }>> }>,
  fileName = "rt179_bess.xlsx",
): Promise<XlsxWorkbookModel> {
  return parseXlsxBytes(buildCleanXlsxBytes(sheets), fileName);
}

describe("Round 179 Staff Red-Team Regressions (Crossfoot v19.2.0)", () => {
  test("RT179-01 & RT179-06: Title banners with MW/MWh + ($ in millions) preserve $M scale & bare ($) overrides to $1", async () => {
    const wb = await parseRows([
      {
        name: "BESS_Banner",
        rows: [
          ["Horizon 500 MW / 2,000 MWh BESS Portfolio ($ in millions)", "FY2027"],
          ["Power Capacity (MW)", 500],
          ["Storage Duration (Hours)", 4],
          ["Energy Capacity (MWh)", 2000],
          ["Installed Cost ($/kWh)", 260],
          ["Total BESS CapEx", 520],
          ["Total Funding Sources", 100], // $420M unfunded gap MUST FAIL BESS-01C!
        ],
      },
    ]);
    const rep = runBessStorageAudit(wb);
    expect(rep.metrics.totalBessCapex).toBe(520_000_000);
    expect(rep.checks.find((c) => c.id === "BESS-01B")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.id === "BESS-01C")?.status).toBe("FAIL");

    // RT179-06: Literal "Total BESS CapEx ($)" = 520,000,000 under "$ in millions" stays $520M (NOT $520T!)
    const wbLit = await parseRows([
      {
        name: "BESS_Lit",
        rows: [
          ["Horizon BESS Portfolio ($ in millions)", "FY2027"],
          ["Power Capacity (MW)", 500],
          ["Storage Duration (Hours)", 4],
          ["Energy Capacity (MWh)", 2000],
          ["Installed Cost ($/kWh)", 260],
          ["Total BESS CapEx ($)", 520_000_000],
        ],
      },
    ]);
    const repLit = runBessStorageAudit(wbLit);
    expect(repLit.metrics.totalBessCapex).toBe(520_000_000);
    expect(repLit.checks.find((c) => c.id === "BESS-01B")?.status).toBe("PASS");
  });

  test("RT179-02: Pure decimal sheet with Aug Reserve 1.05, mixed whole/decimal Deg=0.021 & lone bare Deg=0.8 normalize accurately", async () => {
    // 1. Pure decimal with Aug Reserve = 1.05 (105%)
    const wbDec = await parseRows([
      {
        name: "BESS_Dec",
        rows: [
          ["Grid-Scale BESS Portfolio ($ in millions)", "FY2027"],
          ["Contracted Tolling Share", 0.6],
          ["Round-Trip Efficiency", 0.875],
          ["Annual Cell Degradation", 0.021],
          ["Augmentation Reserve Coverage", 1.05],
        ],
      },
    ]);
    const repDec = runBessStorageAudit(wbDec);
    expect(repDec.overallStatus).toBe("PASS");
    expect(repDec.metrics.contractedTollingPct).toBeCloseTo(60, 2);
    expect(repDec.metrics.roundTripEfficiencyPct).toBeCloseTo(87.5, 2);
    expect(repDec.metrics.annualDegradationPct).toBeCloseTo(2.1, 2);
    expect(repDec.metrics.augmentationReservePct).toBeCloseTo(105, 2);

    // 2. Mixed sheet (RTE=87.5, Aug=105, Deg=0.021)
    const wbMix = await parseRows([
      {
        name: "BESS_Mix",
        rows: [
          ["Grid-Scale BESS Portfolio ($ in millions)", "FY2027"],
          ["Round-Trip Efficiency (%)", 87.5],
          ["Annual Cell Degradation (%)", 0.021],
          ["Augmentation Reserve Coverage (%)", 105],
        ],
      },
    ]);
    expect(runBessStorageAudit(wbMix).metrics.annualDegradationPct).toBeCloseTo(2.1, 2);

    // 3. Lone bare Deg=0.8 with literal "88%" RTE stays 0.8% (NOT 80%!)
    const wbBare = await parseRows([
      {
        name: "BESS_Bare",
        rows: [
          ["Grid-Scale BESS Portfolio ($ in millions)", "FY2027"],
          ["Round-Trip Efficiency (%)", "88%"],
          ["Annual Cell Degradation (%)", 0.8],
        ],
      },
    ]);
    const repBare = runBessStorageAudit(wbBare);
    expect(repBare.metrics.annualDegradationPct).toBeCloseTo(0.8, 2);
    expect(repBare.overallStatus).toBe("PASS");
  });

  test("RT179-03 & RT179-04: DSRA/monetary Augmentation guards, GWh/GW/Minutes conversion, BESS Installed Cost override & US$/CA$ currency detection", async () => {
    expect(detectRowScaleOverride("BESS Installed Cost ($/kWh)")).toBe(1n);
    expect(detectRowScaleOverride("Augmentation Reserve Funded")).toBeUndefined();

    const wb = await parseRows([
      {
        name: "BESS_Units",
        rows: [
          ["Battery Energy Storage System (US$M)", "FY2027"],
          ["Power Capacity (GW)", 0.5],
          ["Storage Duration (Minutes)", 240],
          ["Energy Capacity (GWh)", 2],
          ["BESS Installed Cost ($/kWh)", 260],
          ["Total BESS CapEx", 520],
          ["Augmentation Reserve Funded", 12], // Monetary $12M — must NOT hijack augmentationReservePct!
          ["Battery Augmentation Reserve Coverage ($)", 12], // Monetary — must NOT hijack!
          ["Augmentation Reserve Coverage (%)", 105],
          ["Annual Debt Service Reserve Account", 50], // DSRA — must NOT hijack annualDebtService!
          ["BESS CFADS", 72],
          ["Annual Debt Service", 45],
        ],
      },
    ]);
    const rep = runBessStorageAudit(wb);
    expect(rep.currency).toBe("USD");
    expect(rep.metrics.powerCapacityMw).toBeCloseTo(500, 2);
    expect(rep.metrics.storageDurationHrs).toBeCloseTo(4, 2);
    expect(rep.metrics.energyCapacityMwh).toBeCloseTo(2000, 2);
    expect(rep.metrics.augmentationReservePct).toBeCloseTo(105, 2);
    expect(rep.metrics.bessDscrX).toBeCloseTo(1.6, 2);
    expect(rep.overallStatus).toBe("PASS");

    const wbCad = await parseRows([
      {
        name: "BESS_CA",
        rows: [
          ["Battery Energy Storage System (CA$M)", "FY2027"],
          ["Round-Trip Efficiency (%)", 88],
          ["Annual Cell Degradation (%)", 2.0],
        ],
      },
    ]);
    expect(runBessStorageAudit(wbCad).currency).toBe("CAD");
  });

  test("RT179-05, RT179-07, RT179-08 & RT179-09: 1-site ISO breach, CapEx ISO fallback, blank/placeholder ISO handling, BESS-06 severity ordering, BESS-02 >100% labeling & 1-row bare 1% share", async () => {
    // 1. Single-site ERCOT 100% (no share col) -> BESS-07B FAIL!
    const wbSolo = await parseRows([
      {
        name: "BESS_Solo",
        rows: [
          ["Grid-Scale BESS Portfolio ($ in millions)", "FY2027"],
          ["Round-Trip Efficiency (%)", 88],
          ["", ""],
          ["BESS Site", "ISO", "Power (MW)", "Energy Capacity (MWh)", "CapEx ($M)"],
          ["Solo ERCOT", "ERCOT", 200, 800, 200],
        ],
      },
    ]);
    const repSolo = runBessStorageAudit(wbSolo);
    expect(repSolo.checks.find((c) => c.id === "BESS-07B")?.status).toBe("FAIL");
    expect(repSolo.metrics.maxIsoSharePct).toBeCloseTo(100, 2);
    // Exporter includes Power (MW) column
    const expWb = await parseXlsxBytes(exportBessStorageAuditXlsx(repSolo), "bess_exp.xlsx");
    expect(expWb.sheets[1]!.cells.get("C1")?.cachedValue).toBe("Power (MW)");

    // 2. CapEx-only ISO fallback (80% ERCOT -> FAIL) + blank ISO kept in denominator
    const wbCapIso = await parseRows([
      {
        name: "BESS_CapIso",
        rows: [
          ["Grid-Scale BESS Portfolio ($ in millions)", "FY2027"],
          ["Round-Trip Efficiency (%)", 88],
          ["", ""],
          ["BESS Site", "ISO", "CapEx ($M)"],
          ["Texas I", "ERCOT", 400],
          ["Cali II", "CAISO", 100],
        ],
      },
    ]);
    const repCapIso = runBessStorageAudit(wbCapIso);
    expect(repCapIso.checks.find((c) => c.id === "BESS-07B")?.status).toBe("FAIL");
    expect(repCapIso.metrics.maxIsoSharePct).toBeCloseTo(80, 2);

    // 3. Blank ISO row stays in denominator (ERCOT = 800/2000 = 40% PASS, placeholder "—" skipped)
    const wbBlankIso = await parseRows([
      {
        name: "BESS_BlankIso",
        rows: [
          ["Grid-Scale BESS Portfolio ($ in millions)", "FY2027"],
          ["Round-Trip Efficiency (%)", 88],
          ["", ""],
          ["BESS Site", "ISO", "Energy Capacity (MWh)"],
          ["TX1", "ERCOT", 400],
          ["TX2", "ERCOT", 400],
          ["Unassigned", "—", 1200],
        ],
      },
    ]);
    const repBlankIso = runBessStorageAudit(wbBlankIso);
    expect(repBlankIso.checks.find((c) => c.id === "BESS-07B")?.status).toBe("PASS");
    expect(repBlankIso.metrics.maxIsoSharePct).toBeCloseTo(40, 2);

    // 4. BESS-06 severity ordering (comp 2% < 6% FAIL beats rep 55% > 50% WARN) & BESS-02 computed > 100% labeling
    const wbSev = await parseRows([
      {
        name: "BESS_Sev",
        rows: [
          ["Grid-Scale BESS Portfolio ($ in millions)", "FY2027"],
          ["Total BESS CapEx", 500],
          ["Section 48E ITC Credit", 10], // 2% < 6% FAIL!
          ["ITC Share (%)", 55], // >50% WARN — must NOT hide 2% FAIL!
          ["Tolling / Capacity Revenue", 120],
          ["Total Annual Revenue", 100], // Computed 120% > 100%
          ["Contracted Tolling Share (%)", 60],
        ],
      },
    ]);
    const repSev = runBessStorageAudit(wbSev);
    const c6 = repSev.checks.find((c) => c.id === "BESS-06");
    expect(c6?.status).toBe("FAIL");
    expect(c6?.actualValue).toBeCloseTo(2, 2);
    expect(c6?.detail).toContain("ITC ELIGIBILITY FAILURE");
    const c2 = repSev.checks.find((c) => c.id === "BESS-02");
    expect(c2?.status).toBe("FAIL");
    expect(c2?.detail).toContain("Computed tolling share");
    expect(repSev.metrics.contractedTollingPct).toBeCloseTo(120, 2);

    // 5. RT179-09: Single-row site table with bare `1` (=1%) stays 1%, NOT 100% + C1 controls stripped from markdown
    const wb1Pct = await parseRows([
      {
        name: "BESS_1Pct",
        rows: [
          ["Grid-Scale BESS Portfolio ($ in millions)", "FY2027"],
          ["Round-Trip Efficiency (%)", 88],
          ["", ""],
          ["BESS Site", "ISO", "Portfolio Share (%)"],
          ["Pilot Site", "NYISO", 1],
        ],
      },
    ]);
    const rep1Pct = runBessStorageAudit(wb1Pct);
    expect(rep1Pct.metrics.maxIsoSharePct).toBeCloseTo(1, 2);
    expect(rep1Pct.checks.find((c) => c.id === "BESS-07B")?.status).toBe("PASS");
    expect(renderBessStorageMarkdown(rep1Pct, { clientName: "Acme\u0085BESS\u00AD" })).toContain("AcmeBESS");
  });
});
