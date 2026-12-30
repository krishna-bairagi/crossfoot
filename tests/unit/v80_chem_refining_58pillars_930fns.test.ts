import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "fs";
import { tmpdir } from "os";
import { join } from "path";
import { spawnSync } from "child_process";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportChemRefiningAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import {
  buildChemRefiningAuditMemoMarkdown,
  CROSSFOOT_VERSION,
  runChemRefiningAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";

describe("Crossfoot v8.0.0 LANDMARK — Commercial Engine #58 Chemicals, Petrochemicals, Oil Refining & Basic Materials + 58-Pillar Deal-Room + 930 Canonical Functions", () => {
  test("Institutional Refining (Valero/Marathon 3-2-1 Crack, Throughput, Capture) & Chemicals (Dow/LyondellBasell Unit Margin, Vol×Price, EBITDA/MT, Feedstock %): 2-period PASS + Breaks + 5 AMBER Watches", async () => {
    // 1. Oil Refining model (Valero / Marathon Petroleum)
    const refBytes = buildCleanXlsxBytes([
      {
        name: "Valero_Refining_Model",
        rows: [
          ["Valero Energy Oil Refining Model ($ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["WTI Crude Oil Price ($/bbl)", 75, 70],
          ["RBOB Gasoline Price ($/bbl)", 96, 94],
          ["ULSD Distillate Price ($/bbl)", 102, 97],
          ["3-2-1 Crack Spread ($/bbl)", 23, 25], // (2*96+102)/3-75=23, (2*94+97)/3-70=25
          ["Crude Throughput (Mbpd)", 2800, 2850], // 2.8M, 2.85M bpd
          ["Nameplate Refining Capacity (Mbpd)", 3000, 3000],
          ["Refinery Utilization (%)", 0.9333, 0.95],
          ["Operating Days", 366, 365],
          ["Total Crude Throughput (MMbbl)", 1024.8, 1040.25], // 2.8M*366=1024.8M, 2.85M*365=1040.25M
          ["Realized Refining Margin ($/bbl)", 18.4, 20.0],
          ["Crack Capture Rate (%)", 0.8, 0.8], // 18.4/23=80%, 20/25=80%
          ["Total Refining Gross Margin", 18856.32, 20805.0], // 18.4*1024.8, 20*1040.25
        ],
      },
    ]);
    const rRef = runChemRefiningAudit({ xlsxModel: await parseXlsxBytes(refBytes, "valero.xlsx") });
    expect(rRef.overallStatus).toBe("PASS");
    expect(rRef.failCount).toBe(0);
    expect(rRef.warningCount).toBe(0);
    expect(rRef.passCount).toBe(10); // 5 refining proofs × 2 periods = 10!
    expect(rRef.metrics.latestCrackSpread321).toBeCloseTo(25, 2);
    expect(rRef.metrics.latestCaptureRatePct).toBeCloseTo(0.8, 4);
    expect(rRef.metrics.latestPlantUtilPct).toBeCloseTo(0.95, 4);

    // 2. Petrochemicals & Basic Materials model (Dow / LyondellBasell / BASF)
    const chemBytes = buildCleanXlsxBytes([
      {
        name: "Dow_Petrochem_Model",
        rows: [
          ["Dow Inc. Petrochemicals Model ($ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Chemical Sales Volume (kMT)", 10000, 11000], // 10M, 11M MT
          ["Nameplate Capacity (kMT)", 12000, 12000],
          ["Plant Utilization (%)", 0.8333, 0.9167],
          ["Realized Selling Price ($/MT)", 1200, 1250],
          ["Unit Feedstock Cost ($/MT)", 700, 720],
          ["Chemical Unit Cash Margin ($/MT)", 500, 530],
          ["Total Chemical Revenue", 12000, 13750], // 10M*1200=$12B, 11M*1250=$13.75B
          ["Feedstock and Energy Costs", 7000, 7920],
          ["Feedstock and Energy % of Revenue", 0.5833, 0.576],
          ["Cost of Goods Sold", 8400, 9350],
          ["Gross Profit", 3600, 4400],
          ["Gross Margin (%)", 0.3, 0.32],
          ["Adjusted EBITDA", 2400, 3025],
          ["EBITDA/MT ($/MT)", 240, 275], // 2400M/10M=240, 3025M/11M=275
          ["Adjusted EBITDA Margin (%)", 0.2, 0.22],
          ["Turnaround CapEx", 300, 350], // <20% of EBITDA
        ],
      },
    ]);
    const rChem = runChemRefiningAudit({ xlsxModel: await parseXlsxBytes(chemBytes, "dow.xlsx") });
    expect(rChem.overallStatus).toBe("PASS");
    expect(rChem.failCount).toBe(0);
    expect(rChem.warningCount).toBe(0);
    expect(rChem.passCount).toBe(16); // 8 chemical proofs × 2 periods = 16!

    // Export 2-tab live =COUNTIF .xlsx and verify reload
    const outXlsx = exportChemRefiningAuditXlsx(rChem, { clientName: "Dow Inc." });
    const parsedOut = await parseXlsxBytes(outXlsx, "chem_out.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_ChemRef_Audit", "_Crossfoot_ChemRef_Sched"]);
    expect(parsedOut.sheets[0]!.cells.get("B6")?.evaluatedValue).toBe(16);

    // 3. Stress test: break + all 5 independent AMBER Risk Watches
    const stressedBytes = buildCleanXlsxBytes([
      {
        name: "Stressed_Refiner",
        rows: [
          ["Stressed Refining & Chemicals ($ in millions)"],
          ["Metric", "FY 2025"],
          ["WTI Crude Oil Price ($/bbl)", 80],
          ["RBOB Gasoline Price ($/bbl)", 92],
          ["ULSD Distillate Price ($/bbl)", 92],
          ["3-2-1 Crack Spread ($/bbl)", 15], // BREAK: expected 12!
          ["Plant Utilization (%)", 0.68], // < 75% WATCH_LOW_UTIL!
          ["Realized Refining Margin ($/bbl)", 7.0], // < $8/bbl WATCH_THIN_REFINING_MARGIN!
          ["Crack Capture Rate (%)", 0.58], // < 65% WATCH_LOW_CAPTURE!
          ["Total Revenue", 10000],
          ["Feedstock and Energy Costs", 7000],
          ["Feedstock and Energy % of Revenue", 0.7], // > 65% WATCH_HIGH_FEEDSTOCK_PCT!
          ["Adjusted EBITDA", 1000],
          ["Turnaround CapEx", 250], // 25% > 20% WATCH_HEAVY_TURNAROUND!
        ],
      },
    ]);
    const rStress = runChemRefiningAudit({ xlsxModel: await parseXlsxBytes(stressedBytes, "stress_chem.xlsx") });
    expect(rStress.overallStatus).toBe("FAIL");
    expect(rStress.checks.some((c) => c.accountKey === "CHEM_CRACK_SPREAD_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "CHEM_WATCH_LOW_UTIL" && c.status === "WARNING")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "CHEM_WATCH_LOW_CAPTURE" && c.status === "WARNING")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "CHEM_WATCH_THIN_REFINING_MARGIN" && c.status === "WARNING")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "CHEM_WATCH_HIGH_FEEDSTOCK_PCT" && c.status === "WARNING")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "CHEM_WATCH_HEAVY_TURNAROUND" && c.status === "WARNING")).toBe(true);
  });

  test("58-Pillar IC Deal-Room Exact 100% Weights (42×2% + 16×1% = 100%) + Non-Chem Upstream E&P (ASC 932) Rejection", async () => {
    const basfBytes = buildCleanXlsxBytes([
      {
        name: "BASF_EUR",
        rows: [
          ["BASF SE Chemicals (€ in millions)"],
          ["Metric", "FY 2025"],
          ["Realized Selling Price (€/MT)", 1400],
          ["Unit Feedstock Cost (€/MT)", 850],
          ["Chemical Unit Cash Margin (€/MT)", 550],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(basfBytes, "basf.xlsx");
    const dr = runExecutiveDiligenceSuite({ xlsxModel: wb });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(58);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const chemPillar = dr.pillars.find((p) => p.id === "CHEM_REFINING_MATERIALS");
    expect(chemPillar?.status).toBe("PASS");
    expect(chemPillar?.weight).toBe(1);
    const defPillar = dr.pillars.find((p) => p.id === "DEFENSE_AERO_CONTRACTS");
    expect(defPillar?.weight).toBe(1);

    // Empty Deal-Room also sums to 100% exact across all pillars
    const emptyDr = runExecutiveDiligenceSuite({});
    expect(emptyDr.pillars.length).toBeGreaterThanOrEqual(58);
    expect(emptyDr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);

    // Upstream E&P Reserves (ASC 932 / SMOG / PV-10) MUST be rejected!
    const epBytes = buildCleanXlsxBytes([
      {
        name: "Exxon_Upstream_EP",
        rows: [
          ["ASC 932 Upstream E&P Proved Reserves & SMOG PV-10 ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Proved Reserves (MMBOE)", 18000],
          ["PV-10 Value", 120000],
          ["WTI Crude Oil Price ($/bbl)", 75],
        ],
      },
    ]);
    expect(runChemRefiningAudit({ xlsxModel: await parseXlsxBytes(epBytes, "ep.xlsx") }).overallStatus).toBe("INCOMPLETE");
  });

  test("930 Canonical Functions: 10 new v8.0.0 LEGACY.* Odd-Coupon Bond & Depreciation handlers + 9-arg ARRAYFORMULA + strict empty_arg/boolean + 930/930 unique Oracle rows", () => {
    const ctx = {
      currentSheet: "S",
      getCellValue: () => ({ status: "OK" as const, value: null }),
    };
    expect(
      Number(
        evaluateFormula("=LEGACY.ODDFPRICE(DATE(2026,4,1),DATE(2030,11,15),DATE(2026,2,1),DATE(2026,11,15),0.06,0.055,100,2,0)", ctx).value,
      ),
    ).toBeGreaterThan(100);
    expect(
      Number(
        evaluateFormula("=LEGACY.ODDFYIELD(DATE(2026,4,1),DATE(2030,11,15),DATE(2026,2,1),DATE(2026,11,15),0.06,102.0,100,2,0)", ctx).value,
      ),
    ).toBeCloseTo(0.055, 2);
    expect(Number(evaluateFormula("=LEGACY.ODDLPRICE(DATE(2026,4,1),DATE(2026,9,15),DATE(2026,2,15),0.05,0.045,100,2,0)", ctx).value)).toBeGreaterThan(100);
    expect(Number(evaluateFormula("=LEGACY.ODDLYIELD(DATE(2026,4,1),DATE(2026,9,15),DATE(2026,2,15),0.05,100.2,100,2,0)", ctx).value)).toBeCloseTo(0.045, 2);
    expect(Number(evaluateFormula("=LEGACY.AMORLINC(12000,DATE(2026,3,1),DATE(2026,12,31),1000,1,0.15,0)", ctx).value)).toBe(1800);
    expect(Number(evaluateFormula("=LEGACY.AMORDEGRC(12000,DATE(2026,3,1),DATE(2026,12,31),1000,1,0.15,0)", ctx).value)).toBeGreaterThan(2000);
    expect(Number(evaluateFormula("=LEGACY.FVSCHEDULE(5000,0.07)", ctx).value)).toBeCloseTo(5350, 8);
    expect(Number(evaluateFormula("=LEGACY.SLN(50000,5000,9)", ctx).value)).toBe(5000);
    expect(Number(evaluateFormula("=LEGACY.SYD(50000,5000,9,2)", ctx).value)).toBe(8000);
    expect(Number(evaluateFormula("=LEGACY.DDB(50000,5000,9,2,2)", ctx).value)).toBeCloseTo(50000 * (2 / 9) * (7 / 9), 8);

    // Strict empty_arg, boolean guards & 9-arg ARRAYFORMULA broadcast!
    expect(evaluateFormula("=LEGACY.SLN(,5000,9)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.SYD(50000,TRUE,9,2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.DDB(50000,5000,9,2,TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.FVSCHEDULE(TRUE,0.07)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.AMORLINC(12000,DATE(2026,3,1),DATE(2026,12,31),TRUE,1,0.15,0)", ctx)).toEqual({
      status: "ERROR",
      errorCode: "#VALUE!",
    });
    expect(Number(evaluateFormula("=INDEX(ARRAYFORMULA(LEGACY.SLN(VSTACK(50000,95000),5000,9)),2,1)", ctx).value)).toBe(10000);
    expect(
      Number(
        evaluateFormula(
          "=INDEX(ARRAYFORMULA(LEGACY.ODDFPRICE(DATE(2026,4,1),DATE(2030,11,15),DATE(2026,2,1),DATE(2026,11,15),0.06,VSTACK(0.05,0.06),100,2,0)),2,1)",
          ctx,
        ).value,
      ),
    ).toBeCloseTo(100, 1);

    // Verify 930/930 strictly unique Live Calc Oracle rows!!
    const oracleSrc = readFileSync(join(process.cwd(), "tests/oracle/libreoffice_xlsx_oracle.test.ts"), "utf8");
    const rowRe = /^\s*\["([A-Z0-9_]+)",\s*\{\s*formula:\s*(?:"([^"]+)"|'([^']+)')\s*\}\],/gm;
    const seenLabels = new Set<string>();
    const seenFormulas = new Set<string>();
    const dupLabels: string[] = [];
    const dupFormulas: string[] = [];
    let m: RegExpExecArray | null;
    while ((m = rowRe.exec(oracleSrc)) !== null) {
      const lbl = m[1]!;
      const f = m[2] ?? m[3]!;
      if (seenLabels.has(lbl)) dupLabels.push(lbl);
      if (seenFormulas.has(f)) dupFormulas.push(f);
      seenLabels.add(lbl);
      seenFormulas.add(f);
    }
    expect(seenLabels.size).toBeGreaterThanOrEqual(930);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot chem` end-to-end + Web Studio v8.0.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v80-"));
    try {
      const inPath = join(dir, "valero.xlsx");
      const outXlsx = join(dir, "valero_audit.xlsx");
      const outMemo = join(dir, "valero_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "Valero_Crack",
            rows: [
              ["Valero Refining ($ in millions)"],
              ["Metric", "FY 2025"],
              ["WTI Crude Oil Price ($/bbl)", 70],
              ["RBOB Gasoline Price ($/bbl)", 94],
              ["ULSD Distillate Price ($/bbl)", 97],
              ["3-2-1 Crack Spread ($/bbl)", 25],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "chem",
          inPath,
          "--client",
          "Valero Energy Corp.",
          "--out-xlsx",
          outXlsx,
          "--out-memo",
          outMemo,
          "--json",
          "--fail-on-red",
        ],
        { encoding: "utf-8" },
      );
      expect(res.status).toBe(0);
      const parsed = JSON.parse(res.stdout);
      expect(parsed.overallStatus).toBe("PASS");
      expect(parsed.passCount).toBe(1);
      expect(readFileSync(outMemo, "utf8")).toContain("Crossfoot Institutional Chemicals, Petrochemicals, Oil Refining & Basic Materials Audit Memo");
      expect(readFileSync(outMemo, "utf8")).toContain("Valero Energy Corp.");
      expect(buildChemRefiningAuditMemoMarkdown(parsed, { clientName: "Valero Energy Corp." })).toContain("Valero Energy Corp.");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }

    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(CROSSFOOT_VERSION).toMatch(/^(?:[89]|[1-9]\d+)\.\d+\./);
    expect(html).toContain('id="open-chem-btn"');
    expect(html).toContain('id="chem-panel"');
    expect(html).toMatch(/(?:5[89]|[6-9]\d) Pillars/);
    expect(html).not.toMatch(/\sstyle=/i);
    expect(mainTs).not.toMatch(/\.innerHTML\b|\.outerHTML\b/);
  });
});
