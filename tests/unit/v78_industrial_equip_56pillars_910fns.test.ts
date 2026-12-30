import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "fs";
import { tmpdir } from "os";
import { join } from "path";
import { spawnSync } from "child_process";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportIndustrialEquipAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import {
  buildIndustrialEquipAuditMemoMarkdown,
  CROSSFOOT_VERSION,
  runExecutiveDiligenceSuite,
  runIndustrialEquipAudit,
} from "../../packages/core/src/index.ts";

describe("Crossfoot v7.8.0 — Commercial Engine #56 Industrial Machinery, Equipment Rental, MRO & Construction Engineering + 56-Pillar Deal-Room + 910 Canonical Functions", () => {
  test("Institutional Equipment Rental (URI/Ashtead), Industrial OEM/MRO (Caterpillar/Honeywell) & Construction EPC (Fluor/Jacobs): 2-period PASS across all 16 proofs + Breaks + 5 AMBER Watches", async () => {
    const cleanBytes = buildCleanXlsxBytes([
      {
        name: "URI_CAT_Fluor_Model",
        rows: [
          ["United Rentals, Caterpillar & Fluor Industrial Model ($ in millions, Fleet Days in thousands)"],
          ["Metric", "FY 2024", "FY 2025"],
          // Equipment Rental Fleet & OEC
          ["Beginning Fleet OEC", 20000, 22000],
          ["Gross Rental CapEx", 3500, 3800],
          ["Fleet OEC Disposals", 1500, 1800],
          ["Ending Fleet OEC", 22000, 24000],
          ["Disposal Proceeds", 1200, 1400],
          ["Net Rental CapEx", 2300, 2400],
          ["Rental Revenue", 11550, 12650],
          ["Days on Rent (in thousands)", 680, 700],
          ["Available Fleet Days (in thousands)", 1000, 1000],
          ["Time Utilization (%)", 0.68, 0.7],
          ["Dollar Utilization (%)", 0.55, 0.55], // 11550/21000=0.55, 12650/23000=0.55
          ["Average Fleet Age (months)", 46, 48],
          // Industrial OEM, Aftermarket MRO & Backlog
          ["Total Industrial Revenue", 50000, 54000],
          ["Aftermarket Parts & Service Revenue", 15000, 16740],
          ["Aftermarket Mix (%)", 0.3, 0.31],
          ["New Orders", 55000, 59400],
          ["Book-to-Bill (x)", 1.1, 1.1],
          ["Beginning Backlog", 30000, 35000],
          ["Ending Backlog", 35000, 40400],
          ["Backlog Months Coverage", 8.4, 8.9778], // 35000/(50000/12)=8.4, 40400/(54000/12)=8.9778
          // ASC 606 Construction POC & CIE/BIE
          ["Total Contract Value", 10000, 10000],
          ["Cumulative Costs Incurred", 4000, 6000],
          ["Estimated Total Cost at Completion (EAC)", 8000, 8000],
          ["Percentage of Completion (%)", 0.5, 0.75],
          ["Cumulative Earned Revenue", 5000, 7500],
          ["Progress Billings to Date", 4500, 7200],
          ["Costs in Excess of Billings (CIE)", 800, 700],
          ["Billings in Excess of Costs (BIE)", 300, 400], // CIE - BIE = 500 (=5000-4500), 300 (=7500-7200)
          // Industrial Gross Profit & EBITDA
          ["Cost of Goods Sold", 34000, 36180],
          ["Gross Profit", 16000, 17820],
          ["Gross Margin (%)", 0.32, 0.33],
          ["Adjusted EBITDA", 10000, 11340],
          ["Adjusted EBITDA Margin (%)", 0.2, 0.21],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(cleanBytes, "uri_cat_fluor.xlsx");
    const r = runIndustrialEquipAudit({ xlsxModel: wb });
    expect(r.overallStatus).toBe("PASS");
    expect(r.failCount).toBe(0);
    expect(r.warningCount).toBe(0);
    // 14 per-period proofs × 2 periods + 2 carryforward proofs (OEC + Backlog) = 30 PASS!
    expect(r.passCount).toBe(30);
    expect(r.metrics.latestTimeUtilPct).toBeCloseTo(0.7, 4);
    expect(r.metrics.latestDollarUtilPct).toBeCloseTo(0.55, 4);
    expect(r.metrics.latestBookToBill).toBeCloseTo(1.1, 4);
    expect(r.metrics.latestAftermarketMixPct).toBeCloseTo(0.31, 4);
    expect(r.metrics.latestPocPct).toBeCloseTo(0.75, 4);

    // Export 2-tab live =COUNTIF .xlsx and verify reload
    const outXlsx = exportIndustrialEquipAuditXlsx(r, { clientName: "URI / CAT / Fluor" });
    const parsedOut = await parseXlsxBytes(outXlsx, "ind_out.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Industrial_Audit", "_Crossfoot_Industrial_Sched"]);
    expect(parsedOut.sheets[0]!.cells.get("B6")?.evaluatedValue).toBe(30);

    // Stress test: break + all 5 independent AMBER Risk Watches
    const stressedBytes = buildCleanXlsxBytes([
      {
        name: "Stressed_Industrial",
        rows: [
          ["Stressed Equipment Rental & EPC Co ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Days on Rent", 550],
          ["Available Fleet Days", 1000],
          ["Time Utilization (%)", 0.55], // < 60% WATCH_LOW_TIME_UTIL!
          ["Ending Fleet OEC", 10000],
          ["Rental Revenue", 4000],
          ["Dollar Utilization (%)", 0.4], // < 45% WATCH_LOW_DOLLAR_UTIL!
          ["Average Fleet Age (months)", 60], // > 54 mos WATCH_AGING_FLEET!
          ["Total Industrial Revenue", 5000],
          ["New Orders", 4250],
          ["Book-to-Bill (x)", 0.85], // < 0.90x WATCH_WEAK_BOOK_TO_BILL!
          ["Total Contract Value", 10000],
          ["Cumulative Costs Incurred", 4000],
          ["Estimated Total Cost at Completion (EAC)", 8000],
          ["Percentage of Completion (%)", 0.6], // BREAK: expected 50%!
          ["Costs in Excess of Billings (CIE)", 1000], // 20% of Total Rev > 15% WATCH_HIGH_UNDERBILLING!
        ],
      },
    ]);
    const rStress = runIndustrialEquipAudit({ xlsxModel: await parseXlsxBytes(stressedBytes, "stress_ind.xlsx") });
    expect(rStress.overallStatus).toBe("FAIL");
    expect(rStress.checks.some((c) => c.accountKey === "IND_POC_PCT_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "IND_WATCH_LOW_TIME_UTIL" && c.status === "WARNING")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "IND_WATCH_LOW_DOLLAR_UTIL" && c.status === "WARNING")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "IND_WATCH_WEAK_BOOK_TO_BILL" && c.status === "WARNING")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "IND_WATCH_AGING_FLEET" && c.status === "WARNING")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "IND_WATCH_HIGH_UNDERBILLING" && c.status === "WARNING")).toBe(true);
  });

  test("56-Pillar IC Deal-Room Exact 100% Weights (44×2% + 12×1% = 100%) + Non-Industrial SaaS/Defense Rejection", async () => {
    const catBytes = buildCleanXlsxBytes([
      {
        name: "Ashtead_GBP",
        rows: [
          ["Ashtead Group Equipment Rental (£ in millions)"],
          ["Metric", "FY 2025"],
          ["Beginning Fleet OEC", 14000],
          ["Gross Rental CapEx", 3000],
          ["Fleet OEC Disposals", 1000],
          ["Ending Fleet OEC", 16000],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(catBytes, "ashtead.xlsx");
    const dr = runExecutiveDiligenceSuite({ xlsxModel: wb });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(56);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const indPillar = dr.pillars.find((p) => p.id === "INDUSTRIAL_EQUIP_MRO");
    expect(indPillar?.status).toBe("PASS");
    expect(indPillar?.weight).toBe(1);
    const saasPillar = dr.pillars.find((p) => p.id === "SAAS_COHORT");
    expect(saasPillar?.weight).toBe(1);

    // Empty Deal-Room also sums to 100% exact across all pillars
    const emptyDr = runExecutiveDiligenceSuite({});
    expect(emptyDr.pillars.length).toBeGreaterThanOrEqual(56);
    expect(emptyDr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);

    // Non-Industrial SaaS & Defense sheets MUST be rejected (INCOMPLETE)
    const saasBytes = buildCleanXlsxBytes([
      {
        name: "SaaS_ARR",
        rows: [
          ["Enterprise SaaS ARR & NDR ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Total Revenue", 500],
          ["Gross Profit", 400],
          ["Gross Margin (%)", 0.8],
        ],
      },
    ]);
    expect(runIndustrialEquipAudit({ xlsxModel: await parseXlsxBytes(saasBytes, "saas.xlsx") }).overallStatus).toBe("INCOMPLETE");

    const defBytes = buildCleanXlsxBytes([
      {
        name: "Defense_Contract",
        rows: [
          ["Lockheed Martin Defense Funded Backlog ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Total Revenue", 60000],
          ["New Orders", 66000],
          ["Book-to-Bill (x)", 1.1],
        ],
      },
    ]);
    expect(runIndustrialEquipAudit({ xlsxModel: await parseXlsxBytes(defBytes, "defense.xlsx") }).overallStatus).toBe("INCOMPLETE");
  });

  test("910 Canonical Functions: 10 new v7.8.0 LEGACY.* Fixed-Income/Bond Coupon handlers + ISDATE + ARRAYFORMULA + strict empty_arg/boolean + 910/910 unique Oracle rows", () => {
    const ctx = {
      currentSheet: "S",
      getCellValue: () => ({ status: "OK" as const, value: null }),
    };
    expect(Number(evaluateFormula("=LEGACY.DISC(DATE(2026,1,15),DATE(2026,7,15),97.5,100,2)", ctx).value)).toBeCloseTo(
      ((100 - 97.5) / 100) * (360 / 181),
      8,
    );
    expect(Number(evaluateFormula("=LEGACY.INTRATE(DATE(2026,1,15),DATE(2026,7,15),980,1000,2)", ctx).value)).toBeCloseTo(
      ((1000 - 980) / 980) * (360 / 181),
      8,
    );
    expect(Number(evaluateFormula("=LEGACY.RECEIVED(DATE(2026,1,15),DATE(2026,7,15),980,0.04,2)", ctx).value)).toBeCloseTo(
      980 / (1 - 0.04 * (181 / 360)),
      8,
    );
    expect(Number(evaluateFormula("=LEGACY.PRICEDISC(DATE(2026,1,15),DATE(2026,7,15),0.045,100,2)", ctx).value)).toBeCloseTo(
      100 - 0.045 * 100 * (181 / 360),
      8,
    );
    expect(Number(evaluateFormula("=LEGACY.COUPNUM(DATE(2026,3,15),DATE(2028,11,15),2,1)", ctx).value)).toBe(6);
    expect(Number(evaluateFormula("=LEGACY.COUPDAYS(DATE(2026,3,15),DATE(2028,11,15),2,1)", ctx).value)).toBe(181);
    expect(Number(evaluateFormula("=LEGACY.COUPDAYBS(DATE(2026,3,15),DATE(2028,11,15),2,1)", ctx).value)).toBe(120);
    expect(Number(evaluateFormula("=LEGACY.COUPDAYSNC(DATE(2026,3,15),DATE(2028,11,15),2,1)", ctx).value)).toBe(61);
    expect(Number(evaluateFormula("=LEGACY.COUPPCD(DATE(2026,3,15),DATE(2028,11,15),2,1)", ctx).value)).toBe(45976);
    expect(Number(evaluateFormula("=LEGACY.COUPNCD(DATE(2026,3,15),DATE(2028,11,15),2,1)", ctx).value)).toBe(46157);
    expect(evaluateFormula("=ISDATE(LEGACY.COUPPCD(DATE(2026,3,15),DATE(2028,11,15),2,1))", ctx).value).toBe(true);
    expect(evaluateFormula("=ISDATE(LEGACY.COUPNCD(DATE(2026,3,15),DATE(2028,11,15),2,1))", ctx).value).toBe(true);

    // Strict empty_arg, boolean guards & ARRAYFORMULA broadcast
    expect(evaluateFormula("=LEGACY.DISC(,DATE(2026,7,15),97.5,100,2)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.INTRATE(DATE(2026,1,15),DATE(2026,7,15),TRUE,1000,2)", ctx)).toEqual({
      status: "ERROR",
      errorCode: "#VALUE!",
    });
    expect(evaluateFormula("=LEGACY.COUPNUM(DATE(2026,3,15),,2,1)", ctx)).toEqual({
      status: "ERROR",
      errorCode: "#VALUE!",
    });
    expect(Number(evaluateFormula("=LEGACY.COUPNUM(DATE(2026,3,15),DATE(2028,11,15),2,)", ctx).value)).toBe(6);
    expect(
      Number(evaluateFormula("=INDEX(ARRAYFORMULA(LEGACY.PRICEDISC(DATE(2026,1,15),DATE(2026,7,15),VSTACK(0.04,0.05),100,2)),2,1)", ctx).value),
    ).toBeCloseTo(100 - 0.05 * 100 * (181 / 360), 8);

    // Verify 910/910 strictly unique Live Calc Oracle rows!!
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
    expect(seenLabels.size).toBeGreaterThanOrEqual(910);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot industrial` end-to-end + Web Studio v7.8.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v78-"));
    try {
      const inPath = join(dir, "uri.xlsx");
      const outXlsx = join(dir, "uri_audit.xlsx");
      const outMemo = join(dir, "uri_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "URI_Fleet",
            rows: [
              ["United Rentals Fleet Utilization ($ in millions)"],
              ["Metric", "FY 2025"],
              ["Days on Rent", 700],
              ["Available Fleet Days", 1000],
              ["Time Utilization (%)", 0.7],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "industrial",
          inPath,
          "--client",
          "United Rentals Inc.",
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
      expect(readFileSync(outMemo, "utf8")).toContain("Crossfoot Industrial Machinery, Equipment Rental, MRO & Construction Engineering Audit Memo");
      expect(readFileSync(outMemo, "utf8")).toContain("United Rentals Inc.");
      expect(buildIndustrialEquipAuditMemoMarkdown(parsed, { clientName: "United Rentals Inc." })).toContain("United Rentals Inc.");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }

    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(CROSSFOOT_VERSION).toMatch(/^(?:[7-9]|\d{2,})\./);
    expect(html).toContain('id="open-industrial-btn"');
    expect(html).toContain('id="industrial-panel"');
    expect(html).toMatch(/(?:5[6-9]|[6-9]\d) Pillars/);
    expect(html).not.toMatch(/\sstyle=/i);
    expect(mainTs).not.toMatch(/\.innerHTML\b|\.outerHTML\b/);
  });
});
