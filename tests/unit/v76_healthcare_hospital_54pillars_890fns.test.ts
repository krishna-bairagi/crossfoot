import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "fs";
import { tmpdir } from "os";
import { join } from "path";
import { spawnSync } from "child_process";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportHealthcareHospitalAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import {
  buildHealthcareHospitalAuditMemoMarkdown,
  CROSSFOOT_VERSION,
  runExecutiveDiligenceSuite,
  runHealthcareHospitalAudit,
} from "../../packages/core/src/index.ts";

describe("Crossfoot v7.6.0 — Commercial Engine #54 Healthcare Systems, Hospitals & Managed Care + 54-Pillar Deal-Room + 890 Canonical Functions", () => {
  test("Institutional Managed Care (UNH/Elevance) & Hospital System (HCA) Model: 2-period PASS across all 14 proofs + Carryforward + Breaks + 5 AMBER Watches", async () => {
    const cleanBytes = buildCleanXlsxBytes([
      {
        name: "UNH_HCA_Model",
        rows: [
          ["UnitedHealth & HCA Healthcare Model ($ in millions, Members in millions, Admissions in thousands, Patient Days in thousands)"],
          ["Metric", "FY 2024", "FY 2025"],
          // Managed Care / Payer
          ["Beginning Medical Members", 50.0, 52.0],
          ["New Member Enrollments", 8.0, 8.5],
          ["Disenrolled Members", 6.0, 6.5],
          ["Ending Medical Members", 52.0, 54.0],
          ["PMPM Premium ($)", 500.0, 520.0],
          ["PMPM Medical Cost ($)", 420.0, 442.0],
          ["PMPM Medical Margin ($)", 80.0, 78.0],
          ["Premium Revenue", 306000, 330720], // avg(50,52)=51*500*12=306000; avg(52,54)=53*520*12=330720
          ["Medical Claims Expense", 257040, 281112], // 51*420*12=257040; 53*442*12=281112
          ["Medical Loss Ratio (MLR %)", 0.84, 0.85],
          ["Operating Costs", 42840, 42993.6], // 14%, 13% of Premium Revenue
          ["Operating Cost Ratio (%)", 0.14, 0.13],
          ["Combined Ratio (%)", 0.98, 0.98],
          ["Medical Claims Payable (IBNR)", 35210.96, 38508.49], // 50 days of daily claims (365d)
          ["Days Claims Payable (DCP)", 50.0, 50.0],
          // Hospital System
          ["Staffed Beds", 40000, 42000],
          ["Inpatient Patient Days", 10950, 11804.1], // 75% of 40000*365=10950K; 77% of 42000*365=11804.1K
          ["Bed Occupancy Rate (%)", 0.75, 0.77],
          ["Inpatient Admissions", 2190, 2360.82], // ALOS = 5.0d
          ["Average Length of Stay (ALOS)", 5.0, 5.0],
          ["Adjusted Admissions", 3600, 3800], // 3.6M, 3.8M
          ["Net Patient Service Revenue", 64800, 72200], // $18,000 / $19,000 per adj admission
          ["Net Patient Revenue per Adjusted Admission ($)", 18000, 19000],
          ["Net Patient Accounts Receivable", 8876.71, 9890.41], // 50 days in AR
          ["Days in Accounts Receivable", 50.0, 50.0],
          ["Salaries and Benefits", 29160, 33212], // 45%, 46% of Net Patient Service Rev
          ["Labor % of Revenue", 0.45, 0.46],
          ["Uncompensated Care", 3240, 3610], // 5%, 5%
          ["Uncompensated Care % of Revenue", 0.05, 0.05],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(cleanBytes, "unh_hca_model.xlsx");
    const r = runHealthcareHospitalAudit({ xlsxModel: wb });
    expect(r.overallStatus).toBe("PASS");
    expect(r.failCount).toBe(0);
    expect(r.warningCount).toBe(0);
    expect(r.passCount).toBe(29); // 14 proofs × 2 periods + 1 member carryforward = 29!
    expect(r.metrics.latestMlrPct).toBeCloseTo(0.85, 4);
    expect(r.metrics.latestDcpDays).toBeCloseTo(50.0, 1);
    expect(r.metrics.latestOccupancyPct).toBeCloseTo(0.77, 4);
    expect(r.metrics.latestRevPerAdjAdm).toBe(19000);

    // Export 2-tab live =COUNTIF .xlsx and verify reload
    const outXlsx = exportHealthcareHospitalAuditXlsx(r, { clientName: "UnitedHealth / HCA" });
    const parsedOut = await parseXlsxBytes(outXlsx, "hc_out.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Healthcare_Audit", "_Crossfoot_Healthcare_Sched"]);
    expect(parsedOut.sheets[0]!.cells.get("B6")?.evaluatedValue).toBe(29);

    // Stress test: breaks + all 5 independent AMBER Risk Watches
    const stressedBytes = buildCleanXlsxBytes([
      {
        name: "Stressed_Healthcare",
        rows: [
          ["Stressed Payer & Hospital ($ in millions, Members in millions, Admissions in thousands, Patient Days in thousands)"],
          ["Metric", "FY 2025"],
          ["Beginning Medical Members", 10],
          ["New Member Enrollments", 2],
          ["Disenrolled Members", 1],
          ["Ending Medical Members", 10.5], // BREAK: expected 11!
          ["Premium Revenue", 10000],
          ["Medical Claims Expense", 9200],
          ["Medical Loss Ratio (MLR %)", 0.92], // > 90% WATCH_MLR_BREACH!
          ["Medical Claims Payable (IBNR)", 756.16],
          ["Days Claims Payable (DCP)", 30.0], // < 35d WATCH_THIN_IBNR_DCP!
          ["Staffed Beds", 10000],
          ["Inpatient Patient Days", 1825],
          ["Bed Occupancy Rate (%)", 0.5], // < 60% WATCH_LOW_OCCUPANCY!
          ["Net Patient Service Revenue", 3650],
          ["Net Patient Accounts Receivable", 700],
          ["Days in Accounts Receivable", 70.0], // > 65d WATCH_HIGH_DAYS_AR!
          ["Salaries and Benefits", 2007.5],
          ["Labor % of Revenue", 0.55], // > 52% WATCH_HIGH_LABOR_PCT!
        ],
      },
    ]);
    const rStress = runHealthcareHospitalAudit({ xlsxModel: await parseXlsxBytes(stressedBytes, "stress_hc.xlsx") });
    expect(rStress.overallStatus).toBe("FAIL");
    expect(rStress.checks.some((c) => c.accountKey === "HC_MEMBER_ROLLFORWARD_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "HC_WATCH_MLR_BAND" && c.status === "WARNING")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "HC_WATCH_DCP_THIN" && c.status === "WARNING")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "HC_WATCH_LOW_OCCUPANCY" && c.status === "WARNING")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "HC_WATCH_HIGH_DAR" && c.status === "WARNING")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "HC_WATCH_LABOR_PRESSURE" && c.status === "WARNING")).toBe(true);
  });

  test("54-Pillar IC Deal-Room Exact 100% Weights (46×2% + 8×1% = 100%) + Non-Healthcare P&C Insurer Rejection", async () => {
    const hcaBytes = buildCleanXlsxBytes([
      {
        name: "HCA_Hospital_EUR",
        rows: [
          ["European Hospital Group (€ in millions, Admissions in thousands, Patient Days in thousands)"],
          ["Metric", "FY 2025"],
          ["Staffed Beds", 20000],
          ["Inpatient Patient Days", 5110],
          ["Bed Occupancy Rate (%)", 0.7], // 5110K / (20000*365) = 70%
          ["Inpatient Admissions", 1022],
          ["Average Length of Stay (ALOS)", 5.0],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(hcaBytes, "euro_hosp.xlsx");
    const dr = runExecutiveDiligenceSuite({ xlsxModel: wb });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(54);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const hcPillar = dr.pillars.find((p) => p.id === "HEALTHCARE_HOSPITAL_PAYER");
    expect(hcPillar?.status).toBe("PASS");
    expect(hcPillar?.weight).toBe(1);
    const kpiPillar = dr.pillars.find((p) => p.id === "WORKING_CAPITAL_KPIS");
    expect(kpiPillar?.weight).toBe(1);

    // Empty Deal-Room also sums to 100% exact
    const emptyDr = runExecutiveDiligenceSuite({});
    expect(emptyDr.pillars.length).toBeGreaterThanOrEqual(54);
    expect(emptyDr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);

    // Non-Healthcare P&C Insurance sheet MUST be rejected (INCOMPLETE)
    const pcBytes = buildCleanXlsxBytes([
      {
        name: "Chubb_PC_Insurer",
        rows: [
          ["Chubb Property & Casualty Underwriting ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Net Earned Premiums", 45000],
          ["Incurred Losses", 27000],
          ["Loss Ratio (%)", 0.6],
          ["Combined Ratio (%)", 0.88],
        ],
      },
    ]);
    const rPc = runHealthcareHospitalAudit({ xlsxModel: await parseXlsxBytes(pcBytes, "chubb.xlsx") });
    expect(rPc.overallStatus).toBe("INCOMPLETE");
  });

  test("890 Canonical Functions: 10 new v7.6.0 LEGACY.* Radix & Calendar handlers + ARRAYFORMULA + ISDATE + strict empty_arg + 890/890 unique Oracle rows", () => {
    const emptyCtx = { currentSheet: "S", getCellValue: () => ({ status: "OK" as const, value: null }) };
    expect(evaluateFormula('=LEGACY.BIN2OCT("101101",4)', emptyCtx)).toEqual({ status: "OK", value: "0055" });
    expect(evaluateFormula('=LEGACY.BIN2HEX("11001010",4)', emptyCtx)).toEqual({ status: "OK", value: "00CA" });
    expect(evaluateFormula('=LEGACY.OCT2BIN("75",8)', emptyCtx)).toEqual({ status: "OK", value: "00111101" });
    expect(evaluateFormula('=LEGACY.OCT2HEX("345",4)', emptyCtx)).toEqual({ status: "OK", value: "00E5" });
    expect(evaluateFormula('=LEGACY.HEX2OCT("7B",4)', emptyCtx)).toEqual({ status: "OK", value: "0173" });
    expect(evaluateFormula("=LEGACY.NETWORKDAYS(DATE(2026,1,5),DATE(2026,1,23),DATE(2026,1,19))", emptyCtx)).toEqual({
      status: "OK",
      value: 14,
    });
    expect(evaluateFormula("=LEGACY.WORKDAY(DATE(2026,1,5),12,DATE(2026,1,19))", emptyCtx)).toEqual({
      status: "OK",
      value: 46044,
    });
    expect(evaluateFormula("=LEGACY.EDATE(DATE(2026,1,31),7)", emptyCtx)).toEqual({ status: "OK", value: 46265 });
    expect(evaluateFormula("=LEGACY.EOMONTH(DATE(2026,1,15),1)", emptyCtx)).toEqual({ status: "OK", value: 46081 });
    expect(Number(evaluateFormula("=LEGACY.YEARFRAC(DATE(2026,3,1),DATE(2026,9,1),3)", emptyCtx).value)).toBeCloseTo(
      184 / 365,
      10,
    );

    // ISDATE recognizes LEGACY.EDATE / LEGACY.EOMONTH / LEGACY.WORKDAY
    expect(evaluateFormula("=ISDATE(LEGACY.EDATE(DATE(2026,1,31),7))", emptyCtx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=ISDATE(LEGACY.EOMONTH(DATE(2026,1,15),1))", emptyCtx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=ISDATE(LEGACY.WORKDAY(DATE(2026,1,5),12))", emptyCtx)).toEqual({ status: "OK", value: true });

    // Strict empty_arg, boolean guards & ARRAYFORMULA broadcast (incl. 2-arg cap on NETWORKDAYS/WORKDAY!)
    expect(evaluateFormula("=LEGACY.YEARFRAC(,DATE(2026,9,1),3)", emptyCtx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.YEARFRAC(TRUE,DATE(2026,9,1),3)", emptyCtx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.EDATE(,7)", emptyCtx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.EOMONTH(DATE(2026,1,15),TRUE)", emptyCtx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.NETWORKDAYS(DATE(2026,1,5),)", emptyCtx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.WORKDAY(DATE(2026,1,5),TRUE)", emptyCtx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=INDEX(ARRAYFORMULA(LEGACY.BIN2HEX(VSTACK("1010","1111"),4)),2,1)', emptyCtx)).toEqual({
      status: "OK",
      value: "000F",
    });
    expect(evaluateFormula("=INDEX(ARRAYFORMULA(LEGACY.EOMONTH(DATE(2026,1,15),VSTACK(0,1))),2,1)", emptyCtx)).toEqual({
      status: "OK",
      value: 46081,
    });

    // Verify 890/890 strictly unique Live Calc Oracle rows!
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
    expect(seenLabels.size).toBeGreaterThanOrEqual(890);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot healthcare` end-to-end + Web Studio v7.6.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v76-"));
    try {
      const inPath = join(dir, "unh.xlsx");
      const outXlsx = join(dir, "unh_audit.xlsx");
      const outMemo = join(dir, "unh_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "UNH_Payer",
            rows: [
              ["UnitedHealth Group Managed Care ($ in millions)"],
              ["Metric", "FY 2025"],
              ["Premium Revenue", 300000],
              ["Medical Claims Expense", 255000],
              ["Medical Loss Ratio (MLR %)", 0.85],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "healthcare",
          inPath,
          "--client",
          "UnitedHealth Group",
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
      expect(readFileSync(outMemo, "utf8")).toContain("Crossfoot Healthcare Systems, Hospitals & Managed Care Audit Memo");
      expect(readFileSync(outMemo, "utf8")).toContain("UnitedHealth Group");
      expect(buildHealthcareHospitalAuditMemoMarkdown(parsed, { clientName: "UnitedHealth Group" })).toContain("UnitedHealth Group");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }

    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(CROSSFOOT_VERSION).toMatch(/^(?:[7-9]|\d{2,})\./);
    expect(html).toContain('id="open-healthcare-btn"');
    expect(html).toContain('id="healthcare-panel"');
    expect(html).toMatch(/(?:5[4-9]|[6-9]\d) Pillars/);
    expect(html).not.toMatch(/\sstyle=/i);
    expect(mainTs).not.toMatch(/\.innerHTML\b|\.outerHTML\b/);
  });
});
