import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  renderClinicalDiagnosticsLabsAuditMarkdown,
  runClinicalDiagnosticsLabsAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportClinicalDiagnosticsLabsAuditXlsx,
  parseXlsxBytes,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v12.1.0 — Institutional Clinical Diagnostics, Reference Labs & Molecular Oncology (#99), 99-Pillar Deal-Room & 1,340 CANONICAL FNS!", () => {
  test("PASS: Clean Quest Diagnostics 2-period clinical lab schedule ties all 14 proofs + 2-tab live COUNTIF 54-col .xlsx export", async () => {
    const rawBytes = buildCleanXlsxBytes([
      {
        name: "Quest_Diag_2025",
        rows: [
          ["Quest Diagnostics — Clinical Reference Labs ($ in millions)"],
          ["Line Item", "FY 2024", "FY 2025"],
          ["Gross Billed Patient Charges", 25000, 27000],
          ["Contractual Allowances", 15000, 16200],
          ["Routine Clinical Testing Revenue", 6000, 6480],
          ["Esoteric Testing Revenue", 3000, 3240],
          ["Other Diagnostic Revenue", 1000, 1080],
          ["Total Net Revenue", 10000, 10800],
          ["Net Realization %", "40.0%", "40.0%"],
          ["Esoteric Revenue Mix %", "30.0%", "30.0%"],
          ["Requisition Volume (millions)", 200.0, 216.0],
          ["Revenue per Requisition ($)", 50.0, 50.0],
          ["Test Volume (millions)", 800.0, 864.0],
          ["Revenue per Test ($)", 12.5, 12.5],
          ["Tests per Requisition", 4.0, 4.0],
          ["Commercial Payor Mix %", "55.0%", "56.0%"],
          ["Medicare & Medicaid Mix %", "25.0%", "24.0%"],
          ["Client & Patient Mix %", "20.0%", "20.0%"],
          ["Beginning Patient Service Centers", 2100, 2200],
          ["Patient Service Centers Opened", 150, 160],
          ["Patient Service Centers Closed", 50, 40],
          ["Ending Patient Service Centers", 2200, 2320],
          ["Net PSC Growth %", "4.76%", "5.45%"],
          ["Cost of Services", 6500, 6912],
          ["Lab Labor Expense", 3200, 3456],
          ["Lab Labor Cost Ratio %", "32.0%", "32.0%"],
          ["Gross Profit", 3500, 3888],
          ["Gross Margin %", "35.0%", "36.0%"],
          ["R&D Expense", 200, 216],
          ["R&D Intensity %", "2.0%", "2.0%"],
          ["Operating Income", 1450, 1620],
          ["Depreciation & Amortization", 500, 540],
          ["EBITDA Adjustments", 50, 0],
          ["Adj. EBITDA", 2000, 2160],
          ["Adj. EBITDA Margin %", "20.0%", "20.0%"],
          ["Patient & Client Accounts Receivable", 1370, 1480],
          ["Days Sales Outstanding (DSO)", 50.0, 50.0],
          ["Lab Equipment CapEx", 250, 270],
          ["Facility CapEx", 150, 162],
          ["Total CapEx", 400, 432],
          ["CapEx Intensity %", "4.0%", "4.0%"],
          ["Operating Cash Flow", 1600, 1752],
          ["Free Cash Flow", 1200, 1320],
          ["FCF Conversion %", "60.0%", "61.11%"],
          ["Total Debt", 4500, 4400],
          ["Unrestricted Cash", 500, 600],
          ["Net Debt", 4000, 3800],
          ["Net Debt / Adj. EBITDA", 2.0, 1.76],
          ["Interest Expense", 200, 180],
          ["Interest Coverage Ratio", 10.0, 12.0],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(rawBytes, "quest_diag_2025.xlsx");
    const rep = runClinicalDiagnosticsLabsAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBeGreaterThanOrEqual(45);
    expect(rep.checks.some((c) => c.kind === "DIAG_GTN_ASC606_PROOF" && c.unit === "MONEY" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "DIAG_REQUISITION_PROOF" && c.unit === "MONEY" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "DIAG_PAYOR_MIX_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "DIAG_PSC_CARRYFORWARD_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "DIAG_DSO_AR_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.metrics.subsector).toBe("REFERENCE_CLINICAL_LABS");
    expect(rep.metrics.latestTotalRevenue).toBe(10800e6);
    expect(rep.metrics.latestDsoDays).toBeCloseTo(50.0, 1);

    const md = renderClinicalDiagnosticsLabsAuditMarkdown(rep, { clientName: "Quest Diagnostics" });
    expect(md).toContain("Quest Diagnostics");
    expect(md).toContain("DSO");

    const xlsxOut = exportClinicalDiagnosticsLabsAuditXlsx(rep, { clientName: "Quest Diagnostics" });
    const parsedOut = await parseXlsxBytes(xlsxOut, "diag_out.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Diag_Audit", "_Crossfoot_Diag_Sched"]);
    const auditSheet = parsedOut.sheets[0]!;
    const formulas = [...auditSheet.cells.values()].map((c) => c.formula ?? "");
    expect(formulas.some((f) => f.includes("COUNTA("))).toBe(true);
    expect(formulas.some((f) => f.includes('COUNTIF(') && f.includes('"PASS"'))).toBe(true);
    const totalCell = [...auditSheet.cells.values()].find((c) => c.formula?.includes("COUNTA("));
    expect(totalCell?.evaluatedValue).toBe(rep.checks.length);
    const schedHeaders = [...parsedOut.sheets[1]!.cells.values()].filter((c) => c.row === 1).map((c) => String(c.cachedValue ?? ""));
    expect(schedHeaders.length).toBe(54);
    expect(schedHeaders).toContain("DSO (Days)");
    expect(schedHeaders).toContain("Net Debt");
  });

  test("FAIL & 5 AMBER Watches: catches Payor Mix != 100%, DSO > 60d, GM < 32%, EBITDA < 18%, Realization < 30% & Leverage > 3.5x", async () => {
    const rawBytes = buildCleanXlsxBytes([
      {
        name: "Lab_Stress",
        rows: [
          ["Labcorp — Clinical Diagnostics Stress ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Gross Billed Patient Charges", 40000],
          ["Contractual Allowances", 30000],
          ["Total Net Revenue", 10000],
          ["Net Realization %", "25.0%"], // < 30% watch
          ["Commercial Payor Mix %", "50.0%"],
          ["Medicare & Medicaid Mix %", "30.0%"],
          ["Client & Patient Mix %", "15.0%"], // Sums to 95% -> FAIL!
          ["Cost of Services", 7200],
          ["Gross Profit", 2800],
          ["Gross Margin %", "28.0%"], // < 32% watch
          ["Adj. EBITDA", 1500],
          ["Adj. EBITDA Margin %", "15.0%"], // < 18% watch
          ["Accounts Receivable", 1918],
          ["Days Sales Outstanding (DSO)", 70.0], // > 60d watch
          ["Total Debt", 6500],
          ["Unrestricted Cash", 500],
          ["Net Debt", 6000],
          ["Net Debt / Adj. EBITDA", 4.0], // > 3.5x watch
        ],
      },
    ]);
    const wb = await parseXlsxBytes(rawBytes, "lab_stress.xlsx");
    const rep = runClinicalDiagnosticsLabsAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.some((c) => c.kind === "DIAG_PAYOR_MIX_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "DIAG_WATCH_DSO" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "DIAG_WATCH_GROSS_MARGIN" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "DIAG_WATCH_EBITDA_MARGIN" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "DIAG_WATCH_REALIZATION" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "DIAG_WATCH_LEVERAGE" && c.status === "WARNING")).toBe(true);
  });

  test("99-PILLAR IC DEAL-ROOM: exact 100% weights (1×2% + 98×1% = 100%), CLINICAL_DIAGNOSTICS_LABS integrated & THREE_STATEMENT rebalanced to 1%", async () => {
    const rawBytes = buildCleanXlsxBytes([
      {
        name: "Exact_Oncology",
        rows: [
          ["Exact Sciences — Molecular Oncology Diagnostics ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Screening Revenue", 2100],
          ["Precision Oncology Revenue", 700],
          ["Total Net Revenue", 2800],
          ["Test Volume (millions)", 4.0],
          ["Revenue per Test ($)", 700.0],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(rawBytes, "exact.xlsx");
    const dr = runExecutiveDiligenceSuite({ xlsxModel: wb });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(99);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const diagPillar = dr.pillars.find((p) => p.id === "CLINICAL_DIAGNOSTICS_LABS");
    expect(diagPillar?.status).toBe("PASS");
    expect(diagPillar?.weight).toBe(1);
    const threeStmt = dr.pillars.find((p) => p.id === "THREE_STATEMENT");
    expect(threeStmt?.weight).toBe(1);
    const astPillar = dr.pillars.find((p) => p.id === "EXCEL_AST");
    expect(astPillar?.weight).toBeGreaterThanOrEqual(1);

    const emptyDr = runExecutiveDiligenceSuite({});
    expect(emptyDr.pillars.length).toBeGreaterThanOrEqual(99);
    expect(emptyDr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
  });

  test("1,340 CANONICAL FUNCTIONS: +10 new v12.1.0 ODF/Calc *_ADD handlers + ARRAYFORMULA broadcast + 1,340/1,340 STRICTLY UNIQUE Live Calc Oracle rows!", () => {
    const ctx: EvalContext = {
      currentSheet: "S1",
      getCellValue: (_sh, c, r) => {
        const g: Record<string, number> = { "1,1": 47.25, "1,2": 10.1, "2,1": 2, "2,2": 3 };
        return { status: "OK", value: g[`${c},${r}`] ?? null };
      },
    };
    expect(evaluateFormula("=EVEN_ADD(47.25)", ctx).value).toBe(48);
    expect(evaluateFormula("=ODD_ADD(-47.25)", ctx).value).toBe(-49);
    expect(evaluateFormula("=SIGN_ADD(-384.5)", ctx).value).toBe(-1);
    expect(evaluateFormula("=INT_ADD(-83.14)", ctx).value).toBe(-84);
    expect(evaluateFormula("=TRUNC_ADD(914.6789,2)", ctx).value).toBe(914.67);
    expect(evaluateFormula("=MOD_ADD(197,13)", ctx).value).toBe(2);
    expect(evaluateFormula("=POWER_ADD(3.5,4)", ctx).value).toBe(150.0625);
    expect(Number(evaluateFormula("=LOG10_ADD(25000)", ctx).value)).toBeCloseTo(Math.log10(25000), 10);
    expect(Number(evaluateFormula("=LN_ADD(42.5)", ctx).value)).toBeCloseTo(Math.log(42.5), 10);
    expect(Number(evaluateFormula("=EXP_ADD(1.75)", ctx).value)).toBeCloseTo(Math.exp(1.75), 10);

    // ARRAYFORMULA broadcast + strict empty_arg / boolean / lambda / range guards
    expect(evaluateFormula("=SUM(ARRAYFORMULA(EVEN_ADD(A1:A2)))", ctx).value).toBe(60);
    expect(evaluateFormula("=SUM(ARRAYFORMULA(POWER_ADD(B1:B2,2)))", ctx).value).toBe(13);
    expect(evaluateFormula("=EVEN_ADD(TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=ODD_ADD(A1:A2)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=SIGN_ADD()", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=INT_ADD(LAMBDA(x,x))", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=TRUNC_ADD(914.6,)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=MOD_ADD(197,TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=POWER_ADD(A1:A2,2)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=LOG10_ADD(TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=LN_ADD(A1:A2)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=EXP_ADD(LAMBDA(x,x))", ctx).errorCode).toBe("#VALUE!");

    // 1,340/1,340 STRICTLY UNIQUE Oracle rows
    const oracleSrc = readFileSync(join(process.cwd(), "tests/oracle/libreoffice_xlsx_oracle.test.ts"), "utf-8");
    const rowMatches = [...oracleSrc.matchAll(/\["([A-Z0-9_]+)",\s*\{\s*formula:\s*(?:'([^']*)'|"([^"]*)")\s*\}\]/g)];
    const seenLabels = new Set<string>();
    const seenFormulas = new Set<string>();
    const dupLabels: string[] = [];
    const dupFormulas: string[] = [];
    for (const m of rowMatches) {
      const lbl = m[1]!;
      const f = (m[2] ?? m[3] ?? "").trim();
      if (seenLabels.has(lbl)) dupLabels.push(lbl);
      if (seenFormulas.has(f)) dupFormulas.push(f);
      seenLabels.add(lbl);
      seenFormulas.add(f);
    }
    expect(seenLabels.size).toBeGreaterThanOrEqual(1340);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot diagnostics` end-to-end + Web Studio v12.1.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v121-cli-"));
    try {
      const inPath = join(dir, "natera_oncology.xlsx");
      const outXlsx = join(dir, "natera_out.xlsx");
      const outMemo = join(dir, "natera_out.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "Natera_2025",
            rows: [
              ["Natera Inc. — Molecular Oncology & Genetic Testing ($ in millions)"],
              ["Metric", "FY 2025"],
              ["Test Volume (millions)", 3.0],
              ["Revenue per Test ($)", 600.0],
              ["Total Net Revenue", 1800],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "diagnostics",
          inPath,
          "--client",
          "Natera Inc.",
          "--out-xlsx",
          outXlsx,
          "--out-memo",
          outMemo,
          "--json",
          "--fail-on-red",
        ],
        { cwd: process.cwd(), encoding: "utf-8" },
      );
      expect(res.status).toBe(0);
      const parsed = JSON.parse(res.stdout);
      expect(parsed.overallStatus).toBe("PASS");
      expect(readFileSync(outMemo, "utf-8")).toContain("Natera Inc.");
      const outWb = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "natera_out.xlsx");
      expect(outWb.sheets.some((s) => s.name === "_Crossfoot_Diag_Audit")).toBe(true);

      const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf-8");
      expect(html).toContain('id="open-diag-btn"');
      expect(html).toContain('id="diag-panel"');
      expect(html).toMatch(/\b(?:99|10\d) Pillars/);
      expect(html).toMatch(/Crossfoot v\d+\.\d+\.\d+/);
      expect(html).not.toMatch(/\sstyle=/i);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
