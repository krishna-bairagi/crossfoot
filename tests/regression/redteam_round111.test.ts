import { describe, expect, test } from "bun:test";
import { readFileSync } from "node:fs";
import { join } from "node:path";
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

describe("Red-Team Round 111 Regression Suite — RT111-01..RT111-18 (Crossfoot v12.1.0)", () => {
  test("RT111-01: European XLSX & PDF locale (Eurofins/Sonic/SYNLAB) with plain comma decimals & 1.234,56 parses without 100x corruption", async () => {
    // 1. XLSX with EU string-formatted cells (comma decimals + dot thousands)
    const euBytes = buildCleanXlsxBytes([
      {
        name: "Eurofins_EU",
        rows: [
          ["Eurofins Scientific — Clinical Diagnostics (€ in millions)"],
          ["Metric", "FY 2025"],
          ["Routine Clinical Testing Revenue", "1.234,56"],
          ["Esoteric Testing Revenue", "765,44"],
          ["Total Net Revenue", "2.000,00"],
          ["Requisition Volume (millions)", "40,00"],
          ["Revenue per Requisition (€)", "50,00"],
          ["Commercial Payor Mix %", "55,50%"],
          ["Medicare & Medicaid Mix %", "24,50%"],
          ["Client & Patient Mix %", "20,00%"],
        ],
      },
    ]);
    const rep = runClinicalDiagnosticsLabsAudit({ xlsxModel: await parseXlsxBytes(euBytes, "eurofins_fy25.xlsx") });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.metrics.currency).toBe("EUR");
    expect(rep.schedule[0]?.totalRevenue).toBeCloseTo(2000e6, -2);
    expect(rep.schedule[0]?.routineCoreRev).toBeCloseTo(1234.56e6, -2);
    expect(rep.schedule[0]?.esotericMolecularRev).toBeCloseTo(765.44e6, -2);
    expect(rep.schedule[0]?.revPerRequisition).toBeCloseTo(50, 4);

    // 2. Structured PDF with detectedLocale: "EU"
    const euPdf = {
      fileName: "eurofins_fy25.pdf",
      pageCount: 1,
      detectedLocale: "EU" as const,
      tables: [
        {
          id: "t1",
          pageNumber: 1,
          title: "Eurofins Scientific — Clinical Diagnostics (€ in millions)",
          bannerText: "€ in millions",
          headers: ["Metric", "FY 2025"],
          rows: [
            { label: "Routine Clinical Testing Revenue", cells: [{ rawText: "1.234,56", value: 1234.56, page: 1 }] },
            { label: "Esoteric Testing Revenue", cells: [{ rawText: "765,44", value: 765.44, page: 1 }] },
            { label: "Total Net Revenue", cells: [{ rawText: "2.000,00", value: 2000.0, page: 1 }] },
          ],
        },
      ],
      rawLines: [],
      warnings: [],
    };
    const pdfRep = runClinicalDiagnosticsLabsAudit({ pdfDoc: euPdf as unknown as Parameters<typeof runClinicalDiagnosticsLabsAudit>[0]["pdfDoc"] });
    expect(pdfRep.overallStatus).toBe("PASS");
    expect(pdfRep.schedule[0]?.totalRevenue).toBeCloseTo(2000e6, -2);
  });

  test("RT111-02, RT111-03, RT111-04, RT111-05, RT111-06, RT111-08: Labcorp/Quest/Grifols 10-K/20-F labels, Biopharma exclusion from Requisition Proof, Net Patient Rev for ASC 606, R&D tax credit guard, no parent+child double-count, additive Medicare+Medicaid payor mix", async () => {
    // 1. Labcorp-style schedule with Diagnostics Laboratories + Biopharma Laboratory Services, Net Patient Service Revenue, R&D tax credit + R&D expense, split Medicare + Medicaid + Payor Mix prefix
    const labcorpBytes = buildCleanXlsxBytes([
      {
        name: "Labcorp_10K",
        rows: [
          ["Labcorp Holdings — Diagnostics & Biopharma ($ in millions)"],
          ["Line Item", "FY 2025"],
          ["Gross Billed Patient Charges", 25000],
          ["Contractual Allowances", 15000],
          ["Net Patient Service Revenue", 10000],
          ["Diagnostics Laboratories Revenue", 10000],
          ["Biopharma Laboratory Services Revenue", 3000],
          ["Total Revenue", 13000],
          ["Net Realization %", "40.0%"], // 10,000 / 25,000 (Net Patient Service Revenue!)
          ["Requisition Volume (millions)", 200.0],
          ["Revenue per Requisition ($)", 50.0], // 200M * $50 = $10,000M (Diagnostics subtotal excl. Biopharma!)
          ["Payor Mix - Commercial %", "54.0%"],
          ["Medicare Mix %", "20.0%"],
          ["Medicaid Mix %", "6.0%"],
          ["Payor Mix - Patient %", "20.0%"],
          ["R&D Tax Credits", 35], // Must NOT hijack RD_EXP!
          ["R&D Expense", 260],
          ["R&D Intensity %", "2.0%"],
        ],
      },
    ]);
    const lcRep = runClinicalDiagnosticsLabsAudit({ xlsxModel: await parseXlsxBytes(labcorpBytes, "labcorp_10k.xlsx") });
    expect(lcRep.overallStatus).toBe("PASS");
    expect(lcRep.failCount).toBe(0);
    expect(lcRep.schedule[0]?.netPatientRev).toBe(10000e6);
    expect(lcRep.schedule[0]?.otherLabRev).toBe(3000e6);
    expect(lcRep.schedule[0]?.totalRevenue).toBe(13000e6);
    expect(lcRep.schedule[0]?.govPayorPct).toBeCloseTo(26.0, 4);
    expect(lcRep.schedule[0]?.rdExpense).toBe(260e6);
    expect(lcRep.checks.some((c) => c.kind === "DIAG_GTN_ASC606_PROOF" && c.status === "PASS")).toBe(true);
    expect(lcRep.checks.some((c) => c.kind === "DIAG_REQUISITION_PROOF" && c.status === "PASS")).toBe(true);
    expect(lcRep.checks.some((c) => c.kind === "DIAG_PAYOR_MIX_PROOF" && c.status === "PASS")).toBe(true);

    // 2. RT111-05: Quest parent "Diagnostic Information Services Revenue" + leaf "Routine Clinical Testing Revenue" + parent "Other Diagnostic Revenue" + leaf "Biopharma Services Revenue" must NOT double-count!
    const questParentChildBytes = buildCleanXlsxBytes([
      {
        name: "Quest_Hierarchy",
        rows: [
          ["Quest Diagnostics ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Diagnostic Information Services Revenue", 9500],
          ["Routine Clinical Testing Revenue", 6000],
          ["Esoteric Testing Revenue", 3500],
          ["Biopharma Services Revenue", 500],
          ["Other Diagnostic Revenue", 500],
          ["Total Revenue", 10000],
        ],
      },
    ]);
    const qRep = runClinicalDiagnosticsLabsAudit({ xlsxModel: await parseXlsxBytes(questParentChildBytes, "quest_hier.xlsx") });
    expect(qRep.overallStatus).toBe("PASS");
    expect(qRep.schedule[0]?.routineCoreRev).toBe(6000e6);
    expect(qRep.schedule[0]?.otherLabRev).toBe(500e6);

    // 3. RT111-08: Grifols / CSL Plasma & Testing Volume / Average Reimbursement per Test / Plasma Collections / Revenues per Liter
    const grifolsBytes = buildCleanXlsxBytes([
      {
        name: "Grifols_Plasma",
        rows: [
          ["Grifols S.A. — Plasma Collection (€ in millions)"],
          ["Metric", "FY 2025"],
          ["Plasma Collections (millions)", 12.0],
          ["Revenues per Liter (€)", 250.0],
          ["Total Net Revenue", 3000],
        ],
      },
    ]);
    const gRep = runClinicalDiagnosticsLabsAudit({ xlsxModel: await parseXlsxBytes(grifolsBytes, "grifols.xlsx") });
    expect(gRep.overallStatus).toBe("PASS");
    expect(gRep.metrics.subsector).toBe("PLASMA_BLOOD_COLLECTION");
    expect(gRep.metrics.currency).toBe("EUR");
  });

  test("RT111-07, RT111-09, RT111-11, RT111-12, RT111-18: Rejects OEMs/veterinary/HCA & strips partnered-with noise; preserves ($ in millions) after ex. COVID-19; HK$/NZ$/R$/MX$/S$ & TOTAL_REV currency; plural Testing Volumes header", async () => {
    for (const title of [
      "IDEXX Laboratories — Veterinary Diagnostics ($ in millions)",
      "Hologic Inc. — Diagnostics Instruments OEM ($ in millions)",
      "Bio-Rad Laboratories — Life Science Tools ($ in millions)",
      "Roche Diagnostics — IVD Instruments ($ in millions)",
      "HCA Healthcare — Acute Care Hospitals ($ in millions)",
    ]) {
      const b = buildCleanXlsxBytes([
        {
          name: "NonClinicalLab",
          rows: [
            [title],
            ["Metric", "FY 2025"],
            ["Total Net Revenue", 5000],
            ["Test Volume (millions)", 100],
            ["Revenue per Test ($)", 50],
          ],
        },
      ]);
      const rep = runClinicalDiagnosticsLabsAudit({ xlsxModel: await parseXlsxBytes(b, "non_lab.xlsx") });
      expect(rep.overallStatus).toBe("INCOMPLETE");
    }

    // Unparenthesized "partnered with Labcorp" must NOT hijack non-lab hospital!
    const partnerBytes = buildCleanXlsxBytes([
      {
        name: "PartnerHospital",
        rows: [
          ["Regional Acute Hospital System partnered with Labcorp ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Total Revenue", 4000],
          ["Cost of Services", 2500],
          ["Gross Profit", 1500],
        ],
      },
    ]);
    const pRep = runClinicalDiagnosticsLabsAudit({ xlsxModel: await parseXlsxBytes(partnerBytes, "partner.xlsx") });
    expect(pRep.overallStatus).toBe("INCOMPLETE");

    // RT111-09 + RT111-11 + RT111-12 + RT111-18: "ex. COVID-19 (HK$ in millions)" preserves HK$ & millions, and plural "Testing Volumes (millions)" keeps countScale!
    const hkBytes = buildCleanXlsxBytes([
      {
        name: "KingMed_HKD",
        rows: [
          ["KingMed Diagnostics — ex. COVID-19 (HK$ in millions)"],
          ["Metric", "FY 2025"],
          ["Testing Volumes (millions)", 150.0],
          ["Average Reimbursement per Test (HK$)", 80.0],
          ["Clinical Diagnostics Revenue", 12000],
        ],
      },
    ]);
    const hkRep = runClinicalDiagnosticsLabsAudit({ xlsxModel: await parseXlsxBytes(hkBytes, "kingmed_hk.xlsx") });
    expect(hkRep.overallStatus).toBe("PASS");
    expect(hkRep.metrics.currency).toBe("HKD");
    expect(hkRep.schedule[0]?.routineCoreRev).toBe(12000e6);
    expect(hkRep.schedule[0]?.testVolume).toBe(150e6);
    expect(renderClinicalDiagnosticsLabsAuditMarkdown(hkRep)).toContain("HK$");
  });

  test("RT111-10, RT111-16, RT111-17: Deal-Room Pillar 92 deduplicates Gross Billed Charges typo to score=75, honors materiality=0 on DSO cascade, and emits unit='DAYS' formatted as 50.0d", async () => {
    const rawBytes = buildCleanXlsxBytes([
      {
        name: "Quest_Dedup",
        rows: [
          ["Quest Diagnostics ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Gross Billed Patient Charges", 26000], // Single typo (clean = 25000) -> breaks BOTH GTN MONEY & Net Realization PCT!
          ["Contractual Allowances", 15000],
          ["Total Net Revenue", 10000],
          ["Net Realization %", "40.0%"],
          ["Accounts Receivable", 1370],
          ["Days Sales Outstanding (DSO)", 50.0],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(rawBytes, "quest_dedup.xlsx");
    const rep = runClinicalDiagnosticsLabsAudit({ xlsxModel: wb });
    const dsoCheck = rep.checks.find((c) => c.kind === "DIAG_DSO_AR_PROOF")!;
    expect(dsoCheck.status).toBe("PASS");
    expect(dsoCheck.unit).toBe("DAYS");

    // Exporter formats DAYS as "50.0d"
    const xlsxOut = exportClinicalDiagnosticsLabsAuditXlsx(rep, { clientName: "Quest" });
    const parsedOut = await parseXlsxBytes(xlsxOut, "diag_days.xlsx");
    const auditVals = [...parsedOut.sheets[0]!.cells.values()].map((c) => String(c.cachedValue ?? ""));
    expect(auditVals.some((v) => v.includes("50.0d"))).toBe(true);

    // Deal-Room Pillar 92 dedupes Gross Billed Charges typo to score = 75
    const dr = runExecutiveDiligenceSuite({ xlsxModel: wb });
    const p92 = dr.pillars.find((p) => p.id === "CLINICAL_DIAGNOSTICS_LABS")!;
    expect(p92.failCount).toBe(2);
    expect(p92.score).toBe(75);

    // Web Studio formats unit === "DAYS" cleanly
    const mainSrc = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf-8");
    const diagSection = mainSrc.slice(mainSrc.indexOf("function recomputeAndRenderDiagPanel()"));
    expect(diagSection).toContain('unit === "DAYS"');
  });

  test("RT111-13, RT111-14, RT111-15: 1-arg ARRAYFORMULA(TRUNC_ADD(A1:A2)) broadcast, MOD_ADD extreme-ratio remainder accuracy, and TRUNC_ADD exact decimal truncation parity", () => {
    const ctx: EvalContext = {
      currentSheet: "S1",
      getCellValue: (_sh, c, r) => {
        const g: Record<string, number> = { "1,1": 12.98, "1,2": -7.89 };
        return { status: "OK", value: g[`${c},${r}`] ?? null };
      },
    };
    // RT111-13: 1-arg ARRAYFORMULA(TRUNC_ADD(A1:A2)) = 12 + (-7) = 5
    expect(evaluateFormula("=SUM(ARRAYFORMULA(TRUNC_ADD(A1:A2)))", ctx).value).toBe(5);
    expect(evaluateFormula("=SUM(ARRAYFORMULA(TRUNC(A1:A2)))", ctx).value).toBe(5);

    // RT111-14: MOD_ADD(1000000000 + 1e-4, 1) must preserve 1e-4 remainder instead of snapping to 0!
    const modRes = evaluateFormula("=MOD_ADD(1000000000.0001, 1)", ctx);
    expect(modRes.status).toBe("OK");
    expect(Number(modRes.value)).toBeCloseTo(0.0001, 6);

    // RT111-15: TRUNC_ADD(1.005, 2) = 1.00, TRUNC_ADD(2.3, 1) = 2.3, TRUNC_ADD(12345.67, -2) = 12300
    expect(evaluateFormula("=TRUNC_ADD(1.005, 2)", ctx).value).toBe(1);
    expect(evaluateFormula("=TRUNC_ADD(2.3, 1)", ctx).value).toBe(2.3);
    expect(evaluateFormula("=TRUNC_ADD(12345.67, -2)", ctx).value).toBe(12300);
    expect(evaluateFormula("=TRUNC_ADD(-12345.67, -2)", ctx).value).toBe(-12300);
  });
});
