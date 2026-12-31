import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  renderTradeFinanceMarkdown,
  runTradeFinanceAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportTradeFinanceAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v15.8.0 — Enterprise Super-Engine #36 (Trade Finance, Factoring, LC & Forfaiting) + 1,710 Canonical Functions", () => {
  const buildCleanTradeFinWorkbook = () =>
    buildCleanXlsxBytes([
      {
        name: "Trade_Finance_Facility",
        rows: [
          ["Meridian Global Logistics — FY2026 Trade Finance, Factoring & LC Model ($ in millions)", "", ""],
          ["Metric", "FY2025", "FY2026"],
          ["Gross Trade Receivables", 220, 250],
          ["Ineligible Trade Receivables", 20, 25],
          ["Eligible Trade Receivables", { formula: "=B3-B4", value: 200 }, { formula: "=C3-C4", value: 225 }],
          ["Gross Billed Sales", 1_400, 1_600],
          ["Receivables Dilution Amount", 42, 48],
          ["Receivables Dilution Rate (%)", { formula: "=B7/B6*100", value: 3.0 }, { formula: "=C7/C6*100", value: 3.0 }],
          ["Base Factoring Advance Rate (%)", 85, 85],
          ["Dilution Reserve (%)", 5, 5],
          ["Net Factoring Advance Rate (%)", { formula: "=B9-B10", value: 80 }, { formula: "=C9-C10", value: 80 }],
          ["Availability Reserves & Holdbacks", 4, 5],
          ["Net Factoring Borrowing Base", { formula: "=B5*B11/100-B12", value: 156 }, { formula: "=C5*C11/100-C12", value: 175 }],
          ["Funded Factoring Advances", 110, 130],
          ["Committed Trade Facility Limit", 220, 250],
          ["Sight LCs", 18, 20],
          ["Usance LCs", 22, 25],
          ["Standby LCs (SBLC)", 10, 15],
          ["Total LC Outstandings", { formula: "=B16+B17+B18", value: 50 }, { formula: "=C16+C17+C18", value: 60 }],
          ["LC Sublimit", 75, 80],
          ["LC Sublimit Utilization (%)", { formula: "=B19/B20*100", value: 66.67 }, { formula: "=C19/C20*100", value: 75.0 }],
          ["Trade Facility Utilization (%)", { formula: "=(B14+B19)/B15*100", value: 72.73 }, { formula: "=(C14+C19)/C15*100", value: 76.0 }],
          ["LC Fee Rate (%)", 1.25, 1.25],
          ["Annual LC Fees", { formula: "=B19*B23/100", value: 0.625 }, { formula: "=C19*C23/100", value: 0.75 }],
          ["Forfaiting Face Value", 40, 50],
          ["Forfaiting Discount Rate (%)", 6.0, 6.0],
          ["Forfaiting Tenor (Days)", 180, 180],
          ["Forfaiting Discount Charge", { formula: "=B25*B26/100*B27/360", value: 1.2 }, { formula: "=C25*C26/100*C27/360", value: 1.5 }],
          ["Forfaiting Fees", 0.1, 0.1],
          ["Forfaiting Net Proceeds", { formula: "=B25-B28-B29", value: 38.7 }, { formula: "=C25-C28-C29", value: 48.4 }],
          ["Effective Forfaiting Yield (%)", { formula: "=(B28+B29)/B30*360/B27*100", value: 6.72 }, { formula: "=(C28+C29)/C30*360/C27*100", value: 6.61 }],
          ["SCF Program Outstandings", 35, 40],
          ["Total Accounts Payable", 180, 200],
          ["SCF % of Accounts Payable", { formula: "=B32/B33*100", value: 19.44 }, { formula: "=C32/C33*100", value: 20.0 }],
          ["SCF Payables Tenor (Days)", 90, 90],
        ],
      },
      {
        name: "Obligor_Book",
        rows: [
          ["Trade Receivables Obligor Concentration & Credit Insurance ($ in millions)", "", "", "", "", ""],
          ["Obligor / Buyer", "Country", "Gross Receivables", "Eligible Receivables", "Credit Insurance Limit", "Concentration (%)"],
          ["Siemens Energy AG", "Germany", 35, 32, 35, 14.0],
          ["Toyota Tsusho Corp", "Japan", 30, 28, 30, 12.0],
          ["Bosch Industrial GmbH", "Germany", 25, 23, 25, 10.0],
          ["Honeywell Aerospace", "USA", 30, 27, 30, 12.0],
          ["Diversified IG Buyers (Other)", "Global", 130, 115, 120, 52.0],
          [
            "Total Obligor Pool",
            "—",
            { formula: "=SUM(C3:C7)", value: 250 },
            { formula: "=SUM(D3:D7)", value: 225 },
            { formula: "=SUM(E3:E7)", value: 240 },
            { formula: "=SUM(F3:F7)", value: 100.0 },
          ],
        ],
      },
    ]);

  test("1. Clean Institutional Trade Finance, Factoring, LC & Forfaiting model passes (and 2-tab live-formula .xlsx export verifies)", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    // Use well-diversified obligor schedule (max single obligor 14% <= 15% cap)
    const cleanBytes = buildCleanXlsxBytes([
      {
        name: "Trade_Finance_Facility",
        rows: [
          ["Meridian Global Logistics — FY2026 Trade Finance, Factoring & LC Model ($ in millions)", "", ""],
          ["Metric", "FY2025", "FY2026"],
          ["Gross Trade Receivables", 220, 250],
          ["Ineligible Trade Receivables", 20, 25],
          ["Eligible Trade Receivables", { formula: "=B3-B4", value: 200 }, { formula: "=C3-C4", value: 225 }],
          ["Gross Billed Sales", 1_400, 1_600],
          ["Receivables Dilution Amount", 42, 48],
          ["Receivables Dilution Rate (%)", { formula: "=B7/B6*100", value: 3.0 }, { formula: "=C7/C6*100", value: 3.0 }],
          ["Base Factoring Advance Rate (%)", 85, 85],
          ["Dilution Reserve (%)", 5, 5],
          ["Net Factoring Advance Rate (%)", { formula: "=B9-B10", value: 80 }, { formula: "=C9-C10", value: 80 }],
          ["Availability Reserves & Holdbacks", 4, 5],
          ["Net Factoring Borrowing Base", { formula: "=B5*B11/100-B12", value: 156 }, { formula: "=C5*C11/100-C12", value: 175 }],
          ["Funded Factoring Advances", 110, 130],
          ["Committed Trade Facility Limit", 220, 250],
          ["Sight LCs", 18, 20],
          ["Usance LCs", 22, 25],
          ["Standby LCs (SBLC)", 10, 15],
          ["Total LC Outstandings", { formula: "=B16+B17+B18", value: 50 }, { formula: "=C16+C17+C18", value: 60 }],
          ["LC Sublimit", 75, 80],
          ["LC Sublimit Utilization (%)", { formula: "=B19/B20*100", value: 66.67 }, { formula: "=C19/C20*100", value: 75.0 }],
          ["Trade Facility Utilization (%)", { formula: "=(B14+B19)/B15*100", value: 72.73 }, { formula: "=(C14+C19)/C15*100", value: 76.0 }],
          ["LC Fee Rate (%)", 1.25, 1.25],
          ["Annual LC Fees", { formula: "=B19*B23/100", value: 0.625 }, { formula: "=C19*C23/100", value: 0.75 }],
          ["Forfaiting Face Value", 40, 50],
          ["Forfaiting Discount Rate (%)", 6.0, 6.0],
          ["Forfaiting Tenor (Days)", 180, 180],
          ["Forfaiting Discount Charge", { formula: "=B25*B26/100*B27/360", value: 1.2 }, { formula: "=C25*C26/100*C27/360", value: 1.5 }],
          ["Forfaiting Fees", 0.1, 0.1],
          ["Forfaiting Net Proceeds", { formula: "=B25-B28-B29", value: 38.7 }, { formula: "=C25-C28-C29", value: 48.4 }],
          ["Effective Forfaiting Yield (%)", { formula: "=(B28+B29)/B30*360/B27*100", value: 6.72 }, { formula: "=(C28+C29)/C30*360/C27*100", value: 6.61 }],
          ["SCF Program Outstandings", 35, 40],
          ["Total Accounts Payable", 180, 200],
          ["SCF % of Accounts Payable", { formula: "=B32/B33*100", value: 19.44 }, { formula: "=C32/C33*100", value: 20.0 }],
          ["SCF Payables Tenor (Days)", 90, 90],
        ],
      },
      {
        name: "Obligor_Book",
        rows: [
          ["Trade Receivables Obligor Concentration ($ in millions)", "", "", "", "", ""],
          ["Obligor / Buyer", "Country", "Gross Receivables", "Eligible Receivables", "Credit Insurance Limit", "Concentration (%)"],
          ["Siemens Energy AG", "Germany", 35, 32, 35, 14.0],
          ["Toyota Tsusho Corp", "Japan", 30, 28, 30, 12.0],
          ["Bosch Industrial GmbH", "Germany", 30, 27, 30, 12.0],
          ["Honeywell Aerospace", "USA", 30, 27, 30, 12.0],
          ["Schneider Electric SE", "France", 35, 31, 35, 14.0],
          ["ABB Ltd", "Switzerland", 30, 27, 30, 12.0],
          ["Hitachi Energy Ltd", "Japan", 30, 26, 30, 12.0],
          ["Eaton Corporation plc", "Ireland", 30, 27, 30, 12.0],
          [
            "Total Obligor Pool",
            "—",
            { formula: "=SUM(C3:C10)", value: 250 },
            { formula: "=SUM(D3:D10)", value: 225 },
            { formula: "=SUM(E3:E10)", value: 250 },
            { formula: "=SUM(F3:F10)", value: 100.0 },
          ],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(cleanBytes, "meridian_tradefin_fy26.xlsx");
    const rep = runTradeFinanceAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.metrics.tradeFinScore).toBe(100);
    expect(rep.metrics.tradeFinGrade).toBe("A+");
    expect(rep.metrics.eligibleReceivables).toBeCloseTo(225_000_000, -3);
    expect(rep.metrics.netBorrowingBase).toBeCloseTo(175_000_000, -3);
    expect(rep.metrics.totalLcOutstandings).toBeCloseTo(60_000_000, -3);
    expect(rep.metrics.effectiveDiscountYieldPct).toBeCloseTo(6.61, 2);
    expect(rep.obligors.length).toBe(8);

    const outBytes = exportTradeFinanceAuditXlsx(rep, {
      clientName: "Meridian Global Logistics",
      engagementPeriod: "FY2026",
      preparedBy: "TF",
      reviewer: "CRO",
    });
    const outWb = await parseXlsxBytes(outBytes, "tf_out.xlsx");
    expect(outWb.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Trade_Finance_Audit", "_Crossfoot_TradeFin_Obligors"]);
    expect(outWb.sheets[0]!.cells.get("B10")?.evaluatedValue).toBe(rep.checks.length);
    expect(outWb.sheets[0]!.cells.get("B14")?.evaluatedValue).toBe("PASS");
    expect(outWb.sheets[1]!.cells.get("C10")?.formula).toBe("=SUM(C2:C9)");

    const md = renderTradeFinanceMarkdown(rep, { clientName: "Meridian Global Logistics" });
    expect(md).toContain(`Crossfoot v${CROSSFOOT_VERSION}`);
    expect(md).toContain("100/100 (A+)");
    expect(md).toContain("Siemens Energy AG");
  });

  test("2. Detects Factoring Overadvance, Dilution > 10%, LC Sublimit breach, SCF Tenor > 180d & Obligor > 30%", async () => {
    const brokenBytes = buildCleanXlsxBytes([
      {
        name: "Trade_Finance_Stress",
        rows: [
          ["Stressed Exporter — FY2026 ($ in millions)", "FY2026"],
          ["Gross Trade Receivables", 100],
          ["Ineligible Trade Receivables", 20],
          ["Eligible Trade Receivables", 80],
          ["Receivables Dilution Rate (%)", 12.5], // > 10% FAIL!
          ["Net Factoring Advance Rate (%)", 75],
          ["Net Factoring Borrowing Base", 60],
          ["Funded Factoring Advances", 72], // Overadvance > $60M FAIL!
          ["Committed Trade Facility Limit", 100],
          ["Total LC Outstandings", 45],
          ["LC Sublimit", 40], // LC Sublimit breach 112.5% FAIL!
          ["SCF Program Outstandings", 70],
          ["Total Accounts Payable", 100],
          ["SCF % of Accounts Payable", 70], // > 60% FAIL!
          ["SCF Payables Tenor (Days)", 210], // > 180d FAIL!
        ],
      },
    ]);
    const wb = await parseXlsxBytes(brokenBytes, "stressed_tf.xlsx");
    const rep = runTradeFinanceAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    const failedIds = new Set(rep.checks.filter((c) => c.status === "FAIL").map((c) => c.id));
    expect(failedIds.has("TF-DILUTION-GATE")).toBe(true);
    expect(failedIds.has("TF-OVERADVANCE-GATE")).toBe(true);
    expect(failedIds.has("TF-LC-SUBLIMIT-GATE")).toBe(true);
    expect(failedIds.has("TF-FACILITY-LIMIT-BREACH")).toBe(true);
    expect(failedIds.has("TF-SCF-AP-GATE")).toBe(true);
    expect(failedIds.has("TF-SCF-TENOR-GATE")).toBe(true);
    expect(rep.metrics.tradeFinScore).toBeLessThanOrEqual(45);
  });

  test("3. Rejects unrelated corporate income statement & checks obligor concentration trigger cleanly", async () => {
    const corpBytes = buildCleanXlsxBytes([
      {
        name: "Income_Statement",
        rows: [
          ["Acme SaaS Inc. ($ in millions)", "FY2026"],
          ["Revenue", 500],
          ["Gross Profit", 400],
          ["Operating Income", 90],
          ["Net Income", 70],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(corpBytes, "acme_saas.xlsx");
    const rep = runTradeFinanceAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("INCOMPLETE");
    expect(rep.checks.length).toBe(0);

    // Also verify buildCleanTradeFinWorkbook catches > 30% bucket concentration cleanly
    const concWb = await parseXlsxBytes(buildCleanTradeFinWorkbook(), "conc_tf.xlsx");
    const concRep = runTradeFinanceAudit({ xlsxModel: concWb });
    expect(concRep.checks.find((c) => c.id === "TF-OBL-CONC-GATE")?.status).toBe("FAIL");
  });

  test("4. CLI `crossfoot tradefin` executes end-to-end with --out-xlsx, --out-memo, --json, and strict flag validation", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-tf-cli-"));
    try {
      const inPath = join(dir, "tradefin.xlsx");
      const outXlsx = join(dir, "tf_audit.xlsx");
      const outMemo = join(dir, "tf_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "Trade_Finance_Facility",
            rows: [
              ["Meridian TradeFin ($ in millions)", "FY2026"],
              ["Gross Trade Receivables", 250],
              ["Ineligible Trade Receivables", 25],
              ["Eligible Trade Receivables", 225],
              ["Receivables Dilution Rate (%)", 3.0],
              ["Net Factoring Advance Rate (%)", 80],
              ["Net Factoring Borrowing Base", 180],
              ["Funded Factoring Advances", 130],
              ["Committed Trade Facility Limit", 250],
              ["Total LC Outstandings", 60],
              ["LC Sublimit", 80],
              ["SCF Payables Tenor (Days)", 90],
            ],
          },
        ]),
      );

      const rc = await runCli([
        "tradefin",
        inPath,
        "--max-dilution-pct",
        "5%",
        "--max-single-obligor-pct",
        "15%",
        "--max-scf-tenor-days",
        "120d",
        "--max-scf-ap-pct",
        "30%",
        "--client",
        "Meridian Global Logistics",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--json",
        "--fail-on-red",
      ]);
      expect(rc).toBe(0);
      const parsedOut = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "tf_audit.xlsx");
      expect(parsedOut.sheets[0]?.cells.get("B14")?.evaluatedValue).toBe("PASS");
      expect(readFileSync(outMemo, "utf-8")).toContain("Meridian Global Logistics");

      // Reject unknown flag
      expect(await runCli(["tradefin", inPath, "--max-spending-rate-pct", "5"])).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("5. 1,710 Canonical Functions: All +10 v15.8.0 *_ADD handlers + strict 3D/empty/ARRAYFORMULA edge cases", () => {
    const ctx = {
      currentSheet: "Sheet1",
      getCellValue: (sh: string, col: number, row: number) => {
        if (sh === "Sheet1" && col === 1 && row === 1) return { status: "OK" as const, value: "Eng" };
        if (sh === "Sheet1" && col === 1 && row === 2) return { status: "OK" as const, value: "Sales" };
        if (sh === "Sheet1" && col === 1 && row === 3) return { status: "OK" as const, value: "Eng" };
        if (sh === "Sheet1" && col === 2 && row === 1) return { status: "OK" as const, value: "US" };
        if (sh === "Sheet1" && col === 2 && row === 2) return { status: "OK" as const, value: "US" };
        if (sh === "Sheet1" && col === 2 && row === 3) return { status: "OK" as const, value: "EU" };
        return { status: "OK" as const, value: null };
      },
    };

    expect(evaluateFormula("=COUNTUNIQUE_ADD(A1:A3)", ctx)).toEqual({ status: "OK", value: 2 });
    expect(evaluateFormula('=COUNTUNIQUEIFS_ADD(A1:A3,B1:B3,"US")', ctx)).toEqual({ status: "OK", value: 2 });
    expect(evaluateFormula('=JOIN_ADD(":",A1:A3)', ctx)).toEqual({ status: "OK", value: "Eng:Sales:Eng" });
    expect(evaluateFormula('=PERCENTIF_ADD(B1:B3,"US")', ctx)).toEqual({ status: "OK", value: 2 / 3 });
    expect(evaluateFormula('=REGEXMATCH_ADD("INV-LC-2026-08","LC-[0-9]{4}")', ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula('=REGEXEXTRACT_ADD("INV-LC-2026-08","LC-[0-9]{4}")', ctx)).toEqual({ status: "OK", value: "LC-2026" });
    expect(evaluateFormula('=REGEXREPLACE_ADD("INV-LC-2026-08","[0-9]{4}","2027")', ctx)).toEqual({ status: "OK", value: "INV-LC-2027-08" });
    expect(evaluateFormula('=REGEXTEST_ADD("USD-SBLC-90D","SBLC-[0-9]+D")', ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula("=ARRAYTOTEXT_ADD(A1:A3)", ctx)).toEqual({ status: "OK", value: "Eng, Sales, Eng" });
    expect(evaluateFormula("=VALUETOTEXT_ADD(1710)", ctx)).toEqual({ status: "OK", value: "1710" });
    expect(evaluateFormula('=VALUETOTEXT_ADD("LC",1)', ctx)).toEqual({ status: "OK", value: '"LC"' });

    // Strict _ADD guards: 3D refs, empty_arg, ARRAYFORMULA broadcast
    expect(evaluateFormula("=COUNTUNIQUE_ADD(Sheet1:Sheet2!A1:A3)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=JOIN_ADD(":",)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=REGEXMATCH_ADD(Sheet1:Sheet2!A1,"Eng")', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=ARRAYTOTEXT_ADD(Sheet1:Sheet2!A1:A3)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=VALUETOTEXT_ADD(Sheet1:Sheet2!A1)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    const arrRm = evaluateFormula('=ARRAYFORMULA(REGEXMATCH_ADD(A1:A3,"^Eng$"))', ctx);
    expect(arrRm.status).toBe("OK");
    expect(arrRm.matrix).toEqual([[true], [false], [true]]);
  });
});
