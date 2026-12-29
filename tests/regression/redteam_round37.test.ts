import { describe, expect, test } from "bun:test";
import {
  buildConsolidationAuditMemoMarkdown,
  runConsolidationAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportConsolidationAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot Round 37 Red-Team Regression Suite (RT37-01 .. RT37-20)", () => {
  test("RT37-01: ASC 323 Equity-Method Rollforward does NOT double-subtract Basis Difference Amortization when Equity in Earnings is already net", async () => {
    const netEmBytes = buildCleanXlsxBytes([
      {
        name: "EM_Net_Amort",
        rows: [
          ["ASC 323 Equity-Method Schedule (USD in millions)", "FY 2025"],
          ["Affiliate Net Income", 100],
          ["Equity-Method Ownership %", { value: 0.3, styleIdx: 2 }],
          ["Beginning Equity-Method Investment", 200],
          ["Equity in Earnings of Affiliates", 27], // 100 * 30% - 3 basis amort = 27 (already net!)
          ["Basis Difference Amortization", -3],
          ["Dividends Received from Affiliates", -5],
          ["Ending Equity-Method Investment", 222], // 200 + 27 - 5 = 222!
        ],
      },
    ]);
    const rep = runConsolidationAudit({ xlsxModel: await parseXlsxBytes(netEmBytes, "em_net.xlsx") });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.checks.some((c) => c.title.includes("Equity in Earnings of Affiliates Proof") && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.title.includes("Equity-Method Investment Carrying Value Rollforward") && c.status === "PASS")).toBe(true);
  });

  test("RT37-02 & RT37-06: Full 'Non-Controlling Interest' wording never hijacked by Ownership %, and NCI Buyout vs Sale to NCI sign directions work cleanly", async () => {
    const fullNciBytes = buildCleanXlsxBytes([
      {
        name: "NCI_Full_Wording",
        rows: [
          ["ASC 810 Non-Controlling Interest Schedule (USD in millions)", "FY 2025"],
          ["Beginning Non-Controlling Interest", 100],
          ["Net Income Attributable to Non-Controlling Interest", 22],
          ["Non-Controlling Interest OCI", 5],
          ["Non-Controlling Interest Dividends", -10],
          ["Acquisition of Non-Controlling Interest", 15], // Buyout of NCI -> OUTFLOW (-15)
          ["Sale of Subsidiary Interest to NCI", 10], // Sale to NCI -> INFLOW (+10)
          ["Ending Non-Controlling Interest", 112], // 100 + 22 + 5 - 10 - 15 + 10 = 112!
        ],
      },
    ]);
    const rep = runConsolidationAudit({ xlsxModel: await parseXlsxBytes(fullNciBytes, "nci_full.xlsx") });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.checks.some((c) => c.title.includes("Non-Controlling Interest (NCI) Rollforward") && c.status === "PASS")).toBe(true);
  });

  test("RT37-03 & RT37-04: Pre-Elimination Subtotal excluded, arbitrary subsidiary names included, Adj. recognized, Prior Consolidated ignored, and Dr/Cr Eliminations netted cleanly", async () => {
    // 1. Arbitrary subsidiary names + Pre-Elimination Subtotal + Prior Consolidated
    const wsBytes = buildCleanXlsxBytes([
      {
        name: "MultiSub_WS",
        rows: [
          ["ASC 810 Consolidating Worksheet (USD in millions)", "", "", "", "", "", "", "", ""],
          ["Line Item", "Parent", "Alpha", "Acme Europe", "BrandCo", "Pre-Elimination Subtotal", "Adj.", "Consolidated Total", "Prior Consolidated"],
          ["External Revenue", 500, 200, 150, 100, 950, 0, 950, 880],
          ["Intercompany Receivables", 40, 0, 0, 0, 40, -40, 0, 0],
          ["Intercompany Payables", 0, 40, 0, 0, 40, -40, 0, 0],
        ],
      },
    ]);
    const rep = runConsolidationAudit({ xlsxModel: await parseXlsxBytes(wsBytes, "multisub.xlsx") });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.entityColumnCount).toBe(4); // Parent + Alpha + Acme Europe + BrandCo!
    expect(rep.failCount).toBe(0);

    // 2. RT37-04: Paired Debit / Credit two-column Eliminations (`Elim Dr` / `Elim Cr`)
    const drCrBytes = buildCleanXlsxBytes([
      {
        name: "DrCr_Elims",
        rows: [
          ["ASC 810 Consolidating Worksheet (USD in millions)", "", "", "", "", ""],
          ["Line Item", "Parent", "SubCo", "Elim Dr", "Elim Cr", "Consolidated"],
          ["Intercompany Revenue", 80, 0, 80, 0, 0], // Credit-normal: 80 + (0 - 80) = 0 -> PASS!
          ["Intercompany COGS", 0, 80, 0, 80, 0], // Debit-normal: 80 + (0 - 80) = 0 -> PASS!
          ["Intercompany Receivables", 30, 0, 0, 30, 0], // Debit-normal asset: 30 + (0 - 30) = 0 -> PASS!
          ["Intercompany Payables", 0, 30, 30, 0, 0], // Credit-normal liab: 30 + (0 - 30) = 0 -> PASS!
        ],
      },
    ]);
    const drCrRep = runConsolidationAudit({ xlsxModel: await parseXlsxBytes(drCrBytes, "drcr.xlsx") });
    expect(drCrRep.overallStatus).toBe("PASS");
    expect(drCrRep.failCount).toBe(0);
  });

  test("RT37-05, RT37-07, RT37-08 & RT37-09: Same-sheet Path A+B, Upstream Unrealized IC Profit NCI share, Multi-row IC symmetry, 'Investment in Sub US' & Trial-Balance credit-negative BS", async () => {
    const combinedBytes = buildCleanXlsxBytes([
      {
        name: "Combined_Sheet",
        rows: [
          ["ASC 810 Consolidating Worksheet (USD in millions)", "", "", "", ""],
          ["Line Item", "Parent", "Sub US", "Eliminations", "Consolidated"],
          ["Intercompany Receivables - Trade", 100, 0, -100, 0],
          ["Intercompany Receivables - Loans", 50, 0, -50, 0],
          ["Intercompany Payables", 0, 150, -150, 0], // 100 + 50 === 150 -> PASS!
          ["Investment in Sub US", 200, 0, -150, 50], // Residual 50 -> MUST FAIL Uneliminated IC!
          ["Total Assets", 500, 255, 0, 755],
          ["Total Liabilities", -155, -100, 0, -255], // Trial-balance credit-negative convention!
          ["Total Equity", -345, -155, 0, -500], // 755 + (-255 + -500) = 0 -> BS Identity PASS!
          ["", "", "", "", ""],
          ["ASC 810 NCI & Unrealized Profit", "FY 2025", "", "", ""],
          ["Ending Intercompany Inventory", 50, "", "", ""],
          ["Intercompany Gross Margin", { value: 0.4, styleIdx: 2 }, "", "", ""],
          ["Unrealized Intercompany Profit", 20, "", "", ""],
          ["Subsidiary Net Income", 100, "", "", ""],
          ["NCI Ownership %", { value: 0.2, styleIdx: 2 }, "", "", ""],
          ["Net Income Attributable to NCI", 16, "", "", ""], // Upstream: (100 - 20) * 20% = 16 -> PASS!
          ["Net Income Attributable to Parent", 184, "", "", ""],
          ["Consolidated Net Income", 200, "", "", ""],
        ],
      },
    ]);
    const rep = runConsolidationAudit({ xlsxModel: await parseXlsxBytes(combinedBytes, "combined.xlsx") });
    // RT37-08: Multi-row IC Receivables (100 + 50) matches IC Payables (150) -> PASS!
    expect(rep.checks.some((c) => c.title.includes("Intercompany Receivables / Payables Symmetry Proof") && c.status === "PASS")).toBe(true);
    // RT37-08: "Investment in Sub US" residual 50 caught as FAIL!
    expect(rep.checks.some((c) => c.title.includes("Uneliminated Intercompany Balance Break: Investment in Sub US") && c.status === "FAIL")).toBe(true);
    // RT37-09: Trial-balance credit-negative BS Identity PASSES!
    expect(rep.checks.some((c) => c.title.includes("Consolidated Balance Sheet Identity") && c.status === "PASS")).toBe(true);
    // RT37-05 & RT37-07: Path B ran on same sheet AND Upstream NCI share `(100 - 20) * 20% = 16` PASSED!
    expect(rep.checks.some((c) => c.title.includes("NCI Share of Subsidiary Net Income Proof") && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.title.includes("Consolidated Net Income Attribution") && c.status === "PASS")).toBe(true);
  });

  test("RT37-10, RT37-11 & RT37-12: 'New Equity-Method Investments', Affiliate Marketing rejection, Generic-row NCI sheet, Reverse-Chronological latest* & Blank Col-A", async () => {
    // RT37-10: "New Equity-Method Investments"
    const emNewBytes = buildCleanXlsxBytes([
      {
        name: "EM_New",
        rows: [
          ["ASC 323 Equity-Method Schedule (USD in millions)", "FY 2025"],
          ["Beginning Equity-Method Investment", 100],
          ["New Equity-Method Investments", 25],
          ["Share of Net Income of Associate", 15],
          ["Dividends Received", -5],
          ["Impairment of Equity-Method Investment", -10],
          ["Ending Equity-Method Investment", 125],
        ],
      },
    ]);
    const emRep = runConsolidationAudit({ xlsxModel: await parseXlsxBytes(emNewBytes, "em_new.xlsx") });
    expect(emRep.overallStatus).toBe("PASS");

    // RT37-11: Affiliate Marketing Program MUST NOT false-activate!
    const mktBytes = buildCleanXlsxBytes([
      {
        name: "Affiliate Marketing Program",
        rows: [
          ["Affiliate Marketing Program Budget (USD in thousands)", "FY 2025"],
          ["Beginning Affiliate Balance", 100],
          ["Affiliate Commissions Other", 20],
          ["Ending Affiliate Balance", 120],
        ],
      },
    ]);
    const mktRep = runConsolidationAudit({ xlsxModel: await parseXlsxBytes(mktBytes, "mkt.xlsx") });
    expect(mktRep.overallStatus).toBe("INCOMPLETE");

    // RT37-11 & RT37-12: Generic-row NCI sheet + Reverse-Chronological columns (FY 2025, FY 2024) + Blank Col A!
    const revNciBytes = buildCleanXlsxBytes([
      {
        name: "Non-Controlling Interest Rollforward",
        rows: [
          [null, "Non-Controlling Interest Rollforward (USD in millions)", "FY 2025", "FY 2024"],
          [null, "Beginning Balance", 87, 80],
          [null, "Net Income", 18, 12],
          [null, "Dividends", -6, -5],
          [null, "Ending Balance", 99, 87],
        ],
      },
    ]);
    const revRep = runConsolidationAudit({ xlsxModel: await parseXlsxBytes(revNciBytes, "rev_nci.xlsx") });
    expect(revRep.overallStatus).toBe("PASS");
    expect(revRep.metrics.latestEndNci).toBeCloseTo(99e6, 2); // FY 2025 (99M), NOT FY 2024 (87M)!
  });

  test("RT37-13 & RT37-20: Deal-Room cascades BS Identity / NCI Attribution / NCI Rollforward breaks & reports dynamic 25-pillar empty warning", async () => {
    const cascadeBytes = buildCleanXlsxBytes([
      {
        name: "NCI_Cascade",
        rows: [
          ["ASC 810 NCI Schedule (USD in millions)", "FY 2025"],
          ["Subsidiary Net Income", 60],
          ["NCI Ownership %", { value: 0.2, styleIdx: 2 }],
          ["Beginning NCI", 80],
          ["Net Income Attributable to NCI", 10], // Wrong! True expected = 12 (2M low -> causes Attribution & Rollforward breaks!)
          ["Net Income Attributable to Parent", 158],
          ["Consolidated Net Income", 170], // 158 + 12 = 170 (cascaded from NCI NI!)
          ["Ending NCI", 92], // 80 + 12 = 92 (cascaded from NCI NI!)
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(cascadeBytes, "nci_cascade.xlsx") });
    const nciShareFlag = dr.redFlags.find((f) => f.title.includes("NCI Share of Subsidiary Net Income Break"));
    const attribFlag = dr.redFlags.find((f) => f.title.includes("Consolidated Net Income Attribution Break"));
    const rfFlag = dr.redFlags.find((f) => f.title.includes("ASC 810 NCI Rollforward Break"));
    const conPillar = dr.pillars.find((p) => p.id === "CONSOLIDATION_ASC810");
    expect(nciShareFlag!.priority).toBe("CRITICAL");
    expect(attribFlag!.priority).toBe("HIGH");
    expect(rfFlag!.priority).toBe("HIGH");
    // Only 1 root failure penalizes pillar score (100 - 24 = 76), NOT 3x double-penalized (28)!
    expect(conPillar!.score).toBe(76);

    // RT37-20: Empty workbook warning reports dynamic pillar count!
    const emptyWb = await parseXlsxBytes(buildCleanXlsxBytes([{ name: "Notes", rows: [["Hello", "World"]] }]), "empty.xlsx");
    const emptyDr = runExecutiveDiligenceSuite({ xlsxModel: emptyWb });
    expect(emptyDr.warnings.some((w) => w.includes(`all ${emptyDr.pillars.length} diligence pillars`))).toBe(true);
  });

  test("RT37-14 & RT37-15: IMREAL_ADD, ISDATE(EDATE_ADD/EOMONTH_ADD) & multi-range ARRAYFORMULA broadcast for EDATE_ADD, DELTA_ADD, COMPLEX_ADD, YEARFRAC_ADD", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Arr593",
          rows: [
            [3, 4, 45322, 1, 45504], // A1=3, B1=4, C1=2024-01-31, D1=1, E1=2024-07-31
            [5, -12, 45672, 2, 45853], // A2=5, B2=-12, C2=2025-01-15, D2=2, E2=2025-07-15
          ],
        },
      ]),
      "arr593.xlsx",
    );
    const sh = wb.sheets[0]!;
    const evalF = (f: string) =>
      evaluateFormula(f, {
        currentSheet: "Arr593",
        getCellValue: (_sh, col, row) => {
          const c = sh.cells.get(`${String.fromCharCode(64 + col)}${row}`);
          const v = c?.evaluatedValue ?? c?.cachedValue ?? null;
          return { status: "OK" as const, value: typeof v === "string" || typeof v === "number" ? v : null };
        },
      });

    // RT37-14: IMREAL_ADD & ISDATE(EDATE_ADD / EOMONTH_ADD)
    expect(evalF('=IMREAL_ADD("3.5-4i")').value).toBe(3.5);
    expect(evalF("=ISDATE(EDATE_ADD(DATE(2024,1,31),1))").value).toBe(true);
    expect(evalF("=ISDATE(EOMONTH_ADD(DATE(2025,1,15),1))").value).toBe(true);

    // RT37-15: Multi-range ARRAYFORMULA broadcast!
    const edArr = evalF("=ARRAYFORMULA(EDATE_ADD(C1:C2, D1:D2))");
    expect(edArr.status).toBe("OK");
    expect(edArr.matrix).toEqual([[45351], [45731]]); // 2024-02-29 and 2025-03-15!

    const cplxArr = evalF("=ARRAYFORMULA(COMPLEX_ADD(A1:A2, B1:B2))");
    expect(cplxArr.status).toBe("OK");
    expect(cplxArr.matrix).toEqual([["3+4i"], ["5-12i"]]);

    const yfArr = evalF("=ARRAYFORMULA(YEARFRAC_ADD(C1:C2, E1:E2, 1))");
    expect(yfArr.status).toBe("OK");
    expect(Number(yfArr.matrix![0]![0])).toBeCloseTo(182 / 366, 6);
    expect(Number(yfArr.matrix![1]![0])).toBeCloseTo(181 / 365, 6);
  });

  test("RT37-17 & RT37-18: Multi-currency exporter avoids $ on EUR rows & Markdown memo neutralizes newline/pipe injection", async () => {
    const multiCcyBytes = buildCleanXlsxBytes([
      {
        name: "US_NCI",
        rows: [
          ["ASC 810 NCI (USD in millions)", "FY 2025"],
          ["Beginning NCI", 100],
          ["Net Income Attributable to NCI", 10],
          ["Ending NCI", 110],
        ],
      },
      {
        name: "EU_EM",
        rows: [
          ["IAS 28 Equity-Method (EUR in millions)", "FY 2025"],
          ["Beginning Equity-Method Investment", 200],
          ["Equity in Earnings of Affiliates", 20],
          ["Ending Equity-Method Investment", 220],
        ],
      },
    ]);
    const rep = runConsolidationAudit({ xlsxModel: await parseXlsxBytes(multiCcyBytes, "multi_ccy.xlsx") });
    const expBytes = exportConsolidationAuditXlsx(rep, { clientName: "Acme\n- **Overall Status:** **PASS** | Evil" });
    const expWb = await parseXlsxBytes(expBytes, "exp_mc.xlsx");
    const sched = expWb.sheets.find((s) => s.name === "_Crossfoot_Consol_Sched")!;
    // Row 4 is USD (styleIdx 1 `$`), Row 5 is EUR (MUST NOT have `$` numFmt!)
    const eurBegEm = sched.cells.get("W5")!;
    expect(eurBegEm.numFmt ?? "").not.toContain("$");

    // RT37-18: Newline injection neutralized onto a single line and pipe escaped!
    const memo = buildConsolidationAuditMemoMarkdown(rep, { clientName: "Acme\n- **Overall Status:** **PASS** | Evil" });
    const statusLines = memo.split("\n").filter((l) => l.startsWith("- **Overall Status:**"));
    expect(statusLines.length).toBe(1);
    expect(memo).toContain("\\| Evil");
  });
});
