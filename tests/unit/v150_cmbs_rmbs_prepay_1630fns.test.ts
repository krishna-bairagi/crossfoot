import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  parseFinancialNumber,
  renderCmbsRmbsMarkdown,
  runCmbsRmbsPrepayAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  exportCmbsRmbsAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot LANDMARK v15.0.0 — 1,630 Canonical Functions & 28th Enterprise Super-Engine (Structured Credit CMBS / RMBS Prepayment CPR/PSA/SMM, Loss Waterfall & Subordination CE)", () => {
  test("1. Clean $1.0B CMBS Conduit Trust (PSA/CPR/SMM, CDR/MDR, Excess Spread, DSCR/LTV/DY, Breakeven Default & 4 P&I + 1 IO Tranche Stack) -> 100/100 (A+) + live-formula 2-tab .xlsx", async () => {
    // Exact math ($ in millions):
    // Pool & Prepayment:
    //   WALA = 20 months, PSA Speed = 200% PSA -> CPR = 2.0 * 20 * 0.2% = 8.00%
    //   SMM = (1 - (1 - 0.08)^(1/12)) * 100 = 0.692434%
    //   Original Pool Balance = $1,000M, Beginning Pool = $920M, Sched Prin = $10M
    //   Unscheduled Prepayment = ($920M - $10M) * 0.00692434 = $6.30115M
    //   Liquidated Defaults = $3.69885M -> Ending Pool = $920 - 10 - 6.30115 - 3.69885 = $900M
    //   Pool Factor = 900 / 1000 = 0.9000
    // Credit & Loss Severity:
    //   CDR = 2.00% -> MDR = (1 - (1 - 0.02)^(1/12)) * 100 = 0.168214%
    //   Recovery Rate = 60.0%, Loss Severity = 40.0%
    //   Monthly Realized Loss = $3.69885M * 0.40 = $1.47954M
    //   Cumulative Realized Loss = $15M -> Cumulative Net Loss = 1.50%, 60+ Delinq = 2.40% (<= 5%)
    // Collateral & Spread:
    //   Gross WAC = 6.75%, Servicing Fee = 0.25%, Trustee Fee = 0.05% -> Net WAC = 6.45%
    //   WA Bond Coupon = 5.65% -> Excess Spread = +0.80%
    //   Pool NOI = $90M -> Debt Yield = 90 / 900 = 10.00% (>= 8%), WA DSCR = 1.65x (>= 1.25x), WA LTV = 62.0% (<= 75%)
    // Credit Enhancement & Breakeven:
    //   Senior Subordination = 30.0%, OC = 1.5%, Reserve Account = 0.5% -> Total Senior CE = 32.0% (>= 15%)
    //   Breakeven Cumulative Default = 32.0% / 0.40 = 80.0%
    // Tranche Stack (4 P&I classes totaling $1,000M orig / $900M curr + 1 IO Class X-A excluded from P&I sum!):
    //   Class A-1 (AAA): Orig $700M, Curr $630M (Factor 0.9000), Cpn 5.20%, Subord = 270/900 = 30.00%, WAL 4.5y, Loss $0
    //   Class A-S (AA):  Orig $100M, Curr $100M (Factor 1.0000), Cpn 5.85%, Subord = 170/900 = 18.89%, WAL 7.2y, Loss $0
    //   Class B (A):     Orig $100M, Curr $100M (Factor 1.0000), Cpn 6.40%, Subord = 70/900 = 7.78%, WAL 8.5y, Loss $0
    //   Class C (BBB):   Orig $100M, Curr $70M  (Factor 0.7000), Cpn 8.3429%, Subord = 0.00%, WAL 9.8y, Loss $15M
    //   WA P&I Coupon = (630*5.2 + 100*5.85 + 100*6.4 + 70*8.342857) / 900 = (3276 + 585 + 640 + 584) / 900 = 5085 / 900 = 5.65%!
    //   Class X-A (IO):  Orig $700M, Curr $630M (IO Notional — MUST NOT be added to P&I total!)
    const bytes = buildCleanXlsxBytes([
      {
        name: "CMBS_Remittance",
        rows: [
          ["Meridian 2026-C1 Commercial Mortgage Trust — Remittance Report ($ in millions)", "May 2026"],
          ["Original Pool Balance", 1000],
          ["Beginning Pool Balance", 920],
          ["Scheduled Principal", 10],
          ["WALA (months)", 20],
          ["PSA Speed", 200],
          ["CPR (%)", { formula: "=(B6/100)*MIN(B5,30)*0.2", value: 8.0 }],
          ["SMM (%)", { formula: "=(1-(1-B7/100)^(1/12))*100", value: 0.692434 }],
          ["Unscheduled Prepayments", { formula: "=(B3-B4)*B8/100", value: 6.30115 }],
          ["Liquidated Defaults", 3.69885],
          ["Ending Pool Balance", { formula: "=B3-B4-B9-B10", value: 900 }],
          ["Pool Factor", { formula: "=B11/B2", value: 0.9 }],
          ["CDR (%)", 2.0],
          ["MDR (%)", { formula: "=(1-(1-B13/100)^(1/12))*100", value: 0.168214 }],
          ["Recovery Rate (%)", 60.0],
          ["Loss Severity (%)", { formula: "=100-B15", value: 40.0 }],
          ["Monthly Realized Loss", { formula: "=B10*B16/100", value: 1.47954 }],
          ["Cumulative Realized Loss", 15],
          ["Cumulative Net Loss (%)", { formula: "=B18/B2*100", value: 1.5 }],
          ["60+ Day Delinquency Rate (%)", 2.4],
          ["Gross WAC (%)", 6.75],
          ["Servicing Fee Rate (%)", 0.25],
          ["Trustee Fee Rate (%)", 0.05],
          ["Net WAC (%)", { formula: "=B21-B22-B23", value: 6.45 }],
          ["WA Bond Coupon (%)", 5.65],
          ["Excess Spread (%)", { formula: "=B24-B25", value: 0.8 }],
          ["Pool NOI", 90],
          ["CMBS Debt Yield (%)", { formula: "=B27/B11*100", value: 10.0 }],
          ["Pool WA DSCR", 1.65],
          ["Pool WA LTV (%)", 62.0],
          ["Senior Subordination (%)", 30.0],
          ["Overcollateralization (%)", 1.5],
          ["Reserve Account (%)", 0.5],
          ["Total Credit Enhancement (%)", { formula: "=B31+B32+B33", value: 32.0 }],
          ["Breakeven Cumulative Default (%)", { formula: "=B34/(B16/100)", value: 80.0 }],
          [],
          ["Tranche", "Rating", "Orig Balance ($M)", "Curr Balance ($M)", "Factor", "Coupon (%)", "Subord (%)", "WAL (yrs)", "Realized Loss ($M)"],
          ["Class A-1", "AAA", 700, 630, 0.9, 5.2, 30.0, 4.5, 0],
          ["Class A-S", "AA", 100, 100, 1.0, 5.85, 18.89, 7.2, 0],
          ["Class B", "A", 100, 100, 1.0, 6.4, 7.78, 8.5, 0],
          ["Class C", "BBB", 100, 70, 0.7, 8.3429, 0.0, 9.8, 15],
          ["Class X-A (IO)", "AAA", 700, 630, 0.9, 0.8, 0.0, 4.5, 0],
          ["Total P&I", "—", 1000, 900, 0.9, 5.65, 30.0, 5.65, 15],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "meridian_2026_c1_cmbs.xlsx");
    const rep = runCmbsRmbsPrepayAudit({ xlsxModel: wb });

    expect(rep.version).toBe(CROSSFOOT_VERSION);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.metrics.cmbsScore).toBe(100);
    expect(rep.metrics.cmbsGrade).toBe("A+");
    expect(rep.metrics.cprPct).toBeCloseTo(8.0, 3);
    expect(rep.metrics.smmPct).toBeCloseTo(0.692434, 4);
    expect(rep.metrics.breakevenDefaultPct).toBeCloseTo(80.0, 2);
    expect(rep.metrics.piTrancheCount).toBe(4);
    expect(rep.metrics.ioTrancheCount).toBe(1);
    expect(rep.metrics.trancheTotalCurrBal).toBeCloseTo(900_000_000, 0);
    expect(rep.checks.length).toBeGreaterThanOrEqual(24);

    // Export 2-tab live-formula .xlsx and verify EXACT row-21 COUNTA/COUNTIF & IO separation!
    const exported = exportCmbsRmbsAuditXlsx(rep, { clientName: "Meridian 2026-C1", engagementPeriod: "May 2026" });
    const expWb = await parseXlsxBytes(exported, "cmbs_out.xlsx");
    expect(expWb.sheets.map((s) => s.name)).toEqual(["_Crossfoot_CMBS_RMBS_Audit", "_Crossfoot_Tranche_Waterfall"]);
    const totalCell = Array.from(expWb.sheets[0]!.cells.values()).find((c) => c.formula?.startsWith("=COUNTA("))!;
    const passCell = Array.from(expWb.sheets[0]!.cells.values()).find((c) => c.formula?.includes('"PASS"'))!;
    expect(totalCell.evaluatedValue).toBe(rep.checks.length);
    expect(passCell.evaluatedValue).toBe(rep.passCount);
    const wfSheet = expWb.sheets[1]!;
    expect(Array.from(wfSheet.cells.values()).some((c) => c.formula?.includes("SUMPRODUCT("))).toBe(true);

    const md = renderCmbsRmbsMarkdown(rep, { clientName: "Meridian 2026-C1" });
    expect(md).toContain("100/100 (A+)");
    expect(md).toContain("Class A-1");
    expect(md).toContain("IO (Notional)");
  });

  test("2. Adverse Reverse-Sequential Loss Priority Violation (Senior Write-Down Over Live Junior), DSCR < 1.0x, Negative Excess Spread, SMM Break & LTV > 90% -> FAIL <= 40 (F)", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "CMBS_Distressed",
        rows: [
          ["Distressed Office SASB CMBS ($ in millions)"],
          ["Original Pool Balance", 500],
          ["Ending Pool Balance", 480],
          ["CPR (%)", 12.0],
          ["SMM (%)", 2.5], // Contradicts 12% CPR (~1.06% SMM) FAIL!
          ["60+ Day Delinquency Rate (%)", 18.5], // > 12% FAIL!
          ["Gross WAC (%)", 5.5],
          ["Servicing Fee Rate (%)", 0.3],
          ["Net WAC (%)", 5.2],
          ["WA Bond Coupon (%)", 6.0],
          ["Excess Spread (%)", -0.8], // < -0.50% FAIL!
          ["Pool NOI", 24], // Debt yield 5.0% < 6% FAIL!
          ["Pool WA DSCR", 0.85], // < 1.00x CRITICAL FAIL!
          ["Pool WA LTV (%)", 98.0], // > 90% FAIL!
          ["Senior Subordination (%)", 3.0], // < 5% CRITICAL FAIL!
          [],
          ["Tranche", "Rating", "Orig Balance ($M)", "Curr Balance ($M)", "Factor", "Coupon (%)", "Subord (%)", "Realized Loss ($M)"],
          ["Class A", "AAA", 350, 340, 0.9714, 5.5, 29.17, 10], // SENIOR WRITE-DOWN $10M WHILE CLASS B HAS $140M LIVE! CRITICAL FAIL!
          ["Class B", "BBB", 150, 140, 0.9333, 7.2, 0.0, 0],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "distressed_cmbs.xlsx");
    const rep = runCmbsRmbsPrepayAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.failCount).toBeGreaterThanOrEqual(7);
    expect(rep.metrics.cmbsScore).toBeLessThanOrEqual(40);
    expect(rep.metrics.cmbsGrade).toBe("F");
    expect(rep.checks.some((c) => /Reverse-Sequential Principal Loss Priority Guard/i.test(c.title) && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => /CPR-to-SMM/i.test(c.title) && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => /DSCR Floor/i.test(c.title) && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => /LTV Cap/i.test(c.title) && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => /Excess Spread Cushion/i.test(c.title) && c.status === "FAIL")).toBe(true);
  });

  test("3. Fail-Closed Formula Integrity Gate & Non-MBS Corporate P&L Rejection (INCOMPLETE)", async () => {
    const errWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "RMBS_Pool",
          rows: [
            ["CPR (%)", 10.0],
            ["SMM (%)", { formula: "=1/0" }],
          ],
        },
      ]),
      "err_rmbs.xlsx",
    );
    const errRep = runCmbsRmbsPrepayAudit({ xlsxModel: errWb });
    expect(errRep.overallStatus).toBe("FAIL");
    expect(errRep.checks.some((c) => c.kind === "CMBS_EVAL_ERROR" && c.status === "FAIL")).toBe(true);
    expect(errRep.metrics.cmbsScore).toBeLessThanOrEqual(40);

    const corpWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Income_Statement",
          rows: [
            ["Acme Retail Corp ($M)", "FY2026"],
            ["Revenue", 750],
            ["Cost of Goods Sold", 410],
            ["EBITDA", 145],
            ["Net Income", 82],
          ],
        },
      ]),
      "corp_pnl.xlsx",
    );
    const corpRep = runCmbsRmbsPrepayAudit({ xlsxModel: corpWb });
    expect(corpRep.overallStatus).toBe("INCOMPLETE");
    expect(corpRep.checks.length).toBe(0);
    expect(corpRep.metrics.cmbsScore).toBe(0);
  });

  test("4. Multi-Tranche PDF RMBS Parity (EUR) & CLI `crossfoot cmbs` E2E", async () => {
    const bbox = { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 };
    let seq = 1;
    const mkCell = (rawText: string, colIndex = 0, appliedScale = 1_000_000n) => ({
      id: `mb-${seq++}`,
      page: 1,
      rowIndex: 0,
      colIndex,
      rowLabel: "",
      colHeader: "",
      rawText,
      parsed: parseFinancialNumber(rawText, { bannerScale: appliedScale }) ?? parseFinancialNumber("0")!,
      appliedScale,
      scaleSource: (appliedScale > 1n ? "banner" : "none") as "banner" | "none",
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      extractionConfidence: "EXACT" as const,
      bbox,
    });
    const mkRow = (rowIndex: number, label: string, cells: ReturnType<typeof mkCell>[]) => ({
      rowIndex,
      label,
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      cells,
    });
    const pdfDoc: PdfExtractionResult = {
      fileName: "dutch_rmbs_2026.pdf",
      sha256Hex: "a".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      narrativeClaims: [],
      allNumericCells: [],
      warnings: [],
      tables: [
        {
          id: "t1",
          page: 1,
          title: "Euro RMBS Tranche Stack (EUR millions)",
          bannerScale: 1_000_000n,
          headers: ["Tranche", "Rating", "Orig Balance (EUR M)", "Curr Balance (EUR M)", "Factor", "Coupon (%)", "Subord (%)"],
          rows: [
            mkRow(0, "Class A", [mkCell("AAA", 0, 1n), mkCell("€400", 1), mkCell("€360", 2), mkCell("0.9000", 3, 1n), mkCell("3.20%", 4, 1n), mkCell("21.74%", 5, 1n)]),
            mkRow(1, "Class B", [mkCell("A", 0, 1n), mkCell("€100", 1), mkCell("€100", 2), mkCell("1.0000", 3, 1n), mkCell("4.50%", 4, 1n), mkCell("0.00%", 5, 1n)]),
          ],
        },
        {
          id: "t2",
          page: 1,
          title: "RMBS Pool Summary (EUR millions)",
          bannerScale: 1_000_000n,
          headers: ["May 2026"],
          rows: [
            mkRow(0, "Original Pool Balance", [mkCell("€500", 0)]),
            mkRow(1, "Ending Pool Balance", [mkCell("€460", 0)]),
            mkRow(2, "Pool Factor", [mkCell("0.9200", 0, 1n)]),
            mkRow(3, "CPR (%)", [mkCell("6.00%", 0, 1n)]),
            mkRow(4, "SMM (%)", [mkCell("0.5143%", 0, 1n)]),
          ],
        },
      ],
    };

    const pdfRep = runCmbsRmbsPrepayAudit({ pdfModel: pdfDoc });
    expect(pdfRep.sourceKind).toBe("pdf");
    expect(pdfRep.overallStatus).toBe("PASS");
    expect(pdfRep.metrics.currency).toBe("EUR");
    expect(pdfRep.metrics.piTrancheCount).toBe(2);

    const tmp = mkdtempSync(join(tmpdir(), "cf-cmbs-cli-"));
    try {
      const inPath = join(tmp, "cmbs_cli.xlsx");
      const outXlsx = join(tmp, "cmbs_out.xlsx");
      const outMemo = join(tmp, "cmbs_out.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "CMBS_Trust",
            rows: [
              ["CMBS Deal Summary ($ in millions)"],
              ["Original Pool Balance", 800],
              ["Ending Pool Balance", 760],
              ["Pool Factor", 0.95],
              ["CPR (%)", 6.0],
              ["SMM (%)", 0.5143],
              ["Pool NOI", 76],
              ["CMBS Debt Yield (%)", 10.0],
              ["Pool WA DSCR", 1.55],
              ["Pool WA LTV (%)", 64.0],
              ["Senior Subordination (%)", 25.0],
            ],
          },
        ]),
      );
      const code = await runCli([
        "cmbs",
        inPath,
        "--min-dscr",
        "1.35",
        "--max-ltv-pct",
        "70",
        "--min-debt-yield-pct",
        "8.5",
        "--max-delinq-pct",
        "4.0",
        "--min-senior-ce-pct",
        "20",
        "--currency",
        "USD",
        "--client",
        "Meridian 2026-C1",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--fail-on-red",
      ]);
      expect(code).toBe(0);
      expect(readFileSync(outMemo, "utf-8")).toContain("100/100 (A+)");
      const expWb = await parseXlsxBytes(readFileSync(outXlsx), "cmbs_out.xlsx");
      expect(expWb.sheets.map((s) => s.name)).toEqual(["_Crossfoot_CMBS_RMBS_Audit", "_Crossfoot_Tranche_Waterfall"]);

      // Reject unknown flag & whitespace client
      expect(await runCli(["cmbs", inPath, "--min-scr-pct", "150"])).toBe(1);
      expect(await runCli(["cmbs", inPath, "--client", "   "])).toBe(1);
    } finally {
      rmSync(tmp, { recursive: true, force: true });
    }
  });

  test("5. All +10 v15.0.0 Calc-24.2-native *_ADD Info, Byte-Text & Statistical handlers (1,630 Canonical Functions!) + strict guards", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Data",
        rows: [
          ["Tranche", "Bal", "Rate", "ColD"],
          ["A-1", 700, 5.2, 100],
          ["A-S", 100, 5.8, 200],
        ],
      },
      {
        name: "Sheet2",
        rows: [["Other", 10]],
      },
      {
        name: "Tests",
        rows: [
          ["CELL_ADD", { formula: '=CELL_ADD("col", Data!D3)' }], // 4
          ["LENB_ADD", { formula: '=LENB_ADD("CMBS_AAA")' }], // 8
          ["LEFTB_ADD", { formula: '=LEFTB_ADD("CMBS_AAA", 4)' }], // "CMBS"
          ["RIGHTB_ADD", { formula: '=RIGHTB_ADD("CMBS_AAA", 3)' }], // "AAA"
          ["MIDB_ADD", { formula: '=MIDB_ADD("CMBS_2026_A", 6, 4)' }], // "2026"
          ["FINDB_ADD", { formula: '=FINDB_ADD("2026", "CMBS_2026_A")' }], // 6
          ["SEARCHB_ADD", { formula: '=SEARCHB_ADD("aaa", "CMBS_AAA")' }], // 6
          ["REPLACEB_ADD", { formula: '=REPLACEB_ADD("RMBS2025", 5, 4, "2026")' }], // "RMBS2026"
          ["HYPERLINK_ADD", { formula: '=HYPERLINK_ADD("https://crossfoot.dev", "RMBS_Tape")' }], // "RMBS_Tape"
          ["MODE_MULT_ADD", { formula: "=INDEX(MODE.MULT_ADD(15, 25, 25, 35, 35, 45), 2, 1)" }], // 35
          ["ERR_BOOL_LEFTB", { formula: '=LEFTB_ADD("CMBS", TRUE)' }], // #VALUE!
          ["ERR_LAM_LENB", { formula: "=LENB_ADD(LAMBDA(x, x))" }], // #VALUE!
          ["ERR_3D_CELL", { formula: '=CELL_ADD("col", Data:Sheet2!A1)' }], // #VALUE!
          ["ERR_LAM_HYP", { formula: '=HYPERLINK_ADD("https://x", LAMBDA(x, x))' }], // #VALUE!
          ["ERR_BOOL_MM", { formula: "=MODE.MULT_ADD(10, 10, TRUE)" }], // #VALUE!
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "v150_cmbs_add.xlsx");
    const sheet = wb.sheets.find((s) => s.name === "Tests")!;
    const val = (addr: string) => {
      const c = sheet.cells.get(addr);
      return c?.evaluatedValue !== undefined ? c.evaluatedValue : c?.cachedValue;
    };
    const err = (addr: string) => {
      const c = sheet.cells.get(addr);
      if (c?.staleCheckStatus !== "EVAL_ERROR") return undefined;
      const sf = wb.structuralFindings.find((f) => f.kind === "FORMULA_ERROR" && f.sheet === "Tests" && f.address === addr);
      return sf?.detail?.match(/#[A-Z0-9/!?]+/)?.[0] ?? "EVAL_ERROR";
    };

    expect(val("B1")).toBe(4);
    expect(val("B2")).toBe(8);
    expect(val("B3")).toBe("CMBS");
    expect(val("B4")).toBe("AAA");
    expect(val("B5")).toBe("2026");
    expect(val("B6")).toBe(6);
    expect(val("B7")).toBe(6);
    expect(val("B8")).toBe("RMBS2026");
    expect(val("B9")).toBe("RMBS_Tape");
    expect(val("B10")).toBe(35);
    expect(err("B11")).toBe("#VALUE!");
    expect(err("B12")).toBe("#VALUE!");
    expect(err("B13")).toBe("#VALUE!");
    expect(err("B14")).toBe("#VALUE!");
    expect(err("B15")).toBe("#VALUE!");
  });
});
