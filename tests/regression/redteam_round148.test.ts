import { describe, expect, test } from "bun:test";
import {
  parseFinancialNumber,
  renderTradeFinanceMarkdown,
  runTradeFinanceAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportTradeFinanceAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot Round 148 Red-Team Permanent Regressions (RT148-01 .. RT148-24)", () => {
  test("RT148-01, RT148-18, RT148-19, RT148-20: v15.8.0 *_ADD parity, LEGACY.COUNTUNIQUEIFS top-level error propagation, regex unicode & integer-flag strictness", () => {
    const ctx = {
      currentSheet: "Sheet1",
      getCellValue: (sh: string, col: number, row: number) => {
        if (sh.toLowerCase() === "sheet1" && col === 1 && row === 1) return { status: "OK" as const, value: "Eng" };
        if (sh.toLowerCase() === "sheet1" && col === 1 && row === 2) return { status: "OK" as const, value: "Sales" };
        if (sh.toLowerCase() === "sheet1" && col === 2 && row === 1) return { status: "OK" as const, value: "US" };
        if (sh.toLowerCase() === "sheet1" && col === 2 && row === 2) return { status: "OK" as const, value: "EU" };
        if (sh.toLowerCase() === "sheet1" && col === 3 && row === 1) return { status: "OK" as const, value: 0 };
        if (sh.toLowerCase() === "sheet1" && col === 3 && row === 2) return { status: "OK" as const, value: 1 };
        if (sh.toLowerCase() === "sheet1" && col === 4 && row === 1) return { status: "ERROR" as const, errorCode: "#DIV/0!" };
        return { status: "OK" as const, value: null };
      },
    };

    // RT148-01: Top-level expression errors propagate left-to-right (preserving RT104-09!) while range-cell errors still count as unique tokens
    expect(evaluateFormula("=LEGACY.COUNTUNIQUEIFS(1/0,A1:A2,)", ctx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });
    expect(evaluateFormula("=COUNTUNIQUEIFS_ADD(1/0,A1:A2,)", ctx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });
    expect(evaluateFormula("=COUNTUNIQUE_ADD(1/0)", ctx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });
    expect(evaluateFormula('=COUNTUNIQUEIFS_ADD(1/0,B1:B1,"US")', ctx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });
    expect(evaluateFormula('=COUNTUNIQUEIFS_ADD(A1:A1,1/0,"US")', ctx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });
    expect(evaluateFormula("=COUNTUNIQUE_ADD(D1:D1)", ctx)).toEqual({ status: "OK", value: 1 });

    // RT148-18: Consistent unicode-flag behavior across REGEX{MATCH,TEST,EXTRACT,REPLACE}_ADD (literal \- escape works in all 4!)
    expect(evaluateFormula('=REGEXMATCH_ADD("a-b","a\\-b")', ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula('=REGEXTEST_ADD("a-b","a\\-b")', ctx)).toEqual({ status: "OK", value: true });
    expect(evaluateFormula('=REGEXEXTRACT_ADD("a-b","a\\-b")', ctx)).toEqual({ status: "OK", value: "a-b" });
    expect(evaluateFormula('=REGEXREPLACE_ADD("a-b","a\\-b","c")', ctx)).toEqual({ status: "OK", value: "c" });

    // RT148-19: Reject non-integer mode/flag/occurrence arguments strictly with #VALUE!, reject multi-match mode inside ARRAYFORMULA, and support paired VALUETOTEXT_ADD broadcast + 1x1 unwrap
    expect(evaluateFormula('=VALUETOTEXT_ADD("hi",1.9)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=ARRAYTOTEXT_ADD(A1:A2,1.9)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=REGEXTEST_ADD("abc","ABC",1.9)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=REGEXEXTRACT_ADD("a1 b2","[0-9]",1.9)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=REGEXREPLACE_ADD("a1 b2","[0-9]","X",1.9)', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    const arrRegexMode1 = evaluateFormula('=ARRAYFORMULA(REGEXEXTRACT_ADD(A1:A2,"[A-Za-z]",1))', ctx);
    expect(arrRegexMode1.status).toBe("ERROR");
    expect(arrRegexMode1.errorCode).toBe("#VALUE!");
    const pairedV2t = evaluateFormula("=ARRAYFORMULA(VALUETOTEXT_ADD(A1:A2,C1:C2))", ctx);
    expect(pairedV2t.status).toBe("OK");
    expect(pairedV2t.matrix).toEqual([["Eng"], ['"Sales"']]);
    expect(evaluateFormula("=VALUETOTEXT_ADD(A1:A1,1)", ctx)).toEqual({ status: "OK", value: '"Eng"' });
    // RT148-20: evalStrictAddScalar enforces strict 1x1 range unwrap & rejects multi-cell ranges cleanly
    expect(evaluateFormula('=JOIN_ADD(A1:A2,"x")', ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=JOIN_ADD(Sheet1!A1:sheet1!A1,B1:B2)", ctx)).toEqual({ status: "OK", value: "USEngEU" });
  });

  test("RT148-03: Zero false positives on generic ABL_Borrowing_Base, DCF+Customer_AR, and Cap_Table workbooks", async () => {
    const ablWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "ABL_Borrowing_Base",
          rows: [
            ["ABL Borrowing Base ($M)", "FY2026"],
            ["Gross Trade Receivables", 100],
            ["Ineligible Receivables", 10],
            ["Eligible Receivables", 90],
            ["Receivables Advances", 60],
            ["Net Borrowing Base", 72],
          ],
        },
      ]),
      "abl.xlsx",
    );
    expect(runTradeFinanceAudit({ xlsxModel: ablWb }).overallStatus).toBe("INCOMPLETE");

    const dcfWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "DCF_Valuation",
          rows: [
            ["DCF Model", "FY2026"],
            ["Discount Rate (%)", 10.5],
            ["Structuring Fees", 2.5],
          ],
        },
        {
          name: "Customer_Concentration",
          rows: [
            ["Customer", "Exposure ($M)", "Concentration (%)"],
            ["Acme Corp", 40, 40],
            ["Beta Inc", 60, 60],
          ],
        },
      ]),
      "dcf.xlsx",
    );
    expect(runTradeFinanceAudit({ xlsxModel: dcfWb }).overallStatus).toBe("INCOMPLETE");

    const capWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Cap_Table",
          rows: [
            ["Cap Table Summary", "FY2026"],
            ["Option Dilution (%)", 12],
            ["Net Dilution (%)", 14],
            ["Eligible Receivables", 10],
          ],
        },
      ]),
      "captable.xlsx",
    );
    expect(runTradeFinanceAudit({ xlsxModel: capWb }).overallStatus).toBe("INCOMPLETE");
  });

  test("RT148-04 & RT148-12: Negative cash-outflow forfaiting discount charge passes & fee/discount proofs use scaled tolerance (no 33%-67% error masking)", async () => {
    const negOutflowWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Trade_Finance_Forfaiting",
          rows: [
            ["Forfaiting Facility ($ in millions)", "FY2026"],
            ["Forfaiting Face Value", 50],
            ["Forfaiting Discount Rate (%)", 6.0],
            ["Forfaiting Tenor (Days)", 180],
            ["Forfaiting Discount Charge", -1.5],
            ["Forfaiting Fees", -0.1],
            ["Forfaiting Net Proceeds", 48.4],
            ["Effective Annualized Yield (%)", 6.6116],
          ],
        },
      ]),
      "forfait_neg.xlsx",
    );
    const repNeg = runTradeFinanceAudit({ xlsxModel: negOutflowWb });
    expect(repNeg.checks.find((c) => c.id === "TF-FORFAIT-DISCOUNT-PROOF")?.status).toBe("PASS");
    expect(repNeg.checks.find((c) => c.id === "TF-FORFAIT-PROCEEDS-PROOF")?.status).toBe("PASS");
    expect(repNeg.checks.find((c) => c.id === "TF-FORFAIT-YIELD-PROOF")?.status).toBe("PASS");

    // RT148-12: Large $500M receivables pool must NOT mask a 67% LC fee error ($250K vs $750K) or 33% forfaiting discount error ($1M vs $1.48M)
    const feeMaskWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Trade_Finance_Summary",
          rows: [
            ["Trade Finance Facility ($ in millions)", "FY2026"],
            ["Gross Factored Receivables", 500],
            ["Total LC Outstandings", 60],
            ["LC Fee Rate (%)", 1.25],
            ["Annual LC Fees", 0.25],
            ["Forfaiting Face Value", 50],
            ["Forfaiting Discount Rate (%)", 6.0],
            ["Forfaiting Tenor (Days)", 180],
            ["Forfaiting Discount Charge", 1.0],
          ],
        },
      ]),
      "fee_mask.xlsx",
    );
    const repFee = runTradeFinanceAudit({ xlsxModel: feeMaskWb });
    expect(repFee.checks.find((c) => c.id === "TF-LC-FEE-PROOF")?.status).toBe("FAIL");
    expect(repFee.checks.find((c) => c.id === "TF-FORFAIT-DISCOUNT-PROOF")?.status).toBe("FAIL");
  });

  test("RT148-05: Non-negativity & positive-bound checks block negative LCs, SCF, limits, and obligor insurance/eligible AR", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Trade_Finance_BadSigns",
          rows: [
            ["Trade Finance Facility ($ in millions)", "FY2026"],
            ["Gross Factored Receivables", 100],
            ["Sight LCs", -100],
            ["Usance LCs", 50],
            ["Standby LCs", 30],
            ["Total LC Outstandings", -20],
            ["LC Sublimit", 80],
            ["LC Fee Rate (%)", -0.5],
            ["Funded Factoring Advances", 280],
            ["Committed Trade Facility Limit", 250],
            ["SCF Outstandings", -40],
            ["Total Accounts Payable", 200],
            ["", "", "", ""],
            ["Obligor / Buyer", "Gross Receivables", "Eligible Receivables", "Credit Insurance Limit"],
            ["Alpha Buyer AG", 50, -5, -10],
          ],
        },
      ]),
      "neg_signs.xlsx",
    );
    const rep = runTradeFinanceAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "TF-SIGHT-LC-NEG")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "TF-TOTAL-LC-NEG")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "TF-LC-FEE-RATE-NEG")?.status).toBe("FAIL");
    expect(rep.checks.find((c) => c.id === "TF-SCF-NEG")?.status).toBe("FAIL");
    expect(rep.checks.some((c) => c.id.startsWith("TF-OBL-NEG-ELIG-") && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.id.startsWith("TF-OBL-NEG-INS-") && c.status === "FAIL")).toBe(true);
    expect(rep.metrics.tradeFinScore).toBeLessThanOrEqual(55);
  });

  test("RT148-06, RT148-07, RT148-17: Obligor subtotal/total skip, adjacent table splitting, reversed header guard, insurance footing, concentration proof & DPD watch", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Trade_Finance_Obligors",
          rows: [
            ["Factoring Facility ($ in millions)", "FY2026", "", "", "", ""],
            ["Gross Factored Receivables", 100, "", "", "", ""],
            ["Eligible Factored Receivables", 90, "", "", "", ""],
            ["", "", "", "", "", ""],
            ["Obligor Exposure ($M)", "Buyer Name", "Eligible Receivables", "Concentration (%)", "Allianz Trade Limit", "Days Past Due"],
            [25, "Alpha AG", 22.5, 25, 30, 15],
            [25, "Beta AG", 22.5, 25, 30, 20],
            [50, "Total — Domestic", 45, 50, 60, ""],
            [25, "Gamma SA", 22.5, 25, 30, 105],
            [25, "Delta BV", 22.5, 25, 30, 10],
            [100, "Total Trade Receivables", 90, 100, 999, ""],
            // Adjacent second schedule (no blank row!) must split cleanly into tableIdx=1 without fake dupes!
            ["Obligor / Buyer", "Gross Receivables", "Eligible Receivables", "Concentration (%)", "", ""],
            ["Alpha AG", 60, 55, 60, "", ""],
            ["Epsilon Ltd", 40, 35, 40, "", ""],
          ],
        },
      ]),
      "obl_hardening.xlsx",
    );
    const rep = runTradeFinanceAudit({ xlsxModel: wb });
    // Reversed header ("Obligor Exposure ($M)" before "Buyer Name") resolves buyer names cleanly (4 obligors in table 0 + 2 in table 1 = 6)
    expect(rep.obligors.length).toBe(6);
    expect(rep.obligors.filter((o) => o.tableIdx === 0).length).toBe(4);
    expect(rep.obligors.filter((o) => o.tableIdx === 1).length).toBe(2);
    // No fake duplicate obligors across split tables
    expect(rep.checks.some((c) => c.id === "TF-OBL-DUPES")).toBe(false);
    // Insurance total footing mismatch (999 vs 120) caught!
    expect(rep.checks.some((c) => c.id.startsWith("TF-OBL-FOOT-INS") && c.status === "FAIL")).toBe(true);
    // Over-90 DPD watch surfaced for Gamma SA (105d)
    expect(rep.checks.some((c) => c.id.startsWith("TF-OBL-DPD-") && c.status === "WARNING")).toBe(true);
    // Secondary obligor table concentration ceiling (Alpha AG 60% > 30%) checked & has cell ref!
    const concChecks = rep.checks.filter((c) => c.id.startsWith("TF-OBL-CONC-GATE"));
    expect(concChecks.length).toBe(2);
    expect(concChecks[1]?.status).toBe("FAIL");
    expect(concChecks[1]?.refs.length).toBeGreaterThan(0);
  });

  test("RT148-08, RT148-09, RT148-10, RT148-13, RT148-14: Explicit sheet period rank, LC-omission warning, Dilution Reserve ($), anti-guards & critical cap", async () => {
    // RT148-08: Trade_Finance_FY2025 must NOT be dropped by unrelated Notes_FY2026
    const wbPeriod = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Trade_Finance_FY2025",
          rows: [
            ["Factoring & Trade Finance ($ in millions)", "FY2025"],
            ["Gross Factored Receivables", 100],
            ["Ineligible Receivables", 10],
            ["Eligible Factored Receivables", 90],
            ["Base Advance Rate (%)", 80],
            ["Dilution Reserve ($)", 2],
            ["Net Borrowing Base", 70],
            ["Funded Factoring Advances", 130],
            ["Total LC Outstandings", 60],
            ["LC Sublimit", 80],
            ["Remaining LC Sublimit", 20],
            ["Committed Trade Facility Limit", 250],
            ["Available Committed Facility Limit", 120],
            ["Trade Facility Utilization (%)", 52.0],
          ],
        },
        {
          name: "Notes_FY2026",
          rows: [
            ["General Footnotes", "FY2026"],
            ["Broken Archived Formula", { formula: "=1/0", value: "#DIV/0!" }],
          ],
        },
      ]),
      "period_lc.xlsx",
    );
    const rep = runTradeFinanceAudit({ xlsxModel: wbPeriod });
    expect(rep.overallStatus).not.toBe("INCOMPLETE");
    // RT148-10: "Dilution Reserve ($)" matched -> Borrowing Base Proof PASS (90*80% - 2 = 70)
    expect(rep.checks.find((c) => c.id === "TF-BORROWING-BASE-PROOF")?.status).toBe("PASS");
    // RT148-13: Remaining LC Sublimit (20) did NOT shadow LC Sublimit (80)
    expect(rep.metrics.lcSublimit).toBe(80_000_000);
    expect(rep.metrics.committedFacilityLimit).toBe(250_000_000);
    // RT148-09: Reported 52% omits $60M LCs (combined 76%) -> emits WARNING (never silent PASS!)
    const utilChk = rep.checks.find((c) => c.id === "TF-FACILITY-UTIL-PROOF");
    expect(utilChk?.status).toBe("WARNING");
    expect(utilChk?.detail).toContain("omits");
    // RT148-23: Unrelated Notes_FY2026 error does NOT pollute active Trade_Finance_FY2025 error scan
    expect(rep.checks.some((c) => c.kind === "TF_EVAL_ERROR" && c.sheetName === "Notes_FY2026")).toBe(false);

    // RT148-14: Misreported 3% dilution when true Dilution / Sales = 125/1000 = 12.5% MUST fail TF-DILUTION-GATE & cap score <= 55
    const wbDil = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Trade_Finance_Dilution",
          rows: [
            ["Factoring Facility ($ in millions)", "FY2026"],
            ["Gross Factored Receivables", 100],
            ["Gross Billed Sales (LTM)", 1000],
            ["Credit Memos & Returns (Dilution)", 125],
            ["Historical Dilution Rate (%)", 3.0],
          ],
        },
      ]),
      "dil_cap.xlsx",
    );
    const repDil = runTradeFinanceAudit({ xlsxModel: wbDil });
    expect(repDil.checks.find((c) => c.id === "TF-DILUTION-RATE-PROOF")?.status).toBe("FAIL");
    expect(repDil.checks.find((c) => c.id === "TF-DILUTION-GATE")?.status).toBe("FAIL");
    expect(repDil.metrics.tradeFinScore).toBeLessThanOrEqual(55);
  });

  test("RT148-11, RT148-15, RT148-16, RT148-22, RT148-23: Cross-type unit rejection, [$-409] currency detection, lone-surrogate Markdown escaping & formula-cell labels", async () => {
    const wbTypes = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "LC_Summary",
          rows: [
            ["Trade Finance Facility (€ in millions)", "FY2026", "FY2026E"],
            ["Gross Factored Receivables", "100 days", 999],
            ["Eligible Factored Receivables", "90x", 888],
            ["Historical Dilution Rate (%)", "$5", 4],
            ["Forfaiting Tenor (Days)", "180 bps", 90],
            ["SCF Payables Tenor (Days)", 90, 120],
            [{ formula: '="Sight LCs"' }, 30, 40],
            ["Usance LCs", 20, 25],
            ["Total LC Outstandings", 50, 65],
            ["SCF Outstandings", 20, 25],
            ["Total Accounts Payable", 100, 120],
            ["SCF as % of AP", 20.0, 20.8],
          ],
        },
      ]),
      "types_ccy.xlsx",
    );
    // Attach numFmts directly to parsed cells to exercise RT148-11 & RT148-15!
    const sh = wbTypes.sheets[0]!;
    sh.cells.get("B6")!.numFmt = "$#,##0.00";
    sh.cells.get("B7")!.numFmt = "[$-409]#,##0.00";
    sh.cells.get("B8")!.numFmt = "€#,##0.00";

    const repTypes = runTradeFinanceAudit({ xlsxModel: wbTypes });
    // RT148-11: Wrong-unit values rejected cleanly
    expect(repTypes.metrics.grossReceivables).toBeUndefined();
    expect(repTypes.metrics.eligibleReceivables).toBeUndefined();
    expect(repTypes.metrics.dilutionRatePct).toBeUndefined();
    expect(repTypes.metrics.forfaitingTenorDays).toBeUndefined();
    expect(repTypes.metrics.scfTenorDays).toBeUndefined();
    // RT148-15: [$-409] did NOT hijack currency to USD; € detected cleanly!
    expect(repTypes.metrics.currency).toBe("EUR");
    // RT148-23: Formula-evaluated label "Sight LCs" & "SCF as % of AP" matched, and FY2026E projection column skipped!
    expect(repTypes.metrics.sightLcs).toBe(30_000_000);
    expect(repTypes.metrics.scfToApPct).toBe(20);
    expect(repTypes.checks.find((c) => c.id === "TF-LC-ROLLUP-PROOF")?.status).toBe("PASS");

    // RT148-11 & RT148-15 on PDF: reject "$3" as pct, "120%" / "90M" as days, and don't misdetect "CAD Design" as CAD currency!
    const mkCell = (colIndex: number, colHeader: string, rawText: string, rowIndex: number, rowLabel: string, appliedScale = 1n) => ({
      id: `c-${rowIndex}-${colIndex}`,
      page: 1,
      rowIndex,
      rowLabel,
      colIndex,
      colHeader,
      rawText,
      parsed: parseFinancialNumber(rawText)!,
      bbox: { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 },
      rowBbox: { page: 1, x: 0, y: 0, w: 100, h: 10, pageWidth: 612, pageHeight: 792 },
      appliedScale,
      scaleSource: appliedScale > 1n ? ("banner" as const) : ("none" as const),
      isBold: false,
      isUnderlined: false,
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      extractionConfidence: "EXACT" as const,
    });
    const mkRow = (rowIndex: number, label: string, cells: ReturnType<typeof mkCell>[]) => ({
      rowIndex,
      label,
      cells,
      isSubtotal: false,
      isTotal: /^total/i.test(label),
      underlineKind: "none" as const,
    });
    const pdf: PdfExtractionResult = {
      fileName: "tf_cad_design.pdf",
      sha256Hex: "0".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      tables: [
        {
          id: "t1",
          page: 1,
          title: "Trade Finance — CAD Design Buyer Summary ($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["Line Item", "FY2026"],
          rows: [
            mkRow(0, "Gross Factored Receivables", [mkCell(0, "FY2026", "100", 0, "Gross Factored Receivables", 1_000_000n)]),
            mkRow(1, "Historical Dilution Rate (%)", [mkCell(0, "FY2026", "$3", 1, "Historical Dilution Rate (%)")]),
            mkRow(2, "SCF Payables Tenor (Days)", [mkCell(0, "FY2026", "120%", 2, "SCF Payables Tenor (Days)")]),
            mkRow(3, "Forfaiting Tenor (Days)", [mkCell(0, "FY2026", "90M", 3, "Forfaiting Tenor (Days)")]),
          ],
        },
      ],
      narrativeClaims: [],
      allNumericCells: [],
      warnings: [],
    };
    const repPdf = runTradeFinanceAudit({ pdfModel: pdf });
    expect(repPdf.metrics.currency).toBe("USD");
    expect(repPdf.metrics.dilutionRatePct).toBeUndefined();
    expect(repPdf.metrics.scfTenorDays).toBeUndefined();
    expect(repPdf.metrics.forfaitingTenorDays).toBeUndefined();

    // RT148-22: escMdInline strips lone UTF-16 surrogates cleanly & exporter succeeds cleanly
    const md = renderTradeFinanceMarkdown(repTypes, { clientName: "Atlas\uD800Trade" });
    expect(md).not.toContain("\uD800");
    const xlsxBytes = exportTradeFinanceAuditXlsx(repTypes);
    expect(xlsxBytes.length).toBeGreaterThan(2000);
  });

  test("RT148-21: CLI rejects fractional --max-scf-tenor-days and emits ceiling warning when thresholds exceed non-overridable FAIL ceilings", async () => {
    const captureCli = async (argv: string[]) => {
      let stdout = "";
      let stderr = "";
      const origOut = process.stdout.write.bind(process.stdout);
      const origErr = process.stderr.write.bind(process.stderr);
      const origLog = console.log;
      const origCErr = console.error;
      process.stdout.write = ((chunk: string | Uint8Array) => {
        stdout += typeof chunk === "string" ? chunk : Buffer.from(chunk).toString("utf8");
        return true;
      }) as typeof process.stdout.write;
      process.stderr.write = ((chunk: string | Uint8Array) => {
        stderr += typeof chunk === "string" ? chunk : Buffer.from(chunk).toString("utf8");
        return true;
      }) as typeof process.stderr.write;
      console.log = (...args: unknown[]) => {
        stdout += `${args.map(String).join(" ")}\n`;
      };
      console.error = (...args: unknown[]) => {
        stderr += `${args.map(String).join(" ")}\n`;
      };
      try {
        const exitCode = await runCli(argv);
        return { exitCode, stdout, stderr };
      } finally {
        process.stdout.write = origOut;
        process.stderr.write = origErr;
        console.log = origLog;
        console.error = origCErr;
      }
    };

    const resFrac = await captureCli(["tradefin", "nonexistent.xlsx", "--max-scf-tenor-days", "90.5"]);
    expect(resFrac.exitCode).toBe(1);
    expect(resFrac.stderr).toContain("integer");

    // Ceiling note check on valid workbook
    const { mkdtempSync, writeFileSync, rmSync } = await import("node:fs");
    const { tmpdir } = await import("node:os");
    const { join } = await import("node:path");
    const dir = mkdtempSync(join(tmpdir(), "cf-rt148-cli-"));
    try {
      const p = join(dir, "tf.xlsx");
      writeFileSync(
        p,
        buildCleanXlsxBytes([
          {
            name: "Trade_Finance",
            rows: [
              ["Factoring Facility ($ in millions)", "FY2026"],
              ["Gross Factored Receivables", 100],
              ["Eligible Factored Receivables", 90],
              ["Base Advance Rate (%)", 80],
              ["Net Borrowing Base", 72],
            ],
          },
        ]),
      );
      const resCeil = await captureCli(["tradefin", p, "--max-dilution-pct", "15", "--json"]);
      expect(resCeil.exitCode).toBe(0);
      expect(resCeil.stderr).toContain("non-overridable 10.0% FAIL ceiling");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
