import { describe, expect, test } from "bun:test";
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { unzipSync, zipSync } from "fflate";
import {
  buildValuationMemoMarkdown,
  runValuationAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  parseXlsxBytes,
  prefixOoxmlFutureFunctions,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot Round 18 Red-Team Regression Suite (RT18-01 .. RT18-17)", () => {
  test("RT18-01: dcfImpliedEquity subtracts Preferred Stock & Minority Interest (exact share price)", async () => {
    const xlsx = buildCleanXlsxBytes([
      {
        name: "Valuation",
        rows: [
          ["Item", "Value"],
          ["Market Cap", 1000],
          ["Total Debt", 400],
          ["Preferred Stock", 200],
          ["Minority Interest", 150],
          ["Cash and Cash Equivalents", 100],
          ["Enterprise Value", 1650],
          ["Implied Enterprise Value", 1650],
          ["Diluted Shares", 100],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(xlsx, "rt18_01.xlsx");
    const rep = runValuationAudit({ xlsxModel: wb });
    expect(rep.computedEv).toBe(1650);
    // 1650 - (400 - 100) - 200 - 150 = 1000 => $10.00/sh!
    expect(rep.dcfSummary?.impliedEquityValue).toBeCloseTo(1000, 6);
    expect(rep.dcfSummary?.impliedSharePrice).toBeCloseTo(10.0, 6);
  });

  test("RT18-02 & RT18-15: Sheet unit scales ($M/$000s), Share Price * Diluted Shares, single-sheet $M formatting & unbannered Valuation inheritance", async () => {
    // PoC A: BS ($000s) + Valuation ($M)
    const wbA = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "BS ($ in thousands)",
          rows: [
            ["Account", "FY 2025"],
            ["Total Debt", 200_000],
            ["Cash and Cash Equivalents", 50_000],
          ],
        },
        {
          name: "Valuation ($ in millions)",
          rows: [
            ["Item", "Value"],
            ["Market Cap", 1000],
            ["Diluted Shares", 40],
            ["Share Price", 25],
            ["Implied Enterprise Value", 1150],
          ],
        },
      ]),
      "rt18_02a.xlsx",
    );
    const repA = runValuationAudit({ xlsxModel: wbA });
    expect(repA.computedEv).toBeCloseTo(1_150_000_000, 2);
    expect(repA.dcfSummary?.impliedSharePrice).toBeCloseTo(25.0, 4);
    expect(repA.dcfSummary?.upsidePct).toBeCloseTo(0.0, 4);

    // PoC B: Same omitting Market Cap -> derived Share Price * Diluted Shares = $1.00B
    const wbB = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "BS ($ in thousands)",
          rows: [
            ["Account", "FY 2025"],
            ["Total Debt", 200_000],
            ["Cash and Cash Equivalents", 50_000],
          ],
        },
        {
          name: "Valuation ($ in millions)",
          rows: [
            ["Item", "Value"],
            ["Diluted Shares", 40],
            ["Share Price", 25],
            ["Enterprise Value", 1150],
          ],
        },
      ]),
      "rt18_02b.xlsx",
    );
    const repB = runValuationAudit({ xlsxModel: wbB });
    expect(repB.computedEv).toBeCloseTo(1_150_000_000, 2);
    expect(repB.failCount).toBe(0);

    // PoC C: IS ($ in millions) + unbannered Valuation tab -> inherits $M scale with explicit warning!
    const wbC = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "IS ($ in millions)",
          rows: [
            ["Item", "FY 2025"],
            ["Total Revenue", 500],
            ["EBITDA", 100],
          ],
        },
        {
          name: "Valuation",
          rows: [
            ["Item", "Value"],
            ["Share Price", 25],
            ["Diluted Shares", 40],
            ["Total Debt", 200],
            ["Cash and Cash Equivalents", 50],
            ["Enterprise Value", 1150],
          ],
        },
      ]),
      "rt18_02c.xlsx",
    );
    const repC = runValuationAudit({ xlsxModel: wbC });
    expect(repC.warnings.some((w) => /inherited \$M scale/i.test(w))).toBe(true);
    expect(repC.multiples.find((m) => m.name === "EV / Revenue")?.computed).toBeCloseTo(2.3, 4);
    expect(repC.multiples.find((m) => m.name === "EV / EBITDA")?.computed).toBeCloseTo(11.5, 4);
    expect(repC.multiples.find((m) => m.name === "Net Debt / EBITDA")?.computed).toBeCloseTo(1.5, 4);

    // RT18-15: Single-sheet DCF ($ in millions) formats $1,000M as $1.00B (not $1.0K!)
    const wbSingle = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "DCF ($ in millions)",
          rows: [
            ["Item", "Value"],
            ["Market Cap", 1000],
            ["Total Debt", 200],
            ["Cash and Cash Equivalents", 50],
            ["Enterprise Value", 1150],
          ],
        },
      ]),
      "rt18_15.xlsx",
    );
    const repSingle = runValuationAudit({ xlsxModel: wbSingle });
    expect(repSingle.evBridge[0]?.formattedValue).toBe("$1.00B");
    expect(repSingle.evBridge.find((b) => b.label === "Total Debt")?.formattedValue).toBe("$200.00M");
  });

  test("RT18-03, RT18-04, RT18-05, RT18-10, RT18-11, RT18-12: Rate >100%, --materiality 0, EVAL_ERROR fail-closed, static --period, Markdown escape & currency guards", async () => {
    // RT18-03: Percent-formatted 125% tax rate & 150% terminal growth are NEVER silently divided by 100!
    const wbRates = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "DCF",
          rows: [
            ["Item", "Value"],
            ["Market Cap", 1000],
            ["Total Debt", 500],
            ["Cost of Equity", { value: 0.12, styleIdx: 2 }],
            ["Cost of Debt", { value: 0.06, styleIdx: 2 }],
            ["Tax Rate", { value: 1.25, styleIdx: 2 }], // 125%!
            ["WACC", { value: 0.10, styleIdx: 2 }],
            ["Terminal Growth Rate", { value: 1.50, styleIdx: 2 }], // 150%!
          ],
        },
      ]),
      "rt18_03.xlsx",
    );
    const repRates = runValuationAudit({ xlsxModel: wbRates });
    expect(repRates.dcfSummary?.terminalGrowth).toBeCloseTo(1.5, 6);
    expect(repRates.checks.some((c) => c.kind === "GORDON_GROWTH" && c.status === "FAIL")).toBe(true);
    expect(repRates.warnings.some((w) => /Tax Rate.*outside normal/i.test(w))).toBe(true);

    // RT18-04: Explicit materiality=0 catches $2 drift on $1000 EV (never masked by 25 bps floor!)
    const wbMat = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Valuation",
          rows: [
            ["Item", "Value"],
            ["Market Cap", 1000],
            ["Total Debt", 0],
            ["Cash and Cash Equivalents", 0],
            ["Enterprise Value", 1002],
          ],
        },
      ]),
      "rt18_04.xlsx",
    );
    const repMat0 = runValuationAudit({ xlsxModel: wbMat }, { materiality: 0 });
    expect(repMat0.checks.some((c) => c.kind === "EV_BRIDGE" && c.status === "FAIL")).toBe(true);

    // RT18-10: Missing --period on static-only workbook emits explicit Requested period warning!
    const repStaticPeriod = runValuationAudit({ xlsxModel: wbMat }, { period: "FY2025" });
    expect(repStaticPeriod.warnings.some((w) => w.startsWith('Requested period "FY2025" not found'))).toBe(true);

    // RT18-05: Primary WACC EVAL_ERROR NEVER falls back to Budget tab WACC!
    const wbErrFallback = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Valuation",
          rows: [
            ["Item", "Value"],
            ["WACC", { formula: "=1/0" }],
          ],
        },
        {
          name: "Budget",
          rows: [
            ["Item", "Value"],
            ["WACC", { value: 0.09, styleIdx: 2 }],
          ],
        },
      ]),
      "rt18_05.xlsx",
    );
    const repErr = runValuationAudit({ xlsxModel: wbErrFallback });
    expect(repErr.dcfSummary?.waccReported).toBeUndefined();
    expect(repErr.warnings.some((w) => /Blocked WACC/i.test(w))).toBe(true);

    // RT18-11: Markdown table pipe & newline injection escaped cleanly!
    const md = buildValuationMemoMarkdown(
      { ...repMat0, sourceName: "evil|name.xlsx" },
      { clientName: "Acme\n| Fake | Row |" },
    );
    expect(md).toContain("evil\\|name.xlsx");
    expect(md).toContain("Acme \\| Fake \\| Row \\|");
    expect(md).not.toContain("\n| Fake | Row |");

    // RT18-12: Mixed currency blocks FCF Yield, Unlevered FCF Yield & Net Debt / EBITDA!
    const wbCur = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Mixed",
          rows: [
            ["Item", "FY 2025"],
            ["Market Cap", { value: 1000, styleIdx: 1 }],
            ["Total Debt", { value: 500, styleIdx: 1 }],
            ["Cash and Cash Equivalents", { value: 100, styleIdx: 1 }],
            ["EBITDA", { value: 100, styleIdx: 1 }],
            ["Free Cash Flow", { value: 50, styleIdx: 1 }],
          ],
        },
      ]),
      "rt18_12.xlsx",
    );
    // Tag EBITDA & Free Cash Flow as EUR to prove currency guards across ALL multiples!
    const shMix = wbCur.sheets[0]!;
    shMix.cells.get("B5")!.numFmt = "€#,##0";
    shMix.cells.get("B6")!.numFmt = "€#,##0";
    shMix.cells.get("B2")!.numFmt = "$#,##0";
    shMix.cells.get("B3")!.numFmt = "$#,##0";
    shMix.cells.get("B4")!.numFmt = "$#,##0";
    const repCur = runValuationAudit({ xlsxModel: wbCur });
    expect(repCur.multiples.length).toBe(0);
    expect(repCur.warnings.some((w) => /FCF Yield.*mixed currencies/i.test(w))).toBe(true);
    expect(repCur.warnings.some((w) => /Net Debt \/ EBITDA.*mixed currencies/i.test(w))).toBe(true);
  });

  test("RT18-06, RT18-07, RT18-08, RT18-09, RT18-13, RT18-14, RT18-17: Excel engine parity hardening", async () => {
    // RT18-06 verified against LIVE Ubuntu LibreOffice Calc CI #52500960122: CEILING.PRECISE/FLOOR.PRECISE take _xlfn., ISO.CEILING MUST stay unprefixed!
    expect(prefixOoxmlFutureFunctions("CEILING.PRECISE(-4.3,2)")).toBe("_xlfn.CEILING.PRECISE(-4.3,2)");
    expect(prefixOoxmlFutureFunctions("ISO.CEILING(4.3,2)")).toBe("ISO.CEILING(4.3,2)");

    // Build workbook with real <definedNames> (global + sheet-local localSheetId!)
    const baseBytes = buildCleanXlsxBytes([
      {
        name: "Data",
        rows: [
          ["K", "V"],
          ["A", 10],
          ["B", { formula: "=B2*2" }],
          ["Local", { formula: "=LocalVal" }],
        ],
      },
      {
        name: "Check",
        rows: [
          ["Test", "Val"],
          ["ISFORMULA_LOWER_SHEET", { formula: "=ISFORMULA(data!B3)" }],
          ["ISFORMULA_DEFNAME", { formula: "=ISFORMULA(MyCell)" }],
          ["ISREF_DEFNAME_LOWER", { formula: "=ISREF(mycell)" }],
          ["SHEET_DEFNAME", { formula: "=SHEET(MyCell)" }],
          ["SHEET_DEFRANGE", { formula: "=SHEET(MyRange)" }],
          ["SHEETS_DEFNAME", { formula: "=SHEETS(MyCell)" }],
          ["ISREF_INDEX", { formula: "=ISREF(INDEX(Data!A2:B3,2,2))" }],
          ["ISREF_IF", { formula: "=ISREF(IF(TRUE,Data!B2,123))" }],
          ["LOCAL_SHADOW", { formula: "=LocalVal" }],
          // RT18-08: FIXED / DOLLAR large numbers & negative decimals & precision
          ["FIXED_1E22", { formula: "=FIXED(1E22,2)" }],
          ["DOLLAR_1E22", { formula: "=DOLLAR(1E22,2)" }],
          ["FIXED_NEG20", { formula: "=FIXED(1E18,-20)" }],
          ["FIXED_PREC", { formula: "=FIXED(1.4999999999999,0)" }],
          // RT18-09: Blank cell ref in base converters
          ["OCT2DEC_BLANK", { formula: "=OCT2DEC(Z99)" }],
          ["HEX2BIN_BLANK", { formula: "=HEX2BIN(Z99)" }],
          ["BIN2DEC_BLANK", { formula: "=BIN2DEC(Z99)" }],
          // RT18-13: Tight 1e-14 snap & explicit empty 2nd arg
          ["CEIL_TIGHT", { formula: "=CEILING.PRECISE(1.0000000000005,1)" }],
          ["FLOOR_TIGHT", { formula: "=FLOOR.PRECISE(1.9999999999995,1)" }],
          ["CEIL_EMPTY_SIG", { formula: "=CEILING.PRECISE(4.3,)" }],
          // RT18-14: NUMBERVALUE omitted group_sep with comma decSep & space decSep
          ["NUMVAL_2ARG_COMMA", { formula: '=NUMBERVALUE("12,34",",")' }],
          ["NUMVAL_SPACE_DEC", { formula: '=NUMBERVALUE("1 2"," ",",")' }],
          // RT18-17: TYPE on range returns 64
          ["TYPE_RANGE", { formula: "=TYPE(Data!A2:B3)" }],
        ],
      },
    ]);

    // Inject <definedNames> cleanly into xl/workbook.xml
    const entries = unzipSync(baseBytes);
    const wbXml = new TextDecoder().decode(entries["xl/workbook.xml"]!);
    const dnXml = `<definedNames><definedName name="MyCell">Data!$B$3</definedName><definedName name="MyRange">Data!$A$2:$B$3</definedName><definedName name="LocalVal">999</definedName><definedName name="LocalVal" localSheetId="0">111</definedName></definedNames>`;
    const patchedWbXml = wbXml.replace("</workbook>", `${dnXml}</workbook>`);
    entries["xl/workbook.xml"] = new TextEncoder().encode(patchedWbXml);
    const patchedBytes = zipSync(entries);

    const wb = await parseXlsxBytes(patchedBytes, "rt18_fns.xlsx");
    const dataSh = wb.sheets.find((s) => s.name === "Data")!;
    const chk = wb.sheets.find((s) => s.name === "Check")!;
    const v = (r: number) => chk.cells.get(`B${r}`)!.evaluatedValue;

    expect(dataSh.cells.get("B4")!.evaluatedValue).toBe(111); // sheet-local definedName wins on sheet 0!
    expect(v(2)).toBe(true); // ISFORMULA(data!B3)
    expect(v(3)).toBe(true); // ISFORMULA(MyCell)
    expect(v(4)).toBe(true); // ISREF(mycell)
    expect(v(5)).toBe(1); // SHEET(MyCell)
    expect(v(6)).toBe(1); // SHEET(MyRange)
    expect(v(7)).toBe(1); // SHEETS(MyCell)
    expect(v(8)).toBe(true); // ISREF(INDEX(...))
    expect(v(9)).toBe(true); // ISREF(IF(TRUE, Data!B2, 123))
    expect(v(10)).toBe(999); // global LocalVal on sheet 1!
    expect(String(v(11))).not.toContain("e+");
    expect(String(v(11))).toStartWith("10,000,000,000,000,000,000,000.00");
    expect(String(v(12))).toStartWith("$10,000,000,000,000,000,000,000.00");
    expect(v(13)).toBe("0"); // FIXED(1E18, -20)
    expect(v(14)).toBe("1"); // FIXED(1.4999999999999, 0)
    expect(v(15)).toBe(0); // OCT2DEC(blank)
    expect(v(16)).toBe("0"); // HEX2BIN(blank)
    expect(v(17)).toBe(0); // BIN2DEC(blank)
    expect(v(18)).toBe(2); // CEILING.PRECISE(1.0000000000005, 1)
    expect(v(19)).toBe(1); // FLOOR.PRECISE(1.9999999999995, 1)
    expect(v(20)).toBe(0); // CEILING.PRECISE(4.3, )
    expect(v(21)).toBeCloseTo(12.34, 9); // NUMBERVALUE("12,34", ",")
    expect(v(22)).toBeCloseTo(1.2, 9); // NUMBERVALUE("1 2", " ", ",")
    expect(v(23)).toBe(64); // TYPE(Data!A2:B3) = 64!

    // RT18-16 + RT20-05: Web UI EV Bridge status reflects FAIL/WARN & cell jump uses canonical jumpToWorkbookCell
    const mainTs = readFileSync(join(import.meta.dir, "../../apps/web/src/main.ts"), "utf-8");
    expect(mainTs).toContain("evBridgeFail");
    expect(mainTs).toContain("jumpToWorkbookCell(r.sheet, r.address)");
  });
});
