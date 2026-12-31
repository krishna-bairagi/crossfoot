import { describe, expect, test } from "bun:test";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  detectRowScaleOverride,
  parseFinancialNumber,
  renderQuantAttributionMarkdown,
  runQuantPortfolioAttributionAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  exportQuantAttributionAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Round 137 Permanent Red-Team Regression Suite (RT137-01 .. RT137-15) — Quant Portfolio Attribution, Brinson BHB & 1,600-Fn Calc Parity", () => {
  test("RT137-01 & RT137-15: CLI `muni` rejects leaked `attrib` flags & `attrib` accepts --max-drawdown-pct 0.5", async () => {
    const tmp = mkdtempSync(join(tmpdir(), "cf-rt137-cli-"));
    try {
      const p = join(tmp, "model.xlsx");
      writeFileSync(
        p,
        buildCleanXlsxBytes([
          {
            name: "Brinson_Attribution",
            rows: [
              ["Portfolio Total Return (%)", 6.0],
              ["Benchmark Total Return (%)", 5.0],
              ["Active Return (%)", 1.0],
              ["Max Drawdown (%)", -0.35],
            ],
          },
        ]),
      );
      // RT137-01: `crossfoot muni` MUST reject `--max-te-pct` with exit code 1
      const muniErrCode = await runCli(["muni", p, "--max-te-pct", "5"]);
      expect(muniErrCode).toBe(1);

      // RT137-15: `crossfoot attrib` MUST accept `--max-drawdown-pct 0.5` for money-market funds
      const attribOkCode = await runCli(["attrib", p, "--max-drawdown-pct", "0.5", "--fail-on-red"]);
      expect(attribOkCode).toBe(0);
    } finally {
      rmSync(tmp, { recursive: true, force: true });
    }
  });

  test("RT137-02 & RT137-03: Percent-formatted cell on (bps) row not 10,000x off, PDF cell-level '80 bps' scaled, dash '—' ignored (not 0), parenthesized '(0.45x)' parsed", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Quant_Attribution",
          rows: [
            ["Portfolio Total Return (%)", 12.0],
            ["Benchmark Total Return (%)", 10.0],
            ["Active Return (%)", 2.0],
            ["Allocation Effect (bps)", { value: 0.008, styleIdx: 4 }], // 0.80% formatted as %!
            ["Selection Effect (bps)", 120], // 120 bps = 1.20%
            ["Interaction Effect (bps)", "—"], // dash N/A -> NOT 0!
            ["Active Share (%)", "—"], // dash N/A -> NOT 0% closet indexer!
            ["Risk-Free Rate (%)", 4.0],
            ["Annualized Volatility (%)", 10.0],
            ["Sharpe Ratio", "(0.45x)"], // negative parenthesized multiple parses to -0.45
          ],
        },
      ]),
      "rt137_bps_dash.xlsx",
    );
    const rep = runQuantPortfolioAttributionAudit({ xlsxModel: wb });
    expect(rep.metrics.allocationEffectPct).toBeCloseTo(0.8, 3);
    expect(rep.metrics.selectionEffectPct).toBeCloseTo(1.2, 3);
    expect(rep.metrics.activeSharePct).toBeUndefined();
    expect(rep.metrics.sharpeRatio).toBeCloseTo(-0.45, 3);
    expect(rep.checks.some((c) => /Zero Plug/i.test(c.title) && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => /Closet-Indexing/i.test(c.title))).toBe(false);

    // PDF cell-level "80 bps" under non-bps header
    const bbox = { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 };
    let seq = 1;
    const mkC = (rawText: string, colIndex: number) => ({
      id: `c-${seq++}`,
      page: 1,
      rowIndex: 0,
      colIndex,
      rowLabel: "",
      colHeader: "",
      rawText,
      parsed: parseFinancialNumber(rawText) ?? parseFinancialNumber("0")!,
      appliedScale: 1n,
      scaleSource: "none" as const,
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      extractionConfidence: "EXACT" as const,
      bbox,
    });
    const pdf: PdfExtractionResult = {
      fileName: "bps_pdf.pdf",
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
          title: "Brinson Attribution",
          bannerScale: 1n,
          headers: ["Sector", "Port Wt", "Bmk Wt", "Port Ret", "Bmk Ret", "Allocation", "Selection"],
          rows: [
            { rowIndex: 0, label: "Tech", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkC("60%", 0), mkC("50%", 1), mkC("12%", 2), mkC("10%", 3), mkC("80 bps", 4), mkC("120 bps", 5)] },
            { rowIndex: 1, label: "Health", isSubtotal: false, isTotal: false, underlineKind: "none", cells: [mkC("40%", 0), mkC("50%", 1), mkC("4%", 2), mkC("2%", 3), mkC("0 bps", 4), mkC("80 bps", 5)] },
          ],
        },
      ],
    };
    const pdfRep = runQuantPortfolioAttributionAudit({ pdfModel: pdf });
    expect(pdfRep.sectorSchedule[0]?.allocationEffectPct).toBeCloseTo(0.8, 3);
    expect(pdfRep.sectorSchedule[0]?.selectionEffectPct).toBeCloseTo(1.2, 3);
  });

  test("RT137-04 & RT137-05: No opportunistic 100x mask on Active Return/Active Share (%), schedule-wide Selection convention catches mixed rows, 'Fund Total' excluded", async () => {
    // 1. Erroneous 0.02 under "Active Return (%)" when expected is 2.00% MUST FAIL (not silently 100x-scaled to PASS!)
    //    and erroneous 0.74 under "Active Share (%)" MUST FAIL closet indexing (not silently scaled to 74%!)
    const wbErr = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Brinson_Attribution",
          rows: [
            ["Portfolio Total Return (%)", 12.0],
            ["Benchmark Total Return (%)", 10.0],
            ["Active Return (%)", 0.02], // 100x error!
            ["Active Share (%)", 0.74], // explicit (%) label -> 0.74%, NOT 74%!
          ],
        },
      ]),
      "rt137_no_mask.xlsx",
    );
    const repErr = runQuantPortfolioAttributionAudit({ xlsxModel: wbErr });
    expect(repErr.checks.some((c) => /Active Return Identity/i.test(c.title) && c.status === "FAIL")).toBe(true);
    expect(repErr.checks.some((c) => /Closet-Indexing/i.test(c.title) && c.status === "FAIL")).toBe(true);

    // 2. Mixed 2-factor / 3-factor selection rows in a 2-factor schedule MUST FAIL, and "Fund Total" row MUST be excluded from sectors
    const wbMix = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Brinson_Attribution",
          rows: [
            ["Sector", "Port Wt (%)", "Bmk Wt (%)", "Port Ret (%)", "Bmk Ret (%)", "Allocation (%)", "Selection (%)", "Total Effect (%)"],
            ["Tech", 60, 40, 20, 10, 0.8, 6.0, 6.8], // 2-factor selection = 0.60 * 10 = 6.0
            ["Health", 25, 30, 14, 10, -0.1, 1.0, 0.9], // 2-factor selection = 0.25 * 4 = 1.0
            ["Energy", 15, 30, 12, 2, 0.6, 3.0, 3.6], // MIXED! Used 3-factor w_b=0.30*10=3.0 instead of 2-factor w_p=0.15*10=1.5!
            ["Fund Total", 100, 100, 17.3, 7.6, 1.3, 10.0, 11.3],
          ],
        },
      ]),
      "rt137_mixed_sel.xlsx",
    );
    const repMix = runQuantPortfolioAttributionAudit({ xlsxModel: wbMix });
    expect(repMix.metrics.sectorCount).toBe(3); // "Fund Total" excluded!
    expect(repMix.checks.some((c) => /Per-Sector Security Selection/i.test(c.title) && c.status === "FAIL")).toBe(true);
  });

  test("RT137-06 & RT137-07: formula.ts INDEX_ADD boolean/empty/3D guards in resolveAstToRefNode, OFFSET 3D rejection, and top-level #DIV/0! propagation in MATCH/VLOOKUP/HLOOKUP/LOOKUP_ADD", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        { name: "S1", rows: [["k", 10], ["m", 20]] },
        { name: "S2", rows: [["x", 99], ["y", 88]] },
        {
          name: "Check",
          rows: [
            ["IDX_BOOL_COL", { formula: "=ROW_ADD(INDEX_ADD(S1!A1:B2, 1, TRUE))" }],
            ["IDX_EMPTY_ROW", { formula: "=ROW_ADD(INDEX_ADD(S1!A1:B2, , 1))" }],
            ["OFFSET_3D_ROW", { formula: "=ROW_ADD(OFFSET(S1:S2!A1, 0, 0))" }],
            ["VLOOKUP_OFFSET_3D", { formula: '=VLOOKUP_ADD("k", OFFSET(S1:S2!A1:B2, 0, 0), 2, FALSE)' }],
            ["MATCH_DIV0", { formula: '=MATCH_ADD("k", 1/0, 0)' }],
            ["VLOOKUP_DIV0", { formula: '=VLOOKUP_ADD("k", 1/0, 1, FALSE)' }],
            ["HLOOKUP_DIV0", { formula: '=HLOOKUP_ADD("k", 1/0, 1, FALSE)' }],
            ["LOOKUP_DIV0", { formula: "=LOOKUP_ADD(1, 1/0, S1!B1:B2)" }],
          ],
        },
      ]),
      "rt137_formula.xlsx",
    );
    const s = wb.sheets.find((x) => x.name === "Check")!;
    const getErr = (addr: string) => {
      const c = s.cells.get(addr);
      expect(c?.staleCheckStatus).toBe("EVAL_ERROR");
      const sf = wb.structuralFindings.find((f) => f.kind === "FORMULA_ERROR" && f.sheet === "Check" && f.address === addr);
      return sf?.detail?.match(/#[A-Z0-9/!?]+/)?.[0];
    };
    expect(getErr("B1")).toBe("#VALUE!");
    expect(getErr("B2")).toBe("#VALUE!");
    expect(getErr("B3")).toBe("#VALUE!");
    expect(getErr("B4")).toBe("#VALUE!");
    expect(getErr("B5")).toBe("#DIV/0!");
    expect(getErr("B6")).toBe("#DIV/0!");
    expect(getErr("B7")).toBe("#DIV/0!");
    expect(getErr("B8")).toBe("#DIV/0!");
  });

  test("RT137-08, RT137-09, RT137-10, RT137-11, RT137-12, RT137-13: Fee rebate sign, Barra active factor bridge, L/S relaxed bounds, decimal.ts guards, corporate rejection, bidi Markdown & USD exporter styleIdx", async () => {
    // RT137-10: decimal.ts monetary exclusions vs Value Factor Allocation Effect exemption
    expect(detectRowScaleOverride("Maximum Drawdown - Revolver Facility")).toBeUndefined();
    expect(detectRowScaleOverride("Tracking Error Cost")).toBeUndefined();
    expect(detectRowScaleOverride("Value Factor Allocation Effect")).toBe(1n);

    // RT137-08 + RT137-09: Fee rebate (+0.80% mgmt - 0.30% perf waiver = 0.50% net drag), Barra active Market factor (ties to Active Return), L/S 130/30 weights, enhanced-index --min-active-share-pct 10
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Quant_Attribution",
          rows: [
            ["Portfolio AUM (USD in millions)", 500],
            ["Gross Portfolio Return (%)", 14.0],
            ["Management Fee (%)", 0.8],
            ["Performance Fee (%)", -0.3],
            ["Total Fee Drag (%)", 0.5],
            ["Net Portfolio Return (%)", 13.5],
            ["Portfolio Total Return (%)", 14.0],
            ["Benchmark Total Return (%)", 10.0],
            ["Active Return (%)", 4.0],
            ["Market Factor (%)", 1.0], // Active beta-timing factor
            ["Size Factor (SMB) (%)", 1.0],
            ["Factor Alpha (%)", 2.0], // Sum = 4.0% = Active Return (Barra active model!)
            ["Active Share (%)", 15.0], // Enhanced-index mandate (>= 10% -> PASS, not hardcoded 20% FAIL!)
            [],
            ["Sector", "Port Wt (%)", "Bmk Wt (%)", "Port Ret (%)", "Bmk Ret (%)"],
            ["Long Tech", 130, 50, 12, 10],
            ["Short Utilities", -30, 50, 5.3333, 10],
          ],
        },
      ]),
      "rt137_ls_barra.xlsx",
    );
    const rep = runQuantPortfolioAttributionAudit({ xlsxModel: wb }, { minActiveSharePct: 10 });
    expect(rep.metrics.portfolioAum).toBeCloseTo(500_000_000, 0);
    expect(rep.checks.some((c) => /GIPS Gross-to-Net Fee Bridge/i.test(c.title) && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => /Fee Component Footing/i.test(c.title) && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => /Multi-Factor Return Bridge Ties to Active Return/i.test(c.title) && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => /Long\/Short Portfolio Net Exposure/i.test(c.title) && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => /Closet-Indexing/i.test(c.title) && c.status === "PASS")).toBe(true);

    // RT137-11: Corporate workbook with Revolver Maximum Drawdown & Employee Turnover MUST return INCOMPLETE (0 checks)
    const corpWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Performance_Summary",
          rows: [
            ["Revolver Maximum Drawdown", 250],
            ["Employee Turnover Rate", 12],
            ["Operating Expense Ratio", 35],
            ["Broken Cell", { formula: "=1/0" }],
          ],
        },
      ]),
      "corp_noise.xlsx",
    );
    const corpRep = runQuantPortfolioAttributionAudit({ xlsxModel: corpWb });
    expect(corpRep.overallStatus).toBe("INCOMPLETE");
    expect(corpRep.checks.length).toBe(0);

    // RT137-12: Unicode bidi/zero-width stripped directly inside renderQuantAttributionMarkdown
    const md = renderQuantAttributionMarkdown(rep, { clientName: "Fund\u202E\u200BAlpha" });
    expect(md).not.toMatch(/[\u202E\u200B]/);

    // RT137-13: Exporter does NOT fabricate 100/100/0 when sectorSchedule is empty
    const noSchedWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Quant_Attribution",
          rows: [
            ["Portfolio Total Return (%)", 14.0],
            ["Benchmark Total Return (%)", 10.0],
            ["Active Return (%)", 4.0],
            ["Allocation Effect (%)", 1.5],
            ["Selection Effect (%)", 2.5],
          ],
        },
      ]),
      "no_sched.xlsx",
    );
    const noSchedRep = runQuantPortfolioAttributionAudit({ xlsxModel: noSchedWb });
    const expBytes = exportQuantAttributionAuditXlsx(noSchedRep);
    const expWb = await parseXlsxBytes(expBytes, "out.xlsx");
    const brinsonTab = expWb.sheets[1]!;
    expect(brinsonTab.cells.get("B2")?.cachedValue).toBe("—");
    expect(brinsonTab.cells.get("C2")?.cachedValue).toBe("—");
    expect(brinsonTab.cells.get("D2")?.cachedValue).toBe("—");
  });
});
