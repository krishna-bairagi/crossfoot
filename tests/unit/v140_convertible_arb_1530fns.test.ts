import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  parseFinancialNumber,
  renderConvertibleArbMarkdown,
  runConvertibleArbAudit,
  type PdfExtractionResult,
  type PdfNumericCell,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportConvertibleArbAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

function buildCleanConvArbXlsx(): Uint8Array {
  // Semi-annual 5-year straight bond floor: par=1000, coupon=2.50% ($12.50/period), y=6.50% (3.25%/period), n=10
  const yHalf = 0.0325;
  const bondFloor = 12.5 * ((1 - Math.pow(1 + yHalf, -10)) / yHalf) + 1000 * Math.pow(1 + yHalf, -10);
  // Stock=$45, ConvPrice=$50 => Ratio=20.0, Parity=$900, BondPrice=$1,080 => Prem=$180 (20.0%), InvPrem=(1080-floor)/floor
  // Coupon=$25/bond, CurrYield=25/1080=2.3148%, Div=$0.50/sh (1.1111%), YieldAdv=1.2037%, Breakeven=180/(25-10)=12.0y
  // Soft-Call 130% => $65.00; Make-Whole +3.50 sh => Ratchet Ratio=23.50, EffCP=1000/23.50=42.5532, RatchetVal=45*23.50=1057.50
  // Capped Call Cap=$81.00 => EffCapPrem=(81-45)/45=80.0%; Gross=$500M, UW Fees=$10M, CappedCallCost=$40M => Net=$450M
  // Delta=0.65, Gamma=0.025, Vega=2.8, IV=38.0%, TheoVal=$1,105 => Edge=+$25.00
  // Short/bond=13.0 sh, Bonds=500,000 => TotalShort=6,500,000 sh, ShortProceeds=$292.50M
  // CouponInc=$12.50M, ShortRebate(4.0%)=$11.70M, ShortDivOutflow=$3.25M, FinancingCost=$5.95M => NetCarry=$15.00M (3.00%)
  return buildCleanXlsxBytes([
    {
      name: "ConvArb_Pricing",
      rows: [
        ["Vanguard Convertibles — 2.50% Senior Convertible Notes Arb & Greeks Model ($ in millions)"],
        ["Line Item", "Value", "Notes"],
        ["Par Face Value", 1000, "$1,000 par per bond"],
        ["Total Convertible Issue Size", 500, "$500M gross offering"],
        ["Underlying Stock Price", 45.0, "$45.00 reference stock"],
        ["Conversion Price", 50.0, "$50.00 initial conversion strike"],
        ["Conversion Ratio", { formula: "B3/B6", value: 20.0 }, "20.0000 sh/bond"],
        ["Parity Value", { formula: "B5*B7", value: 900.0 }, "$900.00 parity"],
        ["Parity % of Par", { formula: "B8/B3", value: 0.9, styleIdx: 4 }, "90.0%"],
        ["Convertible Bond Price", 1080.0, "108.00% of par"],
        ["Conversion Premium ($)", { formula: "B10-B8", value: 180.0 }, "$180.00 premium"],
        ["Conversion Premium (%)", { formula: "(B10-B8)/B8", value: 0.2, styleIdx: 4 }, "20.00%"],
        ["Convertible Coupon Rate", { value: 0.025, styleIdx: 4 }, "2.50% semi-annual"],
        ["Annual Coupon per Bond", { formula: "B3*B13", value: 25.0 }, "$25.00/yr"],
        ["Maturity (Years)", 5, "5-year tenor"],
        ["Risk-Free Rate", { value: 0.04, styleIdx: 4 }, "4.00% 5Y UST"],
        ["Credit Spread", { value: 0.025, styleIdx: 4 }, "+250 bps OAS"],
        ["Straight Credit Yield", { formula: "B16+B17", value: 0.065, styleIdx: 4 }, "6.50% straight yield"],
        ["Bond Floor", Number(bondFloor.toFixed(4)), "Semi-annual straight PV"],
        ["Investment Value Premium", { formula: "(B10-B19)/B19", value: (1080 - bondFloor) / bondFloor, styleIdx: 4 }, "Downside premium"],
        ["Current Yield", { formula: "B14/B10", value: 25 / 1080, styleIdx: 4 }, "2.31%"],
        ["Annual Stock Dividend per Share", 0.5, "$0.50/sh"],
        ["Stock Dividend Yield", { formula: "B22/B5", value: 0.5 / 45, styleIdx: 4 }, "1.11%"],
        ["Yield Advantage", { formula: "B21-B23", value: 25 / 1080 - 0.5 / 45, styleIdx: 4 }, "+1.20%"],
        ["Breakeven Time (Years)", { formula: "(B10-B8)/(B14-B22*B7)", value: 12.0 }, "12.00y payback"],
        ["Soft-Call Trigger (%)", { value: 1.3, styleIdx: 4 }, "130% provisional call"],
        ["Soft-Call Trigger Price", { formula: "B6*B26", value: 65.0 }, "$65.00 trigger"],
        ["Make-Whole Additional Shares", 3.5, "Fundamental change add-on"],
        ["Total Ratchet Conversion Ratio", { formula: "B7+B28", value: 23.5 }, "23.5000 sh/bond"],
        ["Effective Ratchet Conversion Price", { formula: "B3/B29", value: 1000 / 23.5 }, "$42.55"],
        ["Make-Whole Ratchet Value", { formula: "B5*B29", value: 1057.5 }, "$1,057.50"],
        ["Capped Call Cap Price", 81.0, "$81.00 upper cap (+80%)"],
        ["Capped Call Effective Conversion Premium", { formula: "(B32-B5)/B5", value: 0.8, styleIdx: 4 }, "80.0% effective prem"],
        ["Underwriting Fees", 10.0, "$10M fees"],
        ["Capped Call Cost", 40.0, "$40M call spread cost"],
        ["Net Convertible Proceeds", { formula: "B4-B34-B35", value: 450.0 }, "$450M net to issuer"],
        ["Convertible Delta", 0.65, "65% equity sensitivity"],
        ["Convertible Gamma", 0.025, "Positive convexity"],
        ["Convertible Vega", 2.8, "Long volatility"],
        ["Implied Volatility", { value: 0.38, styleIdx: 4 }, "38.0% IV"],
        ["Theoretical Bond Value", 1105.0, "$1,105.00 fair value"],
        ["Theoretical Cheapness", { formula: "B41-B10", value: 25.0 }, "+$25.00 cheap"],
        ["Short Shares per Bond", { formula: "B7*B37", value: 13.0 }, "13.00 sh/bond"],
        ["Total Short Hedge Shares (in millions)", 6.5, "6.50M short shares"],
        ["Short Sale Proceeds", 292.5, "$292.50M short proceeds"],
        ["Short Rebate Rate", { value: 0.04, styleIdx: 4 }, "4.00% rebate"],
        ["Annual Coupon Income", { formula: "B4*B13", value: 12.5 }, "$12.50M coupon"],
        ["Annual Short Rebate Income", { formula: "B45*B46", value: 11.7 }, "$11.70M rebate"],
        ["Annual Short Dividend Outflow", 3.25, "$3.25M short div"],
        ["Annual Repo Financing Cost", 5.95, "$5.95M financing"],
        ["Net Annual Arbitrage Carry", { formula: "B47+B48-B49-B50", value: 15.0 }, "$15.00M net carry"],
        ["Net Arbitrage Carry (%)", { formula: "B51/B4", value: 0.03, styleIdx: 4 }, "+3.00% carry"],
      ],
    },
    {
      name: "MakeWhole_Ratchet_Table",
      rows: [
        ["Fundamental Change Make-Whole Ratchet Schedule"],
        ["Line Item", "Tier 1", "Tier 2", "Tier 3"],
        ["Takeout Stock Price", 40.0, 50.0, 65.0],
        ["Make-Whole Additional Shares", 5.0, 3.2, 1.5],
        ["Total Ratchet Conversion Ratio", 25.0, 23.2, 21.5],
        ["Make-Whole Ratchet Value", { formula: "B3*B5", value: 1000.0 }, { formula: "C3*C5", value: 1160.0 }, { formula: "D3*D5", value: 1397.5 }],
      ],
    },
  ]);
}

function buildBrokenConvArbXlsx(): Uint8Array {
  return buildCleanXlsxBytes([
    {
      name: "Broken_ConvArb",
      rows: [
        ["Broken Convertible Arbitrage Model ($ in millions)"],
        ["Line Item", "Value"],
        ["Par Face Value", 1000],
        ["Total Convertible Issue Size", 500],
        ["Underlying Stock Price", 60.0],
        ["Conversion Price", 50.0],
        ["Conversion Ratio", 20.0],
        ["Parity Value", 1200.0],
        ["Convertible Bond Price", 1100.0], // Below $1,200 parity -> No-Arbitrage FAIL!
        ["Conversion Premium (%)", { value: 0.6, styleIdx: 4 }], // Break vs -8.33% -> FAIL + WATCH!
        ["Soft-Call Trigger (%)", { value: 1.3, styleIdx: 4 }],
        ["Soft-Call Trigger Price", 75.0], // Break: 50*1.3=65 != 75 -> FAIL!
        ["Convertible Delta", 1.25], // > 1.0 -> FAIL!
        ["Convertible Gamma", -0.05], // < 0 -> FAIL!
        ["Convertible Vega", -1.2], // < 0 -> FAIL!
        ["Implied Volatility", { value: 0.95, styleIdx: 4 }], // > 80% -> WATCH!
        ["Broken Cell", { formula: "1/0", value: "#DIV/0!" }],
      ],
    },
  ]);
}

describe("Crossfoot v14.0.0 — LANDMARK 1,530 CANONICAL FUNCTIONS & Institutional Convertible Bond Arbitrage, Parity, Ratchet & Greeks Engine", () => {
  test("clean Convertible Arb & Ratchet model achieves PASS (100/100 A+), proves Parity/Floor/Soft-Call/Ratchet/Greeks/Carry & exports 2-tab live .xlsx", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^(?:1[4-9]|[2-9]\d)\./);
    const wb = await parseXlsxBytes(buildCleanConvArbXlsx(), "vanguard_convarb.xlsx");
    const rep = runConvertibleArbAudit({ xlsxModel: wb });

    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.convArbScore).toBe(100);
    expect(rep.metrics.convArbGrade).toBe("A+");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBeGreaterThanOrEqual(30);
    expect(rep.metrics.parityValue).toBeCloseTo(900, 4);
    expect(rep.metrics.conversionPremiumPct).toBeCloseTo(20.0, 4);
    expect(rep.metrics.softCallTriggerPrice).toBeCloseTo(65.0, 4);
    expect(rep.metrics.ratchetTotalRatio).toBeCloseTo(23.5, 4);
    expect(rep.metrics.delta).toBeCloseTo(0.65, 4);
    expect(rep.metrics.netAnnualCarry).toBeCloseTo(15_000_000, 0);
    expect(rep.ratchetSchedule.length).toBe(3);

    const md = renderConvertibleArbMarkdown(rep, { clientName: "Vanguard Arb Desk", preparedBy: "KB" });
    expect(md).toContain("Convertible Bond Arbitrage, Parity, Ratchet & Greeks Audit Memo");
    expect(md).toContain("Vanguard Arb Desk");
    expect(md).toContain("20.00%");

    const expBytes = exportConvertibleArbAuditXlsx(rep, { clientName: "Vanguard Arb Desk", engagementPeriod: "Q4 2026" });
    const parsedExp = await parseXlsxBytes(expBytes, "convarb_out.xlsx");
    const auditSh = parsedExp.sheets.find((s) => s.name === "_Crossfoot_ConvArb_Audit");
    const ratchSh = parsedExp.sheets.find((s) => s.name === "_Crossfoot_Ratchet_Schedule");
    expect(auditSh).toBeDefined();
    expect(ratchSh).toBeDefined();
    expect(auditSh!.cells.get("B8")?.formula).toMatch(/^=COUNTA\(/);
    expect(auditSh!.cells.get("B8")?.evaluatedValue).toBe(rep.checks.length);
    expect(auditSh!.cells.get("B9")?.evaluatedValue).toBe(rep.passCount);
    expect(ratchSh!.cells.get("E5")?.formula).toBe("=MAX(E2:E4)");
    expect(ratchSh!.cells.get("E5")?.evaluatedValue).toBe(1397.5);
  });

  test("broken Convertible Arb model triggers FAIL on Parity floor breach, Soft-Call mismatch, invalid Greeks (Delta>1/Gamma<0/Vega<0) & formula error", async () => {
    const wb = await parseXlsxBytes(buildBrokenConvArbXlsx(), "broken_convarb.xlsx");
    const rep = runConvertibleArbAudit({ xlsxModel: wb });

    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.failCount).toBeGreaterThanOrEqual(6);
    expect(rep.metrics.convArbScore).toBeLessThanOrEqual(69);
    expect(rep.checks.some((c) => c.kind === "CB_EVAL_ERROR" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "CB_PARITY_PREMIUM" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "CB_CALL_RATCHET" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "CB_GREEKS_HEDGE" && c.status === "FAIL")).toBe(true);
  });

  test("PDF Convertible Arbitrage parity extracts Parity, Conversion Premium, Soft-Call & Delta cleanly", () => {
    const rows: Array<[string, string]> = [
      ["Par Face Value", "1000"],
      ["Underlying Stock Price", "45.00"],
      ["Conversion Price", "50.00"],
      ["Conversion Ratio", "20.00"],
      ["Parity Value", "900.00"],
      ["Convertible Bond Price", "1080.00"],
      ["Conversion Premium (%)", "20.00%"],
      ["Soft-Call Trigger (%)", "130.0%"],
      ["Soft-Call Trigger Price", "65.00"],
      ["Convertible Delta", "0.65"],
      ["Implied Volatility", "38.0%"],
    ];
    const mk = (r: number, lbl: string, txt: string): PdfNumericCell => ({
      id: `p1-${r}`,
      page: 1,
      rowIndex: r,
      colIndex: 0,
      rowLabel: lbl,
      colHeader: "Value",
      rawText: txt,
      parsed: parseFinancialNumber(txt, { bannerScale: 1n })!,
      bbox: { page: 1, x: 0, y: 0, w: 10, h: 10, pageWidth: 612, pageHeight: 792 },
      appliedScale: 1n,
      scaleSource: "banner",
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none",
      extractionConfidence: "EXACT",
    });
    const tableRows = rows.map(([label, rawText], idx) => ({
      rowIndex: idx,
      label,
      cells: [mk(idx, label, rawText)],
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
    }));
    const pdfDoc: PdfExtractionResult = {
      fileName: "convarb_offering_memo.pdf",
      sha256Hex: "e".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      tables: [{ id: "t1", page: 1, title: "Convertible Bond Term Sheet (US$ in millions)", bannerScale: 1_000_000n, headers: ["Term", "Value"], rows: tableRows }],
      narrativeClaims: [],
      allNumericCells: tableRows.flatMap((r) => r.cells),
      warnings: [],
    };
    const rep = runConvertibleArbAudit({ pdfDoc, sourceName: pdfDoc.fileName });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.convArbScore).toBe(100);
    expect(rep.failCount).toBe(0);
    expect(rep.passCount).toBeGreaterThanOrEqual(7);
  });

  test("CLI `crossfoot convarb` executes clean/broken models, exports .xlsx/.md, validates flags & supports negative --min-carry-pct", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v140-cli-"));
    try {
      const cleanPath = join(dir, "clean_cb.xlsx");
      const brokenPath = join(dir, "broken_cb.xlsx");
      const outXlsx = join(dir, "cb_audit.xlsx");
      const outMemo = join(dir, "cb_memo.md");
      writeFileSync(cleanPath, buildCleanConvArbXlsx());
      writeFileSync(brokenPath, buildBrokenConvArbXlsx());

      const rcClean = await runCli([
        "convarb",
        cleanPath,
        "--max-conv-premium",
        "45%",
        "--max-implied-vol",
        "80%",
        "--min-carry-pct",
        "-1.5%",
        "--materiality",
        "0.5",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--fail-on-red",
      ]);
      expect(rcClean).toBe(0);
      expect(readFileSync(outMemo, "utf-8")).toContain("Convertible Bond Arbitrage, Parity, Ratchet & Greeks Audit Memo");
      const parsedOut = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "cb_audit.xlsx");
      expect(parsedOut.sheets.some((s) => s.name === "_Crossfoot_ConvArb_Audit")).toBe(true);

      const rcBroken = await runCli(["convarb", brokenPath, "--fail-on-red", "--json"]);
      expect(rcBroken).toBe(2);
      expect(await runCli(["convarb", cleanPath, "--bogus-flag"])).toBe(1);
      expect(await runCli(["convarb", cleanPath, "--out-xlsx", join(dir, ".xlsx")])).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("LANDMARK 1,530 CANONICAL FUNCTIONS — all 10 new v14.0.0 Distribution *_ADD handlers + strict guards + 1,530/1,530 strictly unique oracle rows + Web Studio DOM!", () => {
    const ctx = {
      currentSheet: "S",
      getCellValue: (_sh: string, col: number, row: number) => ({
        status: "OK" as const,
        value: col === 1 && row === 1 ? 5.5 : col === 1 && row === 2 ? 1.1 : null,
      }),
    };

    const cases: Array<[string, number]> = [
      ["=LOGNORMDIST_ADD(5.5,1.1,0.45)", 0.9105071546674429],
      ["=LOGINV_ADD(0.72,1.1,0.45)", 3.905081595750923],
      ["=EXPONDIST_ADD(2.5,0.4,TRUE)", 0.6321205588285577],
      ["=WEIBULL_ADD(3.5,2.2,4.5,TRUE)", 0.4374548211704524],
      ["=BINOMDIST_ADD(4,12,0.3,FALSE)", 0.23113969609499913],
      ["=HYPGEOMDIST_ADD(2,5,6,15)", 0.41958041958042447],
      ["=NEGBINOMDIST_ADD(5,3,0.4)", 0.10450944000000008],
      ["=CRITBINOM_ADD(15,0.35,0.8)", 7],
      ["=GAMMADIST_ADD(4,2,1.5,TRUE)", 0.7452273455163942],
      ["=GAMMAINV_ADD(0.65,3,2)", 6.694760876054417],
    ];
    for (const [formula, expected] of cases) {
      const r = evaluateFormula(formula, ctx);
      expect(r.status).toBe("OK");
      expect(Math.abs(Number(r.value) - expected)).toBeLessThanOrEqual(1e-10);
    }

    // 1x1 range scalar unwrapping + multi-cell range rejection + strict *_ADD guards
    expect(evaluateFormula("=LOGNORMDIST_ADD(A1:A1,1.1,0.45)", ctx).status).toBe("OK");
    expect(evaluateFormula("=LOGNORMDIST_ADD(A1:A2,1.1,0.45)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=LOGINV_ADD(,1.1,0.45)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=EXPONDIST_ADD(-1,0.4,TRUE)", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=WEIBULL_ADD(3,0,4,TRUE)", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=BINOMDIST_ADD(TRUE,12,0.3,FALSE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=HYPGEOMDIST_ADD(2,5,6,15,TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=NEGBINOMDIST_ADD(5,3,0.4,TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=CRITBINOM_ADD(15,0.35,1.0)", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=GAMMADIST_ADD(4,2,1.5,)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=GAMMAINV_ADD(1.0,3,2)", ctx).errorCode).toBe("#NUM!");

    // Verify 1,530/1,530 strictly unique oracle rows + Web Studio DOM & Strict CSP!
    const oracleSrc = readFileSync(join(import.meta.dir, "../oracle/libreoffice_xlsx_oracle.test.ts"), "utf8");
    const formulas = [...oracleSrc.matchAll(/\{\s*formula:\s*(?:"([^"]+)"|'([^']+)')\s*\}/g)].map((m) => (m[1] ?? m[2])!);
    expect(formulas.length).toBeGreaterThanOrEqual(1530);
    expect(new Set(formulas).size).toBe(formulas.length);

    const html = readFileSync(join(import.meta.dir, "../../apps/web/public/index.html"), "utf8");
    expect(html).toContain('id="open-convarb-btn"');
    expect(html).toContain('id="convarb-panel"');
    expect(html).toMatch(/Crossfoot v(?:1[4-9]|[2-9]\d)\.\d+\.\d+/);
    expect(html).not.toMatch(/\sstyle="/);
  });
});
