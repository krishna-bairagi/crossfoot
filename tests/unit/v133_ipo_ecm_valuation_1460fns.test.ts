/**
 * Crossfoot v13.3.0 — 1,460 CANONICAL FUNCTIONS! (100-Pillar IC Deal-Room [100×1%=100%])
 * Platform Super-Engine #11: Institutional IPO & ECM Valuation, Greenshoe (15% Overallotment),
 * SEC Reg S-K Item 506 Immediate Dilution, Use-of-Proceeds & Lock-Up Float Audit Engine
 * + 10 Brand-New Core Date & Time `*_ADD` Handlers!
 */

import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  renderIpoEcmMarkdown,
  runIpoEcmAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportIpoEcmAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

function buildCleanIpoWorkbook() {
  // Clean Institutional Mid-Cap Tech IPO S-1 Pricing Model ($ and shares in millions, except per share data)
  // Price Range: $18.00 - $22.00 -> Midpoint Offer Price = $20.00
  // Primary Shares = 15.0M, Secondary Shares = 5.0M -> Base Offering = 20.0M shares
  // Greenshoe = 3.0M shares (15.0% of Base Offering)
  // Primary Gross = $300.0M, Secondary Gross = $100.0M, Base Gross = $400.0M, Greenshoe Gross = $60.0M, Full Gross = $460.0M
  // Gross Spread = 6.0% -> Underwriting Discount = $18.0M, Offering Expenses = $7.0M -> Net Proceeds to Issuer = $275.0M
  // Uses of Proceeds: Debt Repayment = $100.0M, R&D & Cloud Infra = $125.0M, Working Capital = $50.0M -> Total = $275.0M
  // Pre-IPO Shares = 85.0M -> Post-IPO Basic = 100.0M (85 + 15), TSM Options = 5.0M -> Post-IPO Diluted = 105.0M
  // Post-IPO Market Cap = 105.0M * $20.00 = $2,100.0M, Free Float = 20/100 = 20.0%
  // Pre-IPO Cash = $50.0M, Pre-IPO Debt = $150.0M -> Pro Forma Cash = 50 + 275 - 100 = $225.0M, Pro Forma Debt = 150 - 100 = $50.0M
  // Pro Forma EV = 2,100 + 50 - 225 = $1,925.0M; NTM Revenue = $385.0M -> EV/NTM Rev = 5.00x
  // Reg S-K Item 506: Pre-IPO NTBV = $225.0M -> Pro Forma NTBV = 225 + 275 = $500.0M -> PF NTBV/Sh = $5.00 -> Immediate Dilution = $15.00 (75.0% <= 85%)
  return buildCleanXlsxBytes([
    {
      name: "IPO S-1 Model",
      rows: [
        ["NovaCloud Systems — IPO S-1 Pricing & Item 506 Dilution ($ and shares in millions, except per share data)", "Midpoint"],
        ["Filing Price Range Low", "$18.00"],
        ["Filing Price Range High", "$22.00"],
        ["Offer Price per Share", "$20.00"],
        ["Primary Shares", 15.0],
        ["Secondary Shares", 5.0],
        ["Total Base Offering Shares", 20.0],
        ["Greenshoe Shares", 3.0],
        ["Primary Gross Proceeds", 300.0],
        ["Secondary Gross Proceeds", 100.0],
        ["Total Base Offering Gross Proceeds", 400.0],
        ["Greenshoe Gross Proceeds", 60.0],
        ["Total Offering Proceeds incl. Full Greenshoe", 460.0],
        ["Gross Spread %", "6.0%"],
        ["Underwriting Discount", 18.0],
        ["Offering Expenses", 7.0],
        ["Net Proceeds to Issuer", 275.0],
        ["Use of Proceeds", ""],
        ["Debt Repayment", 100.0],
        ["R&D & AI Cloud Infrastructure", 125.0],
        ["Working Capital & General Corporate", 50.0],
        ["Total Use of Proceeds", 275.0],
        ["Post-IPO Capitalization & Float", ""],
        ["Pre-IPO Shares Outstanding", 85.0],
        ["Post-IPO Basic Shares Outstanding", 100.0],
        ["TSM Dilutive Options", 5.0],
        ["Post-IPO Fully Diluted Shares Outstanding", 105.0],
        ["Post-IPO Market Cap", 2100.0],
        ["Public Free Float %", "20.0%"],
        ["Pre-IPO Cash", 50.0],
        ["Pre-IPO Debt", 150.0],
        ["Pro Forma Cash", 225.0],
        ["Pro Forma Debt", 50.0],
        ["Pro Forma Enterprise Value", 1925.0],
        ["NTM Revenue", 385.0],
        ["EV / NTM Revenue", "5.00x"],
        ["Reg S-K Item 506 Dilution", ""],
        ["Pre-IPO Net Tangible Book Value", 225.0],
        ["Pro Forma Net Tangible Book Value", 500.0],
        ["Pro Forma NTBV per Share", "$5.00"],
        ["Immediate Dilution per Share", "$15.00"],
      ],
    },
  ]);
}

function buildBrokenIpoWorkbook() {
  // Catches 20% Greenshoe FINRA breach, Secondary Proceeds leaked into Issuer Net Proceeds,
  // Secondary Shares double-counted in Post-IPO Basic Shares, Low Float (<10%) watch, High Spread (>8.5%) watch & Steep Dilution (>85%) watch!
  return buildCleanXlsxBytes([
    {
      name: "Broken S-1",
      rows: [
        ["Broken IPO Filing ($ and shares in millions, except per share data)", "Offer"],
        ["Offer Price", "$25.00"],
        ["Primary Shares", 4.0],
        ["Secondary Shares", 4.0],
        ["Total Base Offering Shares", 8.0],
        ["Greenshoe Shares", 1.6], // 20% > 15% FINRA cap -> FAIL!
        ["Primary Gross Proceeds", 100.0],
        ["Secondary Gross Proceeds", 100.0],
        ["Gross Spread %", "9.5%"], // > 8.5% Watch!
        ["Underwriting Discount", 9.5],
        ["Offering Expenses", 5.5],
        ["Net Proceeds to Issuer", 185.0], // FAIL: leaked $100M Secondary Proceeds into Issuer Net Proceeds (should be $85M)!
        ["Pre-IPO Shares Outstanding", 96.0],
        ["Post-IPO Basic Shares Outstanding", 104.0], // FAIL: double-counted 4M Secondary shares (should be 100M)!
        ["Public Free Float %", "8.0%"], // < 10% Low Float Watch!
        ["Pre-IPO Net Tangible Book Value", 115.0],
        ["Pro Forma Net Tangible Book Value", 200.0],
        ["Pro Forma NTBV per Share", "$2.00"],
        ["Immediate Dilution per Share", "$23.00"], // 92% > 85% Steep Dilution Watch!
      ],
    },
  ]);
}

describe("Crossfoot v13.3.0 — 1,460 CANONICAL FUNCTIONS & Institutional IPO / ECM Valuation, Greenshoe & Item 506 Engine", () => {
  test("clean S-1 IPO workbook ties midpoint, gross/net proceeds, 15% Greenshoe, uses, shares, float, EV/NTM Rev, Item 506 dilution & 2-tab live .xlsx", async () => {
    const wb = await parseXlsxBytes(buildCleanIpoWorkbook(), "novacloud_s1.xlsx");
    const rep = runIpoEcmAudit({ xlsxModel: wb });
    expect(rep.version).toMatch(/^(?:1[3-9]|[2-9]\d)\./);
    expect(CROSSFOOT_VERSION).toMatch(/^(?:1[3-9]|[2-9]\d)\./);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBeGreaterThanOrEqual(16);
    expect(rep.metrics.ipoScore).toBe(100);
    expect(rep.metrics.ipoGrade).toBe("A+");
    expect(rep.metrics.netProceedsToIssuer).toBeCloseTo(275e6, 0);
    expect(rep.metrics.postIpoMarketCap).toBeCloseTo(2100e6, 0);
    expect(rep.metrics.proFormaEv).toBeCloseTo(1925e6, 0);
    expect(rep.metrics.immediateDilutionPerShare).toBeCloseTo(15.0, 2);

    const md = renderIpoEcmMarkdown(rep, { clientName: "NovaCloud Systems" });
    expect(md).toContain("NovaCloud Systems");
    expect(md).toContain("100/100 (Grade A+)");
    expect(md).toContain("Use of Net Proceeds Schedule");

    const xlsxOut = exportIpoEcmAuditXlsx(rep, { clientName: "NovaCloud Systems" });
    const parsedOut = await parseXlsxBytes(xlsxOut, "ipo_out.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_IPO_Audit", "_Crossfoot_IPO_Uses"]);
    const f1 = [...parsedOut.sheets[0]!.cells.values()].map((c) => c.formula || "").join(" ");
    expect(f1).toContain("=COUNTA(");
    expect(f1).toContain("=COUNTIF(");
    const f2 = [...parsedOut.sheets[1]!.cells.values()].map((c) => c.formula || "").join(" ");
    expect(f2).toContain("=SUM(");
  });

  test("broken S-1 catches 20% Greenshoe breach, Secondary Proceeds leakage, Secondary share double-count & 3 institutional AMBER Watches", async () => {
    const wb = await parseXlsxBytes(buildBrokenIpoWorkbook(), "broken_s1.xlsx");
    const rep = runIpoEcmAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.failCount).toBeGreaterThanOrEqual(3);
    expect(rep.warningCount).toBeGreaterThanOrEqual(3);
    expect(rep.checks.some((c) => c.status === "FAIL" && /Greenshoe Overallotment Cap/i.test(c.title))).toBe(true);
    expect(rep.checks.some((c) => c.status === "FAIL" && /Secondary selling stockholder proceeds appear leaked/i.test(c.detail))).toBe(true);
    expect(rep.checks.some((c) => c.status === "FAIL" && /Secondary shares were double-counted/i.test(c.detail))).toBe(true);
    expect(rep.checks.some((c) => c.status === "WARNING" && /Gross Spread Watch/i.test(c.title))).toBe(true);
    expect(rep.checks.some((c) => c.status === "WARNING" && /Low Public Free Float/i.test(c.title))).toBe(true);
    expect(rep.checks.some((c) => c.status === "WARNING" && /Steep Immediate Book Value Dilution/i.test(c.title))).toBe(true);
  });

  test("1,460 CANONICAL FUNCTIONS — all 10 new v13.3.0 Core Date & Time *_ADD handlers + ARRAYFORMULA + strict guards + 1,460/1,460 unique oracle rows", () => {
    const ctx = {
      currentSheet: "Sheet1",
      getCellValue: () => ({ status: "OK" as const, value: null }),
    };

    expect(Number(evaluateFormula("=DATE_ADD(2027,8,15)", ctx).value)).toBe(46614);
    expect(Number(evaluateFormula("=YEAR_ADD(DATE(2027,8,15))", ctx).value)).toBe(2027);
    expect(Number(evaluateFormula("=MONTH_ADD(DATE(2027,8,15))", ctx).value)).toBe(8);
    expect(Number(evaluateFormula("=DAY_ADD(DATE(2027,8,15))", ctx).value)).toBe(15);
    expect(Number(evaluateFormula("=TIME_ADD(14,30,45)", ctx).value)).toBeCloseTo(0.6046875, 12);
    expect(Number(evaluateFormula("=HOUR_ADD(TIME(14,30,45))", ctx).value)).toBe(14);
    expect(Number(evaluateFormula("=MINUTE_ADD(TIME(14,30,45))", ctx).value)).toBe(30);
    expect(Number(evaluateFormula("=SECOND_ADD(TIME(14,30,45))", ctx).value)).toBe(45);
    expect(Number(evaluateFormula('=DATEVALUE_ADD("2027-08-15")', ctx).value)).toBe(46614);
    expect(Number(evaluateFormula('=TIMEVALUE_ADD("14:30:45")', ctx).value)).toBeCloseTo(0.6046875, 12);

    // Strict empty_arg, boolean, non-finite & LAMBDA rejection on *_ADD
    expect(evaluateFormula("=DATE_ADD(2027,,15)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=DATE_ADD(TRUE,8,15)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=YEAR_ADD(TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=MONTH_ADD()", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=DAY_ADD(LAMBDA(x,x))", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=TIME_ADD(14,30,TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=HOUR_ADD(TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=MINUTE_ADD(1e309)", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=SECOND_ADD(-1)", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=DATEVALUE_ADD(46614)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=TIMEVALUE_ADD(0.5)", ctx).errorCode).toBe("#VALUE!");

    // ARRAYFORMULA broadcast on Core Date/Time *_ADD
    const arrYr = evaluateFormula("=ARRAYFORMULA(YEAR_ADD(VSTACK(DATE(2026,1,1),DATE(2027,8,15))))", ctx);
    expect(arrYr.status).toBe("OK");
    expect(arrYr.matrix).toEqual([[2026], [2027]]);

    // Verify 1,460/1,460 strictly unique oracle rows
    const oracleSrc = readFileSync(join(import.meta.dir, "../oracle/libreoffice_xlsx_oracle.test.ts"), "utf8");
    const formulas = [...oracleSrc.matchAll(/\{\s*formula:\s*(?:"([^"]+)"|'([^']+)')\s*\}/g)].map((m) => (m[1] ?? m[2])!);
    expect(formulas.length).toBeGreaterThanOrEqual(1460);
    expect(new Set(formulas).size).toBe(formulas.length);
  });

  test("CLI `crossfoot ipo` end-to-end + Web Studio v13.3.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v133-ipo-"));
    try {
      const cleanPath = join(dir, "clean_ipo.xlsx");
      const brokenPath = join(dir, "broken_ipo.xlsx");
      const outXlsx = join(dir, "out_ipo.xlsx");
      const outMemo = join(dir, "out_ipo.md");
      writeFileSync(cleanPath, buildCleanIpoWorkbook());
      writeFileSync(brokenPath, buildBrokenIpoWorkbook());

      expect(await runCli(["ipo", cleanPath, "--out-xlsx", outXlsx, "--out-memo", outMemo, "--fail-on-red"])).toBe(0);
      expect(readFileSync(outMemo, "utf8")).toContain("Crossfoot Institutional IPO & ECM Valuation");
      expect(await runCli(["ipo", brokenPath, "--fail-on-red"])).toBe(2);

      // Flag validation
      expect(await runCli(["ipo", cleanPath, "--offer-price", "0"])).toBe(1);
      expect(await runCli(["ipo", cleanPath, "--out-xlsx", join(dir, "bad.txt")])).toBe(1);

      const html = readFileSync(join(import.meta.dir, "../../apps/web/public/index.html"), "utf8");
      expect(html).toMatch(/Crossfoot v(?:1[3-9]|[2-9]\d)\.\d+\.\d+/);
      expect(html).toContain('id="open-ipo-btn"');
      expect(html).toContain('id="ipo-panel"');
      expect(html).not.toMatch(/style=/i);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
