import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  buildConvertibleDebtAuditMemoMarkdown,
  runConvertibleDebtAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportConvertibleDebtAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v5.3.0 — ASC 470-20 / ASU 2020-06 / IAS 32 Convertible Debt & If-Converted Diluted EPS Engine, 31-Pillar Deal-Room & 660 Canonical Functions (+10 New)", () => {
  test("Institutional ASC 470-20 / ASU 2020-06 Convertible Debt, If-Converted EPS, Anti-Dilution Guard, IAS 32 Bifurcation, Capped Call, Induced Conversion, 31-Pillar Deal-Room & CLI", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^(?:[5-9]|[1-9]\d+)\.\d+\.\d+$/);

    // 1. Clean ASU 2020-06 + IAS 32 + Capped Call + Induced Conversion workbook (USD in millions except per share)
    // Principal = $500M, Conv Price = $100 -> Conv Ratio = 10.0000 shs/$1K, Conv Shares = 5M shs!
    // Ref Stock Price = $80 -> Initial Conv Premium = (100 - 80) / 80 = 25%!
    // Current Stock Price = $90 (< $100 OTM, no ITM watch!), Parity = 5M * $90 = $450M!
    // Pre-Tax Conv Interest = $10M, Tax Rate = 20% -> After-Tax Interest Add-Back = $8M!
    // NI Available to Common = $400M, Basic Shares = 100M (5M / 100M = 5% <= 10%, no overhang watch!), Basic EPS = $4.00!
    // Incremental EPS = $8M / 5M = $1.60 < $4.00 (DILUTIVE!)
    // Adj Diluted NI = $408M, Adj Diluted Shares = 105M -> Diluted EPS = 408 / 105 = $3.8857 -> $3.89!
    // IAS 32 Bifurcation: Liability = $430M, Equity = $70M (sum = $500M), Unamortized DIC = $10M -> Net Carrying Value = $420M!
    // Bond Hedge Cost = $60M, Warrant Proceeds = $35M -> Net Call Spread Cost = $25M!
    // Induced Conversion: Total Consideration FV = $560M, Original Terms FV = $545M -> Induced Conv Expense = $15M!
    const cleanBytes = buildCleanXlsxBytes([
      {
        name: "Convertible_ASC470",
        rows: [
          ["ASC 470-20 / ASU 2020-06 Convertible Senior Notes & If-Converted EPS (USD in millions except per share)", "FY 2025"],
          ["Convertible Notes Principal Face Value", 500],
          ["Conversion Price", 100],
          ["Conversion Ratio (shares per $1,000)", 10],
          ["If-Converted Conversion Shares", 5],
          ["Reference Stock Price", 80],
          ["Current Stock Price", 90],
          ["Conversion Value (Parity)", 450],
          ["Initial Conversion Premium", 0.25],
          ["Pre-Tax Convertible Interest Expense", 10],
          ["Statutory Tax Rate", 0.2],
          ["After-Tax Interest Add-Back", 8],
          ["Net Income Available to Common", 400],
          ["Adjusted Diluted Net Income", 408],
          ["Basic Weighted-Average Shares", 100],
          ["Adjusted Diluted Shares", 105],
          ["Basic EPS", 4.0],
          ["Incremental EPS", 1.6],
          ["If-Converted Diluted EPS", 3.89],
          ["Liability Component", 430],
          ["Equity Conversion Option Component", 70],
          ["Unamortized Debt Issuance Costs", 10],
          ["Net Carrying Value of Convertible Notes", 420],
          ["Bond Hedge Cost", 60],
          ["Warrant Sale Proceeds", 35],
          ["Net Call Spread Cost", 25],
          ["Fair Value of Total Consideration Transferred", 560],
          ["Fair Value of Securities Issuable Under Original Terms", 545],
          ["Induced Conversion Expense", 15],
        ],
      },
    ]);

    const cleanModel = await parseXlsxBytes(cleanBytes, "conv_clean.xlsx");
    const cleanRep = runConvertibleDebtAudit({ xlsxModel: cleanModel });
    expect(cleanRep.overallStatus).toBe("PASS");
    expect(cleanRep.failCount).toBe(0);
    expect(cleanRep.warningCount).toBe(0);
    expect(cleanRep.metrics.hasConversionTerms).toBe(true);
    expect(cleanRep.metrics.hasIfConvertedEps).toBe(true);
    expect(cleanRep.metrics.hasIas32Bifurcation).toBe(true);
    expect(cleanRep.metrics.hasCappedCallOrInduced).toBe(true);
    expect(cleanRep.checks.length).toBeGreaterThanOrEqual(13);

    // 31-Pillar IC Deal-Room integration & EXACT 100% normalized weights!
    const dr = runExecutiveDiligenceSuite({ xlsxModel: cleanModel });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(31);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const convPillar = dr.pillars.find((p) => p.id === "CONVERTIBLE_ASC470");
    expect(convPillar).toBeDefined();
    expect(convPillar!.status).toBe("PASS");
    expect(convPillar!.score).toBe(100);

    // 2-Tab XLSX Export with live =COUNTIF & Memo
    const expBytes = exportConvertibleDebtAuditXlsx(cleanRep, {
      clientName: "Meridian Cloud Systems",
      engagementPeriod: "FY 2025",
    });
    const expModel = await parseXlsxBytes(expBytes, "exp_conv.xlsx");
    expect(expModel.sheets.map((s) => s.name)).toContain("_Crossfoot_ConvDebt_Audit");
    expect(expModel.sheets.map((s) => s.name)).toContain("_Crossfoot_ConvDebt_Sched");
    expect(expModel.sheets[0]!.cells.get("B2")!.evaluatedValue).toBe(cleanRep.passCount);
    const memo = buildConvertibleDebtAuditMemoMarkdown(cleanRep, {
      clientName: "Meridian Cloud Systems",
      engagementPeriod: "FY 2025",
    });
    expect(memo).toContain("ASC 470-20");
    expect(memo).toContain("Meridian Cloud Systems");
    expect(memo).toContain("**Period:** FY 2025");

    // 2. Broken IAS 32 + Anti-Dilutive Convertible Improperly Included + Capped Call Break + ITM & Overhang Watches!
    // Principal = $500M, Conv Price = $50 -> Conv Shares = 10M (10M / 50M = 20% > 10% OVERHANG WATCH!)
    // Current Stock Price = $100 (>= $50 ITM WATCH!, Capped Call Cap = $80 -> max offset = 10M * (80-50)/80 = 3.75M, wrongly reported 5M!)
    // NI Common = $50M, Basic Shares = 50M -> Basic EPS = $1.00!
    // After-Tax Interest = $20M -> Incremental EPS = $20M / 10M = $2.00 > $1.00 (ANTI-DILUTIVE!)
    // Schedule WRONGLY includes it: Adj NI = $70M, Adj Shares = 60M -> Diluted EPS = $1.17 > $1.00!
    const brokenBytes = buildCleanXlsxBytes([
      {
        name: "IAS32_AntiDilutive_Conv",
        rows: [
          ["IAS 32 Convertible Bonds (EUR in millions except per share)", "FY 2025"],
          ["Convertible Notes Principal Face Value", 500],
          ["Conversion Price", 50],
          ["If-Converted Conversion Shares", 10],
          ["Current Stock Price", 100],
          ["Capped Call Cap Price", 80],
          ["Capped Call Anti-Dilution Share Offset", 5], // Wrong! Capped at 3.75M!
          ["After-Tax Interest Add-Back", 20],
          ["Net Income Available to Common", 50],
          ["Adjusted Diluted Net Income", 70], // Anti-dilutive interest wrongly added!
          ["Basic Weighted-Average Shares", 50],
          ["Adjusted Diluted Shares", 60], // Anti-dilutive shares wrongly added!
          ["Basic EPS", 1.0],
          ["If-Converted Diluted EPS", 1.17], // Exceeds Basic EPS $1.00!
          ["Liability Component", 420],
          ["Equity Conversion Option Component", 60], // 420 + 60 = 480 != 500!
        ],
      },
    ]);
    const brokenModel = await parseXlsxBytes(brokenBytes, "conv_broken.xlsx");
    const brokenRep = runConvertibleDebtAudit({ xlsxModel: brokenModel });
    expect(brokenRep.currency).toBe("EUR");
    expect(brokenRep.metrics.standardLabel).toBe("IAS 32");
    expect(brokenRep.overallStatus).toBe("FAIL");
    expect(brokenRep.checks.some((c) => c.title.includes("Anti-Dilutive Interest Improperly Added") && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.title.includes("Anti-Dilutive Convertible Shares Improperly Included") && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.title.includes("Anti-Dilutive Diluted EPS Exceeds Basic EPS") && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.title.includes("Capped Call Anti-Dilution Share Offset Break") && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.title.includes("IAS 32 Liability + Equity Bifurcation Break") && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.accountKey === "ITM_WATCH" && c.status === "WARNING")).toBe(true);
    expect(brokenRep.checks.some((c) => c.accountKey === "OVERHANG_WATCH" && c.status === "WARNING")).toBe(true);

    // 3. CLI `crossfoot convertible` E2E
    const dir = mkdtempSync(join(tmpdir(), "cf-v53-conv-"));
    try {
      const cleanPath = join(dir, "clean_conv.xlsx");
      const brokenPath = join(dir, "broken_conv.xlsx");
      const outXlsx = join(dir, "out_conv.xlsx");
      const outMemo = join(dir, "out_conv.md");
      writeFileSync(cleanPath, cleanBytes);
      writeFileSync(brokenPath, brokenBytes);

      const okCode = await runCli([
        "convertible",
        cleanPath,
        "--client",
        "Meridian Cloud Systems",
        "--period",
        "FY 2025",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--fail-on-red",
      ]);
      expect(okCode).toBe(0);
      expect(readFileSync(outMemo, "utf8")).toContain("Meridian Cloud Systems");
      const failCode = await runCli(["convertible", brokenPath, "--fail-on-red"]);
      expect(failCode).toBe(2);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("660 Canonical Institutional Excel, Sheets & ODF Functions (+10 New ODF *_ADD & LEGACY.TINV Functions)", () => {
    const evalF = (f: string) =>
      evaluateFormula(f, {
        currentSheet: "Fin660",
        getCellValue: () => ({ status: "OK" as const, value: null }),
      });

    expect(Number(evalF("=DOLLARDE_ADD(1.08,32)").value)).toBeCloseTo(1.25, 8);
    expect(Number(evalF("=DOLLARFR_ADD(1.25,32)").value)).toBeCloseTo(1.08, 8);
    expect(Number(evalF('=IMREAL(IMCOT_ADD("1+1i"))').value)).toBeCloseTo(Math.sin(2) / (Math.cosh(2) - Math.cos(2)), 8);
    expect(Number(evalF('=IMREAL(IMCSC_ADD("1+1i"))').value)).toBeCloseTo((2 * Math.sin(1) * Math.cosh(1)) / (Math.cosh(2) - Math.cos(2)), 8);
    expect(Number(evalF('=IMREAL(IMSEC_ADD("1+1i"))').value)).toBeCloseTo((2 * Math.cos(1) * Math.cosh(1)) / (Math.cosh(2) + Math.cos(2)), 8);
    expect(Number(evalF('=IMREAL(IMCSCH_ADD("1+1i"))').value)).toBeCloseTo((2 * Math.sinh(1) * Math.cos(1)) / (Math.cosh(2) - Math.cos(2)), 8);
    expect(Number(evalF('=IMREAL(IMSECH_ADD("1+1i"))').value)).toBeCloseTo((2 * Math.cosh(1) * Math.cos(1)) / (Math.cosh(2) + Math.cos(2)), 8);
    expect(Number(evalF('=IMREAL(IMTANH_ADD("1+0i"))').value)).toBeCloseTo(Math.tanh(1), 8);
    expect(Number(evalF('=IMREAL(IMCOTH_ADD("1+0i"))').value)).toBeCloseTo(1 / Math.tanh(1), 8);
    expect(Number(evalF("=LEGACY.TINV(0.05,10)").value)).toBeCloseTo(2.2281388519649385, 8);
  });

  test("Web Studio v5.3.0 DOM & Strict CSP Invariants (#open-convertible-btn, #convertible-panel, 31 Pillars, Crossfoot v5.3.0, ZERO inline style=, ZERO innerHTML)", () => {
    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(html).toContain('id="open-convertible-btn"');
    expect(html).toContain('id="convertible-panel"');
    expect(html).toContain('id="convertible-summary-grid"');
    expect(html).toContain('id="convertible-checks-tbody"');
    expect(html).toMatch(/\b(?:\d{2,3})\s+Pillars/);
    expect(html).toMatch(/Crossfoot v(?:[5-9]|[1-9]\d+)\.\d+\.\d+/);
    expect(html).not.toMatch(/\sstyle\s*=/i);
    expect(mainTs).not.toMatch(/\.innerHTML\s*=/);
  });
});
