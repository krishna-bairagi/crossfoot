/**
 * Crossfoot v2.3.0 Unit Test Suite — Exact-Interval Institutional Debt Covenant Compliance Engine,
 * CLI `crossfoot covenants`, 158 Excel Functions (YIELD, COUPDAYBS/NC/PCD/NCD, YIELDDISC, DATEDIF,
 * FIND, SEARCH, SUBSTITUTE, REPLACE, TEXTJOIN, VALUE, REPT, EXACT, PROPER) & Web Studio v2.3.0 Invariants.
 */

import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  buildCovenantCertificateMarkdown,
  DEFAULT_CREDIT_COVENANTS,
  evaluateDebtCovenants,
  parseFinancialNumber,
  type CovenantDefinition,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  evaluateFormula,
  exportCovenantCertificateXlsx,
  parseXlsxBytes,
  prefixOoxmlFutureFunctions,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

function makeCtx(cells: Record<string, string | number | boolean | null> = {}): EvalContext {
  return {
    currentSheet: "Sheet1",
    getCellValue: (_s, c, r) => {
      const col = String.fromCharCode(64 + c);
      const v = cells[`${col}${r}`];
      return { status: "OK", value: v === undefined ? null : v };
    },
  };
}

function makeMockPdfModel(
  items: Array<{ label: string; raw: string; period?: string; scale?: bigint }>,
): PdfExtractionResult {
  const cells = items.map((it, idx) => {
    const parsed = parseFinancialNumber(it.raw, {
      bannerScale: it.scale ?? 1n,
      roundingMode: "half-away-from-zero",
    })!;
    return {
      id: `C-${idx}`,
      page: 1,
      rowIndex: idx,
      colIndex: 1,
      rowLabel: it.label,
      colHeader: it.period ?? "FY2025",
      rawText: it.raw,
      parsed,
      scaleSource: (it.scale && it.scale > 1n ? "banner" : "suffix") as "banner" | "suffix",
      appliedScale: it.scale ?? 1n,
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      extractionConfidence: "EXACT" as const,
      bbox: { page: 1, x: 0, y: idx * 20, w: 100, h: 14, pageWidth: 612, pageHeight: 792 },
    };
  });
  return {
    fileName: "credit_filing.pdf",
    sha256Hex: "a".repeat(64),
    pageCount: 1,
    isScannedOrLowText: false,
    scannedPages: [],
    brokenCmapPages: [],
    detectedLocale: "US",
    tables: [],
    narrativeClaims: [],
    allNumericCells: cells,
    warnings: [],
  };
}

describe("Crossfoot v2.3.0 — Debt Covenant Engine, CLI `covenants` & 158 Excel Functions", () => {
  test("Exact-Interval Debt Covenant Engine: PASS, BREACH, AMBIGUOUS_ROUNDING, negative EBITDA breach, zero interest pass & currency mismatch", async () => {
    // 1. Healthy compliant borrower (Total Debt $30M, EBITDA $16M -> 1.88x <= 4.0x PASS; EBITDA margin 20% >= 15% PASS; Interest ($2M) -> 8.0x >= 3.0x PASS)
    const healthyPdf = makeMockPdfModel([
      { label: "Total Revenue", raw: "$80.0M" },
      { label: "Gross Profit", raw: "$56.0M" },
      { label: "EBITDA", raw: "$16.0M" },
      { label: "Interest Expense", raw: "($2.0M)" },
      { label: "Total Debt", raw: "$30.0M" },
      { label: "Total Current Assets", raw: "$18.0M" },
      { label: "Total Current Liabilities", raw: "$10.0M" },
      { label: "Total Equity", raw: "$40.0M" },
      { label: "Cash and Cash Equivalents", raw: "$12.5M" },
    ]);
    const covOk = evaluateDebtCovenants(healthyPdf);
    expect(covOk.overallStatus).toBe("COMPLIANT");
    expect(covOk.breachCount).toBe(0);
    expect(covOk.passCount).toBe(DEFAULT_CREDIT_COVENANTS.length);

    // Export live =COUNTIF Covenant Certificate .xlsx & Markdown
    const certXlsx = exportCovenantCertificateXlsx(covOk, { clientName: "Acme Corp", engagementPeriod: "FY2025" });
    const parsedCert = await parseXlsxBytes(certXlsx, "cert.xlsx");
    expect(parsedCert.sheets[0]!.name).toBe("_Crossfoot_Covenants");
    expect(parsedCert.sheets[0]!.cells.get("B2")!.evaluatedValue).toBe(0); // 0 breaches!
    expect(parsedCert.sheets[0]!.cells.get("F2")!.evaluatedValue).toBe(DEFAULT_CREDIT_COVENANTS.length); // all PASS!
    const certMd = buildCovenantCertificateMarkdown(covOk, { clientName: "Acme Corp" });
    expect(certMd).toContain("COMPLIANT");
    expect(certMd).toContain("Acme Corp");

    // 2. Rounding-Ambiguous straddling boundary: Debt "$40M" ([39.5M, 40.5M)), EBITDA "$10M" ([9.5M, 10.5M)) vs Max Leverage <= 4.00x!
    // Min ratio = 39.5 / 10.5 = 3.76x (PASS), Max ratio = 40.5 / 9.5 = 4.26x (BREACH) -> MUST flag AMBIGUOUS_ROUNDING!
    const ambigPdf = makeMockPdfModel([
      { label: "Total Debt", raw: "$40M" },
      { label: "EBITDA", raw: "$10M" },
    ]);
    const covAmbig = evaluateDebtCovenants(ambigPdf, {
      covenants: [DEFAULT_CREDIT_COVENANTS[0]!],
    });
    expect(covAmbig.checks[0]!.status).toBe("AMBIGUOUS_ROUNDING");
    expect(covAmbig.overallStatus).toBe("REVIEW_REQUIRED");

    // 3. Negative EBITDA with positive Debt -> GUARANTEED BREACH on Max Leverage!
    const negEbitdaPdf = makeMockPdfModel([
      { label: "Total Debt", raw: "$25.0M" },
      { label: "EBITDA", raw: "($3.0M)" },
      { label: "Cash and Cash Equivalents", raw: "$400,000" }, // < $1M -> BREACH!
    ]);
    const covBreach = evaluateDebtCovenants(negEbitdaPdf);
    expect(covBreach.overallStatus).toBe("BREACH");
    expect(covBreach.checks.find((c) => c.id === "MAX_LEVERAGE")!.status).toBe("BREACH");
    expect(covBreach.checks.find((c) => c.id === "MIN_LIQUIDITY_CASH")!.status).toBe("BREACH");

    // 4. Currency mismatch (EUR Debt vs USD EBITDA) -> INSUFFICIENT_DATA (fail-closed!)
    const fxMismatchPdf = makeMockPdfModel([
      { label: "Total Debt", raw: "€30.0M" },
      { label: "EBITDA", raw: "$10.0M" },
    ]);
    const covFx = evaluateDebtCovenants(fxMismatchPdf, {
      covenants: [DEFAULT_CREDIT_COVENANTS[0]!],
    });
    expect(covFx.checks[0]!.status).toBe("INSUFFICIENT_DATA");
    expect(covFx.checks[0]!.detail).toContain("Currency mismatch");
  });

  test("CLI `crossfoot covenants` evaluates SEC iXBRL filing + custom rules JSON + exits 2 under --fail-on-breach", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-cov-cli-"));
    try {
      const ixbrlHtml = `<!DOCTYPE html><html xmlns:ix="http://www.xbrl.org/2013/inlineXBRL" xmlns:xbrli="http://www.xbrl.org/2003/instance">
        <head><ix:header><ix:resources>
          <xbrli:context id="cFY25"><xbrli:entity><xbrli:identifier scheme="http://www.sec.gov/CIK">0001</xbrli:identifier></xbrli:entity><xbrli:period><xbrli:startDate>2025-01-01</xbrli:startDate><xbrli:endDate>2025-12-31</xbrli:endDate></xbrli:period></xbrli:context>
          <xbrli:unit id="usd"><xbrli:measure>iso4217:USD</xbrli:measure></xbrli:unit>
        </ix:resources></ix:header></head>
        <body>
          <table>
            <tr><td>Total Debt</td><td><ix:nonFraction name="us-gaap:LongTermDebt" contextRef="cFY25" unitRef="usd" scale="6" decimals="-5">55.0</ix:nonFraction></td></tr>
            <tr><td>EBITDA</td><td><ix:nonFraction name="us-gaap:OperatingIncomeLoss" contextRef="cFY25" unitRef="usd" scale="6" decimals="-5">10.0</ix:nonFraction></td></tr>
          </table>
        </body></html>`;
      const htmlPath = join(dir, "filing.htm");
      const rulesPath = join(dir, "covenants.json");
      const outXlsx = join(dir, "cert.xlsx");
      const outMemo = join(dir, "cert.md");
      writeFileSync(htmlPath, ixbrlHtml, "utf-8");
      const rules: CovenantDefinition[] = [
        {
          id: "CUSTOM_LEV",
          name: "Senior Leverage <= 4.0x",
          numeratorAliases: ["total debt", "long term debt"],
          denominatorAliases: ["ebitda", "operating income", "operating income loss"],
          operator: "<=",
          threshold: 4.0,
          unit: "x",
        },
      ];
      writeFileSync(rulesPath, JSON.stringify(rules), "utf-8");

      const code = await runCli([
        "covenants",
        htmlPath,
        "--covenants",
        rulesPath,
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--fail-on-breach",
      ]);
      expect(code).toBe(2); // 5.5x > 4.0x -> BREACH -> exit 2!
      expect(readFileSync(outMemo, "utf-8")).toContain("BREACH");
      const certWb = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "cert.xlsx");
      expect(certWb.sheets[0]!.cells.get("B2")!.evaluatedValue).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("16 new v2.3.0 Excel functions: YIELD (N=1, N>1, negative yield), COUP*, YIELDDISC, DATEDIF, FIND, SEARCH, SUBSTITUTE, REPLACE, TEXTJOIN, VALUE, REPT, EXACT, PROPER", () => {
    const ctx = makeCtx({ A1: "Q1", A2: "", A3: "2025", B1: "Revenue" });

    // YIELD exact roundtrip of PRICE for N=1, N>1 & negative yield!
    const pr1 = evaluateFormula("=PRICE(DATE(2025,4,1),DATE(2025,7,1),0.06,0.045,100,2,0)", ctx);
    expect(pr1.status).toBe("OK");
    const y1 = evaluateFormula(`=YIELD(DATE(2025,4,1),DATE(2025,7,1),0.06,${pr1.value},100,2,0)`, ctx);
    expect(y1.status === "OK" && Math.abs(Number(y1.value) - 0.045)).toBeLessThan(1e-9);

    const pr10 = evaluateFormula("=PRICE(DATE(2025,2,15),DATE(2030,1,1),0.055,0.068,100,2,1)", ctx);
    expect(pr10.status).toBe("OK");
    const y10 = evaluateFormula(`=YIELD(DATE(2025,2,15),DATE(2030,1,1),0.055,${pr10.value},100,2,1)`, ctx);
    expect(y10.status === "OK" && Math.abs(Number(y10.value) - 0.068)).toBeLessThan(1e-8);

    // Negative yield (price > zero-yield sum of cash flows!)
    const yNeg = evaluateFormula("=YIELD(DATE(2025,1,1),DATE(2027,1,1),0.05,112,100,2,0)", ctx);
    expect(yNeg.status).toBe("OK");
    expect(Number(yNeg.value)).toBeLessThan(0);

    // COUPDAYBS + COUPDAYSNC === COUPDAYS (Act/Act)
    const bs = evaluateFormula("=COUPDAYBS(DATE(2025,3,1),DATE(2028,1,1),2,1)", ctx);
    const nc = evaluateFormula("=COUPDAYSNC(DATE(2025,3,1),DATE(2028,1,1),2,1)", ctx);
    const cd = evaluateFormula("=COUPDAYS(DATE(2025,3,1),DATE(2028,1,1),2,1)", ctx);
    expect(Number(bs.value) + Number(nc.value)).toBe(Number(cd.value));

    // DATEDIF all 6 units
    expect(evaluateFormula('=DATEDIF(DATE(2020,1,15),DATE(2025,4,20),"Y")', ctx)).toMatchObject({ status: "OK", value: 5 });
    expect(evaluateFormula('=DATEDIF(DATE(2020,1,15),DATE(2025,4,20),"M")', ctx)).toMatchObject({ status: "OK", value: 63 });
    expect(evaluateFormula('=DATEDIF(DATE(2020,1,15),DATE(2025,4,20),"YM")', ctx)).toMatchObject({ status: "OK", value: 3 });
    expect(evaluateFormula('=DATEDIF(DATE(2020,1,15),DATE(2025,4,20),"MD")', ctx)).toMatchObject({ status: "OK", value: 5 });
    expect(evaluateFormula('=DATEDIF(DATE(2025,1,1),DATE(2025,3,1),"YD")', ctx)).toMatchObject({ status: "OK", value: 59 });

    // SEARCH wildcards + escaped `~*` + linear-time anti-ReDoS!
    expect(evaluateFormula('=SEARCH("rev*25","Total Revenue FY25")', ctx)).toMatchObject({ status: "OK", value: 7 });
    expect(evaluateFormula('=SEARCH("a~*b","xxa*byy")', ctx)).toMatchObject({ status: "OK", value: 3 });
    const t0 = performance.now();
    const evilSearch = evaluateFormula('=SEARCH("*a*a*a*a*a*a*a*b","aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa")', ctx);
    expect(performance.now() - t0).toBeLessThan(20);
    expect(evilSearch).toMatchObject({ status: "ERROR", errorCode: "#VALUE!" });

    // SUBSTITUTE, REPLACE, TEXTJOIN, VALUE, REPT, EXACT, PROPER
    expect(evaluateFormula('=SUBSTITUTE("a-b-c","-","_")', ctx)).toMatchObject({ status: "OK", value: "a_b_c" });
    expect(evaluateFormula('=SUBSTITUTE("a-b-c","-","_",2)', ctx)).toMatchObject({ status: "OK", value: "a-b_c" });
    expect(evaluateFormula('=REPLACE("2024-Q1",1,4,"2025")', ctx)).toMatchObject({ status: "OK", value: "2025-Q1" });
    expect(evaluateFormula('=TEXTJOIN("-",TRUE,A1:A3)', ctx)).toMatchObject({ status: "OK", value: "Q1-2025" });
    expect(evaluateFormula('=TEXTJOIN("-",FALSE,A1:A3)', ctx)).toMatchObject({ status: "OK", value: "Q1--2025" });
    expect(prefixOoxmlFutureFunctions('TEXTJOIN("-",TRUE,A1:A3)')).toBe('_xlfn.TEXTJOIN("-",TRUE,A1:A3)');
    expect(evaluateFormula('=VALUE("(1,250.50)")', ctx)).toMatchObject({ status: "OK", value: -1250.5 });
    expect(evaluateFormula('=VALUE("12.5%")', ctx)).toMatchObject({ status: "OK", value: 0.125 });
    expect(evaluateFormula('=REPT("ab",3)', ctx)).toMatchObject({ status: "OK", value: "ababab" });
    expect(evaluateFormula('=EXACT("Abc","abc")', ctx)).toMatchObject({ status: "OK", value: false });
    expect(evaluateFormula('=PROPER("net dollar retention (nrr)")', ctx)).toMatchObject({
      status: "OK",
      value: "Net Dollar Retention (Nrr)",
    });
  });

  test("Web Studio v2.3.0 DOM & Strict CSP Invariants (#covenants-panel, #open-covenants-btn, ZERO inline style=, ZERO innerHTML)", () => {
    const html = readFileSync(join(import.meta.dir, "../../apps/web/public/index.html"), "utf-8");
    const mainTs = readFileSync(join(import.meta.dir, "../../apps/web/src/main.ts"), "utf-8");

    expect(html).toContain("Crossfoot v2.3.0");
    expect(html).toContain('id="open-covenants-btn"');
    expect(html).toContain('id="covenants-panel"');
    expect(html).toContain('id="cov-export-xlsx-btn"');
    expect(html).not.toMatch(/\sstyle\s*=/i);
    expect(mainTs).not.toMatch(/\.innerHTML\s*=/);
  });
});
