import { describe, expect, test } from "bun:test";
import {
  runConvertibleDebtAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportConvertibleDebtAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot Round 43 Red-Team Regression Suite (RT43-01 .. RT43-22)", () => {
  test("RT43-01: Mixed monetary/exact-share scaling & row-level unit label never pollutes sheetScale", async () => {
    const rawSharesWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "RawShares",
          rows: [
            ["ASC 470-20 Convertible Notes (USD in millions)", "FY 2025"],
            ["Convertible Notes Principal Face Value", 500],
            ["Conversion Price", 100],
            ["If-Converted Conversion Shares", 5_000_000], // Exact shares!
            ["After-Tax Interest Add-Back", 8],
            ["Net Income Available to Common", 400],
            ["Adjusted Diluted Net Income", 408],
            ["Basic Weighted-Average Shares", 100_000_000],
            ["Adjusted Diluted Shares", 105_000_000],
            ["Basic EPS", 4.0],
            ["If-Converted Diluted EPS", 3.89],
          ],
        },
      ]),
      "raw_shares.xlsx",
    );
    const r1 = runConvertibleDebtAudit({ xlsxModel: rawSharesWb });
    expect(r1.overallStatus).toBe("PASS");
    expect(r1.warnings.some((w) => w.includes("exact shares"))).toBe(true);

    // Row 4 "(in millions)" under "(USD in thousands)" banner must NOT hijack sheetScale!
    const rowScaleWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "RowScale",
          rows: [
            ["ASC 470-20 Convertible Notes (USD in thousands)", "FY 2025"],
            ["Convertible Notes Principal Face Value", 500_000], // $500M in thousands!
            ["Conversion Price", 100],
            ["Conversion Shares (in millions)", 5], // 5M shares!
            ["After-Tax Interest Add-Back", 8_000],
            ["Net Income Available to Common", 400_000],
            ["Adjusted Diluted Net Income", 408_000],
            ["Basic Weighted-Average Shares (in millions)", 100],
            ["Adjusted Diluted Shares (in millions)", 105],
            ["If-Converted Diluted EPS", 3.89],
          ],
        },
      ]),
      "row_scale.xlsx",
    );
    const r2 = runConvertibleDebtAudit({ xlsxModel: rowScaleWb });
    expect(r2.overallStatus).toBe("PASS");
  });

  test("RT43-02 & RT43-03: ASU 2020-06 Instrument C (Cash-Par / Net Share Settlement) & ASC 260-10-45-18 Anti-Dilution Sequencing", async () => {
    // RT43-02: Instrument C — principal settled in cash ($0 interest add-back), spread shares only!
    const instC = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "InstrumentC_Conv",
          rows: [
            ["ASU 2020-06 Instrument C Net Share Settlement Convertible Notes (USD in millions except per share)", "FY 2025"],
            ["Convertible Notes Principal Face Value", 500],
            ["Conversion Price", 100],
            ["Current Stock Price", 125], // Spread shares = 5M * (125-100)/125 = 1M!
            ["If-Converted Conversion Shares", 1],
            ["Pre-Tax Convertible Interest Expense", 10],
            ["Statutory Tax Rate", 0.2],
            ["After-Tax Interest Add-Back", 0], // Instrument C = $0 add-back!
            ["Net Income Available to Common", 400],
            ["Adjusted Diluted Net Income", 400],
            ["Basic Weighted-Average Shares", 100],
            ["Adjusted Diluted Shares", 101],
            ["If-Converted Diluted EPS", 3.96],
          ],
        },
      ]),
      "inst_c.xlsx",
    );
    const r1 = runConvertibleDebtAudit({ xlsxModel: instC });
    expect(r1.failCount).toBe(0);
    expect(r1.checks.some((c) => c.accountKey === "CONV_SHARES" && c.status === "PASS")).toBe(true);
    expect(r1.checks.some((c) => c.accountKey === "AFTER_TAX_INT" && c.status === "PASS")).toBe(true);

    // RT43-03: ASC 260-10-45-18 sequencing — RSUs (25M, $0 impact) drop EPS from $1.00 to $0.80 BEFORE testing convertible (Incr EPS = $0.90 > $0.80 -> ANTI-DILUTIVE!)
    const seqWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "SeqAntiDil",
          rows: [
            ["ASC 470-20 / ASC 260-10-45-18 Sequencing (USD in millions except per share)", "FY 2025"],
            ["Convertible Notes Principal Face Value", 500],
            ["Conversion Price", 50],
            ["If-Converted Conversion Shares", 10],
            ["After-Tax Interest Add-Back", 9], // Incr EPS = $0.90 (dilutive vs Basic $1.00, ANTI-DILUTIVE vs post-RSU $0.80!)
            ["Net Income Available to Common", 100],
            ["Adjusted Diluted Net Income", 100], // Properly excludes convertible!
            ["Basic Weighted-Average Shares", 100],
            ["Other Dilutive Shares", 25], // Post-RSU baseline EPS = 100 / 125 = $0.80
            ["Adjusted Diluted Shares", 125], // Properly excludes convertible!
            ["Basic EPS", 1.0],
            ["If-Converted Diluted EPS", 0.8],
          ],
        },
      ]),
      "seq_antidil.xlsx",
    );
    const r2 = runConvertibleDebtAudit({ xlsxModel: seqWb });
    expect(r2.failCount).toBe(0);
    expect(r2.checks.some((c) => c.title.includes("Anti-Dilutive Numerator Exclusion Proof") && c.status === "PASS")).toBe(true);
    expect(r2.checks.some((c) => c.title.includes("Anti-Dilutive Share Exclusion Proof") && c.status === "PASS")).toBe(true);
  });

  test("RT43-04, RT43-10 & RT43-11: BASIC_EPS typo proof cannot disable anti-dilution guard, #DIV/0! NI_COMMON guards branch & Deal-Room keeps independent ANTIDILUTION_CAP CRITICAL", async () => {
    // RT43-04: Basic EPS typo ($99.00 vs $4.00) MUST FAIL!
    const badBasic = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "BadBasicEps",
          rows: [
            ["ASC 470-20 Convertibles (USD in millions except per share)", "FY 2025"],
            ["If-Converted Conversion Shares", 5],
            ["After-Tax Interest Add-Back", 8],
            ["Net Income Available to Common", 400],
            ["Adjusted Diluted Net Income", 408],
            ["Basic Weighted-Average Shares", 100],
            ["Adjusted Diluted Shares", 105],
            ["Basic EPS", 99.0], // Typo!
            ["If-Converted Diluted EPS", 3.89],
          ],
        },
      ]),
      "bad_basic.xlsx",
    );
    const r1 = runConvertibleDebtAudit({ xlsxModel: badBasic });
    expect(r1.checks.some((c) => c.accountKey === "BASIC_EPS" && c.status === "FAIL")).toBe(true);

    // RT43-10: Error on NI_COMMON must NOT cause false ADJ_DILUTED_SHARES FAIL!
    const errNi = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "ErrNiCommon",
          rows: [
            ["ASC 470-20 Convertibles (USD in millions except per share)", "FY 2025"],
            ["If-Converted Conversion Shares", 5],
            ["Net Income Available to Common", { formula: "=1/0" }],
            ["Basic Weighted-Average Shares", 100],
            ["Adjusted Diluted Shares", 100],
          ],
        },
      ]),
      "err_ni.xlsx",
    );
    const r2 = runConvertibleDebtAudit({ xlsxModel: errNi });
    expect(r2.checks.some((c) => c.kind === "CONV_EVAL_ERROR" && c.status === "FAIL")).toBe(true);
    expect(r2.checks.some((c) => c.accountKey === "ADJ_DILUTED_SHARES")).toBe(false);

    // RT43-11: Deal-Room preserves independent ANTIDILUTION_CAP breach as CRITICAL when DILUTED_EPS itself broke!
    const indepCap = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "IndepCap",
          rows: [
            ["ASC 470-20 Convertibles (USD in millions except per share)", "FY 2025"],
            ["If-Converted Conversion Shares", 5],
            ["After-Tax Interest Add-Back", 20], // Anti-dilutive ($4 > $1)
            ["Net Income Available to Common", 50],
            ["Adjusted Diluted Net Income", 51], // $1M break
            ["Basic Weighted-Average Shares", 50],
            ["Adjusted Diluted Shares", 50],
            ["Basic EPS", 1.0],
            ["If-Converted Diluted EPS", 1.5], // Independent $0.48 break above 51/50=1.02 AND exceeds cap $1.00!
          ],
        },
      ]),
      "indep_cap.xlsx",
    );
    const dr = runExecutiveDiligenceSuite({ xlsxModel: indepCap });
    const capFlag = dr.redFlags.find((f) => f.pillar === "CONVERTIBLE_ASC470" && f.title.includes("Exceeds Basic EPS"));
    expect(capFlag).toBeDefined();
    expect(capFlag!.priority).toBe("CRITICAL");
  });

  test("RT43-05 & RT43-15: LEGACY.TINV / TINV / T.INV.2T reject booleans with #VALUE! & IMCOTH_ADD handles tiny finite inputs without underflow", () => {
    const evalF = (f: string) =>
      evaluateFormula(f, {
        currentSheet: "F",
        getCellValue: () => ({ status: "OK" as const, value: null }),
      });

    expect(evalF("=LEGACY.TINV(TRUE,10)").errorCode).toBe("#VALUE!");
    expect(evalF("=LEGACY.TINV(0.05,TRUE)").errorCode).toBe("#VALUE!");
    expect(evalF("=TINV(TRUE,10)").errorCode).toBe("#VALUE!");
    expect(evalF("=T.INV.2T(FALSE,10)").errorCode).toBe("#VALUE!");

    // RT43-15: Tiny finite complex inputs to IMCOTH_ADD
    expect(evalF('=IMCOTH_ADD("0")').errorCode).toBe("#NUM!");
    const tinyRe = evalF('=IMREAL(IMCOTH_ADD("1e-200+0i"))');
    expect(tinyRe.status).toBe("OK");
    expect(Number(tinyRe.value)).toBeCloseTo(1e200, -190);
    const tinyIm = evalF('=IMAGINARY(IMCOTH_ADD("0+1e-200i"))');
    expect(tinyIm.status).toBe("OK");
    expect(Number(tinyIm.value)).toBeCloseTo(-1e200, -190);
  });

  test("RT43-06..RT43-09, RT43-12..RT43-14, RT43-18..RT43-20: 10-K coupon labels, €100K par ratio, multi-tranche Notes due 2028/2030, domain guards, 1.2% prem & 4-dec export", async () => {
    const multiTranche = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "MultiTranche_10K",
          rows: [
            ["ASC 470-20 Convertible Notes (EUR in millions except per share)", "0.75% Notes due 2028", "1.25% Notes due 2030"],
            ["0.75% Convertible Senior Notes due 2028 Principal", 500, 300],
            ["Conversion Price", 100, 150],
            ["Conversion ratio (shares per €100,000)", 1000, 666.6667], // RT43-08 Eurobond €100K par!
            ["If-Converted Conversion Shares", 5, 2],
            ["Reference Stock Price", 98.8142, 120],
            ["Initial Conversion Premium", 1.2, 25], // RT43-14 unformatted 1.2% vs 25%!
            ["1.5% Interest expense on convertible senior notes", 10, 6], // RT43-06 inline coupon prefix!
            ["Statutory Tax Rate", 20, 20],
            ["After-Tax Interest Add-Back", 8, 4.8],
            ["Net income (loss) attributable to common stockholders", 400, 400], // RT43-07!
            ["Adjusted Diluted Net Income", 408, 404.8],
            ["Basic Weighted-Average Shares", 100, 100],
            ["Weighted-average diluted shares", 105, 102], // RT43-07!
            ["If-Converted Diluted EPS", 3.89, 3.97],
          ],
        },
      ]),
      "multi_tranche.xlsx",
    );
    const rep = runConvertibleDebtAudit({ xlsxModel: multiTranche });
    expect(rep.metrics.periodCount).toBe(2); // Both tranches audited (RT43-09)!
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.latestConversionPriceCurrency).toBe("EUR"); // RT43-18!

    // RT43-20: conversionRatio preserved with full precision in XLSX export (not truncated to 2 decimals!)
    const expWb = await parseXlsxBytes(exportConvertibleDebtAuditXlsx(rep), "exp_rt43.xlsx");
    const sched = expWb.sheets.find((s) => s.name === "_Crossfoot_ConvDebt_Sched")!;
    expect(sched.cells.get("F5")!.cachedValue).toBeCloseTo(666.6667, 4);

    // RT43-13: Domain guards (Tax Rate > 100%, Negative Stock Price, Cap <= Strike, Negative Induced Conversion)
    const domainBad = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "DomainGuards",
          rows: [
            ["ASC 470-20 Domain Traps (USD in millions except per share)", "FY 2025"],
            ["Convertible Notes Principal Face Value", 500],
            ["Conversion Price", 100],
            ["Current Stock Price", -50],
            ["Capped Call Cap Price", 90], // <= Strike 100!
            ["Pre-Tax Convertible Interest Expense", 10],
            ["Statutory Tax Rate", { value: 1.5, styleIdx: 4 }], // 150.00% Excel percent format!
            ["After-Tax Interest Add-Back", -5],
            ["Fair Value of Total Consideration Transferred", 500],
            ["Fair Value of Securities Issuable Under Original Terms", 520],
            ["Induced Conversion Expense", -20], // Extinguishment, not negative induced conv!
          ],
        },
      ]),
      "domain_bad.xlsx",
    );
    const drRep = runConvertibleDebtAudit({ xlsxModel: domainBad });
    expect(drRep.checks.some((c) => c.accountKey === "STOCK_PRICE_DOMAIN" && c.status === "FAIL")).toBe(true);
    expect(drRep.checks.some((c) => c.accountKey === "CAPPED_CALL_CAP_DOMAIN" && c.status === "FAIL")).toBe(true);
    expect(drRep.checks.some((c) => c.accountKey === "TAX_RATE_DOMAIN" && c.status === "FAIL")).toBe(true);
    expect(drRep.checks.some((c) => c.title.includes("Extinguishment Guard") && c.status === "FAIL")).toBe(true);

    // RT43-12: Monetary --materiality 500000 must NOT suppress a 100K-share CONV_SHARES break!
    const shareMat = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "ShareMat",
          rows: [
            ["ASC 470-20 Share Materiality (USD in millions)", "FY 2025"],
            ["Convertible Notes Principal Face Value", 500],
            ["Conversion Price", 100],
            ["If-Converted Conversion Shares", 5.1], // 100K share break ($10M equity!)
          ],
        },
      ]),
      "share_mat.xlsx",
    );
    const smRep = runConvertibleDebtAudit({ xlsxModel: shareMat }, { materiality: 500_000 });
    expect(smRep.checks.some((c) => c.accountKey === "CONV_SHARES" && c.status === "FAIL")).toBe(true);
  });
});
