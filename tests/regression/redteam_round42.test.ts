import { describe, expect, test } from "bun:test";
import {
  runDiscontinuedOpsAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportDiscontinuedOpsAuditXlsx,
  findVolatileFunctionsInFormula,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot Round 42 Red-Team Regression Suite (RT42-01 .. RT42-22)", () => {
  test("RT42-01: DISC_TAX_BRIDGE rejects inverted tax signs (expense added to gain & benefit subtracted from loss) without peeking at discNet", async () => {
    const invertedExp = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "TaxSignExp",
          rows: [
            ["ASC 205-20 Discontinued Operations (USD in millions)", "FY 2025"],
            ["Pre-Tax Income from Discontinued Operations", 50],
            ["Income Tax Expense on Discontinued Operations", 12],
            ["Income from Discontinued Operations, Net of Tax", 62], // WRONG: tax expense added to gain!
          ],
        },
      ]),
      "tax_inv_exp.xlsx",
    );
    const r1 = runDiscontinuedOpsAudit({ xlsxModel: invertedExp });
    expect(r1.overallStatus).toBe("FAIL");
    expect(r1.checks.some((c) => c.accountKey === "DISC_TAX_BRIDGE" && c.status === "FAIL" && Math.abs((c.expectedValue ?? 0) - 38e6) < 1)).toBe(true);

    const invertedBen = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "TaxSignBen",
          rows: [
            ["ASC 205-20 Discontinued Operations (USD in millions)", "FY 2025"],
            ["Pre-Tax Loss from Discontinued Operations", -40],
            ["Income Tax Benefit on Discontinued Operations", 10],
            ["Loss from Discontinued Operations, Net of Tax", -50], // WRONG: tax benefit subtracted from loss!
          ],
        },
      ]),
      "tax_inv_ben.xlsx",
    );
    const r2 = runDiscontinuedOpsAudit({ xlsxModel: invertedBen });
    expect(r2.overallStatus).toBe("FAIL");
    expect(r2.checks.some((c) => c.accountKey === "DISC_TAX_BRIDGE" && c.status === "FAIL" && Math.abs((c.expectedValue ?? 0) - -30e6) < 1)).toBe(true);

    // Valid mixed "Income tax expense (benefit)" across profit & loss periods!
    const validMixed = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "TaxMixedValid",
          rows: [
            ["ASC 205-20 Discontinued Operations (USD in millions)", "FY 2024", "FY 2025"],
            ["Pre-Tax Income from Discontinued Operations", 50, -40],
            ["Income Tax Expense (Benefit) on Discontinued Operations", 12, -10],
            ["Income from Discontinued Operations, Net of Tax", 38, -30],
          ],
        },
      ]),
      "tax_mixed_valid.xlsx",
    );
    const r3 = runDiscontinuedOpsAudit({ xlsxModel: validMixed });
    expect(r3.overallStatus).toBe("PASS");
  });

  test("RT42-02 & RT42-11: HFS_LOWER_OF_CV_FVLCTS derives net (Assets - Liabilities) instead of gross Assets, and unrelated cell errors never hide HFS breaks", async () => {
    const netNoRow = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "HFS_NetDerived",
          rows: [
            ["ASC 360-10-45 Disposal Group Held for Sale (USD in millions)", "FY 2025"],
            ["Total Assets Held for Sale", 180],
            ["Total Liabilities Held for Sale", 60],
            ["Carrying Value Before HFS Write-Down", 120],
            ["Fair Value Less Costs to Sell", 110], // Net CV = 180 - 60 = 120 > FVLCTS 110 -> missing write-down of 10M (NOT 70M!)
          ],
        },
      ]),
      "hfs_net_derived.xlsx",
    );
    const r1 = runDiscontinuedOpsAudit({ xlsxModel: netNoRow });
    const chk = r1.checks.find((c) => c.accountKey === "HFS_LOWER_OF_CV_FVLCTS")!;
    expect(chk.status).toBe("FAIL");
    expect(chk.actualValue).toBe(120e6);
    expect(chk.expectedValue).toBe(110e6);

    // RT42-11: An error on unused HFS_FAIR_VALUE must NOT suppress an illegal write-up when HFS_FVLCTS and HFS_REPORTED_CV are valid!
    const errOnUnused = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "HFS_UnusedErr",
          rows: [
            ["ASC 360-10-45 HFS Valuation (USD in millions)", "FY 2025"],
            ["Carrying Value Before HFS Write-Down", 100],
            ["Fair Value of Disposal Group", { formula: "=1/0" }],
            ["Fair Value Less Costs to Sell", 120],
            ["Reported HFS Carrying Value", 120], // Illegal write-up above CV 100!
          ],
        },
      ]),
      "hfs_unused_err.xlsx",
    );
    const r2 = runDiscontinuedOpsAudit({ xlsxModel: errOnUnused });
    expect(r2.checks.some((c) => c.kind === "DISC_OPS_EVAL_ERROR" && c.status === "FAIL")).toBe(true);
    expect(r2.checks.some((c) => c.title.includes("Illegal HFS Write-Up") && c.status === "FAIL")).toBe(true);
  });

  test("RT42-03 & RT42-04: Net-liability disposal gain preserves negative CV & valid HFS impairment recovery/reversal passes (capped at FVLCTS)", async () => {
    const netLiab = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "NetLiabDisposal",
          rows: [
            ["ASC 205-20 Carve-Out Disposal (USD in millions)", "FY 2025"],
            ["Gross Sale Proceeds", 100],
            ["Transaction Costs", 5],
            ["Net Carrying Value of Assets Disposed", -20], // Net liability disposal group!
            ["Pre-Tax Gain on Disposal", 115], // 100 - 5 - (-20) = 115!
          ],
        },
      ]),
      "net_liab_disp.xlsx",
    );
    const r1 = runDiscontinuedOpsAudit({ xlsxModel: netLiab });
    expect(r1.overallStatus).toBe("PASS");

    const hfsRec = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "HFS_Recovery",
          rows: [
            ["ASC 360-10-35-40 HFS Subsequent Recovery (USD in millions)", "FY 2025"],
            ["Carrying Value Before HFS Write-Down", 100],
            ["Fair Value Less Costs to Sell", 110],
            ["HFS Impairment Loss", -5], // Reversal of prior write-down!
            ["Reported HFS Carrying Value", 105],
          ],
        },
      ]),
      "hfs_rec.xlsx",
    );
    const r2 = runDiscontinuedOpsAudit({ xlsxModel: hfsRec });
    expect(r2.overallStatus).toBe("PASS");

    const dedicatedRec = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "HFS_DedicatedRec",
          rows: [
            ["IFRS 5.21 HFS Impairment Reversal (EUR in millions)", "FY 2025"],
            ["Prior Carrying Value", 100],
            ["Fair Value Less Costs to Sell", 112],
            ["Reversal of Prior HFS Impairment", 8],
            ["Reported HFS Carrying Value", 108],
          ],
        },
      ]),
      "hfs_ded_rec.xlsx",
    );
    expect(runDiscontinuedOpsAudit({ xlsxModel: dedicatedRec }).overallStatus).toBe("PASS");
  });

  test("RT42-05, RT42-06, RT42-13 & RT42-14: RANDBETWEEN_ADD volatile & overflow guard, boolean rejection on T-Bill/Bond fns, ARRAYFORMULA broadcasts", async () => {
    expect(findVolatileFunctionsInFormula("=RANDBETWEEN_ADD(1,10)")).toContain("RANDBETWEEN_ADD");

    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Arr650",
          rows: [
            ["10+0i", 10, 0.04],
            ["100+0i", 10, 0.05],
          ],
        },
      ]),
      "arr650.xlsx",
    );
    const sh = wb.sheets[0]!;
    const evalF = (f: string) =>
      evaluateFormula(f, {
        currentSheet: "Arr650",
        getCellValue: (_s, col, row) => {
          const c = sh.cells.get(`${String.fromCharCode(64 + col)}${row}`);
          return { status: "OK" as const, value: (c?.evaluatedValue ?? c?.cachedValue ?? null) as string | number | null };
        },
      });

    // RT42-06: Overflow guard
    expect(evalF("=RANDBETWEEN_ADD(-1E308,1E308)").errorCode).toBe("#NUM!");

    // RT42-13: Strict boolean rejection
    expect(evalF("=TBILLEQ_ADD(TRUE,DATE(1900,1,10),0.05)").errorCode).toBe("#VALUE!");
    expect(evalF("=TBILLEQ_ADD(DATE(2025,2,1),DATE(2025,5,2),TRUE)").errorCode).toBe("#VALUE!");
    expect(evalF("=YIELD_ADD(DATE(2025,1,1),DATE(2035,1,1),TRUE,100,100,2,0)").errorCode).toBe("#VALUE!");
    expect(evalF("=YIELDDISC_ADD(DATE(2025,1,1),DATE(2025,7,1),TRUE,100,0)").errorCode).toBe("#VALUE!");
    expect(evalF("=PRICEMAT_ADD(DATE(2025,3,1),DATE(2025,9,1),DATE(2025,1,1),0.05,FALSE,0)").errorCode).toBe("#VALUE!");

    // RT42-14: ARRAYFORMULA broadcasts for IMLOG_ADD (1-arg and 2-arg) & TBILLPRICE_ADD!
    const imLog1 = evalF("=ARRAYFORMULA(IMLOG_ADD(A1:A2))");
    expect(imLog1.status).toBe("OK");
    expect(imLog1.matrix?.length).toBe(2);
    expect(imLog1.matrix?.[0]?.[0]).toBe("1");
    expect(imLog1.matrix?.[1]?.[0]).toBe("2");

    const imLog2 = evalF("=ARRAYFORMULA(IMLOG_ADD(A1:A2,B1:B2))");
    expect(imLog2.status).toBe("OK");
    expect(imLog2.matrix?.length).toBe(2);

    const tbArr = evalF("=ARRAYFORMULA(TBILLPRICE_ADD(DATE(2025,2,1),DATE(2025,5,2),C1:C2))");
    expect(tbArr.status).toBe("OK");
    expect(tbArr.matrix?.length).toBe(2);
    expect(Number(tbArr.matrix?.[0]?.[0])).toBeCloseTo(99, 8);
    expect(Number(tbArr.matrix?.[1]?.[0])).toBeCloseTo(98.75, 8);

    // RT42-20/21: TBILLEQ dsm > 182 quadratic branch + IMAGINARY(IMTAN/IMSINH/IMCOSH)
    expect(Number(evalF("=TBILLEQ_ADD(DATE(2025,1,1),DATE(2025,7,3),0.05)").value)).toBeCloseTo(0.0520128354682795, 8);
    expect(Number(evalF('=IMAGINARY(IMTAN_ADD("1+1i"))').value)).toBeCloseTo(Math.sinh(2) / (Math.cos(2) + Math.cosh(2)), 8);
    expect(Number(evalF('=IMAGINARY(IMSINH_ADD("1+2i"))').value)).toBeCloseTo(Math.cosh(1) * Math.sin(2), 8);
    expect(Number(evalF('=IMAGINARY(IMCOSH_ADD("1+2i"))').value)).toBeCloseTo(Math.sinh(1) * Math.sin(2), 8);
  });

  test("RT42-07: Deal-Room algebraic cascading preserves independent $50M breaks & cascades HFS_NET_ASSETS -> HFS_LOWER_OF_CV_FVLCTS", async () => {
    const indep = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "IndepBreaks",
          rows: [
            ["ASC 205-20 Discontinued Operations (USD in millions)", "FY 2025"],
            ["Income from Continuing Operations", 100],
            ["Pre-Tax Income from Discontinued Operations", 10],
            ["Gross Sale Proceeds", 100],
            ["Net Carrying Value of Assets Disposed", 80],
            ["Pre-Tax Gain on Disposal", 21], // $1M break (expected 20)
            ["Income Tax Expense on Discontinued Operations", -5],
            ["Income from Discontinued Operations, Net of Tax", 26],
            ["Consolidated Net Income", 176], // Independent $50M break (expected 126)!
            ["Carrying Value Before HFS Write-Down", 100],
            ["Fair Value of Disposal Group", 125],
            ["Estimated Costs to Sell", 5],
            ["Fair Value Less Costs to Sell", 121], // $1M FVLCTS break
            ["Reported HFS Carrying Value", 150], // Independent $50M illegal write-up above CV 100!
          ],
        },
      ]),
      "indep_breaks.xlsx",
    );
    const dr1 = runExecutiveDiligenceSuite({ xlsxModel: indep });
    const discFlags1 = dr1.redFlags.filter((f) => f.pillar === "DISC_OPS_ASC205");
    // ALL 4 breaks are independent -> ALL 4 remain CRITICAL!
    expect(discFlags1.filter((f) => f.priority === "CRITICAL").length).toBe(4);

    // Single broken HFS_NET_ASSETS cascading into HFS_LOWER_OF_CV_FVLCTS -> ONLY 1 CRITICAL!
    const cascNet = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "CascHfsNet",
          rows: [
            ["ASC 360-10-45 HFS (USD in millions)", "FY 2025"],
            ["Total Assets Held for Sale", 180],
            ["Total Liabilities Held for Sale", 60],
            ["Net Assets Held for Sale", 130], // $10M break (expected 120)
            ["Carrying Value Before HFS Write-Down", 120],
            ["Fair Value Less Costs to Sell", 120],
          ],
        },
      ]),
      "casc_hfs_net.xlsx",
    );
    const dr2 = runExecutiveDiligenceSuite({ xlsxModel: cascNet });
    const discFlags2 = dr2.redFlags.filter((f) => f.pillar === "DISC_OPS_ASC205");
    expect(discFlags2.filter((f) => f.priority === "CRITICAL").length).toBe(1);
    expect(discFlags2.filter((f) => f.priority === "HIGH").length).toBe(1);
  });

  test("RT42-08, RT42-09, RT42-10, RT42-12, RT42-15..RT42-19: SEC 10-K/IFRS 5 labels, component/CTA protection, #GETTING_DATA, exact $0.01 EPS tol, 0-NI watch, dup cols & 29-col export", async () => {
    const sec10k = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "SEC_10K_DiscOps",
          rows: [
            ["", ""],
            ["", ""],
            ["", ""],
            ["", ""],
            ["ASC 205-20 Carve-Out Schedule (USD in millions)", ""], // Row 5 banner (RT42-15!)
            ["Line Item", "FY 2025"],
            ["Income from Continuing Operations", 100],
            ["Loss before income taxes from discontinued operations", -40],
            ["Loss on disposal of discontinued operations, net of tax", -15], // Must NOT steal DISC_NET!
            ["Income tax (provision) benefit related to discontinued operations", 5],
            ["Income from discontinued operations, net of tax", -15], // (-40 + 20 disposal gain) + 5 tax benefit = -15!
            ["Consolidated Net Income ($M)", 85],
            ["Basic EPS - Continuing Operations", 4.2],
            ["Basic EPS - Discontinued Operations", 0.22],
            ["Basic EPS - Consolidated Total", 4.43], // 1-cent rounding PASS!
            ["Diluted EPS - Continuing Operations", 0.1],
            ["Diluted EPS - Discontinued Operations", 0.2],
            ["Diluted EPS - Consolidated Total", 0.32], // Exact $0.02 break -> deterministic FAIL (RT42-12)!
            ["Assets held for sale - Cash", 20], // Component row must NOT steal HFS_ASSETS (RT42-09)!
            ["Total assets of discontinued operations held for sale", 180],
            ["Liabilities held for sale - Accounts payable", 15],
            ["Total liabilities of discontinued operations held for sale", 60],
            ["Net Assets Held for Sale", 120],
            ["Carrying value of assets held for sale before write-down", 130],
            ["Impairment of assets held for sale", 10],
            ["Cumulative translation adjustment", 45], // Ordinary AOCI CTA must NOT steal CTA_RECLASSIFIED!
            ["Gross Sale Proceeds", 100],
            ["Net Carrying Value of Assets Disposed", 80],
            ["Pre-Tax Gain on Disposal", 20],
          ],
        },
      ]),
      "sec10k.xlsx",
    );
    const rep = runDiscontinuedOpsAudit({ xlsxModel: sec10k });
    expect(rep.checks.some((c) => c.accountKey === "INCOME_BRIDGE" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "DISC_TAX_BRIDGE" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "BASIC_EPS" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "DILUTED_EPS" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "HFS_NET_ASSETS" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "HFS_IMPAIRMENT_BRIDGE" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "DISPOSAL_GAIN" && c.status === "PASS")).toBe(true);

    // RT42-19: Export includes all EPS + HFS Impairment + HFS Recovery columns!
    const expWb = await parseXlsxBytes(exportDiscontinuedOpsAuditXlsx(rep), "exp_rt42.xlsx");
    const sched = expWb.sheets.find((s) => s.name === "_Crossfoot_DiscOps_Sched")!;
    const headers = Array.from(sched.cells.values())
      .filter((c) => c.row === 3)
      .map((c) => String(c.cachedValue ?? ""));
    expect(headers).toContain("Basic EPS Total");
    expect(headers).toContain("Diluted EPS Total");
    expect(headers).toContain("HFS Impairment");
    expect(headers).toContain("HFS Recovery");

    // RT42-10 (#GETTING_DATA) + RT42-16 (Consol NI = 0 complete offset) + RT42-17 (duplicate period headers)
    const edgeWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "EdgeCases",
          rows: [
            ["ASC 205-20 Edge Cases (USD in millions)", "FY 2025", "FY 2025"],
            ["Income from Continuing Operations", 100, 100],
            ["Income from Discontinued Operations, Net of Tax", -100, "#GETTING_DATA"],
            ["Consolidated Net Income", 0, 100],
          ],
        },
      ]),
      "edge_rt42.xlsx",
    );
    const edgeRep = runDiscontinuedOpsAudit({ xlsxModel: edgeWb });
    expect(edgeRep.warnings.some((w) => w.includes("duplicate period column"))).toBe(true);
    expect(edgeRep.checks.some((c) => c.kind === "DISC_OPS_QUALITY_WATCH" && c.title.includes("Complete Earnings Offset"))).toBe(true);
    expect(edgeRep.checks.some((c) => c.kind === "DISC_OPS_EVAL_ERROR" && c.formattedActual === "#GETTING_DATA")).toBe(true);
  });
});
