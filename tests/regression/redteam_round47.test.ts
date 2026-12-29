import { describe, expect, test } from "bun:test";
import {
  runExecutiveDiligenceSuite,
  runGovGrantsAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportGovGrantsAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot Round 47 Red-Team Regression Suite (RT47-01 .. RT47-12)", () => {
  test("RT47-01 & RT47-12: Exact BigInt/Decimal ROUNDBANK (|num|*10^d >= 1e21, 17 sig-figs, extreme digits, -0), ARRAYFORMULA broadcast, inverted FORMULA range & strict boolean/arity guards", () => {
    const evalF = (f: string) =>
      evaluateFormula(f, {
        currentSheet: "RT47",
        getCellValue: (_sheet, col, row) => {
          const vals: Record<string, number> = {
            "1,1": 2.5,
            "1,2": 3.5,
            "2,1": 5,
            "2,2": 6,
          };
          return { status: "OK" as const, value: vals[`${col},${row}`] ?? null };
        },
        getCellFormula: (_sheet, col, row) => {
          if (col === 1 && row === 1) return "=SUM(B1:B3)";
          if (col === 2 && row === 5) return "=PI()";
          return undefined;
        },
      });

    // RT47-01: High magnitude, high precision, extreme negative digits, binary FP traps & no -0!
    expect(Number(evalF("=ROUNDBANK(1e21, 0)").value)).toBe(1e21);
    expect(Number(evalF("=ROUNDBANK(1.5, 21)").value)).toBe(1.5);
    expect(Number(evalF("=ROUNDBANK(1.5, 22)").value)).toBe(1.5);
    expect(Number(evalF("=ROUNDBANK(123, 20)").value)).toBe(123);
    expect(Number(evalF("=ROUNDBANK(0.5, 300)").value)).toBe(0.5);
    expect(Number(evalF("=ROUNDBANK(1e200, 150)").value)).toBe(1e200);
    expect(Number(evalF("=ROUNDBANK(2.5e305, -305)").value)).toBe(2e305);
    expect(Number(evalF("=ROUNDBANK(1.499999999999999, 0)").value)).toBe(1);
    expect(Number(evalF("=ROUNDBANK(2.500000000000001, 0)").value)).toBe(3);
    expect(Number(evalF("=ROUNDBANK(12345678901234568, 0)").value)).toBe(12345678901234568);
    expect(Number(evalF("=ROUNDBANK(2.675, 2)").value)).toBeCloseTo(2.68, 12);
    expect(Object.is(evalF("=ROUNDBANK(-0.5, 0)").value, 0)).toBe(true);

    // RT47-12: ARRAYFORMULA unary broadcast for GAMMA.LN & 1-arg ROUNDBANK
    const rbArr = evalF("=ARRAYFORMULA(ROUNDBANK(A1:A2))");
    expect(rbArr.matrix).toEqual([[2], [4]]);
    const glArr = evalF("=ARRAYFORMULA(GAMMA.LN(B1:B2))");
    expect(glArr.matrix?.length).toBe(2);
    expect(Number(glArr.matrix![0]![0])).toBeCloseTo(Math.log(24), 10);
    expect(Number(glArr.matrix![1]![0])).toBeCloseTo(Math.log(120), 10);

    // RT47-12: Inverted range FORMULA(B5:A1) resolves top-left A1!
    expect(evalF("=FORMULA(B5:A1)").value).toBe("=SUM(B1:B3)");

    // RT47-12: Strict boolean & arity guards
    expect(evalF("=GAMMA.LN(TRUE)").errorCode).toBe("#VALUE!");
    expect(evalF("=CHISQ.DIST.LT(4, TRUE)").errorCode).toBe("#VALUE!");
    expect(evalF("=CHISQ.DIST.LT(TRUE, 2)").errorCode).toBe("#VALUE!");
    expect(evalF("=DAYS_ADD(TRUE, 0)").errorCode).toBe("#VALUE!");
    expect(evalF("=DAYS_ADD(45000, 44990, 999)").errorCode).toBe("#VALUE!");
    expect(evalF("=EFFECTIVE(TRUE, 2)").errorCode).toBe("#VALUE!");
    expect(evalF("=EFFECTIVE(0.06, TRUE)").errorCode).toBe("#VALUE!");
    expect(evalF("=EFFECTIVE_ADD(0.06, TRUE)").errorCode).toBe("#VALUE!");
    expect(evalF('=EUROCONVERT_ADD(TRUE,"DEM","EUR")').errorCode).toBe("#VALUE!");
  });

  test("RT47-02, RT47-03, RT47-04, RT47-08, RT47-09: Deferred Grant Amortization precedence, US$/CA$/CNY currency detection, independent clawback exposure, SEC/IFRS/IPCEI labels & strict headerRow banner", async () => {
    // RT47-02 + RT47-03 + RT47-08: "Amortization of Deferred Government Grants" + "US$ in millions" + multiple recognition rows summed!
    const b1 = buildCleanXlsxBytes([
      {
        name: "CHIPS_Grants",
        rows: [
          ["ASC 832 Government Grants (US$ in millions)", "FY 2025"],
          ["Beginning Deferred Government Grants", 100],
          ["Cash Grants Received", 50],
          ["Amortization of Deferred Government Grants", 20],
          ["Reduction of R&D Expense from Government Grants", 10],
          ["Ending Deferred Government Grants", 120],
        ],
      },
    ]);
    const m1 = await parseXlsxBytes(b1, "rt47_1.xlsx");
    const r1 = runGovGrantsAudit({ xlsxModel: m1 });
    expect(r1.overallStatus).toBe("PASS");
    expect(r1.currency).toBe("USD"); // NOT SGD!
    expect(r1.failCount).toBe(0);

    // RT47-03: CA$ -> CAD, CNY -> CNY, IPCEI -> IAS 20!
    const bCa = buildCleanXlsxBytes([
      {
        name: "SR_ED",
        rows: [
          ["SR&ED Government Grants (CA$ in millions)", "FY 2025"],
          ["Beginning Deferred Government Grants", 10],
          ["Government Grants Deferred During Period", 5],
          ["Amortization of Government Grants", 3],
          ["Ending Deferred Government Grants", 12],
        ],
      },
    ]);
    const rCa = runGovGrantsAudit({ xlsxModel: await parseXlsxBytes(bCa, "ca.xlsx") });
    expect(rCa.overallStatus).toBe("PASS");
    expect(rCa.currency).toBe("CAD"); // NOT AUD!

    const bIpcei = buildCleanXlsxBytes([
      {
        name: "IPCEI_Grants",
        rows: [
          ["European IPCEI Government Grants (CNY in millions)", "FY 2025"],
          ["Beginning Deferred Government Grants", 100],
          ["Government Grants Deferred During Period", 40],
          ["Grant Offset to Depreciation", 20],
          ["Ending Deferred Government Grants", 120],
        ],
      },
    ]);
    const rIpcei = runGovGrantsAudit({ xlsxModel: await parseXlsxBytes(bIpcei, "ipcei.xlsx") });
    expect(rIpcei.overallStatus).toBe("PASS");
    expect(rIpcei.currency).toBe("CNY");
    expect(rIpcei.metrics.standardLabel).toBe("IAS 20");

    // RT47-04: Both small repayment ($1M) AND huge clawback exposure ($150M = 75%) emit independent AMBER watches!
    const bClaw = buildCleanXlsxBytes([
      {
        name: "Clawback_Test",
        rows: [
          ["ASC 832 Grants (USD in millions)", "FY 2025"],
          ["Beginning Deferred Government Grants", 200],
          ["Government Grants Deferred During Period", 20],
          ["Government Grant Income Recognized", 19],
          ["Grant Repayment Clawback", 1],
          ["Ending Deferred Government Grants", 200],
          ["Grant Clawback Exposure", 150],
        ],
      },
    ]);
    const rClaw = runGovGrantsAudit({ xlsxModel: await parseXlsxBytes(bClaw, "claw.xlsx") });
    expect(rClaw.checks.some((c) => c.accountKey === "GRANT_CLAWBACK_EVENT_WATCH")).toBe(true);
    expect(rClaw.checks.some((c) => c.accountKey === "GRANT_CLAWBACK_EXPOSURE_WATCH")).toBe(true);

    // RT47-09: Row-level EUR note in data row MUST NOT poison sheet-level USD currency!
    const bBanner = buildCleanXlsxBytes([
      {
        name: "Banner_Test",
        rows: [
          ["ASC 832 Grants (USD in millions)", "FY 2025"],
          ["Beginning Deferred Government Grants", 100],
          ["Government Grants Deferred (EUR memo ref)", 50],
          ["Government Grant Income Recognized", 30],
          ["Ending Deferred Government Grants", 120],
        ],
      },
    ]);
    const rBanner = runGovGrantsAudit({ xlsxModel: await parseXlsxBytes(bBanner, "banner.xlsx") });
    expect(rBanner.currency).toBe("USD");
    expect(rBanner.overallStatus).toBe("PASS");
  });

  test("RT47-05, RT47-06, RT47-07, RT47-10, RT47-11: Net Cash Proceeds, Section-Aware FX Translation, Negative Grant Income XLSX %, Domain/Polarity/Reverse-Chronological & Deal-Room Cascade", async () => {
    // RT47-05: Net Cash Proceeds does NOT double-count broker fees!
    const bNet = buildCleanXlsxBytes([
      {
        name: "IRA_Net_Proceeds",
        rows: [
          ["IRC §6418 Transferable Tax Credits (USD in millions)", "FY 2025"],
          ["Sale of Transferable Tax Credits", 100],
          ["Net Cash Proceeds from Sale of Tax Credits", 91],
          ["Tax Credit Transfer Broker Fees", 2],
          ["Loss on Sale of Tax Credits", 9],
        ],
      },
    ]);
    const rNet = runGovGrantsAudit({ xlsxModel: await parseXlsxBytes(bNet, "net.xlsx") });
    expect(rNet.overallStatus).toBe("PASS");
    expect(rNet.failCount).toBe(0);

    // RT47-06: Dual-schedule FX Translation routes cleanly to DEF and REC sections!
    const bFx = buildCleanXlsxBytes([
      {
        name: "Dual_FX",
        rows: [
          ["IAS 20 Government Grants (EUR in millions)", "FY 2025"],
          ["Beginning Deferred Government Grants", 100],
          ["Government Grants Deferred During Period", 40],
          ["Government Grant Income Recognized", -20],
          ["FX Translation", 5],
          ["Ending Deferred Government Grants", 125],
          ["Beginning Government Grant Receivable", 30],
          ["Government Grants Awarded", 50],
          ["Grants Received in Cash", 30],
          ["FX Translation", 3],
          ["Ending Government Grant Receivable", 53],
          ["Operating Income", 100],
        ],
      },
    ]);
    const rFx = runGovGrantsAudit({ xlsxModel: await parseXlsxBytes(bFx, "dualfx.xlsx") });
    expect(rFx.overallStatus).toBe("PASS");
    expect(rFx.failCount).toBe(0);

    // RT47-07: Negative grantIncomeRecognized (-20) still populates Grant % Operating Income (20%) in exported XLSX!
    const expBytes = exportGovGrantsAuditXlsx(rFx);
    const expModel = await parseXlsxBytes(expBytes, "exp_fx.xlsx");
    const schedSheet = expModel.sheets.find((s) => s.name === "_Crossfoot_GovGrants_Sched")!;
    const y4 = schedSheet.cells.get("Y4");
    expect(Number(y4?.evaluatedValue ?? y4?.cachedValue)).toBeCloseTo(0.2, 6);

    // RT47-10: Single-period negative Loss on plain "Loss on Sale" FAILS; reverse-chronological carryforward break CAUGHT; Offset > Cost caught even when Net < 0; Broker Fees > Face caught!
    const bBad = buildCleanXlsxBytes([
      {
        name: "RT47_10_Checks",
        rows: [
          ["ASC 832 Grants & IRA §45X Credits (USD in millions)", "FY 2025", "FY 2024"],
          ["Beginning Deferred Government Grants", 999, 100], // Reverse-chrono break: FY24 End=120 != FY25 Beg=999!
          ["Government Grants Deferred During Period", 10, 50],
          ["Government Grant Income Recognized", 10, 30],
          ["Ending Deferred Government Grants", 999, 120],
          ["Gross Grant-Funded Asset Cost", 100, 100],
          ["Capital Grant Asset Offset", 120, 20],
          ["Net Grant-Funded Asset Carrying Cost", -20, 80], // Offset > Cost MUST fire even though Net < 0!
          ["Face Value of Tax Credits Sold", 100, 100],
          ["Cash Proceeds from Tax Credit Sales", 93, 93],
          ["Tax Credit Transfer Broker Fees", 120, 2], // Fees > Face MUST fail!
          ["Loss on Sale of Tax Credits", -9, 9],
        ],
      },
    ]);
    const rBad = runGovGrantsAudit({ xlsxModel: await parseXlsxBytes(bBad, "bad.xlsx") });
    expect(rBad.checks.some((c) => c.accountKey === "GRANT_DEF_CARRYFORWARD" && c.status === "FAIL")).toBe(true);
    expect(rBad.checks.some((c) => c.accountKey === "GRANT_OFFSET_EXCEEDS_COST" && c.status === "FAIL")).toBe(true);
    expect(rBad.checks.some((c) => c.accountKey === "TAX_CREDIT_FEES_EXCEED_FACE" && c.status === "FAIL")).toBe(true);

    // RT47-11: Deal-Room cascades TAX_CREDIT_PROCEEDS_EXCEEDS_FACE -> floored TAX_CREDIT_TRANSFER_LOSS (0) -> 76/100 (NOT 52/100)!
    const bCasc = buildCleanXlsxBytes([
      {
        name: "Casc_Test",
        rows: [
          ["IRC §6418 Tax Credits (USD in millions)", "FY 2025"],
          ["Face Value of Tax Credits Sold", 100],
          ["Cash Proceeds from Tax Credit Sales", 120],
          ["Loss on Sale of Tax Credits", 0],
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(bCasc, "casc.xlsx") });
    const ggPillar = dr.pillars.find((p) => p.id === "GOV_GRANTS_ASC832")!;
    expect(ggPillar.status).toBe("FAIL");
    expect(ggPillar.score).toBe(76);
  });
});
