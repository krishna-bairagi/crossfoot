import { describe, expect, test } from "bun:test";
import {
  buildEquityAuditMemoMarkdown,
  runEquityAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportEquityAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot Round 39 Red-Team Regression Suite (RT39-01 .. RT39-18)", () => {
  test("RT39-01: bannerText does NOT hijack AOCI / Treasury Stock ($) rollforwards & explicit labels always beat section hints", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Share_Rollforward",
          rows: [
            ["ASC 505 Retained Earnings, Treasury & Share Rollforward (USD in millions)", "FY 2024", "FY 2025"],
            ["Common Shares", "", ""],
            ["Beginning Retained Earnings", 600, 710],
            ["Net Income", 150, 180],
            ["Dividends Declared", -40, -45],
            ["Ending Retained Earnings", 710, 845],
            ["Beginning AOCI", -20, -8],
            ["Net Other Comprehensive Income", 999, 15], // Deliberate $987M AOCI fraud in FY 2024!
            ["Ending AOCI", -8, 7],
            ["Cash Summary", "", ""], // Unrecognized header resets secHint!
            ["Beginning Treasury Stock", -80, -130],
            ["Share Repurchases ($)", -50, -60],
            ["Ending Treasury Stock", -130, -190],
          ],
        },
      ]),
      "rt39_01.xlsx",
    );
    const rep = runEquityAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.some((c) => c.title.includes("AOCI Rollforward Break (FY 2024)") && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.title.includes("ASC 505-30 Treasury Stock Rollforward (FY 2024)") && c.status === "PASS")).toBe(true);
    expect(rep.schedule[0]!.begRetainedEarnings).toBe(600e6);
    expect(rep.schedule[0]!.begSharesOutstanding).toBeUndefined();
    expect(rep.schedule[0]!.endSharesOutstanding).toBeUndefined();
  });

  test("RT39-02 & RT39-11: Two-total-column 10-K matrix (Parent Subtotal + NCI + Total Equity) & standalone 'Total' header PASS cleanly", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Equity_10K_NCI",
          rows: [
            ["ASC 505 Statement of Stockholders' Equity (USD in millions)", "", "", "", "", "", "", ""],
            [
              "Activity",
              "Common Stock",
              "APIC",
              "Retained Earnings",
              "AOCI",
              "Total Stockholders' Equity",
              "Non-Controlling Interests",
              "Total Equity",
            ],
            ["Balance as of December 31, 2023", 10, 490, 500, 0, 1000, 100, 1100],
            ["Net Income", 0, 0, 120, 0, 120, 20, 140],
            ["Balance as of December 31, 2024", 10, 490, 620, 0, 1120, 120, 1240],
          ],
        },
        {
          name: "Apple_Style_Total",
          rows: [
            ["Consolidated Statement of Shareholders' Equity (USD in millions)", "", "", ""],
            ["Activity", "Common Stock", "Retained Earnings", "Total"],
            ["Beginning Balance", 100, 200, 300],
            ["Net Income", 0, 50, 50],
            ["Ending Balance", 100, 250, 350],
          ],
        },
      ]),
      "rt39_02.xlsx",
    );
    const rep = runEquityAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.checks.some((c) => c.title.includes("Parent Equity Subtotal Proof") && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.title.includes("Parent Equity + NCI = Total Equity") && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.sheet === "Apple_Style_Total" && c.kind === "EQ_HORIZONTAL_PROOF" && c.status === "PASS")).toBe(true);
  });

  test("RT39-03: Path A skips subtotal rows (Total Comprehensive Income) and audits Opening Balance As Previously Reported -> Adoption Adj -> As Adjusted", async () => {
    const wbClean = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Equity_Subtotal_Adopt",
          rows: [
            ["ASC 505 Statement of Stockholders' Equity (USD in millions)", "", "", "", ""],
            ["Activity", "Common Stock", "Retained Earnings", "AOCI", "Total Equity"],
            ["Opening Balance, as previously reported", 10, 500, -10, 500],
            ["ASC 842 Adoption Adjustment", 0, 5, 0, 5],
            ["Opening Balance, as adjusted", 10, 505, -10, 505],
            ["Net Income", 0, 100, 0, 100],
            ["Other Comprehensive Income", 0, 0, 15, 15],
            ["Total Comprehensive Income", 0, 100, 15, 115], // Subtotal row — MUST NOT be double-counted!
            ["Ending Balance", 10, 605, 5, 620],
          ],
        },
      ]),
      "rt39_03_clean.xlsx",
    );
    const cleanRep = runEquityAudit({ xlsxModel: wbClean });
    expect(cleanRep.overallStatus).toBe("PASS");
    expect(cleanRep.failCount).toBe(0);

    // Bogus ASC 842 Adoption Adjustment (999 vs +5) MUST FAIL!
    const wbBroken = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Equity_Adopt_Break",
          rows: [
            ["ASC 505 Statement of Stockholders' Equity (USD in millions)", "", "", "", ""],
            ["Activity", "Common Stock", "Retained Earnings", "AOCI", "Total Equity"],
            ["Opening Balance, as previously reported", 10, 500, -10, 500],
            ["ASC 842 Adoption Adjustment", 0, 999, 0, 999],
            ["Opening Balance, as adjusted", 10, 505, -10, 505],
          ],
        },
      ]),
      "rt39_03_broken.xlsx",
    );
    const brokenRep = runEquityAudit({ xlsxModel: wbBroken });
    expect(brokenRep.overallStatus).toBe("FAIL");
    expect(brokenRep.checks.some((c) => c.kind === "EQ_VERTICAL_ROLLFORWARD_PROOF" && c.status === "FAIL")).toBe(true);
  });

  test("RT39-04: Path A handles Shares column with '$0.01 par value', 2-row stacked headers, and consistent positive Treasury Stock contra-equity", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Stacked_Header_PosTreasury",
          rows: [
            ["ASC 505 Statement of Stockholders' Equity (USD in millions)", "", "", "", "", ""],
            ["Activity", "Common Stock", "", "Retained Earnings", "Treasury Stock", "Total Stockholders' Equity"],
            ["", "Shares ($0.01 par value)", "Amount", "", "", ""],
            ["Beginning Balance", 100, 500, 600, 100, 1000], // Positive Treasury cost (100) subtracted: 500 + 600 - 100 = 1000!
            ["Share Repurchases", -2, 0, 0, 50, -50], // +50 Treasury cost -> -50 Total Equity!
            ["Ending Balance", 98, 500, 600, 150, 950], // 500 + 600 - 150 = 950!
          ],
        },
      ]),
      "rt39_04.xlsx",
    );
    const rep = runEquityAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.checks.some((c) => c.kind === "EQ_HORIZONTAL_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "EQ_VERTICAL_ROLLFORWARD_PROOF" && c.status === "PASS")).toBe(true);
  });

  test("RT39-05 & RT39-06: 'Common stock ($0.10 par value)' is COMMON_STOCK_DOLLARS (not PAR_VALUE), and mixed '(shares in thousands)' / '(in 000s)' scales reconcile cleanly", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Mixed_Scale_Par",
          rows: [
            ["ASC 505 Share Rollforward ($ in millions, shares in thousands)", "FY 2025"],
            ["Common stock ($0.10 par value)", 11],
            ["Par Value per Share ($)", 0.1],
            ["Common Shares Issued (shares in thousands)", 110000],
            ["Treasury Shares (in 000s)", 10000],
            ["Common Shares Outstanding (in 000s)", 100000],
          ],
        },
      ]),
      "rt39_05_06.xlsx",
    );
    const rep = runEquityAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.schedule[0]!.commonStockDollars).toBe(11e6);
    expect(rep.schedule[0]!.parValuePerShare).toBe(0.1);
    expect(rep.schedule[0]!.sharesIssued).toBe(110_000_000);
    expect(rep.schedule[0]!.treasuryShares).toBe(10_000_000);
    expect(rep.checks.some((c) => c.title.includes("Common Stock Par Value Proof") && c.status === "PASS")).toBe(true);
  });

  test("RT39-07 & RT39-08: Deal-Room Pillar 20 isolates RE/AOCI/Treasury cascade keys, cascades Path A/Path B typos, and warns (not CRITICAL) on 0.5c avg-price rounding", async () => {
    // 1. Account key isolation: RE FY24 breaks (exp=900, act=800), RE FY25 beg=710 (INDEPENDENT break!), AOCI FY24 breaks (exp=710, act=720).
    //    AOCI MUST NOT falsely suppress RE FY25 carryforward break!
    const wbIso = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Key_Iso",
          rows: [
            ["ASC 505 Retained Earnings Rollforward (USD in millions)", "FY 2024", "FY 2025"],
            ["Beginning Retained Earnings", 800, 710],
            ["Net Income", 100, 50],
            ["Ending Retained Earnings", 800, 760], // FY24 exp=900 != 800; FY25 beg=710 != 800 AND != 900 (independent!)
            ["Beginning AOCI", 700, 720],
            ["Net Other Comprehensive Income", 10, 5],
            ["Ending AOCI", 720, 725], // FY24 AOCI exp=710 != 720
          ],
        },
      ]),
      "rt39_07.xlsx",
    );
    const drIso = runExecutiveDiligenceSuite({ xlsxModel: wbIso });
    const eqFlagsIso = drIso.redFlags.filter((f) => f.pillar === "EQUITY_ASC505");
    const carryFlag = eqFlagsIso.find((f) => f.title.includes("Retained Earnings Opening Carryforward Break"));
    expect(carryFlag).toBeDefined();
    expect(carryFlag!.priority).toBe("CRITICAL"); // NOT falsely downgraded to HIGH by AOCI's 710!

    // 2. Single typo in Path A matrix Total Equity cell cascades Vertical Break to HIGH (only 1 CRITICAL!) + half-cent avg buyback rounding emits WARNING!
    const wbCascade = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Single_Typo_Matrix",
          rows: [
            ["ASC 505 Statement of Stockholders' Equity (USD in millions)", "", "", ""],
            ["Activity", "Common Stock", "Retained Earnings", "Total Stockholders' Equity"],
            ["Beginning Balance", 100, 200, 300],
            ["Net Income", 0, 100, 105], // Single typo on Total cell (+5)!
            ["Ending Balance", 100, 300, 400],
          ],
        },
        {
          name: "Rounding_Buyback",
          rows: [
            ["ASC 505 Share Rollforward (USD in millions)", "FY 2025"],
            ["Share Repurchases ($)", -166.67],
            ["Shares Repurchased in Period (M)", 10],
            ["Average Repurchase Price ($)", 16.67], // 10M * $16.67 = $166.70M vs $166.67M (diff $0.03M <= 0.5c * 10M = $0.05M -> WARNING!)
          ],
        },
      ]),
      "rt39_08.xlsx",
    );
    const drCascade = runExecutiveDiligenceSuite({ xlsxModel: wbCascade });
    const critFlags = drCascade.redFlags.filter((f) => f.pillar === "EQUITY_ASC505" && f.priority === "CRITICAL");
    const highFlags = drCascade.redFlags.filter((f) => f.pillar === "EQUITY_ASC505" && f.priority === "HIGH");
    expect(critFlags.length).toBe(1); // Only the horizontal root typo is CRITICAL!
    expect(highFlags.length).toBe(1); // Vertical Total Equity break cascaded to HIGH!
    expect(drCascade.redFlags.some((f) => f.title.includes("Share Repurchase Cost Rounding Watch") && f.priority === "MEDIUM")).toBe(true);
  });

  test("RT39-09, RT39-10 & RT39-11: Positive Treasury full retirement to $0, Treasury/AOCI carryforwards, Dividends Receivable exclusion, additive splits & Path B below Row 15", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Combined_Eq_Below15",
          rows: [
            ["ASC 505 Statement of Stockholders' Equity (USD in millions)", "", "", ""],
            ["Activity", "Common Stock", "Retained Earnings", "Total Equity"],
            ["Beginning Balance", 10, 100, 110],
            ["Net Income", 0, 20, 20],
            ["Ending Balance", 10, 120, 130],
            ...Array.from({ length: 12 }, () => ["", "", "", ""]), // Push Path B below Row 15!
            ["Supplementary Schedule", "FY 2024", "FY 2025", ""],
            ["Beginning Retained Earnings", 600, 710, ""],
            ["Net Income", 150, 180, ""],
            ["Common Dividends Declared", -30, -35, ""],
            ["Preferred Dividends Declared", -10, -10, ""], // Additive dividends!
            ["Dividends Receivable", 5, 6, ""], // MUST NOT be deducted from RE!
            ["Ending Retained Earnings", 710, 845, ""],
            ["Beginning Treasury Stock", 80, 0, ""],
            ["Treasury Stock Retirements", -80, 0, ""], // Positive basis full retirement to $0!
            ["Ending Treasury Stock", 0, 0, ""],
            ["Ending Total Equity", 1127, 1257, ""],
          ],
        },
      ]),
      "rt39_09_10_11.xlsx",
    );
    const rep = runEquityAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.metrics.periodCount).toBe(2);
    expect(rep.metrics.latestEndTotalEquity).toBe(1257e6);
    expect(rep.checks.some((c) => c.title.includes("ASC 505-30 Treasury Stock Rollforward (FY 2024)") && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.title.includes("Treasury Stock Opening Carryforward") && c.status === "PASS")).toBe(true);
  });

  test("RT39-12 & RT39-13: NETWORKDAYS_ADD/WORKDAY_ADD dynamic holiday matrices, ARRAYFORMULA broadcast & ACCRINT_ADD firstInt < issue #NUM!", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Dates",
          rows: [
            [45721, 45722, 45723], // 2025-03-05, 2025-03-06, 2025-03-07
          ],
        },
      ]),
      "rt39_12.xlsx",
    );
    const sh = wb.sheets[0]!;
    const evalF = (f: string) =>
      evaluateFormula(f, {
        currentSheet: "Dates",
        getCellValue: (_s, col, row) => {
          const c = sh.cells.get(`${String.fromCharCode(64 + col)}${row}`);
          const v = c?.evaluatedValue ?? c?.cachedValue ?? null;
          return { status: "OK" as const, value: typeof v === "number" || typeof v === "string" ? v : null };
        },
      });

    // Dynamic holiday matrix via OFFSET (3 holidays inside 10 business days -> 7, NOT 9!)
    expect(evalF("=NETWORKDAYS_ADD(DATE(2025,3,3),DATE(2025,3,14),OFFSET(A1,0,0,1,3))").value).toBe(7);
    expect(evalF("=WORKDAY_ADD(DATE(2025,3,3),3,OFFSET(A1,0,0,1,3))").value).toBe(45727); // Mar 3 + 3 workdays skipping Mar 5,6,7 -> Mar 11 (45727)!

    // ARRAYFORMULA 2-arg broadcast for NETWORKDAYS_ADD & WORKDAY_ADD!
    const ndArr = evalF("=ARRAYFORMULA(NETWORKDAYS_ADD(A1:C1, A1:C1+7))");
    expect(ndArr.status).toBe("OK");
    expect(ndArr.matrix).toEqual([[6, 6, 6]]);
    const wdArr = evalF("=ARRAYFORMULA(WORKDAY_ADD(A1:C1, 2))");
    expect(wdArr.status).toBe("OK");
    expect(wdArr.matrix).toEqual([[45723, 45726, 45727]]);

    // RT39-13: ACCRINT_ADD firstInt < issue returns #NUM!
    const badAcc = evalF("=ACCRINT_ADD(DATE(2025,5,1),DATE(2025,1,1),DATE(2025,7,1),0.08,1000,2,0)");
    expect(badAcc.status).toBe("ERROR");
    expect(badAcc.errorCode).toBe("#NUM!");
  });

  test("RT39-14, RT39-15, RT39-16 & RT39-17: Multi-currency memo accuracy, Balance Sheet non-activation, 4-decimal parValuePerShare numFmt, mdCell control strip & engagementPeriod", async () => {
    // 1. Balance Sheet with negative equity MUST NOT false-activate Path B!
    const bsOnly = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Balance_Sheet",
          rows: [
            ["Consolidated Balance Sheet — Stockholders' Equity Section (USD in millions)", "FY 2025"],
            ["Cash and Cash Equivalents", 100],
            ["Total Stockholders' Equity", -50],
          ],
        },
      ]),
      "neg_bs.xlsx",
    );
    expect(runEquityAudit({ xlsxModel: bsOnly }).overallStatus).toBe("INCOMPLETE");

    // 2. Multi-currency memo + HK$ detection + parValuePerShare 4-decimal format + control-char strip + --period!
    const multiCcy = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "EU_Equity",
          rows: [
            ["ASC 505 Retained Earnings Rollforward (EUR in millions)", "FY 2024"],
            ["Beginning Retained Earnings", 100],
            ["Net Income", 20],
            ["Ending Retained Earnings", 120],
          ],
        },
        {
          name: "US_Equity",
          rows: [
            ["ASC 505 Retained Earnings Rollforward (USD in millions)", "FY 2025"],
            ["Beginning Retained Earnings", 200],
            ["Net Income", 50],
            ["Ending Retained Earnings", 250],
            ["Par Value per Share ($)", 0.001],
            ["Common Shares Issued (M)", 100],
            ["Common Stock ($)", 0.1],
          ],
        },
      ]),
      "multi_ccy.xlsx",
    );
    const rep = runEquityAudit({ xlsxModel: multiCcy });
    expect(rep.metrics.latestEndRetainedEarnings).toBe(250e6);
    expect(rep.metrics.latestEndRetainedEarningsCurrency).toBe("USD");
    const memo = buildEquityAuditMemoMarkdown(rep, {
      clientName: "Acme\x1b[31m Corp",
      engagementPeriod: "FY 2025",
    });
    expect(memo).toContain("Latest Ending Retained Earnings:** $250.00M"); // USD $, NOT EUR €!
    expect(memo).toContain("**Period:** FY 2025");
    expect(memo).not.toContain("\x1b");

    // RT39-15: exportEquityAuditXlsx uses 4-decimal numFmt for parValuePerShare (no truncation of 0.001 -> 0.00!)
    const expBytes = exportEquityAuditXlsx(rep);
    const expModel = await parseXlsxBytes(expBytes, "exp_rt39.xlsx");
    const sched = expModel.sheets.find((s) => s.name === "_Crossfoot_Equity_Sched")!;
    const parCell = sched.cells.get("S5")!; // Row 5 is US_Equity FY 2025
    expect(parCell.cachedValue).toBeCloseTo(0.001, 6);
    expect(parCell.numFmt).toContain("0.0000");
  });
});
