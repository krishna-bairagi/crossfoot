import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import {
  buildExchangesMarketInfraAuditMemoMarkdown,
  runExchangesMarketInfraAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot Round 90 Red-Team Regression Suite (RT90-01 .. RT90-19)", () => {
  test("RT90-01, RT90-02, RT90-07, RT90-08, RT90-09: Exact Nasdaq/ICE/Cboe/CME/DB1/HKEX 10-K/20-F labels, Net Revenue before TXN_BASED_EXP, Clearing Cash isolation & Licensing OpEx guard", async () => {
    // 1. Nasdaq + ICE + Cboe Net Revenue & TXN_BASED_EXP lines
    const wbNdaq = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Nasdaq_10K",
          rows: [
            ["Nasdaq Inc. (NDAQ) ($ in millions)"],
            ["Metric", "FY 2025"],
            ["Clearing and settlement fees ($M)", 1800],
            ["Market data and information services ($M)", 1500],
            ["Fixed income and data services ($M)", 500],
            ["Regulatory fees ($M)", 200],
            ["Total Gross Revenues ($M)", 4000],
            ["Liquidity rebates ($M)", 700],
            ["Brokerage, clearance and exchange fees ($M)", 300],
            ["Revenues less transaction-based expenses ($M)", 3000],
            ["Operating costs ($M)", 1700],
            ["Operating Income ($M)", 1300],
            ["Operating Margin (%)", 1300 / 3000],
          ],
        },
      ]),
      "rt90_ndaq.xlsx",
    );
    const repN = runExchangesMarketInfraAudit({ xlsxModel: wbNdaq });
    expect(repN.overallStatus).toBe("PASS");
    expect(repN.schedule[0]!.txnBasedExp).toBe(1000e6);
    expect(repN.schedule[0]!.netRevenue).toBe(3000e6);
    expect(repN.schedule[0]!.marketDataRev).toBe(2000e6);
    expect(repN.schedule[0]!.otherRev).toBe(200e6);
    expect(repN.schedule[0]!.totalOpex).toBe(1700e6);

    // 2. ICE comma caption + Cboe "Revenues less cost of revenues" + "Routing and clearing"
    const wbIceCboe = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "ICE_Cboe",
          rows: [
            ["Intercontinental Exchange (ICE) ($ in millions)"],
            ["Metric", "FY 2025"],
            ["Transaction and clearing fees ($M)", 5000],
            ["Market data fees ($M)", 3300],
            ["Total Gross Revenues ($M)", 8300],
            ["Routing and clearing ($M)", 1800],
            ["Total revenues, less transaction-based expenses ($M)", 6500],
          ],
        },
        {
          name: "Cboe_10K",
          rows: [
            ["Cboe Global Markets ($ in millions)"],
            ["Metric", "FY 2025"],
            ["Transaction and clearing fees ($M)", 1800],
            ["Market data fees ($M)", 400],
            ["Total Gross Revenues ($M)", 2200],
            ["Cost of revenues ($M)", 660],
            ["Revenues less cost of revenues ($M)", 1540],
          ],
        },
      ]),
      "rt90_ice_cboe.xlsx",
    );
    const repIc = runExchangesMarketInfraAudit({ xlsxModel: wbIceCboe });
    expect(repIc.overallStatus).toBe("PASS");
    expect(repIc.schedule[0]!.netRevenue).toBe(6500e6);
    expect(repIc.schedule[1]!.netRevenue).toBe(1540e6);

    // 3. CME Cash held for clearing members NEVER hijacks corporate Cash, Licensing OpEx stays OpEx, Combined Safeguard Pool & DB1 Cash Collateral
    const wbCme = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "CME_DB1_CCP",
          rows: [
            ["CME Group ($ in millions)"],
            ["Metric", "FY 2025"],
            ["Clearing and transaction fees ($M)", 4300],
            ["Market data and information services ($M)", 1300],
            ["Other revenues ($M)", 400],
            ["Total Gross Revenues ($M)", 6000],
            ["Compensation and benefits ($M)", 1100],
            ["Licensing and other fee agreements ($M)", 350],
            ["Total Operating Expenses ($M)", 1450],
            ["Operating Income ($M)", 4550],
            ["Cash held for clearing members ($M)", 100000],
            ["Cash and cash equivalents ($M)", 2000],
            ["Total Corporate Debt ($M)", 3500],
            ["Net Debt ($M)", 1500],
            ["Cash collateral from clearing members ($M)", 74000],
            ["Guaranty fund contributions ($M)", 8000],
            ["Cash performance bonds and guaranty fund contributions ($M)", 82000],
          ],
        },
      ]),
      "rt90_cme.xlsx",
    );
    const repCme = runExchangesMarketInfraAudit({ xlsxModel: wbCme });
    expect(repCme.overallStatus).toBe("PASS");
    expect(repCme.schedule[0]!.otherRev).toBe(400e6);
    expect(repCme.schedule[0]!.otherOpex).toBe(350e6);
    expect(repCme.schedule[0]!.cashEquiv).toBe(2000e6);
    expect(repCme.schedule[0]!.netDebt).toBe(1500e6);
    expect(repCme.schedule[0]!.clearingMarginDeposits).toBe(74000e6);
    expect(repCme.schedule[0]!.totalSafeguardPool).toBe(82000e6);
  });

  test("RT90-03, RT90-05, RT90-06: Deal-Room Pillar 71 single-typo dedup (CLEARING_TXN_REV & DA_EXPENSE -> score 75) & NOTIONAL_VOLUME excluded from moneyTol", async () => {
    const makeRows = (ov: Record<string, number | undefined>) => {
      const base: Array<[string, number]> = [
        ["Average Daily Volume (in millions of contracts)", 27.5],
        ["Trading Days (days)", 252],
        ["Total Contracts Traded (in millions of contracts)", 6930],
        ["Average Rate per Contract ($/contract)", 0.72],
        ["Clearing and Transaction Fees ($M)", 4989.6],
        ["Market Data and Analytics Fees ($M)", 2100],
        ["Listings and Issuer Services Fees ($M)", 540],
        ["Market Technology Fees ($M)", 960.4],
        ["Other Operating Revenues ($M)", 310],
        ["Total Gross Revenues ($M)", 8900],
        ["Transaction-Based Expenses ($M)", 900],
        ["Net Revenues ($M)", 8000],
        ["Non-Transaction Revenue Mix (%)", (2100 + 540 + 960.4) / 8000],
        ["Compensation and Benefits ($M)", 1750],
        ["Technology and Communications ($M)", 750],
        ["Depreciation and Amortization ($M)", 700],
        ["Other Operating Expenses ($M)", 700],
        ["Total Operating Expenses ($M)", 3900],
        ["Operating Income ($M)", 4100],
        ["Operating Margin (%)", 4100 / 8000],
        ["Adjusted EBITDA ($M)", 4800],
        ["Adjusted EBITDA Margin (%)", 4800 / 8000],
      ];
      return [
        ["CME Group ($ in millions)"],
        ["Metric", "FY 2025"],
        ...base.map(([k, v]) => [k, ov[k] ?? v]),
      ];
    };

    for (const ov of [
      { "Clearing and Transaction Fees ($M)": 4989.6 * 1.2 },
      { "Clearing and Transaction Fees ($M)": 4989.6 * 0.8 },
      { "Depreciation and Amortization ($M)": 700 * 1.2 },
      { "Depreciation and Amortization ($M)": 700 * 0.8 },
    ]) {
      const wb = await parseXlsxBytes(buildCleanXlsxBytes([{ name: "CME_Typo", rows: makeRows(ov) }]), "typo.xlsx");
      const dr = runExecutiveDiligenceSuite({ xlsxModel: wb });
      const p = dr.pillars.find((x) => x.id === "EXCHANGES_MARKET_INFRA")!;
      expect(p.status).toBe("FAIL");
      expect(p.score).toBe(75);
    }

    // RT90-06: $500T Notional Volume does NOT inflate corporate P&L moneyTol ($100M independent EBIT break stays unmasked!)
    const wbTw = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Tradeweb_Tol",
          rows: [
            ["Tradeweb Markets (TW) ($ in millions)"],
            ["Metric", "FY 2025"],
            ["Notional Value Traded ($T)", 500],
            ["Variable Transaction Fee per Million ($/M)", "$2.50/M"], // 0.025 bps -> 500T * 0.025 bps = 1250M
            ["Trading Fees ($M)", 1250],
            ["Market Data Fees ($M)", 500],
            ["Total Gross Revenues ($M)", 1750],
            ["Transaction-Based Expenses ($M)", 150],
            ["Net Revenues ($M)", 2200], // +600M break
            ["Total Operating Expenses ($M)", 800],
            ["Operating Income ($M)", 900], // Independent +100M break vs 1600 - 800 = 800!
          ],
        },
      ]),
      "rt90_tw.xlsx",
    );
    const repTw = runExchangesMarketInfraAudit({ xlsxModel: wbTw });
    expect(repTw.schedule[0]!.moneyTol).toBeLessThan(1e8); // MUST NOT be $15B!
    const drTw = runExecutiveDiligenceSuite({ xlsxModel: wbTw });
    const pTw = drTw.pillars.find((x) => x.id === "EXCHANGES_MARKET_INFRA")!;
    expect(pTw.score).toBeLessThanOrEqual(50); // BOTH Net Rev break AND independent $100M EBIT break penalized!
  });

  test("RT90-04: LEGACY.F.INV / LEGACY.F.INV.RT / BETA.INV exact at huge df = 1e10, p = 0.5 (no 67%-200% fallback error!)", () => {
    const ctx = {
      currentSheet: "Model",
      getCellValue: () => ({ status: "OK" as const, value: null }),
    };
    const f1 = evaluateFormula("=LEGACY.F.INV(0.5,1E10,1E10)", ctx);
    expect(f1.status).toBe("OK");
    expect(Math.abs(Number(f1.value) - 1.0)).toBeLessThan(1e-6);

    const f2 = evaluateFormula("=LEGACY.F.INV.RT(0.5,1E10,1E10)", ctx);
    expect(f2.status).toBe("OK");
    expect(Math.abs(Number(f2.value) - 1.0)).toBeLessThan(1e-6);

    const f3 = evaluateFormula("=LEGACY.F.INV.RT(0.5,1E10,5E9)", ctx);
    expect(f3.status).toBe("OK");
    expect(Math.abs(Number(f3.value) - 1.0)).toBeLessThan(1e-4);

    const b1 = evaluateFormula("=BETA.INV(0.5,5E9,5E9)", ctx);
    expect(b1.status).toBe("OK");
    expect(Math.abs(Number(b1.value) - 0.5)).toBeLessThan(1e-9);
  });

  test("RT90-10, RT90-11, RT90-12, RT90-16, RT90-19: Tradeweb Notional ADV & '$2.50/M' & 42% EBIT floor, RPC cents, negative Other OpEx divestiture gain & mixed-sign CAPEX conflict", async () => {
    // 1. Tradeweb Notional ADV ($B) × Trading Days = Notional Volume + "$2.50/M" + 42% EBIT margin (no AMBER under 35% FI venue floor!)
    const wbTw = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Tradeweb_FI",
          rows: [
            ["Tradeweb Markets (TW) ($ in millions)"],
            ["Metric", "FY 2025"],
            ["Average Daily Volume ($B)", 2000],
            ["Trading Days (days)", 250],
            ["Notional Value Traded ($T)", 500],
            ["Variable Transaction Fee per Million ($/M)", "$2.50/M"],
            ["Trading Fees ($M)", 1250],
            ["Market Data Fees ($M)", 500],
            ["Total Gross Revenues ($M)", 1750],
            ["Total Operating Expenses ($M)", 1015],
            ["Operating Income ($M)", 735],
            ["Operating Margin (%)", 735 / 1750], // 42% >= 35% FI venue floor -> 0 warnings!
          ],
        },
      ]),
      "rt90_tw_fi.xlsx",
    );
    const repTw = runExchangesMarketInfraAudit({ xlsxModel: wbTw });
    expect(repTw.overallStatus).toBe("PASS");
    expect(repTw.warningCount).toBe(0);
    expect(repTw.checks.some((c) => c.accountKey === "EXCH_NOTIONAL_VOL_PROOF" && c.status === "PASS")).toBe(true);
    expect(repTw.checks.some((c) => c.accountKey === "EXCH_CAPTURE_YIELD_PROOF" && c.status === "PASS")).toBe(true);

    // 2. Inline "$2.18T" ADV routes to notionalAdv (NOT advContracts!), RPC in cents (70 cents -> $0.70), negative Other OpEx credit (-100)
    const wbMisc = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "CME_Cents_Credit",
          rows: [
            ["CME Group ($ in millions)"],
            ["Metric", "FY 2025"],
            ["Average Daily Volume", "$2.18T"],
            ["Total Contracts Traded (in millions of contracts)", 6300],
            ["Average Rate per Contract (cents)", 70],
            ["Clearing and Transaction Fees ($M)", 4410],
            ["Market Data Fees ($M)", 1590],
            ["Total Gross Revenues ($M)", 6000],
            ["Compensation and Benefits ($M)", 1200],
            ["Technology and Communications ($M)", 400],
            ["Depreciation and Amortization ($M)", 300],
            ["Other Operating Expenses ($M)", -100], // Divestiture gain / credit!
            ["Total Operating Expenses ($M)", 1800],
            ["Operating Income ($M)", 4200],
          ],
        },
      ]),
      "rt90_misc.xlsx",
    );
    const repMisc = runExchangesMarketInfraAudit({ xlsxModel: wbMisc });
    expect(repMisc.overallStatus).toBe("PASS");
    expect(repMisc.schedule[0]!.advContracts).toBeUndefined();
    expect(repMisc.schedule[0]!.notionalAdv).toBeCloseTo(2.18e12, 0);
    expect(repMisc.schedule[0]!.rpc).toBeCloseTo(0.7, 6);
    expect(repMisc.schedule[0]!.otherOpex).toBe(-100e6);

    // 3. Mixed-sign additive CAPEX emits EXCH_CAPEX_SIGN_ERR
    const wbCap = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "MixedCapex",
          rows: [
            ["Nasdaq Inc. ($ in millions)"],
            ["Metric", "FY 2025"],
            ["Clearing and Transaction Fees ($M)", 2000],
            ["Operating Cash Flow ($M)", 1000],
            ["Purchases of property and equipment ($M)", -200],
            ["Capitalized software development costs ($M)", 150],
            ["Free Cash Flow ($M)", 650],
          ],
        },
      ]),
      "rt90_capex.xlsx",
    );
    const repCap = runExchangesMarketInfraAudit({ xlsxModel: wbCap });
    expect(repCap.checks.some((c) => c.accountKey === "EXCH_CAPEX_SIGN_ERR" && c.status === "FAIL")).toBe(true);
    expect(repCap.checks.some((c) => c.accountKey === "EXCH_OCF_FCF_BRIDGE_PROOF")).toBe(false);
  });

  test("RT90-13, RT90-14, RT90-15: LSEG ADR (volume) rescued, generic Data/Software rejected, CLI --client in memo & Web Studio card routing", async () => {
    // 1. LSEG with "ADR (volume)" is NOT falsely rejected as a Hotel!
    const wbLseg = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "LSEG_GBP",
          rows: [
            ["London Stock Exchange Group (LSEG) (£ in millions)"],
            ["Metric", "FY 2025"],
            ["ADR (volume) (in millions of contracts)", 10],
            ["Clearing and Transaction Fees (£M)", 2500],
            ["Market Data Fees (£M)", 5500],
            ["Total Gross Revenues (£M)", 8000],
          ],
        },
      ]),
      "rt90_lseg.xlsx",
    );
    expect(runExchangesMarketInfraAudit({ xlsxModel: wbLseg }).overallStatus).toBe("PASS");

    // 2. Generic Data/Software company with ZERO exchange signature keys is rejected as INCOMPLETE
    const wbGen = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "GenericDataCo",
          rows: [
            ["Acme Enterprise Data Corp ($ in millions)"],
            ["Metric", "FY 2025"],
            ["Data and Analytics Fees ($M)", 600],
            ["Software and Workflow Fees ($M)", 400],
            ["Net Revenues ($M)", 1000],
          ],
        },
      ]),
      "rt90_gen.xlsx",
    );
    expect(runExchangesMarketInfraAudit({ xlsxModel: wbGen }).overallStatus).toBe("INCOMPLETE");

    // 3. RT90-14: Memo & CLI preserve --client / --prepared-by / --reviewer
    const repLseg = runExchangesMarketInfraAudit({ xlsxModel: wbLseg });
    const memo = buildExchangesMarketInfraAuditMemoMarkdown(repLseg, {
      clientName: "LSEG plc",
      preparedBy: "KB",
      reviewer: "IC",
    });
    expect(memo).toContain("LSEG plc");
    expect(memo).toContain("KB");
    expect(memo).toContain("IC");

    const dir = mkdtempSync(join(tmpdir(), "cf-rt90-"));
    try {
      const p = join(dir, "lseg.xlsx");
      const outM = join(dir, "lseg.md");
      writeFileSync(
        p,
        buildCleanXlsxBytes([
          {
            name: "LSEG_CLI",
            rows: [
              ["London Stock Exchange Group (LSEG) (£ in millions)"],
              ["Metric", "FY 2025"],
              ["Clearing and Transaction Fees (£M)", 2500],
              ["Market Data Fees (£M)", 5500],
              ["Total Gross Revenues (£M)", 8000],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        ["run", "packages/cli/src/index.ts", "exchanges", p, "--client", "LSEG plc", "--prepared-by", "KB", "--out-memo", outM],
        { encoding: "utf-8" },
      );
      expect(res.status).toBe(0);
      expect(readFileSync(outM, "utf-8")).toContain("LSEG plc");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }

    // 4. RT90-15: Web Studio Safeguard Pool currency mismatch excluded from isVolRevCcy & complete card fallback
    const mainSrc = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(mainSrc).toContain("Safeguard|Guaranty|Margin\\s+Deposit");
    expect(mainSrc).toContain("report.checks.filter((c) => !isVolRevCheck(c) && !isMarginCheck(c))");
  });
});
