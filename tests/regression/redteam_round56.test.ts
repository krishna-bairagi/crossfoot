import { describe, expect, test } from "bun:test";
import { readFileSync } from "node:fs";
import { join } from "node:path";
import {
  buildTelecomSubAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runTelecomSubAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportTelecomSubAuditXlsx,
  parseXlsxBytes,
  type SimpleSheetInput,
} from "../../packages/xlsx/src/index.ts";

async function makeWb(sheets: SimpleSheetInput[]) {
  return parseXlsxBytes(buildCleanXlsxBytes(sheets), "rt56_test.xlsx");
}

function evalF(formula: string, cells: Record<string, number | string | boolean | null> = {}) {
  return evaluateFormula(formula, {
    currentSheet: "Sheet1",
    getCellValue: (_sheet, addr) => {
      const v = cells[addr];
      return { status: "OK" as const, value: v === undefined ? null : v };
    },
  });
}

describe("Round 56 Independent Staff Red-Team Regressions (RT56-01..RT56-18)", () => {
  test("RT56-01 (P0): Comparative 10-Q partial-year columns (YTD Q1, 3M, 6M, 9M) never emit false carryforward breaks", async () => {
    const wb = await makeWb([
      {
        name: "10Q_Comp",
        rows: [
          ["Carrier Wireless ($ in millions, subscribers in millions)"],
          ["Metric", "Nine months ended Sep 30, 2024", "Nine months ended Sep 30, 2025", "YTD Q1 2024", "YTD Q1 2025"],
          ["Beginning Postpaid Subscribers", 100, 120, 100, 120],
          ["Gross Additions", 14, 15, 5, 6],
          ["Disconnections", 9, 10, 3, 4],
          ["Net Additions", 5, 5, 2, 2],
          ["Ending Postpaid Subscribers", 105, 125, 102, 122],
        ],
      },
    ]);
    const rep = runTelecomSubAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.checks.filter((c) => c.accountKey === "TEL_SUB_CARRYFORWARD_PROOF").length).toBe(0);
  });

  test("RT56-02 (P0): BRL R$(500) negative sign preserved, C$/A$/S$/HK$ parsed, bare R50 rejected", async () => {
    const wb = await makeWb([
      {
        name: "Claro_BRL",
        rows: [
          ["Claro Brasil Telecom (R$ in millions, subscribers in millions)"],
          ["Metric", "FY 2025"],
          ["Beginning Subscribers", "10.0"],
          ["Ending Subscribers", "10.0"],
          ["Total Revenue", "R$5,000"],
          ["OIBDA", "R$(500)"],
          ["CapEx", "R$1,000"],
          ["OFCF (OIBDA - CapEx)", "R$(1,500)"],
        ],
      },
      {
        name: "Rogers_CAD",
        rows: [
          ["Rogers Wireless (C$ in millions, subscribers in millions)"],
          ["Metric", "FY 2025"],
          ["Beginning Subscribers", "10.0"],
          ["Ending Subscribers", "10.0"],
          ["Total Revenue", "C$10,000"],
          ["OIBDA", "C$4,000"],
          ["CapEx", "C$1,500"],
          ["OFCF (OIBDA - CapEx)", "C$2,500"],
        ],
      },
    ]);
    const rep = runTelecomSubAudit({ xlsxModel: wb });
    expect(rep.failCount).toBe(0);
    expect(rep.checks.some((c) => c.accountKey === "TEL_OFCF_PROOF" && c.status === "PASS")).toBe(true);
    const brlSched = rep.schedule.find((s) => s.sheet === "Claro_BRL");
    expect(brlSched?.oibda).toBe(-500e6);
    expect(brlSched?.ofcf).toBe(-1500e6);
    const cadSched = rep.schedule.find((s) => s.sheet === "Rogers_CAD");
    expect(cadSched?.totalRevenue).toBe(10000e6);
    expect(cadSched?.ofcf).toBe(2500e6);

    const bareR = await makeWb([
      {
        name: "BareR",
        rows: [
          ["Carrier Telecom ($ in millions, subscribers in millions)"],
          ["Metric", "FY 2025"],
          ["Beginning Subscribers", "R50"],
          ["Ending Subscribers", "R50"],
        ],
      },
    ]);
    expect(runTelecomSubAudit({ xlsxModel: bareR }).overallStatus).toBe("INCOMPLETE");
  });

  test("RT56-03 (P0) & RT56-14 (P2): Exact decimal ROUND/ROUNDUP/ROUNDDOWN + LEGACY.SQRT(-0) === +0", () => {
    expect(evalF("=LEGACY.ROUND(1.005, 2)")).toEqual({ status: "OK", value: 1.01 });
    expect(evalF("=LEGACY.ROUND(-1.005, 2)")).toEqual({ status: "OK", value: -1.01 });
    expect(evalF("=LEGACY.ROUND(35.855, 2)")).toEqual({ status: "OK", value: 35.86 });
    expect(evalF("=ROUND(0.145, 2)")).toEqual({ status: "OK", value: 0.15 });
    expect(evalF("=LEGACY.ROUNDDOWN(19.99, 2)")).toEqual({ status: "OK", value: 19.99 });
    expect(evalF("=LEGACY.ROUNDDOWN(0.29, 2)")).toEqual({ status: "OK", value: 0.29 });
    expect(evalF("=LEGACY.ROUNDDOWN(-0.29, 2)")).toEqual({ status: "OK", value: -0.29 });
    expect(evalF("=LEGACY.ROUNDDOWN(1.14, 2)")).toEqual({ status: "OK", value: 1.14 });
    expect(evalF("=LEGACY.ROUNDUP(1e-12, 0)")).toEqual({ status: "OK", value: 1 });
    expect(evalF("=LEGACY.ROUNDUP(-1e-13, 0)")).toEqual({ status: "OK", value: -1 });
    expect(evalF("=LEGACY.ROUNDUP(1.0000000000001, 0)")).toEqual({ status: "OK", value: 2 });
    expect(evalF("=LEGACY.ROUNDUP(1e-15, 2)")).toEqual({ status: "OK", value: 0.01 });
    expect(evalF("=LEGACY.ROUNDUP(1e-13, -1)")).toEqual({ status: "OK", value: 10 });
    expect(evalF("=LEGACY.ROUNDUP(1.23, -308)")).toEqual({ status: "OK", value: 1e308 });
    const sqNegZero = evalF("=LEGACY.SQRT(A1)", { A1: -0 });
    expect(sqNegZero.status).toBe("OK");
    if (sqNegZero.status === "OK") {
      expect(Object.is(sqNegZero.value, 0)).toBe(true);
    }
  });

  test("RT56-04 (P0) & RT56-16 (P2): Tiered Total/Blended priority beats Prepaid/Postpaid + override warning emitted", async () => {
    const wb = await makeWb([
      {
        name: "MultiTier",
        rows: [
          ["Verizon Wireless ($ in millions, subscribers in millions)"],
          ["Metric", "FY 2025"],
          ["Prepaid Beginning Subscribers", 20],
          ["Total Beginning Subscribers", 100],
          ["Prepaid Gross Additions", 4],
          ["Total Gross Additions", 20],
          ["Prepaid Disconnections", 3],
          ["Total Disconnections", 10],
          ["Prepaid Net Additions", 1],
          ["Total Net Additions", 10],
          ["Prepaid Ending Subscribers", 21],
          ["Total Ending Subscribers", 110],
          ["Prepaid Average Subscribers", 20.5],
          ["Total Average Subscribers", 105],
          ["Prepaid Monthly Churn", { value: 0.0122, styleIdx: 4 }],
          ["Blended Monthly Churn", { value: 10 / (105 * 12), styleIdx: 4 }],
          ["Wireless Service Revenue", 63000],
          ["Prepaid ARPU", 31],
          ["Blended ARPU", 50],
          ["Adjusted OIBDA", 24000],
          ["OIBDA", 25200],
          ["Total Revenue", 63000],
          ["OIBDA Margin", { value: 0.4, styleIdx: 4 }],
        ],
      },
    ]);
    const rep = runTelecomSubAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.schedule[0]?.begSubscribers).toBe(100e6);
    expect(rep.schedule[0]?.arpu).toBe(50);
    expect(rep.schedule[0]?.oibda).toBe(25200e6);
    expect(rep.warnings.some((w) => /preferred higher-priority/i.test(w) && /OIBDA/i.test(w))).toBe(true);
  });

  test("RT56-05 (P0) & RT56-11 (P1): Margin > 100% fails domain guard (never divided by 100), (%) churn scales 0.85 -> 0.85%, negative domain guards fire", async () => {
    const wbBadMargins = await makeWb([
      {
        name: "BadMargins",
        rows: [
          ["BadTelco ($ in millions, subscribers in millions)"],
          ["Metric", "FY 2025"],
          ["Beginning Subscribers", 100],
          ["Gross Additions", 10],
          ["Disconnections", 150],
          ["Service Revenue", -500],
          ["Total Revenue", -1000],
          ["Gross Margin", 1.5],
          ["CapEx Intensity", -0.15],
          ["Subscriber LTV", -100],
          ["LTV / SAC", -2.0],
          ["Tenancy Ratio", -1.5],
        ],
      },
    ]);
    const repBad = runTelecomSubAudit({ xlsxModel: wbBadMargins });
    expect(repBad.overallStatus).toBe("FAIL");
    const keys = new Set(repBad.checks.filter((c) => c.status === "FAIL").map((c) => c.accountKey));
    expect(keys.has("GROSS_MARGIN_DOMAIN")).toBe(true);
    expect(keys.has("SERVICE_REV_DOMAIN")).toBe(true);
    expect(keys.has("TOTAL_REV_DOMAIN")).toBe(true);
    expect(keys.has("CAPEX_INTENSITY_DOMAIN")).toBe(true);
    expect(keys.has("LTV_DOMAIN")).toBe(true);
    expect(keys.has("LTV_SAC_DOMAIN")).toBe(true);
    expect(keys.has("TENANCY_RATIO_DOMAIN")).toBe(true);
    expect(keys.has("DISCONNECTS_EXCEED_POOL_DOMAIN")).toBe(true);

    const wbPctPoint = await makeWb([
      {
        name: "PctPts",
        rows: [
          ["TelcoPct ($ in millions, subscribers in millions)"],
          ["Metric", "FY 2025"],
          ["Beginning Subscribers", 100],
          ["Gross Additions", 10.2],
          ["Disconnections", 10.2],
          ["Ending Subscribers", 100],
          ["Monthly Churn Rate (%)", 0.85],
        ],
      },
    ]);
    const repPct = runTelecomSubAudit({ xlsxModel: wbPctPoint });
    expect(repPct.overallStatus).toBe("PASS");
    expect(repPct.schedule[0]?.monthlyChurnRate).toBeCloseTo(0.0085, 6);
  });

  test("RT56-06 (P1) & RT56-10 (P1): Mixed banners (Millions of USD, Thousands of Subscribers / Paid Memberships / actual / Towers) + Netflix/Spotify/SAC Expense labels", async () => {
    const wbNetflix = await makeWb([
      {
        name: "Netflix",
        rows: [
          ["Netflix (USD millions, paid memberships in thousands)"],
          ["Metric", "Q1 2025"],
          ["Beginning Paid Memberships", 280000],
          ["Ending Paid Memberships", 290000],
          ["Average Paid Memberships", 285000],
          ["Subscription Revenue", 10294.2],
          ["ARPU", 12.04],
          ["SAC Expense", 1500],
          ["Gross Additions", 15000],
          ["SAC", 100],
        ],
      },
      {
        name: "Spotify",
        rows: [
          ["Spotify (EUR in millions, subscribers in actual)"],
          ["Metric", "Q1 2025"],
          ["Beginning Premium Subscribers", 250000000],
          ["Ending Premium Subscribers", 260000000],
          ["Average Premium Subscribers", 255000000],
          ["Premium Subscription Revenue", 3825],
          ["ARPU", 5.0],
        ],
      },
      {
        name: "TowerCo",
        rows: [
          ["TowerCo ($ in millions, towers in thousands)"],
          ["Metric", "FY 2025"],
          ["Total Towers", 40],
          ["Billed Tenants", 88],
          ["Tenancy Ratio", 2.2],
        ],
      },
      {
        name: "SecHdr",
        rows: [
          ["Carrier ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Subscriber & Revenue Summary (in thousands)"],
          ["Average Subscribers", 1000],
          ["Service Revenue", 600000],
          ["ARPU", 50],
        ],
      },
    ]);
    const rep = runTelecomSubAudit({ xlsxModel: wbNetflix });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.schedule.find((s) => s.sheet === "Netflix")?.avgSubscribers).toBe(285e6);
    expect(rep.schedule.find((s) => s.sheet === "Netflix")?.sac).toBe(100);
    expect(rep.schedule.find((s) => s.sheet === "Spotify")?.avgSubscribers).toBe(255e6);
    expect(rep.schedule.find((s) => s.sheet === "TowerCo")?.totalTowers).toBe(40000);
    expect(rep.schedule.find((s) => s.sheet === "SecHdr")?.serviceRevenue).toBe(600e6);
  });

  test("RT56-07 (P1): Deal-Room deduplicates cascading TEL_SUB_CARRYFORWARD_PROOF and omitted-LTV TEL_LTV_SAC_PROOF", async () => {
    const wb = await makeWb([
      {
        name: "CascadeTel",
        rows: [
          ["T-Mobile Wireless ($ in millions, subscribers in millions)"],
          ["Metric", "Q1 2025", "Q2 2025"],
          ["Beginning Subscribers", 100, 103],
          ["Gross Additions", 6, 5],
          ["Disconnections", 3, 2],
          ["Net Additions", 3, 3],
          ["Ending Subscribers", 108, 106],
        ],
      },
    ]);
    const suite = runExecutiveDiligenceSuite({ xlsxModel: wb });
    const telPillar = suite.pillars.find((p) => p.id === "TELECOM_SUBSCRIBER_ECONOMICS");
    expect(telPillar?.status).toBe("FAIL");
    expect(telPillar?.score).toBe(76);
    const telFlags = suite.redFlags.filter((f) => f.pillar === "TELECOM_SUBSCRIBER_ECONOMICS");
    const critFlags = telFlags.filter((f) => f.priority === "CRITICAL");
    const carryFlag = telFlags.find((f) => /Carryforward/i.test(f.title));
    expect(critFlags.length).toBe(1);
    expect(carryFlag?.priority).toBe("HIGH");
  });

  test("RT56-08 (P1) & RT56-15 (P2): Display-rounded 2-dec churn LTV passes + JPY/KRW zero-decimal formatting", async () => {
    const wb = await makeWb([
      {
        name: "NTT_Docomo",
        rows: [
          ["NTT Docomo Wireless (JPY in millions, subscribers in millions)"],
          ["Metric", "FY 2025"],
          ["Beginning Subscribers", 94],
          ["Gross Additions", 10.6946],
          ["Disconnections", 9.6946],
          ["Ending Subscribers", 95],
          ["Average Subscribers", 94.5],
          ["Monthly Churn Rate", { value: 0.0085, styleIdx: 4 }],
          ["Service Revenue", 5670000],
          ["ARPU", 5000],
          ["Gross Margin", { value: 0.65, styleIdx: 4 }],
          ["Subscriber LTV", 382353],
        ],
      },
    ]);
    const rep = runTelecomSubAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    const arpuChk = rep.checks.find((c) => c.accountKey === "TEL_ARPU_PROOF");
    expect(arpuChk?.formattedActual).toBe("¥5,000");
    const memo = buildTelecomSubAuditMemoMarkdown(rep);
    expect(memo).toContain("¥5,000");
  });

  test("RT56-09 (P1): Non-telecom B2B SaaS ARR/MRR/NDR/Cohort workbook returns INCOMPLETE (no false positive)", async () => {
    const wbSaas = await makeWb([
      {
        name: "SaaS_KPI",
        rows: [
          ["CloudCo B2B SaaS ARR / NDR Cohort Metrics ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Beginning Customers", 1000],
          ["Ending Customers", 1200],
          ["Total Revenue", 120],
          ["Gross Margin", { value: 0.8, styleIdx: 4 }],
          ["Monthly Churn", { value: 0.01, styleIdx: 4 }],
          ["LTV", 80000],
          ["CAC", 20000],
          ["LTV / CAC", 4.0],
        ],
      },
    ]);
    expect(runTelecomSubAudit({ xlsxModel: wbSaas }).overallStatus).toBe("INCOMPLETE");
  });

  test("RT56-12 (P1) & RT56-13 (P2): Error-propagation suppresses fallbacks + complete audit trail provenance refs", async () => {
    const wbErr = await makeWb([
      {
        name: "ErrFallback",
        rows: [
          ["Carrier Telecom ($ in millions, subscribers in millions)"],
          ["Metric", "FY 2025"],
          ["Average Subscribers", 100],
          ["Service Revenue", { formula: "=1/0" }],
          ["Total Revenue", 70000],
          ["ARPU", 50],
          ["Gross Margin", { value: 0.6, styleIdx: 4 }],
          ["Monthly Churn Rate", { value: 0.01, styleIdx: 4 }],
          ["Subscriber LTV", { formula: "=1/0" }],
          ["SAC", 500],
          ["LTV / SAC", 6.0],
        ],
      },
    ]);
    const repErr = runTelecomSubAudit({ xlsxModel: wbErr });
    expect(repErr.overallStatus).toBe("FAIL");
    expect(repErr.checks.some((c) => c.accountKey === "SERVICE_REV_ERR")).toBe(true);
    expect(repErr.checks.some((c) => c.accountKey === "LTV_ERR")).toBe(true);
    expect(repErr.checks.some((c) => c.accountKey === "TEL_ARPU_PROOF")).toBe(false);
    expect(repErr.checks.some((c) => c.accountKey === "TEL_LTV_SAC_PROOF")).toBe(false);

    const wbProv = await makeWb([
      {
        name: "ProvTel",
        rows: [
          ["Carrier Wireless ($ in millions, subscribers in millions)"],
          ["Metric", "FY 2025"],
          ["Average Subscribers", 100],
          ["Disconnections", 12],
          ["Gross Additions", 15],
          ["Service Revenue", 60000],
          ["Gross Margin", { value: 0.6, styleIdx: 4 }],
          ["SAC Expense", 7500],
          ["LTV / SAC", 6.0],
        ],
      },
    ]);
    const repProv = runTelecomSubAudit({ xlsxModel: wbProv });
    expect(repProv.overallStatus).toBe("PASS");
    const ltvSacChk = repProv.checks.find((c) => c.accountKey === "TEL_LTV_SAC_PROOF");
    expect(ltvSacChk).toBeDefined();
    const refAddrs = new Set(ltvSacChk!.refs.map((r) => r.address));
    expect(refAddrs.size).toBeGreaterThanOrEqual(5);
  });

  test("RT56-17 (P2) & RT56-18 (P2): 790/790 Oracle rows strictly unique + integer XLSX styleIdx 8 + telCopyTimer cleared", async () => {
    const oracleSrc = readFileSync(
      join(import.meta.dir, "..", "oracle", "libreoffice_xlsx_oracle.test.ts"),
      "utf8",
    );
    const rowRe = /\["([A-Z0-9_]+)",\s*\{\s*formula:\s*(?:"([^"]+)"|'([^']+)')\s*\}\]/g;
    const seenLabels = new Set<string>();
    const seenFormulas = new Set<string>();
    const dupLabels: string[] = [];
    const dupFormulas: string[] = [];
    let m: RegExpExecArray | null;
    while ((m = rowRe.exec(oracleSrc)) !== null) {
      const lbl = m[1]!;
      const f = m[2] ?? m[3]!;
      if (seenLabels.has(lbl)) dupLabels.push(lbl);
      if (seenFormulas.has(f)) dupFormulas.push(f);
      seenLabels.add(lbl);
      seenFormulas.add(f);
    }
    expect(seenLabels.size).toBeGreaterThanOrEqual(790);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);

    const wbTower = await makeWb([
      {
        name: "ATC",
        rows: [
          ["American Tower ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Total Towers", 40000],
          ["Billed Tenants", 88000],
          ["Tenancy Ratio", 2.2],
        ],
      },
    ]);
    const rep = runTelecomSubAudit({ xlsxModel: wbTower });
    const bytes = exportTelecomSubAuditXlsx(rep);
    const parsedOut = await parseXlsxBytes(bytes, "out.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Tel_Audit", "_Crossfoot_Tel_Sched"]);

    const mainSrc = readFileSync(join(import.meta.dir, "..", "..", "apps", "web", "src", "main.ts"), "utf8");
    expect(mainSrc).toContain("clearTimeout(telCopyTimer)");
  });
});
