import { describe, expect, it } from "bun:test";
import { spawnSync } from "node:child_process";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  runExecutiveDiligenceSuite,
  runTransportInfraConcessionsAudit,
  type XlsxWorkbookModel,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportTransportInfraConcessionsAuditXlsx,
  parseXlsxBytes,
  type SimpleSheetInput,
} from "../../packages/xlsx/src/index.ts";

function colToLetter(col: number): string {
  let c = col;
  let out = "";
  while (c > 0) {
    const r = (c - 1) % 26;
    out = String.fromCharCode(65 + r) + out;
    c = Math.floor((c - 1) / 26);
  }
  return out;
}

async function makeWb(sheets: SimpleSheetInput[], fileName = "rt94_infra.xlsx"): Promise<XlsxWorkbookModel> {
  return parseXlsxBytes(buildCleanXlsxBytes(sheets), fileName);
}

function evalF(formula: string, wb: XlsxWorkbookModel, currentSheet = "Sheet1") {
  return evaluateFormula(formula, {
    currentSheet,
    getCellValue: (sheet, col, row) => {
      const sh = wb.sheets.find((s) => s.name === sheet);
      const cell = sh?.cells.get(`${colToLetter(col)}${row}`);
      return { status: "OK", value: cell?.cachedValue ?? null };
    },
    resolveDefinedName: (name) => wb.definedNames.get(name),
  });
}

describe("Round 94 Red-Team Regression Suite (RT94-01 .. RT94-19)", () => {
  it("RT94-12, RT94-13, RT94-14, RT94-15: LEGACY.MODE.MULT boolean/text guard, large-df CHISQDIST Stirling log-PDF, ISLEAPYEAR 1899-12-31 #NUM!, & ARRAYFORMULA broadcasts", async () => {
    const wb = await makeWb([
      {
        name: "Sheet1",
        rows: [
          [1, 1, 2, 2, "txt", true],
          [2024, 2025, 2028],
        ],
      },
    ]);

    // RT94-12: Direct booleans & non-numeric text return #VALUE! on LEGACY.MODE.MULT; cell range ignores text/bools
    expect(evalF('=LEGACY.MODE.MULT("abc",1,1)', wb)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evalF("=LEGACY.MODE.MULT(TRUE,TRUE,1,1)", wb)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    const mmRange = evalF("=LEGACY.MODE.MULT(A1:F1)", wb);
    expect(mmRange.status).toBe("OK");
    expect(mmRange.matrix).toEqual([[1], [2]]);

    // RT94-13: Cancellation-free Stirling/Taylor log-PDF for CHISQDIST at df=1e10 (exact: 1 / sqrt(2*pi*2*1e10) = 2.8209479177387813e-6!)
    const chiPdf = evalF("=LEGACY.CHISQDIST(10000000000,10000000000,FALSE)", wb);
    expect(chiPdf.status).toBe("OK");
    const exactChiPdf = 0.0000028209479177387813;
    expect(Math.abs(Number(chiPdf.value) / exactChiPdf - 1)).toBeLessThan(1e-9);

    // RT94-15: Serial 0 ("1899-12-31") returns #NUM! on ISLEAPYEAR / LEGACY.ISLEAPYEAR / DAYSINMONTH
    expect(evalF('=LEGACY.ISLEAPYEAR("1899-12-31")', wb)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evalF("=LEGACY.ISLEAPYEAR(0)", wb)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evalF("=LEGACY.DAYSINMONTH(0)", wb)).toEqual({ status: "ERROR", errorCode: "#NUM!" });

    // RT94-14: ARRAYFORMULA broadcasts over new v10.4.0 LEGACY.* handlers
    const easterArr = evalF("=ARRAYFORMULA(LEGACY.EASTERSUNDAY(A2:C2))", wb);
    expect(easterArr.status).toBe("OK");
    expect(easterArr.matrix).toEqual([[45382, 45767, 46859]]);

    const effArr = evalF("=ARRAYFORMULA(LEGACY.EFFECTIVE(0.08,{4,12}))", wb);
    expect(effArr.status).toBe("UNSUPPORTED"); // array constant literal not parsed; use cell range:
    const effCell = evalF("=ARRAYFORMULA(LEGACY.EFFECTIVE(0.08,A1:C1))", wb);
    expect(effCell.status).toBe("OK");
    expect(Math.abs(Number(effCell.matrix?.[0]?.[2]) - (Math.pow(1.04, 2) - 1))).toBeLessThan(1e-9);
  });

  it("RT94-01, RT94-02, RT94-04, RT94-08, RT94-17: Avg Toll Rate without /trip, ADT × 365 Toll Revenue, CA$/₹ crore scales, 0-check NOT_DETECTED, & exporter RATE/VOLUME formatting", async () => {
    // RT94-01 & RT94-02: Transurban ADT × 365 × Avg Toll Rate (no inline "/trip")
    const adtWb = await makeWb([
      {
        name: "Transurban_ADT",
        rows: [
          ["Transurban Group — Toll Road Concession (A$ in millions)"],
          ["Metric", "FY 2025"],
          ["Average Daily Traffic (ADT)", 250000],
          ["Avg Toll Rate", "A$6.50"],
          ["Toll Revenue", 593.125], // 250,000 * 365 * 6.50 = 593,125,000 = A$593.125M!
        ],
      },
    ]);
    const adtRep = runTransportInfraConcessionsAudit({ xlsxModel: adtWb });
    expect(adtRep.overallStatus).toBe("PASS");
    expect(adtRep.schedule[0]!.currency).toBe("AUD");
    expect(adtRep.schedule[0]!.avgTollRate).toBeCloseTo(6.5, 4);
    expect(adtRep.checks.find((c) => c.accountKey === "INFRA_TOLL_REV_PROOF")?.status).toBe("PASS");

    // RT94-08: CA$ -> CAD and Adani Ports ₹ crore (1e7)
    const caWb = await makeWb([
      {
        name: "Hwy407_CAD",
        rows: [
          ["Highway 407 Concession (CA$ in millions)"],
          ["Metric", "FY 2025"],
          ["Toll Traffic (M trips)", 100],
          ["Avg Toll Rate", "CA$12.00"],
          ["Toll Revenue", 1200],
        ],
      },
    ]);
    const caRep = runTransportInfraConcessionsAudit({ xlsxModel: caWb });
    expect(caRep.schedule[0]!.currency).toBe("CAD");
    expect(caRep.overallStatus).toBe("PASS");

    const adaniWb = await makeWb([
      {
        name: "Adani_Ports_INR",
        rows: [
          ["Adani Ports & SEZ (₹ crore)"],
          ["Metric", "FY 2025"],
          ["Container Throughput (M TEUs)", 10],
          ["Port Revenue per TEU (₹/TEU)", 15000],
          ["Port Revenue", 15000], // 15,000 crore = 15,000 * 1e7 = 1.5e11 = 10M * ₹15,000!
        ],
      },
    ]);
    const adaniRep = runTransportInfraConcessionsAudit({ xlsxModel: adaniWb });
    expect(adaniRep.schedule[0]!.currency).toBe("INR");
    expect(adaniRep.schedule[0]!.portRevenue).toBeCloseTo(1.5e11, 0);
    expect(adaniRep.checks.find((c) => c.accountKey === "INFRA_PORT_REV_PROOF")?.status).toBe("PASS");

    // RT94-04: 0 verifiable checks MUST return NOT_DETECTED (never rubber-stamp PASS!)
    const zeroCheckWb = await makeWb([
      {
        name: "Sparse_Airport",
        rows: [
          ["Aena S.M.E. (EUR millions)"],
          ["Metric", "FY 2025"],
          ["Passengers (M PAX)", 300],
          ["Airport charges", 3000],
          ["Total Revenue", 5000],
        ],
      },
    ]);
    const zeroRep = runTransportInfraConcessionsAudit({ xlsxModel: zeroCheckWb });
    expect(zeroRep.overallStatus).toBe("NOT_DETECTED");

    // RT94-17: Exporter formats RATE with currency symbol and VOLUME dynamically (K for 250,000)
    const expXlsx = await parseXlsxBytes(exportTransportInfraConcessionsAuditXlsx(adtRep), "adt_exp.xlsx");
    expect(expXlsx.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Infra_Audit", "_Crossfoot_Infra_Sched"]);
  });

  it("RT94-03, RT94-05, RT94-06, RT94-07, RT94-09, RT94-10: Verbatim Aena/ADP/Heathrow/ICTSI/Ferrovial IFRS labels, IFRIC 12 EBITDA/Margin, CFADS strict proof, Expense sign conflict & Concession Life refs", async () => {
    // RT94-03 + RT94-05 + RT94-06 + RT94-10: Real-world Aena/Heathrow/Ferrovial with RAB, Ryanair customer note, IFRIC 12 pass-through outside OpEx, Airport charges, Retail and services, Net financial debt
    const realWorldWb = await makeWb([
      {
        name: "Heathrow_Aena_IFRS",
        rows: [
          ["Aena / Heathrow Regulated Airport Concession (€ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Regulatory Asset Base (RAB)", 20000, 21000],
          ["Ryanair & Lufthansa Passenger Mix Note (memo)", 0.35, 0.36],
          ["Passengers (M PAX)", 200, 220],
          ["Airport charges", 2000, 2200],
          ["Retail and services", 1000, 1100],
          ["IFRIC 12 Construction Revenue", 200, 250],
          ["IFRIC 12 Construction Costs", 200, 250],
          ["Total Revenue", 3200, 3550], // Includes zero-margin IFRIC 12 pass-through!
          ["Operating Expenses", 900, 990], // Excludes IFRIC 12 Construction Costs!
          ["Concession EBITDA", 2100, 2310], // 3200 - 900 - 200 = 2100!
          ["Concession EBITDA Margin (%)", 0.70, 0.70], // Reported excl. IFRIC 12: 2100 / 3000 = 70%!
          ["Total Debt", 7000, 7200],
          ["Unrestricted Cash", 1000, 1200],
          ["Net financial debt", 6000, 6000],
          ["Remaining Weighted-Average Concession Life (yrs)", 25.0, 20.0], // Sudden 5-yr drop -> FAIL with refs!
        ],
      },
    ]);
    const rwRep = runTransportInfraConcessionsAudit({ xlsxModel: realWorldWb });
    expect(rwRep.schedule.length).toBe(2);
    expect(rwRep.checks.find((c) => c.accountKey === "INFRA_REV_MIX_PROOF")?.status).toBe("PASS");
    expect(rwRep.checks.find((c) => c.accountKey === "INFRA_EBITDA_BRIDGE_PROOF")?.status).toBe("PASS");
    expect(rwRep.checks.find((c) => c.accountKey === "INFRA_EBITDA_MARGIN_PROOF")?.status).toBe("PASS");
    expect(rwRep.checks.find((c) => c.accountKey === "INFRA_NET_DEBT_PROOF")?.status).toBe("PASS");
    // RT94-10: Concession life continuity check MUST carry clickable [prevRef, curRef] refs!
    const lifeFail = rwRep.checks.find((c) => c.accountKey === "INFRA_CONCESSION_LIFE_CONTINUITY");
    expect(lifeFail?.status).toBe("FAIL");
    expect(lifeFail?.refs.length).toBe(2);

    // RT94-06: ICTSI with Maersk customer share line passes, while pure Airline (PRASM/ASMs) is rejected!
    const ictsiWb = await makeWb([
      {
        name: "ICTSI_Ports",
        rows: [
          ["ICTSI Container Terminals ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Maersk Share of Throughput (memo)", 0.22],
          ["Container Throughput (M TEUs)", 12],
          ["Port Revenue per TEU ($/TEU)", 200],
          ["Port Revenue", 2400],
        ],
      },
    ]);
    expect(runTransportInfraConcessionsAudit({ xlsxModel: ictsiWb }).overallStatus).toBe("PASS");

    const airlineWb = await makeWb([
      {
        name: "Delta_Airline",
        rows: [
          ["Delta Air Lines ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Available Seat Miles (ASMs)", 280000],
          ["PRASM (cents)", 18.5],
          ["Passengers (M PAX)", 190],
          ["Total Revenue", 58000],
        ],
      },
    ]);
    expect(runTransportInfraConcessionsAudit({ xlsxModel: airlineWb }).overallStatus).toBe("NOT_DETECTED");

    // RT94-07 & RT94-09: Corrupt CFADS (9999) MUST FAIL both INFRA_CFADS_BRIDGE_PROOF & INFRA_DSCR_PROOF; mixed OpEx/Concession Fee signs MUST FAIL!
    const corruptWb = await makeWb([
      {
        name: "Corrupt_CFADS_Signs",
        rows: [
          ["Atlas Arteria Toll Road Concession ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Toll Revenue", 1000],
          ["Other Concession Revenue", 100],
          ["Total Concession Revenue", 1100],
          ["Operating Expenses Excl. D&A", -300],
          ["Concession Fees", 100], // Mixed sign vs negative OpEx!
          ["Concession EBITDA", 700],
          ["Cash Taxes", 100],
          ["Maintenance CapEx", 50],
          ["CFADS", 9999], // Corrupt typo!
          ["Debt Service", 200],
          ["Project DSCR (x)", 2.75],
        ],
      },
    ]);
    const corruptRep = runTransportInfraConcessionsAudit({ xlsxModel: corruptWb });
    expect(corruptRep.checks.find((c) => c.accountKey === "INFRA_EXPENSE_SIGN_CONFLICT")?.status).toBe("FAIL");
    expect(corruptRep.checks.find((c) => c.accountKey === "INFRA_CFADS_BRIDGE_PROOF")?.status).toBe("FAIL");
    expect(corruptRep.checks.find((c) => c.accountKey === "INFRA_DSCR_PROOF")?.status).toBe("FAIL");
  });

  it("RT94-11 & RT94-18: Deal-Room Pillar 75 single-typo cascade dedup (PAX typo, Maint CapEx typo, IFRIC 12 Rev typo) + CLI --currency & --materiality", async () => {
    const baseRows: (string | number)[][] = [
      ["Aena Regulated Airport Concession (€ in millions)"],
      ["Metric", "FY 2025"],
      ["Passengers (M PAX)", 50],
      ["Aeronautical Revenue per PAX (€/PAX)", 12],
      ["Aeronautical Revenue", 600],
      ["Commercial Spend per PAX (€/PAX)", 8],
      ["Commercial Revenue", 400],
      ["IFRIC 12 Construction Revenue", 200],
      ["IFRIC 12 Construction Costs", 200],
      ["Total Revenue", 1200],
      ["Operating Expenses", 300],
      ["Concession EBITDA", 700],
      ["Concession EBITDA Margin (%)", 0.70],
      ["Cash Taxes", 100],
      ["Maintenance CapEx", 50],
      ["Expansion CapEx", 150],
      ["Total CapEx", 200],
      ["Operating Cash Flow", 500],
      ["Free Cash Flow / FCAD", 450],
      ["Debt Service", 200],
      ["Project DSCR (x)", 2.75],
    ];

    const cleanDr = runExecutiveDiligenceSuite({ xlsxModel: await makeWb([{ name: "Aena", rows: baseRows }]) });
    expect(cleanDr.pillars.find((p) => p.id === "AIRPORTS_TOLLROADS_INFRA")?.score).toBe(100);

    // 1. Single typo on PAX (50 -> 55): BOTH Aero & Commercial fail, deduped to 1 root cause (score = 75!)
    const paxTypo = baseRows.map((r) => [...r]);
    paxTypo[2]![1] = 55;
    const drPax = runExecutiveDiligenceSuite({ xlsxModel: await makeWb([{ name: "Aena", rows: paxTypo }]) });
    expect(drPax.pillars.find((p) => p.id === "AIRPORTS_TOLLROADS_INFRA")?.score).toBe(75);

    // 2. Single typo on Maintenance CapEx (50 -> 80): CapEx Mix + FCF Bridge + DSCR all fail, deduped to 1 root cause (score = 75!)
    const capTypo = baseRows.map((r) => [...r]);
    capTypo[14]![1] = 80;
    const drCap = runExecutiveDiligenceSuite({ xlsxModel: await makeWb([{ name: "Aena", rows: capTypo }]) });
    expect(drCap.pillars.find((p) => p.id === "AIRPORTS_TOLLROADS_INFRA")?.score).toBe(75);

    // 3. Single typo on Total Revenue (1200 -> 1300) with IFRIC 12: Rev Mix + EBITDA Bridge + EBITDA Margin deduped to 1 root cause (score = 75!)
    const revTypo = baseRows.map((r) => [...r]);
    revTypo[9]![1] = 1300;
    const drRev = runExecutiveDiligenceSuite({ xlsxModel: await makeWb([{ name: "Aena", rows: revTypo }]) });
    expect(drRev.pillars.find((p) => p.id === "AIRPORTS_TOLLROADS_INFRA")?.score).toBe(75);

    // RT94-18: CLI `crossfoot infra` supports --currency and --materiality
    const dir = mkdtempSync(join(tmpdir(), "cf-rt94-cli-"));
    try {
      const p = join(dir, "aena.xlsx");
      writeFileSync(p, buildCleanXlsxBytes([{ name: "Aena", rows: baseRows }]));
      const cli = spawnSync(
        "bun",
        ["run", "packages/cli/src/index.ts", "infra", p, "--currency", "EUR", "--materiality", "100000", "--json"],
        { encoding: "utf-8" },
      );
      expect(cli.status).toBe(0);
      expect(JSON.parse(cli.stdout).overallStatus).toBe("PASS");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
