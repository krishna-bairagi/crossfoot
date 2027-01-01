import { describe, expect, test } from "bun:test";
import { readFileSync } from "fs";
import { join } from "path";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import {
  buildSportsEntertainmentAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runSportsEntertainmentAudit,
} from "../../packages/core/src/index.ts";

describe("Crossfoot v8.2.0 — Round 72 Independent Staff Red-Team Regression Suite (RT72-01 .. RT72-15)", () => {
  test("RT72-01, RT72-02, RT72-03, RT72-04: 'Slot Win Percentage' & 'Table Games Hold Percentage', Six Flags 'In-Park Per Capita Spending' & 'Total Guest Spending Per Capita', 'Player Payroll (% of Revenue)', & mid-sheet MOP$ section currency", async () => {
    // 1. RT72-01 & RT72-04: LVS/Wynn Macau with "Table Games Hold Percentage", "Slot Win Percentage" & MOP$ section currency!
    const macauBytes = buildCleanXlsxBytes([
      {
        name: "Wynn_Macau_MOP",
        rows: [
          ["Wynn Resorts Consolidated Casino ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Wynn Macau Operations (MOP$ in millions)"],
          ["Table Games Drop", 10000],
          ["Table Games Hold Percentage", 0.22],
          ["Table Games Win", 2200],
          ["Slot Handle", 30000],
          ["Slot Win Percentage", 0.08], // MUST NOT overwrite Slot Win ($2,400M)!
          ["Slot Win", 2400],
          ["Gross Gaming Revenue (GGR)", 4600],
        ],
      },
    ]);
    const rMacau = runSportsEntertainmentAudit({ xlsxModel: await parseXlsxBytes(macauBytes, "macau.xlsx") });
    expect(rMacau.overallStatus).toBe("PASS");
    expect(rMacau.failCount).toBe(0);
    expect(rMacau.passCount).toBe(3);
    expect(rMacau.schedule[0]!.currency).toBe("MOP");
    expect(rMacau.checks.every((c) => c.currency === "MOP")).toBe(true);

    // 2. RT72-02: Six Flags "In-Park Per Capita Spending" vs "Total Guest Spending Per Capita"
    const sfBytes = buildCleanXlsxBytes([
      {
        name: "SixFlags_10K",
        rows: [
          ["Six Flags Theme Parks ($ in millions, Attendance in thousands)"],
          ["Metric", "FY 2025"],
          ["Park Attendance", 27000], // 27M guests
          ["Admissions Per Capita ($)", 34],
          ["Admissions Revenue", 918],
          ["In-Park Per Capita Spending ($)", 26],
          ["In-Park Revenue", 702],
          ["Total Guest Spending Per Capita ($)", 60],
          ["Total Park Revenue", 1620],
        ],
      },
    ]);
    const rSf = runSportsEntertainmentAudit({ xlsxModel: await parseXlsxBytes(sfBytes, "sf.xlsx") });
    expect(rSf.overallStatus).toBe("PASS");
    expect(rSf.passCount).toBe(3);

    // 3. RT72-03: "Player Payroll (% of Revenue)" & "Team Payroll %" actually fire ENT_PAYROLL_PCT_PROOF!
    const msgBytes = buildCleanXlsxBytes([
      {
        name: "MSG_Sports",
        rows: [
          ["Madison Square Garden Sports ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Media Rights Revenue", 300],
          ["Gate Revenue", 200],
          ["Sponsorship & Advertising Revenue", 100],
          ["Total Franchise Revenue", 600],
          ["Player Payroll", 330],
          ["Player Payroll (% of Revenue)", 0.55],
        ],
      },
    ]);
    const rMsg = runSportsEntertainmentAudit({ xlsxModel: await parseXlsxBytes(msgBytes, "msg.xlsx") });
    expect(rMsg.overallStatus).toBe("PASS");
    expect(rMsg.checks.some((c) => c.accountKey === "ENT_PAYROLL_PCT_PROOF" && c.status === "PASS")).toBe(true);
    expect(rMsg.checks.some((c) => c.accountKey === "ENT_SPORTS_REV_BRIDGE_PROOF" && c.status === "PASS")).toBe(true);
  });

  test("RT72-05 & RT72-07: Out-of-bounds decimal percentages (1.35 util, 1.25 EBITDA, 1.80 payroll, 1.25 slot hold) FAIL domain guards (never silently divided by 100!), negative unit prices/holds FAIL, and dual Table+Slot hold watches both fire", async () => {
    const oobBytes = buildCleanXlsxBytes([
      {
        name: "OOB_Decimals_And_Negs",
        rows: [
          ["Theme Park & Casino Domain Traps ($ in millions, Attendance in millions, Capacity in millions)"],
          ["Metric", "FY 2025"],
          ["Park Attendance", 10],
          ["Park Capacity", 10],
          ["Park Utilization (%)", 1.35], // Out-of-bounds 135% > 105% -> ENT_UTIL_DOMAIN_ERR FAIL!
          ["Average Ticket Price ($)", -50], // Negative ATP -> ENT_ATP_DOMAIN_ERR FAIL!
          ["Admissions Revenue", -500], // Negative Ticket Rev -> ENT_TICKET_REV_DOMAIN_ERR FAIL!
          ["Table Games Drop", 1000],
          ["Table Games Hold (%)", -0.05], // Negative Table Hold -> ENT_THOLD_DOMAIN_ERR FAIL!
          ["Slot Handle", 1000],
          ["Slot Hold (%)", 1.25], // > 100% Slot Hold -> ENT_SHOLD_DOMAIN_ERR FAIL!
          ["Total Revenue", 500],
          ["Player Payroll (% of Revenue)", 1.8], // > 150% -> ENT_PAYROLL_PCT_DOMAIN_ERR FAIL!
          ["Adjusted EBITDA Margin (%)", 1.25], // > 100% -> ENT_EBITDA_MARGIN_DOMAIN_ERR FAIL!
        ],
      },
    ]);
    const rOob = runSportsEntertainmentAudit({ xlsxModel: await parseXlsxBytes(oobBytes, "oob.xlsx") });
    expect(rOob.overallStatus).toBe("FAIL");
    expect(rOob.checks.some((c) => c.accountKey === "ENT_UTIL_DOMAIN_ERR" && c.status === "FAIL")).toBe(true);
    expect(rOob.checks.some((c) => c.accountKey === "ENT_ATP_DOMAIN_ERR" && c.status === "FAIL")).toBe(true);
    expect(rOob.checks.some((c) => c.accountKey === "ENT_TICKET_REV_DOMAIN_ERR" && c.status === "FAIL")).toBe(true);
    expect(rOob.checks.some((c) => c.accountKey === "ENT_THOLD_DOMAIN_ERR" && c.status === "FAIL")).toBe(true);
    expect(rOob.checks.some((c) => c.accountKey === "ENT_SHOLD_DOMAIN_ERR" && c.status === "FAIL")).toBe(true);
    expect(rOob.checks.some((c) => c.accountKey === "ENT_PAYROLL_PCT_DOMAIN_ERR" && c.status === "FAIL")).toBe(true);
    expect(rOob.checks.some((c) => c.accountKey === "ENT_EBITDA_MARGIN_DOMAIN_ERR" && c.status === "FAIL")).toBe(true);

    // Dual Table Hold (<12%) + Slot Hold (<5%) BOTH emit independent watches!
    const dualHoldBytes = buildCleanXlsxBytes([
      {
        name: "Dual_Hold_Watch",
        rows: [
          ["Casino Hold Variance ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Table Games Drop", 1000],
          ["Table Games Hold (%)", 0.08],
          ["Table Games Win", 80],
          ["Slot Handle", 2000],
          ["Slot Hold (%)", 0.03],
          ["Slot Win", 60],
        ],
      },
    ]);
    const rDual = runSportsEntertainmentAudit({ xlsxModel: await parseXlsxBytes(dualHoldBytes, "dual.xlsx") });
    const holdWatches = rDual.checks.filter((c) => c.accountKey === "ENT_WATCH_HOLD_VARIANCE" && c.status === "WARNING");
    expect(holdWatches.length).toBe(2);
    expect(holdWatches.some((w) => w.label.includes("Table Hold"))).toBe(true);
    expect(holdWatches.some((w) => w.label.includes("Slot Hold"))).toBe(true);
  });

  test("RT72-06, RT72-09 & RT72-10: Carnival APCD/Net Yields/Occupancy %, ManU Broadcasting, Live Nation Fans, signed negative Cruise NCC ex-Fuel, & full periodChronoKey ordering", async () => {
    // 1. Carnival APCD + Net Yields + bare Occupancy % + signed negative NCC ex-Fuel
    const cclBytes = buildCleanXlsxBytes([
      {
        name: "Carnival_APCD",
        rows: [
          ["Carnival Cruise Line ($ in millions, APCDs in millions, PCDs in millions)"],
          ["Metric", "FY24", "H1 2025", "9M 2025", "FY 2025"],
          ["Available Passenger Cruise Days (APCDs)", 90, 45, 70, 95],
          ["Passenger Cruise Days (PCDs)", 95.4, 48.6, 75.6, 102.6],
          ["Occupancy (%)", 1.06, 1.08, 1.08, 1.08],
          ["Net Cruise Revenue", 21600, 11250, 18200, 24700],
          ["Net Yields ($/APCD)", 240, 250, 260, 260],
          ["Net Cruise Costs ex-Fuel", -12600, -6300, -10150, -13775],
          ["Net Cruise Costs ex-Fuel per APCD", -140, -140, -145, -145],
        ],
      },
    ]);
    const rCcl = runSportsEntertainmentAudit({ xlsxModel: await parseXlsxBytes(cclBytes, "ccl.xlsx") });
    expect(rCcl.overallStatus).toBe("PASS");
    expect(rCcl.passCount).toBe(12); // 3 proofs × 4 periods!
    expect(rCcl.schedule.map((s) => s.period)).toEqual(["FY24", "H1 2025", "9M 2025", "FY 2025"]);

    // 2. Manchester United (Broadcasting + Matchday + Commercial)
    const manuBytes = buildCleanXlsxBytes([
      {
        name: "ManU_PLC",
        rows: [
          ["Manchester United (£ in millions)"],
          ["Metric", "FY 2025"],
          ["Broadcasting Revenue", 220],
          ["Matchday Revenue", 140],
          ["Commercial Revenue", 300],
          ["Total Revenue", 660],
        ],
      },
    ]);
    const rManu = runSportsEntertainmentAudit({ xlsxModel: await parseXlsxBytes(manuBytes, "manu.xlsx") });
    expect(rManu.overallStatus).toBe("PASS");
    expect(rManu.currency).toBe("GBP");
    expect(rManu.passCount).toBe(1);
  });

  test("RT72-08: Cross-sector FP rejection (Regional Airline, Convention Hotel, Specialty Retail) + FN acceptance (Live Nation Ticketing GMV, MGM Sportsbook Take Rate, Wynn Casino + Hotel RevPAR)", async () => {
    const rejectModels: Array<[string, (string | number)[][]]> = [
      [
        "Regional_Airline",
        [
          ["Regional Airline Operations ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Seat Capacity", 50],
          ["Load Factor (%)", 0.85],
          ["Ticket Revenue", 1200],
          ["Total Revenue", 1300],
          ["Adjusted EBITDA", 260],
          ["Adjusted EBITDA Margin (%)", 0.2],
        ],
      ],
      [
        "Marriott_Convention_Hotel",
        [
          ["Marriott Convention Hotel ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Room Occupancy (%)", 0.78],
          ["ADR ($)", 240],
          ["Event Attendance", 2],
          ["Average Ticket Price ($)", 100],
          ["Ticket Revenue", 200],
        ],
      ],
      [
        "Specialty_Retail",
        [
          ["Specialty Retail Chain ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Admissions Revenue", 0],
          ["Total Revenue", 5000],
          ["Adjusted EBITDA", 1000],
          ["Adjusted EBITDA Margin (%)", 0.2],
        ],
      ],
    ];
    for (const [name, rows] of rejectModels) {
      const wb = await parseXlsxBytes(buildCleanXlsxBytes([{ name, rows }]), `${name}.xlsx`);
      expect(runSportsEntertainmentAudit({ xlsxModel: wb }).overallStatus).toBe("INCOMPLETE");
    }

    // Live Nation with "Ticketing GMV" & MGM with "Online Sportsbook Take Rate" + "Hotel RevPAR" MUST PASS!
    const lnvBytes = buildCleanXlsxBytes([
      {
        name: "LiveNation_And_MGM",
        rows: [
          ["Live Nation Entertainment ($ in millions, Fans in millions)"],
          ["Metric", "FY 2025"],
          ["Fans", 145],
          ["Average Ticket Price ($)", 80],
          ["Ticketing Revenue", 11600],
          ["Ticketing GMV", 35000], // MUST NOT trigger false marketplace rejection!
        ],
      },
      {
        name: "MGM_Integrated_Resort",
        rows: [
          ["MGM Resorts ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Table Games Drop", 10000],
          ["Table Games Hold (%)", 0.2],
          ["Table Games Win", 2000],
          ["Hotel RevPAR ($)", 215], // MUST NOT trigger false pure-hotel rejection!
          ["Online Sportsbook Take Rate (%)", 0.08], // MUST NOT trigger false marketplace rejection!
        ],
      },
    ]);
    const rLnv = runSportsEntertainmentAudit({ xlsxModel: await parseXlsxBytes(lnvBytes, "lnv.xlsx") });
    expect(rLnv.overallStatus).toBe("PASS");
    expect(rLnv.passCount).toBe(2);
  });

  test("RT72-11, RT72-12, RT72-13, RT72-14, RT72-15: Deal-Room Gate->SportsBridge & Yield->EBITDA cascade dedup, per-metric multi-sheet currency, LEGACY.DAYS360 bool flag & classic DAYS arity, memo reviewer/warnings & clean 950-row oracle comment", async () => {
    // 1. RT72-11: Gate Revenue typo cascades ENT_TICKET_REV_PROOF -> ENT_SPORTS_REV_BRIDGE_PROOF (downgraded to HIGH!)
    const gateCascadeBytes = buildCleanXlsxBytes([
      {
        name: "Gate_Cascade",
        rows: [
          ["Sports Franchise ($ in millions, Attendance in millions)"],
          ["Metric", "FY 2025"],
          ["Stadium Attendance", 2],
          ["Average Ticket Price ($)", 100],
          ["Gate Revenue", 250], // BREAK: expected 200!
          ["Media Rights Revenue", 300],
          ["Sponsorship Revenue", 100],
          ["Total Franchise Revenue", 600], // Cascades from Gate Revenue typo!
        ],
      },
    ]);
    const dr = runExecutiveDiligenceSuite({ xlsxModel: await parseXlsxBytes(gateCascadeBytes, "gc.xlsx") });
    const entFlags = dr.redFlags.filter((f) => f.pillar === "SPORTS_ENTERTAINMENT_VENUE");
    expect(entFlags.some((f) => f.priority === "CRITICAL" && f.title.includes("Ticket Revenue"))).toBe(true);
    expect(entFlags.some((f) => f.priority === "HIGH" && f.title.includes("Sports Franchise Revenue Bridge"))).toBe(true);

    // 2. RT72-12 & RT72-14: Multi-sheet USD Parks + MOP Macau preserves per-metric currencies & memo includes reviewer/Per-Cap/TableHold
    const multiCcyBytes = buildCleanXlsxBytes([
      {
        name: "Parks_USD",
        rows: [
          ["US Theme Parks ($ in millions, Attendance in millions)"],
          ["Metric", "FY 2025"],
          ["Park Attendance", 10],
          ["Total Per-Capita Spend ($)", 200],
          ["Total Park Revenue", 2000],
        ],
      },
      {
        name: "Macau_MOP",
        rows: [
          ["Macau Casino (MOP$ in millions)"],
          ["Metric", "FY 2025"],
          ["Table Games Drop", 10000],
          ["Table Games Hold (%)", 0.22],
          ["Table Games Win", 2200],
          ["Slot Handle", 20000],
          ["Slot Hold (%)", 0.08],
          ["Slot Win", 1600],
          ["Gross Gaming Revenue (GGR)", 3800],
        ],
      },
    ]);
    const rMulti = runSportsEntertainmentAudit({ xlsxModel: await parseXlsxBytes(multiCcyBytes, "mc.xlsx") });
    expect(rMulti.metrics.latestTotalPerCapCurrency).toBe("USD");
    expect(rMulti.metrics.latestGgrCurrency).toBe("MOP");
    const memo = buildSportsEntertainmentAuditMemoMarkdown(rMulti, { clientName: "Global Ent", reviewer: "KB" });
    expect(memo).toContain("**Reviewer:** KB");
    expect(memo).toContain("$200.00");
    expect(memo).toContain("MOP$3.80B");
    expect(memo).toContain("22.00%");

    // 3. RT72-13: LEGACY.DAYS360 accepts "TRUE" via toExcelBoolFlag & classic DAYS rejects 3 args
    const ctx = { currentSheet: "S", getCellValue: () => ({ status: "OK" as const, value: null }) };
    expect(evaluateFormula('=LEGACY.DAYS360(DATE(2026,1,31),DATE(2026,7,31),"TRUE")', ctx)).toEqual({ status: "OK", value: 180 });
    expect(evaluateFormula("=DAYS(DATE(2026,9,30),DATE(2026,7,1),99)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=DAYS360(DATE(2026,1,31),DATE(2026,7,31),TRUE,99)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // 4. RT72-15: Updated oracle comment & Deal-Room header
    const oracleSrc = readFileSync(join(process.cwd(), "tests/oracle/libreoffice_xlsx_oracle.test.ts"), "utf8");
    expect(oracleSrc).toMatch(/(?:9[5-9]\d|[1-9]\d\d\d) oracle rows \(B2\.\.B(?:9[5-9]\d|[1-9]\d\d\d)\)/);
    const drSrc = readFileSync(join(process.cwd(), "packages/core/src/dealRoom.ts"), "utf8");
    expect(drSrc).toMatch(/6[0-9]-Pillar/);
  });
});
