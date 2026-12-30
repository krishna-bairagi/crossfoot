import { describe, expect, test } from "bun:test";
import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  buildLeaseAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runLeaseAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  exportLeaseAuditXlsx,
  parseXlsxBytes,
  prefixOoxmlFutureFunctions,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v3.5.0 — Institutional ASC 842 / IFRS 16 Lease Audit Engine & 455 Institutional Excel Functions (+22 New!)", () => {
  test("all 22 new v3.5.0 Excel functions evaluate accurately (LAMBDA, ISOMITTED, MAP, REDUCE, SCAN, BYROW, BYCOL, MAKEARRAY, TRIMRANGE, REGEXTEST/EXTRACT/REPLACE, SINGLE, ASC, JIS, RAND, RANDBETWEEN, RANDARRAY, FORECAST.ETS*)", async () => {
    const rawBytes = buildCleanXlsxBytes([
      {
        name: "Data",
        rows: [
          [1, 100, 10, 20],
          [2, 120, 30, 40],
          [3, 140, 50, 60],
          [4, 160, null, null],
          [5, 180, null, null],
          [6, 200, null, null],
          [7, 220, null, null],
          [8, 240, null, null],
        ],
      },
      {
        name: "Model",
        rows: [
          ["Fn", "Formula"],
          ["LAMBDA_IMM", { formula: "=LAMBDA(x,y,x*10+y)(3,4)" }],
          ["LET_LAMBDA", { formula: "=LET(sq,LAMBDA(n,n^2),sq(7))" }],
          ["ISOMITTED_T", { formula: "=LAMBDA(a,b,IF(ISOMITTED(b),a*2,a+b))(5)" }],
          ["ISOMITTED_F", { formula: "=LAMBDA(a,b,IF(ISOMITTED(b),a*2,a+b))(5,9)" }],
          ["MAP_SUM", { formula: "=SUM(MAP(Data!C1:D2,LAMBDA(v,v*2)))" }],
          ["REDUCE_SUM", { formula: "=REDUCE(100,Data!C1:D2,LAMBDA(acc,v,acc+v))" }],
          ["SCAN_LAST", { formula: "=INDEX(SCAN(0,Data!A1:A4,LAMBDA(acc,v,acc+v)),4,1)" }],
          ["BYROW_MAX", { formula: "=INDEX(BYROW(Data!C1:D3,LAMBDA(r,SUM(r))),2,1)" }],
          ["BYCOL_SUM", { formula: "=INDEX(BYCOL(Data!C1:D3,LAMBDA(c,SUM(c))),1,2)" }],
          ["MAKEARRAY_S", { formula: "=SUM(MAKEARRAY(3,3,LAMBDA(r,c,r*c)))" }],
          ["TRIMRANGE_R", { formula: "=ROWS(TRIMRANGE(Data!C1:D8))" }],
          ["REGEXTEST_T", { formula: '=REGEXTEST("ASC-842-Lease","^ASC-\\d{3}")' }],
          ["REGEXTEST_F", { formula: '=REGEXTEST("IFRS-16","^ASC-\\d{3}")' }],
          ["REGEXEXT", { formula: '=REGEXEXTRACT("FY2025 Q4 Revenue","\\d{4}")' }],
          ["REGEXREP", { formula: '=REGEXREPLACE("Debt: $1,200M","\\d+","999")' }],
          ["SINGLE_VAL", { formula: "=SINGLE(Data!A1:D1)" }],
          ["ASC_FW", { formula: '=ASC("ＡＢＣ１２３")' }],
          ["JIS_HW", { formula: '=JIS("ABC123")' }],
          ["RAND_RNG", { formula: "=RAND()" }],
          ["RANDBET_RNG", { formula: "=RANDBETWEEN(10,20)" }],
          ["RANDARR_CNT", { formula: "=COUNT(RANDARRAY(3,2,1,10,TRUE))" }],
          ["ETS_LIN", { formula: "=FORECAST.ETS(9,Data!B1:B8,Data!A1:A8,0)" }],
          ["ETS_CONF", { formula: "=FORECAST.ETS.CONFINT(9,Data!B1:B8,Data!A1:A8,0.95,0)" }],
          ["ETS_SEAS", { formula: "=FORECAST.ETS.SEASONALITY(Data!B1:B8,Data!A1:A8)" }],
          ["ETS_STAT_A", { formula: "=FORECAST.ETS.STAT(Data!B1:B8,Data!A1:A8,1,0)" }],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(rawBytes, "v35_455fns.xlsx");
    const m = wb.sheets.find((s) => s.name === "Model")!;
    expect(m.cells.get("B2")!.evaluatedValue).toBe(34);
    expect(m.cells.get("B3")!.evaluatedValue).toBe(49);
    expect(m.cells.get("B4")!.evaluatedValue).toBe(10);
    expect(m.cells.get("B5")!.evaluatedValue).toBe(14);
    expect(m.cells.get("B6")!.evaluatedValue).toBe(200); // (10+20+30+40)*2
    expect(m.cells.get("B7")!.evaluatedValue).toBe(200); // 100 + 100
    expect(m.cells.get("B8")!.evaluatedValue).toBe(10); // 1+2+3+4
    expect(m.cells.get("B9")!.evaluatedValue).toBe(70); // 30+40
    expect(m.cells.get("B10")!.evaluatedValue).toBe(120); // 20+40+60
    expect(m.cells.get("B11")!.evaluatedValue).toBe(36); // (1+2+3)^2
    expect(m.cells.get("B12")!.evaluatedValue).toBe(3); // trimmed from 8 rows to 3 non-blank rows
    expect(m.cells.get("B13")!.evaluatedValue).toBe(true);
    expect(m.cells.get("B14")!.evaluatedValue).toBe(false);
    expect(m.cells.get("B15")!.evaluatedValue).toBe("2025");
    expect(m.cells.get("B16")!.evaluatedValue).toBe("Debt: $999,999M");
    expect(m.cells.get("B17")!.evaluatedValue).toBe(100);
    expect(m.cells.get("B18")!.evaluatedValue).toBe("ABC123");
    expect(m.cells.get("B19")!.evaluatedValue).toBe("ＡＢＣ１２３");
    const randVal = Number(m.cells.get("B20")!.evaluatedValue);
    expect(randVal).toBeGreaterThanOrEqual(0);
    expect(randVal).toBeLessThan(1);
    const rbVal = Number(m.cells.get("B21")!.evaluatedValue);
    expect(rbVal).toBeGreaterThanOrEqual(10);
    expect(rbVal).toBeLessThanOrEqual(20);
    expect(Number.isInteger(rbVal)).toBe(true);
    expect(m.cells.get("B22")!.evaluatedValue).toBe(6);
    expect(Math.abs(Number(m.cells.get("B23")!.evaluatedValue) - 260)).toBeLessThan(1e-6);
    expect(Number(m.cells.get("B24")!.evaluatedValue)).toBeGreaterThanOrEqual(0);
    expect(Number(m.cells.get("B25")!.evaluatedValue)).toBeGreaterThanOrEqual(0);
    const alpha = Number(m.cells.get("B26")!.evaluatedValue);
    expect(alpha).toBeGreaterThan(0);
    expect(alpha).toBeLessThanOrEqual(1);

    // OOXML [MS-XLSX] _xlfn. + _xlpm. prefixer for LAMBDA + LET!
    const prefixed = prefixOoxmlFutureFunctions("MAP(A1:A5,LAMBDA(x,IF(ISOMITTED(x),0,x*2)))");
    expect(prefixed).toContain("_xlfn.MAP(");
    expect(prefixed).toContain("_xlfn.LAMBDA(_xlpm.x,");
    expect(prefixed).toContain("_xlfn.ISOMITTED(_xlpm.x)");
  });

  test("runLeaseAudit proves clean ASC 842 Operating Lease (escalating rent, IDC, incentives, Current/Non-Current split), Finance/IFRS 16 Annuity Due, and catches material breaks + 13-pillar Deal-Room + CLI", async () => {
    // Build a mathematically exact 5-year ASC 842 Operating Lease with escalating rent, IDC ($10,000), Prepaid ($5,000), Lease Incentives ($15,000), IBR = 6.00%
    const ibr = 0.06;
    const payments = [100000, 103000, 106090, 109272.7, 112550.88];
    const idc = 10000;
    const prepaid = 5000;
    const incentives = 15000;
    const initLiab = payments.reduce((acc, p, i) => acc + p / Math.pow(1 + ibr, i + 1), 0);
    const initRou = initLiab + idc + prepaid - incentives; // = initLiab since 10k + 5k - 15k = 0
    const slExp = (payments.reduce((a, b) => a + b, 0) + idc + prepaid - incentives) / 5;

    const schedRows: any[][] = [
      ["ASC 842 Operating Lease Amortization Schedule (USD)", ""],
      ["Incremental Borrowing Rate (IBR)", ibr],
      ["Lease Term (Years)", 5],
      ["Initial Lease Liability", initLiab],
      ["Initial Direct Costs", idc],
      ["Prepaid Rent", prepaid],
      ["Lease Incentives Received", incentives],
      ["Initial ROU Asset", initRou],
      [],
      [
        "Period",
        "Beginning Lease Liability",
        "Cash Lease Payment",
        "Interest Accretion",
        "Ending Lease Liability",
        "Beginning ROU Asset",
        "ROU Amortization",
        "Ending ROU Asset",
        "Straight-Line Lease Expense",
        "Current Lease Liability",
        "Non-Current Lease Liability",
      ],
    ];

    let curLiab = initLiab;
    let curRou = initRou;
    const endLiabs: number[] = [];
    const rowsData: any[][] = [];
    for (let i = 0; i < 5; i++) {
      const pmt = payments[i]!;
      const interest = curLiab * ibr;
      const endLiab = curLiab + interest - pmt;
      const rouAmort = slExp - interest;
      const endRou = curRou - rouAmort;
      endLiabs.push(endLiab);
      rowsData.push([`Year ${i + 1}`, curLiab, pmt, interest, endLiab, curRou, rouAmort, endRou, slExp, 0, 0]);
      curLiab = endLiab;
      curRou = endRou;
    }
    // Fill Current & Non-Current split accurately (Current = principal paid next year)
    for (let i = 0; i < 5; i++) {
      const endL = endLiabs[i]!;
      const nextEnd = i < 4 ? endLiabs[i + 1]! : 0;
      const currentPortion = Math.max(0, endL - nextEnd);
      const nonCurrentPortion = Math.max(0, endL - currentPortion);
      rowsData[i]![9] = currentPortion;
      rowsData[i]![10] = nonCurrentPortion;
      schedRows.push(rowsData[i]!);
    }

    const cleanBytes = buildCleanXlsxBytes([{ name: "ASC842_Operating", rows: schedRows }]);
    const cleanWb = await parseXlsxBytes(cleanBytes, "clean_lease.xlsx");
    const cleanRep = runLeaseAudit({ xlsxModel: cleanWb });
    expect(cleanRep.overallStatus).toBe("PASS");
    expect(cleanRep.failCount).toBe(0);
    expect(cleanRep.metrics.leaseType).toBe("OPERATING");
    expect(cleanRep.metrics.paymentTiming).toBe("END");
    expect(cleanRep.metrics.frequency).toBe("ANNUAL");
    expect(cleanRep.passCount).toBeGreaterThanOrEqual(20);

    // 13-Pillar Deal-Room integration & weights sum strictly to 100%!
    const drRep = runExecutiveDiligenceSuite({ xlsxModel: cleanWb });
    expect(drRep.pillars.length).toBeGreaterThanOrEqual(13);
    expect(drRep.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const leasePillar = drRep.pillars.find((p) => p.id === "LEASE_ASC842")!;
    expect(leasePillar.status).toBe("PASS");
    expect(leasePillar.score).toBe(100);

    // Export Lease Audit .xlsx & Memo Markdown
    const expBytes = exportLeaseAuditXlsx(cleanRep, { clientName: "HQ Lease 2025" });
    const expWb = await parseXlsxBytes(expBytes, "lease_out.xlsx");
    expect(expWb.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Lease_Audit", "_Crossfoot_Lease_Schedule"]);
    const memo = buildLeaseAuditMemoMarkdown(cleanRep, { clientName: "HQ Lease 2025" });
    expect(memo).toContain("ASC 842 Operating");
    expect(memo).toContain("Initial Lease Liability");

    // Clean IFRS 16 / Finance Lease (Annuity Due beginning-of-period, horizontal layout)
    const finRate = 0.08;
    const finPmts = [50000, 50000, 50000];
    const finInitLiab = finPmts.reduce((acc, p, i) => acc + p / Math.pow(1 + finRate, i), 0); // Annuity due!
    const finAmort = finInitLiab / 3;
    const finBegL = [finInitLiab, 0, 0];
    const finInt = [0, 0, 0];
    const finEndL = [0, 0, 0];
    const finBegR = [finInitLiab, 0, 0];
    const finEndR = [0, 0, 0];
    for (let i = 0; i < 3; i++) {
      if (i > 0) {
        finBegL[i] = finEndL[i - 1]!;
        finBegR[i] = finEndR[i - 1]!;
      }
      finInt[i] = (finBegL[i]! - finPmts[i]!) * finRate;
      finEndL[i] = finBegL[i]! + finInt[i]! - finPmts[i]!;
      finEndR[i] = finBegR[i]! - finAmort;
    }
    const finBytes = buildCleanXlsxBytes([
      {
        name: "IFRS16_Finance",
        rows: [
          ["IFRS 16 Finance Lease — Annuity Due (Beginning of Period)", "", "", ""],
          ["Discount Rate (IBR)", finRate, "", ""],
          ["Initial Lease Liability", finInitLiab, "", ""],
          ["Initial ROU Asset", finInitLiab, "", ""],
          ["Line Item", "Year 1", "Year 2", "Year 3"],
          ["Beginning Lease Liability", ...finBegL],
          ["Cash Lease Payment", ...finPmts],
          ["Interest Accretion", ...finInt],
          ["Ending Lease Liability", ...finEndL],
          ["Beginning ROU Asset", ...finBegR],
          ["ROU Amortization", finAmort, finAmort, finAmort],
          ["Ending ROU Asset", ...finEndR],
          ["Total Lease Expense", finInt[0]! + finAmort, finInt[1]! + finAmort, finInt[2]! + finAmort],
        ],
      },
    ]);
    const finWb = await parseXlsxBytes(finBytes, "ifrs16.xlsx");
    const finRep = runLeaseAudit({ xlsxModel: finWb });
    expect(finRep.overallStatus).toBe("PASS");
    expect(finRep.metrics.leaseType).toBe("FINANCE");
    expect(finRep.metrics.paymentTiming).toBe("BEGINNING");

    // Broken ASC 842 Operating Lease: Incentives ADDED instead of subtracted + wrong ending balance + non-zero terminal balance!
    const badRows = schedRows.map((r) => [...r]);
    badRows[7]![1] = initLiab + idc + prepaid + incentives; // Added incentives instead of subtracting!
    badRows[14]![4] = 25000; // Terminal Ending Liability = $25,000 instead of $0!
    const badBytes = buildCleanXlsxBytes([{ name: "ASC842_Broken", rows: badRows }]);
    const badWb = await parseXlsxBytes(badBytes, "bad_lease.xlsx");
    const badRep = runLeaseAudit({ xlsxModel: badWb });
    expect(badRep.overallStatus).toBe("FAIL");
    expect(badRep.checks.some((c) => c.kind === "ROU_ASSET_INITIAL_PROOF" && c.status === "FAIL" && c.detail.includes("ADDED instead of SUBTRACTED"))).toBe(true);
    expect(badRep.checks.some((c) => c.kind === "LEASE_TERMINAL_ZERO_PROOF" && c.status === "FAIL")).toBe(true);

    // CLI `crossfoot lease` end-to-end
    const dir = mkdtempSync(join(tmpdir(), "cf-lease-cli-"));
    try {
      const cleanPath = join(dir, "clean_lease.xlsx");
      const badPath = join(dir, "bad_lease.xlsx");
      const outXlsx = join(dir, "audit.xlsx");
      const outMemo = join(dir, "memo.md");
      writeFileSync(cleanPath, cleanBytes);
      writeFileSync(badPath, badBytes);

      const okCode = await runCli(["lease", cleanPath, "--out-xlsx", outXlsx, "--out-memo", outMemo, "--fail-on-red"]);
      expect(okCode).toBe(0);
      expect(existsSync(outXlsx)).toBe(true);
      expect(existsSync(outMemo)).toBe(true);

      const failCode = await runCli(["lease", badPath, "--fail-on-red", "--json"]);
      expect(failCode).toBe(2);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("Web Studio v3.5.0 DOM & Strict CSP Invariants (#lease-panel, 13-pillar Deal-Room, ZERO inline style=, ZERO innerHTML)", () => {
    const html = readFileSync(join(import.meta.dir, "../../apps/web/public/index.html"), "utf-8");
    const mainTs = readFileSync(join(import.meta.dir, "../../apps/web/src/main.ts"), "utf-8");
    expect(html).toMatch(/Crossfoot v(?:[3-9]|[1-9]\d+)\./);
    expect(html).toContain('id="open-lease-btn"');
    expect(html).toContain('id="lease-panel"');
    expect(html).toContain('id="lease-summary-grid"');
    expect(html).toContain('id="lease-checks-tbody"');
    expect(html).toMatch(/(?:1[3-9]|[2-9]\d) Pillars/);
    expect(html).not.toMatch(/\sstyle\s*=/i);
    expect(mainTs).not.toMatch(/\.innerHTML\s*=/);
    expect(mainTs).toContain("recomputeAndRenderLeasePanel");
  });
});
