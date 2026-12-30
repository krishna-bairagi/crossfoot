import { describe, expect, test } from "bun:test";
import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  buildCeclMemoMarkdown,
  CROSSFOOT_VERSION,
  runCeclAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  exportCeclAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v4.1.0 — 530 Canonical Excel Functions (+10 New) & Commercial Engine #19 (ASC 326 / IFRS 9 CECL & AR Aging)", () => {
  test("Version & +10 New Canonical Functions (POW, UMINUS, UPLUS, UNARY_PERCENT, AVERAGE.WEIGHTED, COUNTUNIQUE, COUNTUNIQUEIFS, ISDATE, PERCENTIF, SORTN)", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^(?:[4-9]|[1-9]\d+)\.\d+\.\d+$/);
    const wbBytes = buildCleanXlsxBytes([
      {
        name: "Data",
        rows: [
          ["Dept", "Score", "Weight"],
          ["Eng", 90, 2],
          ["Sales", 80, 1],
          ["Eng", 90, 3],
          ["Ops", 70, 4],
          ["Sales", 95, 2],
        ],
      },
      {
        name: "Tests",
        rows: [
          ["Metric", "Formula"],
          ["POW_SCALAR", { formula: "=POW(2, 10)" }],
          ["POW_ARRAY", { formula: "=SUM(POW(SEQUENCE(3,1,1,1), 2))" }],
          ["UMINUS", { formula: "=UMINUS(42.5)" }],
          ["UPLUS", { formula: "=UPLUS(-7)" }],
          ["UNARY_PCT", { formula: "=UNARY_PERCENT(25)" }],
          ["AVG_W", { formula: "=AVERAGE.WEIGHTED(Data!B2:B6, Data!C2:C6)" }],
          ["COUNTUNIQUE", { formula: "=COUNTUNIQUE(Data!A2:A6)" }],
          ["COUNTUNIQUEIFS", { formula: '=COUNTUNIQUEIFS(Data!B2:B6, Data!A2:A6, "Eng")' }],
          ["ISDATE_STR", { formula: '=ISDATE("2025-07-01")' }],
          ["ISDATE_CALL", { formula: "=ISDATE(DATE(2025,7,1))" }],
          ["ISDATE_NUM", { formula: "=ISDATE(45839)" }],
          ["PERCENTIF", { formula: '=PERCENTIF(Data!A2:A6, "Eng")' }],
          ["SORTN_TOP2", { formula: "=INDEX(SORTN(Data!A2:B6, 2, 0, 2, FALSE), 1, 2)" }],
          ["SORTN_TIES", { formula: "=ROWS(SORTN(Data!B2:B6, 2, 1, 1, FALSE))" }],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(wbBytes, "v41_530fns.xlsx");
    const sh = wb.sheets.find((s) => s.name === "Tests")!;
    const v = (r: number) => sh.cells.get(`B${r}`)?.evaluatedValue;
    expect(v(2)).toBe(1024);
    expect(v(3)).toBe(14); // 1+4+9
    expect(v(4)).toBe(-42.5);
    expect(v(5)).toBe(-7);
    expect(v(6)).toBe(0.25);
    // (90*2 + 80*1 + 90*3 + 70*4 + 95*2) / (2+1+3+4+2) = (180+80+270+280+190)/12 = 1000/12
    expect(Number(v(7))).toBeCloseTo(1000 / 12, 6);
    expect(v(8)).toBe(3); // Eng, Sales, Ops
    expect(v(9)).toBe(1); // Both Eng rows have score 90 -> 1 unique score!
    expect(v(10)).toBe(true);
    expect(v(11)).toBe(true);
    expect(v(12)).toBe(false);
    expect(v(13)).toBe(0.4); // 2 of 5
    expect(v(14)).toBe(95); // Highest score
    expect(v(15)).toBe(3); // 95, 90, 90 (tie at 2nd position included in tiesMode=1!)
  });

  test("Commercial Engine #19: Clean ASC 326 CECL AR Aging + Loss Matrix + Allowance Rollforward + Net AR + 19-Pillar Deal-Room + Export + CLI + Broken Detection", async () => {
    const cleanBytes = buildCleanXlsxBytes([
      {
        name: "CECL_Allowance",
        rows: [
          ["Meridian SaaS — ASC 326 / IFRS 9 CECL Credit Loss Schedule ($ in thousands)", "", ""],
          ["Line Item", "FY2024", "FY2025"],
          ["AR Aging Schedule", "", ""],
          ["Current AR", 10_000, 12_000],
          ["1-30 Days Past Due", 3_000, 4_000],
          ["31-60 Days Past Due", 1_000, 1_500],
          ["61-90 Days Past Due", 500, 500],
          ["90+ Days Past Due", 500, 1_000],
          ["Gross Accounts Receivable", { formula: "=SUM(B4:B8)", cachedValue: 15_000 }, { formula: "=SUM(C4:C8)", cachedValue: 19_000 }],
          ["Expected Credit Loss Rates", "", ""],
          ["Current Loss Rate", { value: 0.01, styleIdx: 2 }, { value: 0.01, styleIdx: 2 }],
          ["1-30 Days Loss Rate", { value: 0.03, styleIdx: 2 }, { value: 0.03, styleIdx: 2 }],
          ["31-60 Days Loss Rate", { value: 0.10, styleIdx: 2 }, { value: 0.10, styleIdx: 2 }],
          ["61-90 Days Loss Rate", { value: 0.25, styleIdx: 2 }, { value: 0.25, styleIdx: 2 }],
          ["90+ Days Loss Rate", { value: 0.50, styleIdx: 2 }, { value: 0.50, styleIdx: 2 }],
          // FY24 Req = 100 + 90 + 100 + 125 + 250 = 665; FY25 Req = 120 + 120 + 150 + 125 + 500 = 1,015
          ["Allowance Rollforward", "", ""],
          ["Beginning Allowance", 500, 665],
          ["Credit Loss Provision", 300, 500],
          ["Write-Offs", -150, -180],
          ["Recoveries", 15, 30],
          ["Ending Allowance", { formula: "=B17+B18+B19+B20", cachedValue: 665 }, { formula: "=C17+C18+C19+C20", cachedValue: 1_015 }],
          ["Net Accounts Receivable", { formula: "=B9-B21", cachedValue: 14_335 }, { formula: "=C9-C21", cachedValue: 17_985 }],
        ],
      },
    ]);

    const cleanWb = await parseXlsxBytes(cleanBytes, "meridian_cecl.xlsx");
    const cleanRep = runCeclAudit({ xlsxModel: cleanWb });
    expect(cleanRep.overallStatus).toBe("PASS");
    expect(cleanRep.failCount).toBe(0);
    expect(cleanRep.passCount).toBe(11);
    expect(cleanRep.metrics.latestGrossAr).toBe(19_000_000);
    expect(cleanRep.metrics.latestEndAllowance).toBe(1_015_000);
    expect(cleanRep.metrics.latestNetAr).toBe(17_985_000);

    // 19+ Pillar Deal-Room integration & weights sum strictly to 100%!
    const drRep = runExecutiveDiligenceSuite({ xlsxModel: cleanWb });
    expect(drRep.pillars.length).toBeGreaterThanOrEqual(19);
    expect(drRep.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const ceclPillar = drRep.pillars.find((p) => p.id === "CECL_ASC326")!;
    expect(ceclPillar.status).toBe("PASS");
    expect(ceclPillar.score).toBe(100);

    // Export CECL Audit .xlsx & Memo Markdown
    const expBytes = exportCeclAuditXlsx(cleanRep, { clientName: "Meridian SaaS", engagementPeriod: "FY2025", preparedBy: "KB", reviewer: "CF" });
    const expWb = await parseXlsxBytes(expBytes, "cecl_out.xlsx");
    expect(expWb.sheets.map((s) => s.name)).toEqual(["_Crossfoot_CECL_Audit", "_Crossfoot_CECL_Schedule"]);
    const memo = buildCeclMemoMarkdown(cleanRep, { clientName: "Meridian SaaS" });
    expect(memo).toContain("ASC 326 / IFRS 9");

    // Non-CECL plain BS exclusion (0% false positives!)
    const plainBs = buildCleanXlsxBytes([
      {
        name: "Balance_Sheet",
        rows: [
          ["Line Item", "FY2025"],
          ["Cash", 50_000_000],
          ["Accounts Receivable", 18_000_000],
          ["Inventory", 12_000_000],
        ],
      },
    ]);
    expect(runCeclAudit({ xlsxModel: await parseXlsxBytes(plainBs, "plain_bs.xlsx") }).overallStatus).toBe("INCOMPLETE");

    // Broken CECL schedule detection
    const brokenBytes = buildCleanXlsxBytes([
      {
        name: "ASC326_Broken",
        rows: [
          ["ASC 326 CECL Schedule (USD)", ""],
          ["Line Item", "FY2025"],
          ["Current AR", 10_000],
          ["1-30 Days Past Due", 2_000],
          ["90+ Days Past Due", 1_000],
          ["Gross Accounts Receivable", 14_500], // Break! Sum = 13,000!
          ["Current Loss Rate", { value: 0.05, styleIdx: 2 }],
          ["1-30 Days Loss Rate", { value: 0.02, styleIdx: 2 }], // Non-monotonic warning!
          ["90+ Days Loss Rate", { value: 0.50, styleIdx: 2 }],
          ["Beginning Allowance", 500],
          ["Credit Loss Provision", 600],
          ["Write-Offs", -200],
          ["Ending Allowance", 1_500], // Break! Rollforward=900 & Matrix=500+40+500=1,040!
          ["Net Accounts Receivable", 14_000], // Break! 14,500 - 1,500 = 13,000!
        ],
      },
    ]);
    const badRep = runCeclAudit({ xlsxModel: await parseXlsxBytes(brokenBytes, "bad_cecl.xlsx") });
    expect(badRep.overallStatus).toBe("FAIL");
    expect(badRep.checks.some((c) => c.kind === "CECL_AGING_BUCKET_SUM_PROOF" && c.status === "FAIL")).toBe(true);
    expect(badRep.checks.some((c) => c.kind === "CECL_EXPECTED_LOSS_MATRIX_PROOF" && c.status === "FAIL")).toBe(true);
    expect(badRep.checks.some((c) => c.kind === "CECL_EXPECTED_LOSS_MATRIX_PROOF" && c.status === "WARNING")).toBe(true);
    expect(badRep.checks.some((c) => c.kind === "CECL_ALLOWANCE_ROLLFORWARD_PROOF" && c.status === "FAIL")).toBe(true);
    expect(badRep.checks.some((c) => c.kind === "CECL_NET_AR_PROOF" && c.status === "FAIL")).toBe(true);

    // CLI `crossfoot cecl` end-to-end
    const dir = mkdtempSync(join(tmpdir(), "cf-cecl-cli-"));
    try {
      const cleanPath = join(dir, "clean_cecl.xlsx");
      const badPath = join(dir, "bad_cecl.xlsx");
      const outXlsx = join(dir, "cecl_audit.xlsx");
      const outMemo = join(dir, "cecl_memo.md");
      writeFileSync(cleanPath, cleanBytes);
      writeFileSync(badPath, brokenBytes);

      const okCode = await runCli(["cecl", cleanPath, "--out-xlsx", outXlsx, "--out-memo", outMemo, "--fail-on-red"]);
      expect(okCode).toBe(0);
      expect(existsSync(outXlsx)).toBe(true);
      expect(existsSync(outMemo)).toBe(true);

      const failCode = await runCli(["cecl", badPath, "--fail-on-red", "--json"]);
      expect(failCode).toBe(2);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("Web Studio v4.1.0 DOM & Strict CSP Invariants (#cecl-panel, 19-pillar Deal-Room, ZERO inline style=, ZERO innerHTML)", () => {
    const html = readFileSync(join(import.meta.dir, "../../apps/web/public/index.html"), "utf-8");
    const mainTs = readFileSync(join(import.meta.dir, "../../apps/web/src/main.ts"), "utf-8");
    expect(html).toMatch(/Crossfoot v(?:[4-9]|[1-9]\d+)\.\d+\.\d+/);
    expect(html).toContain('id="open-cecl-btn"');
    expect(html).toContain('id="cecl-panel"');
    expect(html).toContain('id="cecl-summary-grid"');
    expect(html).toContain('id="cecl-checks-tbody"');
    expect(html).toMatch(/\b(19|[2-9]\d)\s+Pillars/);
    expect(html).not.toMatch(/\sstyle\s*=/i);
    expect(mainTs).not.toMatch(/\.innerHTML\s*=/);
    expect(mainTs).toContain("recomputeAndRenderCeclPanel");
  });
});
