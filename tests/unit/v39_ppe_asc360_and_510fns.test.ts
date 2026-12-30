import { describe, expect, test } from "bun:test";
import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  buildFixedAssetsMemoMarkdown,
  CROSSFOOT_VERSION,
  runExecutiveDiligenceSuite,
  runFixedAssetsAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  exportFixedAssetsAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v3.9.0 — 510 Canonical Excel Functions (+10 New) & Commercial Engine #17 (ASC 360 PP&E & ASC 350 Intangibles)", () => {
  test("Version & +10 New Canonical Functions (TO_PERCENT, TO_DOLLARS, TO_DATE, ISBETWEEN, JOIN, SPLIT, FLATTEN, ARRAY_CONSTRAIN, REGEXMATCH, ISURL)", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^(?:3\.9|(?:[4-9]|[1-9]\d+)\.\d)\./);
    const wbBytes = buildCleanXlsxBytes([
      {
        name: "Grid",
        rows: [
          ["A", "B", "C"],
          [10, 20, 30],
          [40, 50, 60],
        ],
      },
      {
        name: "Tests",
        rows: [
          ["Metric", "Formula"],
          ["TO_PERCENT_NUM", { formula: "=TO_PERCENT(0.25)" }],
          ["TO_PERCENT_STR", { formula: '=TO_PERCENT("42.5%")' }],
          ["TO_PERCENT_TXT", { formula: '=TO_PERCENT("N/A")' }],
          ["TO_DOLLARS_STR", { formula: '=TO_DOLLARS("$1,250.75")' }],
          ["TO_DOLLARS_PAR", { formula: '=TO_DOLLARS("($500.25)")' }],
          ["TO_DATE_ISO", { formula: '=TO_DATE("2025-07-01")' }],
          ["TO_DATE_NUM", { formula: "=TO_DATE(45839)" }],
          ["ISBETWEEN_IN", { formula: "=ISBETWEEN(50, 10, 100)" }],
          ["ISBETWEEN_EDGE_INC", { formula: "=ISBETWEEN(10, 10, 100, TRUE, TRUE)" }],
          ["ISBETWEEN_EDGE_EXC", { formula: "=ISBETWEEN(10, 10, 100, FALSE, TRUE)" }],
          ["ISBETWEEN_INV", { formula: "=ISBETWEEN(50, 100, 10)" }],
          ["JOIN_RANGE", { formula: '=JOIN("-", Grid!A1:C1)' }],
          ["JOIN_MULTI", { formula: '=JOIN("|", Grid!A2:B2, 99)' }],
          ["SPLIT_DEFAULT", { formula: '=INDEX(SPLIT("Q1,Q2;Q3", ",;"), 1, 2)' }],
          ["SPLIT_EXACT", { formula: '=INDEX(SPLIT("FY24--FY25", "--", FALSE, TRUE), 1, 2)' }],
          ["SPLIT_KEEP_EMPTY", { formula: '=COLUMNS(SPLIT("a,,b", ",", TRUE, FALSE))' }],
          ["FLATTEN_SUM", { formula: "=SUM(FLATTEN(Grid!A2:C3))" }],
          ["FLATTEN_ROWS", { formula: "=ROWS(FLATTEN(Grid!A2:C3))" }],
          ["CONSTRAIN_SUM", { formula: "=SUM(ARRAY_CONSTRAIN(Grid!A2:C3, 2, 2))" }],
          ["CONSTRAIN_ROWS", { formula: "=ROWS(ARRAY_CONSTRAIN(Grid!A2:C3, 1, 2))" }],
          ["REGEXMATCH_TRUE", { formula: '=REGEXMATCH("ASC-360-PPE", "^ASC-\\d{3}")' }],
          ["REGEXMATCH_FALSE", { formula: '=REGEXMATCH("asc-360", "^ASC-\\d{3}")' }],
          ["ISURL_HTTPS", { formula: '=ISURL("https://sec.gov/edgar/search")' }],
          ["ISURL_MAIL", { formula: '=ISURL("mailto:audit@crossfoot.io")' }],
          ["ISURL_BAD", { formula: '=ISURL("not a url at all")' }],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(wbBytes, "v39_510fns.xlsx");
    const sh = wb.sheets.find((s) => s.name === "Tests")!;
    const v = (row: number) => sh.cells.get(`B${row}`)?.evaluatedValue;

    expect(v(2)).toBe(0.25);
    expect(v(3)).toBe(0.425);
    expect(v(4)).toBe("N/A");
    expect(v(5)).toBe(1250.75);
    expect(v(6)).toBe(-500.25);
    expect(v(7)).toBe(45839);
    expect(v(8)).toBe(45839);
    expect(v(9)).toBe(true);
    expect(v(10)).toBe(true);
    expect(v(11)).toBe(false);
    expect(v(12)).toBe(false);
    expect(v(13)).toBe("A-B-C");
    expect(v(14)).toBe("10|20|99");
    expect(v(15)).toBe("Q2");
    expect(v(16)).toBe("FY25");
    expect(v(17)).toBe(3);
    expect(v(18)).toBe(210);
    expect(v(19)).toBe(6);
    expect(v(20)).toBe(120); // 10+20+40+50 = 120
    expect(v(21)).toBe(1);
    expect(v(22)).toBe(true);
    expect(v(23)).toBe(false);
    expect(v(24)).toBe(true);
    expect(v(25)).toBe(true);
    expect(v(26)).toBe(false);
  });

  test("Commercial Engine #17: Clean ASC 360 PP&E + Disposals + ASC 350 Intangibles + 17-Pillar Deal-Room + Export + CLI + Broken Detection", async () => {
    const cleanBytes = buildCleanXlsxBytes([
      {
        name: "PPE_Rollforward",
        rows: [
          ["Meridian Industrials — ASC 360 PP&E & ASC 350 Intangibles Schedule ($ in thousands)", "", ""],
          ["Line Item", "FY2024", "FY2025"],
          ["Gross PP&E Rollforward", "", ""],
          ["Beginning Gross PP&E", 10_000, 11_500],
          ["Capital Expenditures", 2_000, 2_500],
          ["Disposals - Gross Cost", -500, -1_000],
          ["Ending Gross PP&E", { formula: "=B4+B5+B6", cachedValue: 11_500 }, { formula: "=C4+C5+C6", cachedValue: 13_000 }],
          ["Accumulated Depreciation", "", ""],
          ["Beginning Accumulated Depreciation", 3_000, 3_600],
          ["Depreciation Expense", 1_000, 1_200],
          ["Disposals - Accumulated Depreciation", -400, -700],
          ["Ending Accumulated Depreciation", { formula: "=B9+B10+B11", cachedValue: 3_600 }, { formula: "=C9+C10+C11", cachedValue: 4_100 }],
          ["Beginning Net PP&E", { formula: "=B4-B9", cachedValue: 7_000 }, { formula: "=C4-C9", cachedValue: 7_900 }],
          ["Ending Net PP&E", { formula: "=B7-B12", cachedValue: 7_900 }, { formula: "=C7-C12", cachedValue: 8_900 }],
          ["Disposals Summary", "", ""],
          ["Net Book Value of Disposals", 100, 300],
          ["Proceeds from Disposal", 140, 250],
          ["Gain/(Loss) on Disposal", { formula: "=B17-B16", cachedValue: 40 }, { formula: "=C17-C16", cachedValue: -50 }],
          ["ASC 350 Intangibles Rollforward", "", ""],
          ["Beginning Gross Intangibles", 4_000, 4_500],
          ["Additions to Intangibles", 500, 600],
          ["Ending Gross Intangibles", { formula: "=B20+B21", cachedValue: 4_500 }, { formula: "=C20+C21", cachedValue: 5_100 }],
          ["Beginning Accumulated Amortization", 1_200, 1_650],
          ["Amortization Expense", 450, 510],
          ["Ending Accumulated Amortization", { formula: "=B23+B24", cachedValue: 1_650 }, { formula: "=C23+C24", cachedValue: 2_160 }],
          ["Ending Net Intangibles", { formula: "=B22-B25", cachedValue: 2_850 }, { formula: "=C22-C25", cachedValue: 2_940 }],
        ],
      },
    ]);

    const cleanWb = await parseXlsxBytes(cleanBytes, "meridian_ppe.xlsx");
    const cleanRep = runFixedAssetsAudit({ xlsxModel: cleanWb });
    expect(cleanRep.overallStatus).toBe("PASS");
    expect(cleanRep.failCount).toBe(0);
    expect(cleanRep.passCount).toBeGreaterThanOrEqual(16);
    expect(cleanRep.metrics.latestGrossPpe).toBe(13_000_000);
    expect(cleanRep.metrics.latestAccumDepr).toBe(4_100_000);
    expect(cleanRep.metrics.latestNetPpe).toBe(8_900_000);
    expect(cleanRep.metrics.latestNetIntangibles).toBe(2_940_000);
    expect(cleanRep.metrics.latestDisposalGainLoss).toBe(-50_000);

    // 17+-Pillar Deal-Room integration & weights sum strictly to 100%!
    const drRep = runExecutiveDiligenceSuite({ xlsxModel: cleanWb });
    expect(drRep.pillars.length).toBeGreaterThanOrEqual(17);
    expect(drRep.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const ppePillar = drRep.pillars.find((p) => p.id === "PPE_ASC360")!;
    expect(ppePillar.status).toBe("PASS");
    expect(ppePillar.score).toBe(100);

    // Export PP&E Audit .xlsx & Memo Markdown
    const expBytes = exportFixedAssetsAuditXlsx(cleanRep, { clientName: "Meridian Industrials" });
    const expWb = await parseXlsxBytes(expBytes, "ppe_out.xlsx");
    expect(expWb.sheets.map((s) => s.name)).toEqual(["_Crossfoot_PPE_Audit", "_Crossfoot_PPE_Schedule"]);
    const memo = buildFixedAssetsMemoMarkdown(cleanRep, { clientName: "Meridian Industrials" });
    expect(memo).toContain("ASC 360 / IAS 16");
    expect(memo).toContain("ASC 350");

    // Non-PP&E plain 3-statement exclusion (0% false positives!)
    const plainBs = buildCleanXlsxBytes([
      {
        name: "Balance_Sheet",
        rows: [
          ["Line Item", "FY2025"],
          ["Cash", 50_000_000],
          ["Net PP&E", 25_000_000],
          ["CapEx", 4_000_000],
          ["Depreciation Expense", 3_000_000],
        ],
      },
    ]);
    expect(runFixedAssetsAudit({ xlsxModel: await parseXlsxBytes(plainBs, "plain_bs.xlsx") }).overallStatus).toBe("INCOMPLETE");

    // Straight-Line Useful Life Proof + Contra-Negative Accum Depr + Broken PP&E detection
    const brokenBytes = buildCleanXlsxBytes([
      {
        name: "Fixed_Assets_Broken",
        rows: [
          ["ASC 360 Fixed Assets Schedule (USD)", ""],
          ["Line Item", "FY2025"],
          ["Beginning Gross PP&E", 1_000_000],
          ["Capital Expenditures", 200_000],
          ["Disposals - Gross Cost", -100_000],
          ["Ending Gross PP&E", 1_250_000], // Break! 1,000k + 200k - 100k = 1,100k!
          ["Beginning Accumulated Depreciation", 900_000],
          ["Depreciation Expense", 400_000],
          ["Disposals - Accumulated Depreciation", -150_000], // Break! Accum depr removed (150k) > Gross disposed (100k)!
          ["Ending Accumulated Depreciation", 1_300_000], // Break! Rollforward=1,150k AND exceeds 1,250k ceiling!
          ["Ending Net PP&E", 100_000], // Break! 1,250k - 1,300k = -50k!
          ["Net Book Value of Disposals", 50_000],
          ["Proceeds from Disposal", 80_000],
          ["Gain/(Loss) on Disposal", 99_000], // Break! 80k - 50k = 30k!
          ["Depreciable Base", 900_000],
          ["Salvage Value", 100_000],
          ["Useful Life", 10], // SL = 900k / 10 = 90k != 400k!
        ],
      },
    ]);
    const badRep = runFixedAssetsAudit({ xlsxModel: await parseXlsxBytes(brokenBytes, "bad_ppe.xlsx") });
    expect(badRep.overallStatus).toBe("FAIL");
    expect(badRep.checks.some((c) => c.kind === "PPE_GROSS_COST_ROLLFORWARD" && c.status === "FAIL")).toBe(true);
    expect(badRep.checks.some((c) => c.kind === "PPE_ACCUM_DEPR_ROLLFORWARD" && c.status === "FAIL")).toBe(true);
    expect(badRep.checks.some((c) => c.kind === "PPE_NET_BOOK_VALUE_PROOF" && c.status === "FAIL")).toBe(true);
    expect(badRep.checks.some((c) => c.kind === "PPE_DISPOSAL_GAIN_LOSS_PROOF" && c.status === "FAIL")).toBe(true);
    expect(badRep.checks.some((c) => c.kind === "PPE_USEFUL_LIFE_SL_PROOF" && c.status === "FAIL")).toBe(true);

    // CLI `crossfoot ppe` end-to-end
    const dir = mkdtempSync(join(tmpdir(), "cf-ppe-cli-"));
    try {
      const cleanPath = join(dir, "clean_ppe.xlsx");
      const badPath = join(dir, "bad_ppe.xlsx");
      const outXlsx = join(dir, "ppe_audit.xlsx");
      const outMemo = join(dir, "ppe_memo.md");
      writeFileSync(cleanPath, cleanBytes);
      writeFileSync(badPath, brokenBytes);

      const okCode = await runCli(["ppe", cleanPath, "--out-xlsx", outXlsx, "--out-memo", outMemo, "--fail-on-red"]);
      expect(okCode).toBe(0);
      expect(existsSync(outXlsx)).toBe(true);
      expect(existsSync(outMemo)).toBe(true);

      const failCode = await runCli(["ppe", badPath, "--fail-on-red", "--json"]);
      expect(failCode).toBe(2);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("Web Studio v3.9.0 DOM & Strict CSP Invariants (#ppe-panel, 17-pillar Deal-Room, ZERO inline style=, ZERO innerHTML)", () => {
    const html = readFileSync(join(import.meta.dir, "../../apps/web/public/index.html"), "utf-8");
    const mainTs = readFileSync(join(import.meta.dir, "../../apps/web/src/main.ts"), "utf-8");
    expect(html).toMatch(/Crossfoot v(?:3\.9|(?:[4-9]|[1-9]\d+)\.\d)\./);
    expect(html).toContain('id="open-ppe-btn"');
    expect(html).toContain('id="ppe-panel"');
    expect(html).toContain('id="ppe-summary-grid"');
    expect(html).toContain('id="ppe-checks-tbody"');
    expect(html).toMatch(/\b(?:1[7-9]|[2-9]\d)\s+Pillars\b/);
    expect(html).not.toMatch(/\sstyle\s*=/i);
    expect(mainTs).not.toMatch(/\.innerHTML\s*=/);
    expect(mainTs).toContain("recomputeAndRenderPpePanel");
  });
});
