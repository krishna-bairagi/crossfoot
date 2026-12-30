import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  buildCapTableMemoMarkdown,
  runCapTableAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  exportCapTableAuditXlsx,
  parseXlsxBytes,
  prefixOoxmlFutureFunctions,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v3.2.0 — Institutional Cap Table, SAFE & ASC 260 Diluted EPS Engine + 383 Institutional Excel Functions (+24 New)", () => {
  test("all 24 new Excel functions evaluate accurately (AGGREGATE, TEXT, CEILING/FLOOR, ISERR, CONCATENATE, HYPERLINK, 7 stats, BINOM.DIST.RANGE, BESSEL I/J/K/Y, AMORLINC/DEGRC, ODDLPRICE/YIELD, CONVERT)", async () => {
    const xlsx = buildCleanXlsxBytes([
      {
        name: "Fn383",
        rows: [
          ["Fn", "Formula", "Data"],
          ["AGG_SUM_IGNERR", { formula: "=AGGREGATE(9,6,C2:C5)" }, 10],
          ["AGG_LARGE2", { formula: "=AGGREGATE(14,6,C2:C5,2)" }, { formula: "=1/0" }],
          ["TEXT_CURR", { formula: '=TEXT(12345.678,"$#,##0.00")' }, 30],
          ["TEXT_DATE", { formula: '=TEXT(DATE(2025,7,1),"yyyy-mm-dd")' }, 20],
          ["CONCATENATE", { formula: '=CONCATENATE("Series ","B")' }],
          ["ISERR_DIV0", { formula: "=ISERR(1/0)" }],
          ["ISERR_NA", { formula: "=ISERR(NA())" }],
          ["CEILING_NEG", { formula: "=CEILING(-4.3,2)" }],
          ["FLOOR_NEG", { formula: "=FLOOR(-4.3,2)" }],
          ["HYPERLINK", { formula: '=HYPERLINK("https://crossfoot.io","Open Model")' }],
          ["CHIDIST", { formula: "=CHIDIST(18.307,10)" }],
          ["GAMMADIST", { formula: "=GAMMADIST(10,9,2,FALSE)" }],
          ["WEIBULL", { formula: "=WEIBULL(105,20,100,TRUE)" }],
          ["LOGNORMDIST", { formula: "=LOGNORMDIST(4,3.5,1.2)" }],
          ["LOGINV", { formula: "=LOGINV(0.5,3.5,1.2)" }],
          ["BINOM_RANGE", { formula: "=BINOM.DIST.RANGE(10,0.5,4,6)" }],
          ["BESSELI", { formula: "=BESSELI(1.5,1)" }],
          ["BESSELJ", { formula: "=BESSELJ(1.9,2)" }],
          ["BESSELK", { formula: "=BESSELK(1.5,1)" }],
          ["BESSELY", { formula: "=BESSELY(2.5,1)" }],
          ["AMORLINC", { formula: "=AMORLINC(2400,DATE(2008,8,19),DATE(2008,12,31),300,1,0.15,1)" }],
          ["AMORDEGRC", { formula: "=AMORDEGRC(2400,DATE(2008,8,19),DATE(2008,12,31),300,1,0.15,1)" }],
          ["CONVERT_MI_KM", { formula: '=CONVERT(10,"mi","km")' }],
          ["CONVERT_C_F", { formula: '=CONVERT(0,"C","F")' }],
          ["ODDLPRICE", { formula: "=ODDLPRICE(DATE(2025,2,7),DATE(2025,6,15),DATE(2024,10,15),0.0375,0.0405,100,2,0)" }],
          ["ODDLYIELD", { formula: "=ODDLYIELD(DATE(2025,2,7),DATE(2025,6,15),DATE(2024,10,15),0.0375,99.875,100,2,0)" }],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(xlsx, "fn383.xlsx");
    const sh = wb.sheets[0]!;
    const v = (r: number) => sh.cells.get(`B${r}`)!.evaluatedValue;

    expect(v(2)).toBe(60); // 10 + 30 + 20 ignoring #DIV/0!
    expect(v(3)).toBe(20); // 2nd largest of [10, 20, 30]
    expect(v(4)).toBe("$12,345.68");
    expect(v(5)).toBe("2025-07-01");
    expect(v(6)).toBe("Series B");
    expect(v(7)).toBe(true);
    expect(v(8)).toBe(false);
    expect(v(9)).toBe(-4);
    expect(v(10)).toBe(-6);
    expect(v(11)).toBe("Open Model");
    expect(Number(v(12))).toBeCloseTo(0.050000589, 7);
    expect(Number(v(13))).toBeCloseTo(0.0326390197, 8);
    expect(Number(v(14))).toBeCloseTo(1 - Math.exp(-Math.pow(1.05, 20)), 7);
    expect(Number(v(15))).toBeCloseTo(0.039083556, 7);
    expect(Number(v(16))).toBeCloseTo(Math.exp(3.5), 7);
    expect(Number(v(17))).toBeCloseTo(0.65625, 10);
    expect(Number(v(18))).toBeCloseTo(0.9816664286, 7);
    expect(Number(v(19))).toBeCloseTo(0.3299257286, 7);
    expect(Number(v(20))).toBeCloseTo(0.2773878005, 7);
    expect(Number(v(21))).toBeCloseTo(0.145918138, 7);
    expect(Number(v(22))).toBeCloseTo(360, 6);
    expect(Number(v(23))).toBeGreaterThan(500);
    expect(Number(v(24))).toBeCloseTo(16.09344, 7);
    expect(Number(v(25))).toBeCloseTo(32, 7);
    expect(Number(v(26))).toBeCloseTo(99.878286, 4);
    expect(Number(v(27))).toBeCloseTo(0.04059, 4);

    // _xlfn. prefixing check (RT22-06 + [MS-XLSX] 2.2.2: both BINOM.DIST.RANGE and AGGREGATE take _xlfn.!)
    expect(prefixOoxmlFutureFunctions("BINOM.DIST.RANGE(10,0.5,4,6)+AGGREGATE(9,6,A1:A5)")).toBe(
      "_xlfn.BINOM.DIST.RANGE(10,0.5,4,6)+_xlfn.AGGREGATE(9,6,A1:A5)",
    );
  });

  test("runCapTableAudit ties clean Series B cap table & catches broken FD sum, ownership != 100%, SAFE cap/discount error, underwater TSM & anti-dilutive EPS + Pillar 10 + CLI", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^(?:[3-9]|[1-9]\d+)\./);

    // 1. Clean Series B Cap Table + SAFE + ASC 260 TSM EPS
    // Basic Shares = 10,000,000; Options = 1,000,000 @ $2.50 strike; Share Price = $10.00 -> TSM incr = 750,000 -> Diluted = 10,750,000
    // Pre-Money = $80M, New Investment = $20M, Post-Money = $100M, FD Shares = 10,000,000 -> Share Price = $10.00
    // SAFE Cap = $60M on 8,000,000 pre-money shares = $7.50 vs 20% discount ($8.00) -> min = $7.50!
    const cleanBytes = buildCleanXlsxBytes([
      {
        name: "Cap_Table",
        rows: [
          ["Security / Class", "Shares", "Ownership %"],
          ["Founders Common", 5_000_000, { formula: "=B2/B7", styleIdx: 2 }],
          ["Series A Preferred", 1_500_000, { formula: "=B3/B7", styleIdx: 2 }],
          ["Series B Preferred", 2_000_000, { formula: "=B4/B7", styleIdx: 2 }],
          ["Employee Options Outstanding", 500_000, { formula: "=B5/B7", styleIdx: 2 }],
          ["Unallocated Option Pool", 1_000_000, { formula: "=B6/B7", styleIdx: 2 }],
          ["Total Fully Diluted Shares", { formula: "=SUM(B2:B6)" }, { formula: "=SUM(C2:C6)", styleIdx: 2 }],
          ["Pre-Money Valuation", 80_000_000, null],
          ["New Investment", 20_000_000, null],
          ["Post-Money Valuation", { formula: "=B8+B9" }, null],
          ["Price Per Share", { formula: "=B10/B7" }, null],
          ["SAFE Valuation Cap", 60_000_000, null],
          ["SAFE Discount %", { value: 0.2, styleIdx: 2 }, null],
          ["SAFE Conversion Price", 7.5, null],
          ["Basic Shares Outstanding", 8_000_000, null],
          ["Option Strike Price", 2.5, null],
          // TSM on 500,000 options @ $2.50 strike vs $10 price = 500,000 * 0.75 = 375,000 -> Diluted = 8,375,000
          ["Diluted Weighted Average Shares", 8_375_000, null],
          ["Net Income", 16_750_000, null],
          ["Basic EPS", { formula: "=B18/B15" }, null],
          ["Diluted EPS", { formula: "=B18/B17" }, null],
        ],
      },
    ]);
    const cleanWb = await parseXlsxBytes(cleanBytes, "clean_captable.xlsx");
    const cleanRep = runCapTableAudit({ xlsxModel: cleanWb });
    expect(cleanRep.overallStatus).toBe("PASS");
    expect(cleanRep.failCount).toBe(0);
    expect(cleanRep.passCount).toBeGreaterThanOrEqual(8);

    // Pillar 10 activates inside 10-pillar Unified IC Deal-Room Suite (weights === 100%)!
    const drRep = runExecutiveDiligenceSuite({ xlsxModel: cleanWb });
    expect(drRep.pillars.length).toBeGreaterThanOrEqual(10);
    expect(drRep.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const capPillar = drRep.pillars.find((p) => p.id === "CAP_TABLE")!;
    expect(capPillar.status).toBe("PASS");
    expect(capPillar.score).toBe(100);

    // Export .xlsx with live =COUNTIF & Markdown memo
    const expBytes = exportCapTableAuditXlsx(cleanRep, { clientName: "Apex Cloud Inc" });
    const expWb = await parseXlsxBytes(expBytes, "cap_out.xlsx");
    expect(expWb.sheets.find((s) => s.name === "_Crossfoot_CapTable_Audit")!.cells.get("F2")?.evaluatedValue).toBe(0);
    expect(buildCapTableMemoMarkdown(cleanRep)).toContain("Fully Diluted Cap Table Waterfall");

    // 2. Adversarial Cap Table:
    //    - Ownership sums to 92% (missing 8% option pool!)
    //    - FD Shares plugged (11M vs sum 10M!)
    //    - Underwater options ($15 strike >= $10 share price) illegally added to Diluted Shares (anti-dilutive!)
    //    - Diluted EPS ($2.50) > Basic EPS ($2.00) on positive Net Income (ASC 260 violation!)
    const badBytes = buildCleanXlsxBytes([
      {
        name: "Cap_Table",
        rows: [
          ["Security / Class", "Shares", "Ownership %"],
          ["Founders Common", 6_000_000, { value: 0.6, styleIdx: 2 }],
          ["Series A Preferred", 4_000_000, { value: 0.32, styleIdx: 2 }], // Sums to 92% != 100%!
          ["Total Fully Diluted Shares", 12_500_000, null], // Sum is 11M (6M+4M+1M) -> 1.5M break!
          ["Price Per Share", 10.0, null],
          ["Basic Shares Outstanding", 10_000_000, null],
          ["Employee Options Outstanding", 1_000_000, null],
          ["Option Strike Price", 15.0, null], // Underwater ($15 >= $10)!
          ["Diluted Weighted Average Shares", 11_000_000, null], // Illegally includes 1M underwater options!
          ["Net Income", 20_000_000, null],
          ["Basic EPS", 2.0, null],
          ["Diluted EPS", 2.5, null], // Diluted > Basic -> ASC 260 Anti-Dilution FAIL!
        ],
      },
    ]);
    const badWb = await parseXlsxBytes(badBytes, "bad_captable.xlsx");
    const badRep = runCapTableAudit({ xlsxModel: badWb });
    expect(badRep.overallStatus).toBe("FAIL");
    expect(badRep.checks.some((c) => c.kind === "FD_SHARE_WATERFALL" && c.status === "FAIL")).toBe(true);
    expect(badRep.checks.some((c) => c.kind === "OWNERSHIP_SUM_100" && c.status === "FAIL")).toBe(true);
    expect(badRep.checks.some((c) => c.kind === "TSM_ANTIDILUTIVE_GUARD" && c.status === "FAIL")).toBe(true);
    expect(badRep.checks.some((c) => c.kind === "EPS_ANTIDILUTION_GUARD" && c.status === "FAIL")).toBe(true);

    // CLI `crossfoot captable` exits 2 under --fail-on-red!
    const dir = mkdtempSync(join(tmpdir(), "cf-v32-cli-"));
    try {
      const p = join(dir, "bad_cap.xlsx");
      const outX = join(dir, "cap.xlsx");
      writeFileSync(p, badBytes);
      const code = await runCli(["captable", p, "--out-xlsx", outX, "--fail-on-red", "--json"]);
      expect(code).toBe(2);
      expect(readFileSync(outX).byteLength).toBeGreaterThan(500);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("Web Studio v3.2.0 DOM & Strict CSP Invariants (#captable-panel, 10-pillar Deal-Room, ZERO inline style=, ZERO innerHTML)", () => {
    const html = readFileSync(join(import.meta.dir, "../../apps/web/public/index.html"), "utf-8");
    const mainTs = readFileSync(join(import.meta.dir, "../../apps/web/src/main.ts"), "utf-8");
    expect(html).toContain(`Crossfoot v${CROSSFOOT_VERSION}`);
    expect(html).toContain('id="open-captable-btn"');
    expect(html).toContain('id="captable-panel"');
    expect(html).toContain('id="captable-holders-grid"');
    expect(html).toContain('id="captable-checks-tbody"');
    expect(html).toContain("Pillars");
    expect(html).not.toMatch(/\sstyle\s*=/i);
    expect(mainTs).toContain("recomputeAndRenderCapTablePanel");
    expect(mainTs).not.toMatch(/\.innerHTML\s*=/);
  });
});
