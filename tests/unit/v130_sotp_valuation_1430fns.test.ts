/**
 * Crossfoot v13.0.0 — LANDMARK 1,430 CANONICAL FUNCTIONS! (100-Pillar IC Deal-Room [100×1%=100%])
 * Platform Super-Engine #8: Institutional Sum-of-the-Parts (SOTP) Conglomerate Valuation,
 * Corporate Overhead Drag, HoldCo Discount / NAV & Spin-Off Bridge Audit Engine
 * + 10 Brand-New ODF/Calc `*_ADD` Inverse & Discrete Distribution Handlers!
 */

import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  renderSotpValuationMarkdown,
  runSotpValuationAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportSotpValuationAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

function buildCleanSotpWorkbook() {
  // Apex Industrials HoldCo — SOTP Conglomerate Valuation ($ in millions)
  //   Cloud & Automation: $400M EBITDA × 18.0x = $7,200M
  //   Aerospace Systems:  $500M EBITDA × 12.0x = $6,000M
  //   Listed JV Stake:    $250M EBITDA × 10.0x × 40% stake = $1,000M
  //   Corporate Overhead: -$100M EBITDA × 12.0x = -$1,200M (9.1% of Op EV < 15% watch)
  //   Consolidated SOTP EV = 7,200 + 6,000 + 1,000 - 1,200 = $13,000M
  //   Less: Total Debt = $3,500M; Plus: Cash = $1,000M; Less: Minority Interest = $500M -> Net Claims = $3,000M
  //   Implied SOTP Equity Value (NAV) = $10,000M
  //   FD Shares (in millions) = 100 -> Implied SOTP Value Per Share = $100.00
  //   Current Share Price = $85.00 -> Implied Upside = +17.65%, Conglomerate Discount = 15.0% (< 25% watch!)
  return buildCleanXlsxBytes([
    {
      name: "SOTP Valuation",
      rows: [
        ["Apex Industrials — Sum-of-the-Parts (SOTP) Valuation ($ in millions)", "", "", "", "", "", ""],
        ["Segment", "Valuation Methodology", "NTM EBITDA", "Applied Multiple", "Stake %", "Implied EV", "% of EV"],
        ["Cloud & Automation", "EV / EBITDA", 400, "18.0x", "100.0%", 7200, "55.4%"],
        ["Aerospace Systems", "EV / EBITDA", 500, "12.0x", "100.0%", 6000, "46.2%"],
        ["Listed JV Stake", "Public Comps", 250, "10.0x", "40.0%", 1000, "7.7%"],
        ["Corporate Overhead", "Blended Multiple", -100, "12.0x", "100.0%", -1200, "-9.2%"],
        ["Consolidated SOTP Enterprise Value", "", "", "", "", 13000, "100.0%"],
        ["Less: Total Debt", "", "", "", "", 3500, ""],
        ["Plus: Cash & Equivalents", "", "", "", "", 1000, ""],
        ["Less: Minority Interest", "", "", "", "", 500, ""],
        ["Implied SOTP Equity Value (NAV)", "", "", "", "", 10000, ""],
        ["Fully Diluted Shares (in millions)", "", "", "", "", 100, ""],
        ["Implied SOTP Value Per Share", "", "", "", "", 100.0, ""],
        ["Current Share Price", "", "", "", "", 85.0, ""],
        ["Implied Upside / (Downside)", "", "", "", "", "17.65%", ""],
        ["Conglomerate Discount", "", "", "", "", "15.0%", ""],
      ],
    },
  ]);
}

function buildBrokenSotpWorkbook() {
  // Broken SOTP catching segment EV break, positive corporate drag sign error, EV footing break, equity bridge break, NAV/Sh break & activist >25% HoldCo discount watch!
  return buildCleanXlsxBytes([
    {
      name: "SOTP Valuation",
      rows: [
        ["Broken HoldCo SOTP ($ in millions)", "", "", "", "", ""],
        ["Segment", "NTM EBITDA", "Applied Multiple", "Stake %", "Implied EV", "% of EV"],
        ["Core Software", 500, "20.0x", "100.0%", 9500, "80.0%"], // Should be 10,000! + >75% concentration!
        ["Legacy Hardware", 100, "5.0x", "100.0%", 500, "4.2%"],
        ["Corporate Overhead", -200, "10.0x", "100.0%", -2000, "-16.8%"], // 20% drag > 15% watch!
        ["Consolidated SOTP Enterprise Value", "", "", "", 9000, ""], // Should be 8,000!
        ["Less: Net Debt", "", "", "", 2000, ""],
        ["Implied SOTP Equity Value (NAV)", "", "", "", 7500, ""], // Should be 7,000 (9,000 - 2,000)!
        ["Fully Diluted Shares (in millions)", "", "", "", 100, ""],
        ["Implied SOTP Value Per Share", "", "", "", 80.0, ""], // Should be 75.0!
        ["Current Share Price", "", "", "", 50.0, ""], // 37.5% HoldCo discount > 25% watch!
        ["Conglomerate Discount", "", "", "", "20.0%", ""], // Should be 37.5%!
      ],
    },
  ]);
}

describe("Crossfoot v13.0.0 — LANDMARK 1,430 CANONICAL FUNCTIONS & Sum-of-the-Parts (SOTP) Valuation Engine", () => {
  test("clean conglomerate SOTP ties all segment EVs, corporate drag, EV-to-Equity bridge, NAV/Sh, HoldCo discount & 2-tab live COUNTIF .xlsx", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^(?:1[3-9]|[2-9]\d)\.\d+\.\d+$/);
    const wb = await parseXlsxBytes(buildCleanSotpWorkbook(), "apex_sotp.xlsx");
    const rep = runSotpValuationAudit({ xlsxModel: wb, sourceName: "apex_sotp.xlsx" });

    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.metrics.sotpScore).toBe(100);
    expect(rep.metrics.sotpGrade).toBe("A+");
    expect(rep.metrics.consolidatedSotpEv).toBeCloseTo(13_000_000_000, -2);
    expect(rep.metrics.impliedEquityValue).toBeCloseTo(10_000_000_000, -2);
    expect(rep.metrics.impliedNavPerShare).toBeCloseTo(100, 4);
    expect(rep.metrics.conglomerateDiscountPct).toBeCloseTo(15, 2);

    const md = renderSotpValuationMarkdown(rep, { clientName: "Apex Industrials" });
    expect(md).toContain("Apex Industrials");
    expect(md).toContain("$13.00B");
    expect(md).toContain("## SOTP Segment Valuation Breakdown");

    const xlsxBytes = exportSotpValuationAuditXlsx(rep, { clientName: "Apex Industrials" });
    const parsedOut = await parseXlsxBytes(xlsxBytes, "sotp_out.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_SOTP_Audit", "_Crossfoot_SOTP_Parts"]);
    const auditSheet = parsedOut.sheets[0]!;
    expect(auditSheet.cells.get("B11")?.formula).toContain("=COUNTA(A17:");
    expect(auditSheet.cells.get("B12")?.formula).toContain('=COUNTIF(I17:');
    expect(Number(auditSheet.cells.get("B12")?.evaluatedValue)).toBe(rep.passCount);
    expect(Number(auditSheet.cells.get("B14")?.evaluatedValue)).toBe(0);
  });

  test("broken SOTP catches segment EV break, gross EV footing, equity bridge, NAV/Sh, discount mismatch & concentration/drag/activist watches", async () => {
    const repBad = runSotpValuationAudit({ xlsxModel: await parseXlsxBytes(buildBrokenSotpWorkbook(), "broken_sotp.xlsx") });
    expect(repBad.overallStatus).toBe("FAIL");
    expect(repBad.checks.some((c) => c.kind === "SOTP_SEGMENT_VALUATION" && c.status === "FAIL")).toBe(true);
    expect(repBad.checks.some((c) => c.kind === "SOTP_GROSS_EV_FOOTING" && c.status === "FAIL")).toBe(true);
    expect(repBad.checks.some((c) => c.kind === "SOTP_EQUITY_BRIDGE" && c.status === "FAIL")).toBe(true);
    expect(repBad.checks.some((c) => c.kind === "SOTP_PER_SHARE_AND_DISCOUNT" && c.status === "FAIL")).toBe(true);
    expect(repBad.checks.filter((c) => c.kind === "SOTP_CONCENTRATION_WATCH" && c.status === "WARNING").length).toBeGreaterThanOrEqual(3);
  });

  test("1,430 CANONICAL FUNCTIONS — all 10 new v13.0.0 *_ADD inverse & discrete distribution handlers + ARRAYFORMULA + strict guards", () => {
    const ctx = {
      currentSheet: "Sheet1",
      getCellValue: () => ({ status: "OK" as const, value: 1 }),
    };
    expect(Number(evaluateFormula("=F.DIST_ADD(2.8,5,12,TRUE)", ctx).value)).toBeCloseTo(0.9331840799, 7);
    expect(Number(evaluateFormula("=F.INV_ADD(0.95,5,12)", ctx).value)).toBeCloseTo(3.1058752391, 7);
    expect(Number(evaluateFormula("=CHISQ.INV_ADD(0.95,8)", ctx).value)).toBeCloseTo(15.5073130559, 7);
    expect(Number(evaluateFormula("=GAMMA.INV_ADD(0.82,4,2.5)", ctx).value)).toBeCloseTo(14.2511638731, 7);
    expect(Number(evaluateFormula("=BETA.INV_ADD(0.65,3,4)", ctx).value)).toBeCloseTo(0.4966776067, 7);
    expect(Number(evaluateFormula("=BINOM.INV_ADD(20,0.35,0.8)", ctx).value)).toBe(9);
    expect(Number(evaluateFormula("=NEGBINOM.DIST_ADD(6,4,0.35,TRUE)", ctx).value)).toBeCloseTo(0.4861729836, 7);
    expect(Number(evaluateFormula("=HYPGEOM.DIST_ADD(3,10,12,30,TRUE)", ctx).value)).toBeCloseTo(0.3500249875, 7);
    expect(Number(evaluateFormula("=T.DIST.2T_ADD(2.1,14)", ctx).value)).toBeCloseTo(0.0543331460, 7);
    expect(Number(evaluateFormula("=T.INV.2T_ADD(0.05,14)", ctx).value)).toBeCloseTo(2.1447866879, 7);

    // ARRAYFORMULA broadcast + strict scalar matrix/empty/range/boolean guards!
    const arr = evaluateFormula("=ARRAYFORMULA(CHISQ.INV_ADD(HSTACK(0.90,0.95),8))", ctx);
    expect(arr.status).toBe("OK");
    expect(Number(arr.matrix?.[0]?.[1])).toBeCloseTo(15.5073130559, 6);
    expect(evaluateFormula("=F.DIST_ADD(HSTACK(1/0,2.8),5,12,TRUE)", ctx).errorCode).toBe("#DIV/0!");
    expect(evaluateFormula("=F.INV_ADD(A1:A2,5,12)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=BINOM.INV_ADD(,0.35,0.8)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=T.INV.2T_ADD(TRUE,14)", ctx).errorCode).toBe("#VALUE!");

    // 1,430/1,430 STRICTLY UNIQUE Live Calc Oracle rows verified!
    const oracleSrc = readFileSync(join(process.cwd(), "tests/oracle/libreoffice_xlsx_oracle.test.ts"), "utf8");
    const rowFormulas = [...oracleSrc.matchAll(/\{\s*formula:\s*("=[^"]+"|'=[^']+')\s*\}/g)].map((m) => m[1]!);
    expect(rowFormulas.length).toBeGreaterThanOrEqual(1430);
    expect(new Set(rowFormulas).size).toBe(rowFormulas.length);
  });

  test("CLI `crossfoot sotp` runs cleanly, respects --share-price, --shares & --fail-on-red, and exports 2-tab .xlsx + memo", async () => {
    const tmp = mkdtempSync(join(tmpdir(), "cf-v130-sotp-"));
    try {
      const cleanFile = join(tmp, "apex_sotp.xlsx");
      const brokenFile = join(tmp, "broken_sotp.xlsx");
      const outXlsx = join(tmp, "audit.xlsx");
      const outMemo = join(tmp, "memo.md");
      writeFileSync(cleanFile, buildCleanSotpWorkbook());
      writeFileSync(brokenFile, buildBrokenSotpWorkbook());

      expect(
        await runCli([
          "sotp",
          cleanFile,
          "--share-price",
          "$85.00",
          "--shares",
          "100M",
          "--client",
          "Apex Industrials",
          "--out-xlsx",
          outXlsx,
          "--out-memo",
          outMemo,
          "--fail-on-red",
        ]),
      ).toBe(0);
      expect(readFileSync(outMemo, "utf8")).toContain("Apex Industrials");
      const expParsed = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "audit.xlsx");
      expect(expParsed.sheets.map((s) => s.name)).toEqual(["_Crossfoot_SOTP_Audit", "_Crossfoot_SOTP_Parts"]);

      expect(await runCli(["sotp", brokenFile, "--fail-on-red"])).toBe(2);
      expect(await runCli(["sotp", cleanFile, "--share-price", "-10"])).toBe(1);
    } finally {
      rmSync(tmp, { recursive: true, force: true });
    }
  });

  test("Web Studio #open-sotp-btn & #sotp-panel satisfy zero-inline-style CSP & zero-innerHTML invariants", () => {
    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(html).toContain('id="open-sotp-btn"');
    expect(html).toContain('id="sotp-panel"');
    expect(html).toMatch(/Crossfoot v(?:1[3-9]|[2-9]\d)\.\d+\.\d+/);
    expect(html).not.toMatch(/\sstyle="/i);
    expect(mainTs).not.toMatch(/\.innerHTML\s*=/);
  });
});
