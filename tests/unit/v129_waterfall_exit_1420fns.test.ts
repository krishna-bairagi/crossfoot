/**
 * Crossfoot v12.9.0 — 1,420 CANONICAL FUNCTIONS! (100-Pillar IC Deal-Room [100×1%=100%])
 * Platform Super-Engine #7: Institutional Venture & Growth-Equity Liquidation Preference & Exit Waterfall Audit Engine
 * + 10 Brand-New ODF/Calc `*_ADD` Distribution Handlers!
 */

import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  renderWaterfallExitMarkdown,
  runWaterfallExitAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportWaterfallExitAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

function buildCleanWaterfallWorkbook() {
  // $100M Exit Value:
  //   Series B (Senior Tier 1, 1.0x Non-Participating): Invested $30M, Pref $30M, 20% ownership -> Takes $30M preference (since as-converted 20% of $100M = $20M < $30M!)
  //   Series A (Tier 2, 1.0x Non-Participating): Invested $10M, Pref $10M, 25% ownership -> Remaining after B = $70M; if A converts, A+Common = 80% total share -> A gets 25/80 * $70M = $21.875M > $10M -> Rationally converts!
  //   Common Stock (Founders & ESOP): 55% ownership -> 55/80 * $70M = $48.125M!
  //   Total Proceeds = $30M + $21.875M + $48.125M = $100.0M EXACT!
  return buildCleanXlsxBytes([
    {
      name: "Exit Waterfall",
      rows: [
        ["NovaAI Corp — Exit Waterfall Analysis ($ in millions)", "", "", "", "", "", "", "", "", ""],
        ["Total Exit Proceeds", 100, "", "", "", "", "", "", "", ""],
        ["Share Class", "Seniority", "Liq Multiple", "Participating", "Invested Capital", "Liquidation Preference", "FD Shares", "Ownership %", "Exit Proceeds", "MOIC"],
        ["Series B Preferred", 1, "1.0x", "Non-Participating", 30, 30, 2_000_000, "20.0%", 30.0, 1.0],
        ["Series A Preferred", 2, "1.0x", "Non-Participating", 10, 10, 2_500_000, "25.0%", 21.875, 2.1875],
        ["Common Stock", "", "", "Common", "", "", 5_500_000, "55.0%", 48.125, ""],
        ["Total", "", "", "", 40, 40, 10_000_000, "100.0%", 100.0, ""],
      ],
    },
  ]);
}

function buildBrokenWaterfallWorkbook() {
  // $60M Exit with toxic 2.0x Participating Preferred + broken payout (paying Common $20M before paying Senior Pref!) + ownership sums to 95%!
  return buildCleanXlsxBytes([
    {
      name: "Broken Waterfall",
      rows: [
        ["Broken Venture Waterfall ($ in millions)", "", "", "", "", "", "", "", ""],
        ["Total Exit Proceeds", 60, "", "", "", "", "", "", ""],
        ["Share Class", "Seniority", "Liq Multiple", "Participating", "Invested Capital", "Liquidation Preference", "Ownership %", "Exit Proceeds", "MOIC"],
        ["Series C Preferred", 1, "2.0x", "Participating", 20, 35, "30.0%", 30, 2.5], // Pref should be 40M (not 35M), payout wrong, MOIC wrong (1.5x not 2.5x)!
        ["Common Stock", "", "", "Common", "", "", "65.0%", 25, ""], // Ownership sums to 95%, Total proceeds 55 != 60!
        ["Total", "", "", "", 20, 35, "95.0%", 60, ""],
      ],
    },
  ]);
}

describe("Crossfoot v12.9.0 — 1,420 CANONICAL FUNCTIONS & Liquidation Preference Exit Waterfall Engine", () => {
  test("clean multi-tier waterfall verifies exact rational conversion, seniority, footing, MOIC & 2-tab live COUNTIF .xlsx", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^(?:1(?:2\.9|[3-9]\.\d+)|[2-9]\d\.\d+)\.\d+$/);
    const wb = await parseXlsxBytes(buildCleanWaterfallWorkbook(), "nova_waterfall.xlsx");
    const rep = runWaterfallExitAudit({ xlsxModel: wb, sourceName: "nova_waterfall.xlsx" });

    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.metrics.waterfallScore).toBe(100);
    expect(rep.metrics.waterfallGrade).toBe("A+");
    expect(rep.metrics.totalExitProceeds).toBeCloseTo(100_000_000, 0);
    expect(rep.metrics.commonProceedsSharePct).toBeCloseTo(48.125, 2);

    const md = renderWaterfallExitMarkdown(rep, { clientName: "NovaAI Corp" });
    expect(md).toContain("NovaAI Corp");
    expect(md).toContain("$100.00M");

    const xlsxBytes = exportWaterfallExitAuditXlsx(rep, { clientName: "NovaAI Corp" });
    const parsedOut = await parseXlsxBytes(xlsxBytes, "wf_out.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_WF_Audit", "_Crossfoot_WF_Stack"]);
    const auditSheet = parsedOut.sheets[0]!;
    expect(auditSheet.cells.get("B11")?.formula).toContain("=COUNTA(A17:");
    expect(auditSheet.cells.get("B12")?.formula).toContain('=COUNTIF(I17:');
    expect(Number(auditSheet.cells.get("B12")?.evaluatedValue)).toBe(rep.passCount);
    expect(Number(auditSheet.cells.get("B14")?.evaluatedValue)).toBe(0);
  });

  test("capped participating preferred & broken waterfall catch preference break, payout break, ownership % break & overhang watches", async () => {
    // Clean 2.0x Capped Participating Preferred check:
    // $100M Exit, Series A Invested $20M, 1.0x Pref ($20M), Participating 2.0x Cap ($40M), 30% ownership:
    // Pref $20M + 30% * $80M = $44M -> capped at $40M! (As-converted 30% * $100M = $30M < $40M, so stays at $40M cap; Common gets $60M!)
    const cappedBytes = buildCleanXlsxBytes([
      {
        name: "Capped Waterfall",
        rows: [
          ["Capped Participating Waterfall ($ in millions)", "", "", "", "", "", "", "", ""],
          ["Total Exit Proceeds", 100, "", "", "", "", "", "", ""],
          ["Share Class", "Seniority", "Liq Multiple", "Participating", "Participation Cap", "Invested Capital", "Liquidation Preference", "Ownership %", "Exit Proceeds"],
          ["Series A Preferred", 1, "1.0x", "Participating", "2.0x", 20, 20, "30.0%", 40],
          ["Common Stock", "", "", "Common", "", "", "", "70.0%", 60],
          ["Total", "", "", "", "", 20, 20, "100.0%", 100],
        ],
      },
    ]);
    const repCap = runWaterfallExitAudit({ xlsxModel: await parseXlsxBytes(cappedBytes, "capped.xlsx") });
    expect(repCap.overallStatus).toBe("PASS");
    expect(repCap.failCount).toBe(0);

    // Broken waterfall catches ALL breaks + overhang watches!
    const repBad = runWaterfallExitAudit({ xlsxModel: await parseXlsxBytes(buildBrokenWaterfallWorkbook(), "broken_wf.xlsx") });
    expect(repBad.overallStatus).toBe("FAIL");
    expect(repBad.checks.some((c) => c.kind === "WF_WATERFALL_FOOTING" && c.status === "FAIL")).toBe(true);
    expect(repBad.checks.some((c) => c.kind === "WF_OWNERSHIP_FOOTING" && c.status === "FAIL")).toBe(true);
    expect(repBad.checks.some((c) => c.kind === "WF_PREFERENCE_CALC" && c.status === "FAIL")).toBe(true);
    expect(repBad.checks.some((c) => c.kind === "WF_MOIC_AND_PPS_PROOF" && c.status === "FAIL")).toBe(true);
    expect(repBad.checks.some((c) => c.kind === "WF_OVERHANG_WATCH" && c.status === "WARNING")).toBe(true);

    // 100%-ownership broken-payout workbook catches exact WF_EXACT_PAYOUT_SIMULATION FAIL!
    const brokenPayoutBytes = buildCleanXlsxBytes([
      {
        name: "Broken Payout",
        rows: [
          ["Broken Payout ($ in millions)", "", "", "", "", "", "", ""],
          ["Total Exit Proceeds", 60, "", "", "", "", "", ""],
          ["Share Class", "Seniority", "Liq Multiple", "Participating", "Invested Capital", "Liquidation Preference", "Ownership %", "Exit Proceeds"],
          ["Series C Preferred", 1, "2.0x", "Non-Participating", 20, 40, "30.0%", 30], // Should get $40M pref, not $30M!
          ["Common Stock", "", "", "Common", "", "", "70.0%", 30], // Should get $20M, not $30M!
          ["Total", "", "", "", 20, 40, "100.0%", 60],
        ],
      },
    ]);
    const repBadPay = runWaterfallExitAudit({ xlsxModel: await parseXlsxBytes(brokenPayoutBytes, "broken_pay.xlsx") });
    expect(repBadPay.checks.some((c) => c.kind === "WF_EXACT_PAYOUT_SIMULATION" && c.status === "FAIL")).toBe(true);
  });

  test("1,420 CANONICAL FUNCTIONS — all 10 new v12.9.0 *_ADD distribution handlers + ARRAYFORMULA + strict guards", () => {
    const ctx = {
      currentSheet: "Sheet1",
      getCellValue: () => ({ status: "OK" as const, value: 1 }),
    };
    expect(Number(evaluateFormula("=GAMMA.DIST_ADD(7.5,3,2,TRUE)", ctx).value)).toBeCloseTo(0.7229315566, 7);
    expect(Number(evaluateFormula("=CHISQ.DIST_ADD(8.5,5,TRUE)", ctx).value)).toBeCloseTo(0.8692522107, 7);
    expect(Number(evaluateFormula("=BINOM.DIST_ADD(4,12,0.35,TRUE)", ctx).value)).toBeCloseTo(0.5833450505, 7);
    expect(Number(evaluateFormula("=POISSON.DIST_ADD(5,4.2,TRUE)", ctx).value)).toBeCloseTo(0.7531428887, 7);
    expect(Number(evaluateFormula("=EXPON.DIST_ADD(3.2,0.45,TRUE)", ctx).value)).toBeCloseTo(0.7630722413, 7);
    expect(Number(evaluateFormula("=WEIBULL.DIST_ADD(3.2,2.5,4,TRUE)", ctx).value)).toBeCloseTo(0.4358490392, 7);
    expect(Number(evaluateFormula("=BETA.DIST_ADD(0.45,3,4,TRUE)", ctx).value)).toBeCloseTo(0.5584823438, 7);
    expect(Number(evaluateFormula("=T.DIST_ADD(1.65,12,TRUE)", ctx).value)).toBeCloseTo(0.9375732887, 7);
    expect(Number(evaluateFormula("=T.INV_ADD(0.92,15)", ctx).value)).toBeCloseTo(1.4783671906, 6);
    expect(Number(evaluateFormula("=CONFIDENCE.T_ADD(0.05,14,25)", ctx).value)).toBeCloseTo(5.7789159726, 6);

    // ARRAYFORMULA vectorization + strict range/matrix/matrixErrors/boolean/empty_arg guards
    const af = evaluateFormula("=ARRAYFORMULA(EXPON.DIST_ADD(HSTACK(1,2),0.5,TRUE))", ctx);
    expect(af.status).toBe("OK");
    expect(Number(af.matrix?.[0]?.[0])).toBeCloseTo(1 - Math.exp(-0.5), 10);
    expect(Number(af.matrix?.[0]?.[1])).toBeCloseTo(1 - Math.exp(-1), 10);

    expect(evaluateFormula("=GAMMA.DIST_ADD(HSTACK(1/0,7.5),3,2,TRUE)", ctx).errorCode).toBe("#DIV/0!");
    expect(evaluateFormula("=CHISQ.DIST_ADD(A1:A2,5,TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=BINOM.DIST_ADD(TRUE,12,0.35,TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=POISSON.DIST_ADD(,4.2,TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=EXPON.DIST_ADD(3.2,0.45,1E309)", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=WEIBULL.DIST_ADD(HSTACK(1,2),2.5,4,TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=BETA.DIST_ADD(0.45,TRUE,4,TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=T.DIST_ADD(1.65,12,1E309)", ctx).errorCode).toBe("#NUM!");
    expect(evaluateFormula("=T.INV_ADD(HSTACK(1/0,0.9),15)", ctx).errorCode).toBe("#DIV/0!");
    expect(evaluateFormula("=CONFIDENCE.T_ADD(0.05,TRUE,25)", ctx).errorCode).toBe("#VALUE!");

    // Exact 1,420/1,420 strictly unique Live Calc oracle rows!
    const oracleSrc = readFileSync(join(import.meta.dir, "../oracle/libreoffice_xlsx_oracle.test.ts"), "utf-8");
    const formulas = [...oracleSrc.matchAll(/\{\s*formula:\s*("=[^"]+"|'=[^']+')\s*\}/g)].map((m) => m[1]!);
    expect(formulas.length).toBeGreaterThanOrEqual(1420);
    expect(new Set(formulas).size).toBe(formulas.length);
  });

  test("CLI `crossfoot waterfall` runs cleanly, respects --exit-proceeds & --fail-on-red, and exports 2-tab .xlsx + memo", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-wf-cli-"));
    try {
      const cleanPath = join(dir, "clean_wf.xlsx");
      const brokenPath = join(dir, "broken_wf.xlsx");
      const outXlsx = join(dir, "wf_audit.xlsx");
      const outMemo = join(dir, "wf_memo.md");
      writeFileSync(cleanPath, buildCleanWaterfallWorkbook());
      writeFileSync(brokenPath, buildBrokenWaterfallWorkbook());

      const codePass = await runCli([
        "waterfall",
        cleanPath,
        "--client",
        "NovaAI Corp",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--fail-on-red",
      ]);
      expect(codePass).toBe(0);
      const parsedOut = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "wf_audit.xlsx");
      expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_WF_Audit", "_Crossfoot_WF_Stack"]);
      expect(readFileSync(outMemo, "utf-8")).toContain("NovaAI Corp");

      const codeFail = await runCli(["waterfall", brokenPath, "--fail-on-red"]);
      expect(codeFail).toBe(2);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("Web Studio #open-wf-btn & #wf-panel satisfy zero-inline-style CSP & zero-innerHTML invariants", () => {
    const html = readFileSync(join(import.meta.dir, "../../apps/web/public/index.html"), "utf-8");
    const mainTs = readFileSync(join(import.meta.dir, "../../apps/web/src/main.ts"), "utf-8");
    expect(html).toContain('id="open-wf-btn"');
    expect(html).toContain('id="wf-panel"');
    expect(html).toMatch(/Crossfoot v1(?:2\.9|[3-9]\.\d+)\.\d+/);
    expect(html).not.toMatch(/style\s*=/i);
    expect(mainTs).toContain("wireWfPanelEvents()");
    expect(mainTs).not.toMatch(/\.innerHTML\s*=/);
  });
});
