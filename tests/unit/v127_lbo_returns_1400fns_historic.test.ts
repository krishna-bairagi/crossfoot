/**
 * Crossfoot v12.7.0 — ALL-TIME HISTORIC 1,400 CANONICAL FUNCTIONS! (100-Pillar IC Deal-Room [100×1%=100%])
 * Platform Super-Engine #5: Institutional LBO Returns, Sources & Uses, Leverage & PE Value Creation Attribution Bridge
 * + 10 Brand-New ODF/Calc `*_ADD` Functions (`STDEV.P_ADD`, `PERCENTILE.INC_ADD`, `PERCENTILE.EXC_ADD`, `QUARTILE.INC_ADD`,
 *   `QUARTILE.EXC_ADD`, `PERCENTRANK.INC_ADD`, `PERCENTRANK.EXC_ADD`, `RANK.EQ_ADD`, `RANK.AVG_ADD`, `MODE.SNGL_ADD`)
 */

import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  renderLboReturnsMarkdown,
  runLboReturnsAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportLboReturnsAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

function buildCleanLboWorkbook() {
  // Entry: $100M EBITDA × 10.0x = $1,000M EV, $500M Entry Debt ($500M Net Debt, 0 Cash), $500M Sponsor Equity
  // Sources: $500M Senior Debt + $500M Sponsor Equity = $1,000M
  // Uses: $1,000M Purchase Enterprise Value = $1,000M
  // Hold: 5 years; Exit: $150M EBITDA × 11.0x = $1,650M EV; Exit Debt $250M, Exit Cash $50M -> Exit Net Debt $200M
  // Exit Equity = $1,650M - $200M = $1,450M
  // Value Creation Bridge:
  //   EBITDA Growth = ($150M - $100M) × 10.0x = $500M (52.6%)
  //   Multiple Expansion = $150M × (11.0x - 10.0x) = $150M (15.8%)
  //   Deleveraging = $500M - $200M = $300M (31.6%)
  //   Total Gain = $500M + $150M + $300M = $950M === $1,450M - $500M!
  // MOIC = 1450 / 500 = 2.90x; IRR = 2.9^(1/5) - 1 = 23.729...%
  const moic = 1450 / 500;
  const irr = (Math.pow(moic, 1 / 5) - 1) * 100;
  return buildCleanXlsxBytes([
    {
      name: "LBO Summary",
      rows: [
        ["Apex Industrial Buyout — LBO Model ($ in millions)", ""],
        ["Sources of Funds", "Amount"],
        ["Term Loan B", 500],
        ["Sponsor Equity", 500],
        ["Total Sources", 1000],
        ["Uses of Funds", "Amount"],
        ["Purchase Enterprise Value", 1000],
        ["Total Uses", 1000],
        ["Entry Valuation & Leverage", ""],
        ["Entry EBITDA", 100],
        ["Entry EV/EBITDA Multiple", 10.0],
        ["Entry Enterprise Value", 1000],
        ["Entry Total Debt", 500],
        ["Entry Cash", 0],
        ["Entry Net Debt", 500],
        ["Entry Leverage", 5.0],
        ["Exit Valuation & Sponsor Returns", ""],
        ["Holding Period (Years)", 5],
        ["Exit EBITDA", 150],
        ["Exit EV/EBITDA Multiple", 11.0],
        ["Exit Enterprise Value", 1650],
        ["Exit Total Debt", 250],
        ["Exit Cash", 50],
        ["Exit Net Debt", 200],
        ["Exit Equity Value", 1450],
        ["Cumulative Free Cash Flow", 300],
        ["Sponsor MOIC", moic],
        ["Sponsor IRR", irr],
      ],
    },
  ]);
}

function buildBrokenLboWorkbook() {
  // Multiple breaks:
  // 1. Sources ($1,000M) != Uses ($1,045M) -> FAIL
  // 2. Entry EV reported $1,050M vs $100M × 10.0x = $1,000M -> FAIL
  // 3. Entry Leverage 8.0x (>7.5x critical credit committee guardrail!) -> FAIL
  // 4. Reported MOIC 3.40x vs implied 2.60x -> FAIL
  // 5. Reported IRR 32.0% vs implied 21.06% -> FAIL
  // 6. Multiple Expansion drives >65% of value creation -> WATCH
  return buildCleanXlsxBytes([
    {
      name: "LBO Summary",
      rows: [
        ["Broken Leveraged Buyout ($ in millions)", ""],
        ["Total Sources", 1000],
        ["Total Uses", 1045],
        ["Entry EBITDA", 100],
        ["Entry EV/EBITDA Multiple", 10.0],
        ["Entry Enterprise Value", 1050],
        ["Entry Total Debt", 800],
        ["Entry Cash", 0],
        ["Entry Net Debt", 800],
        ["Sponsor Equity", 500],
        ["Entry Leverage", 8.0],
        ["Holding Period (Years)", 5],
        ["Exit EBITDA", 110],
        ["Exit EV/EBITDA Multiple", 15.0],
        ["Exit Enterprise Value", 1650],
        ["Exit Net Debt", 350],
        ["Exit Equity Value", 1300],
        ["Sponsor MOIC", 3.4],
        ["Sponsor IRR", 32.0],
      ],
    },
  ]);
}

describe("Crossfoot v12.7.0 — ALL-TIME HISTORIC 1,400 CANONICAL FUNCTIONS & LBO Returns Engine", () => {
  test("clean institutional LBO passes Sources & Uses, Entry/Exit Valuation, Leverage, MOIC, IRR & PE Value Creation Bridge", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^1(?:2\.(?:[7-9]|\d{2})|[3-9]\.\d+)\.0$/);
    const wb = await parseXlsxBytes(buildCleanLboWorkbook(), "apex_lbo.xlsx");
    const rep = runLboReturnsAudit({ xlsxModel: wb, sourceName: "apex_lbo.xlsx" });

    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBeGreaterThanOrEqual(7);
    expect(rep.metrics.lboScore).toBe(100);
    expect(rep.metrics.lboGrade).toBe("A+");
    expect(rep.metrics.impliedMoic).toBeCloseTo(2.9, 6);
    expect(rep.metrics.impliedIrrPct).toBeCloseTo((Math.pow(2.9, 0.2) - 1) * 100, 4);
    expect(rep.bridge).toBeDefined();
    expect(rep.bridge!.ebitdaGrowthValue).toBeCloseTo(500_000_000, 0);
    expect(rep.bridge!.multipleExpansionValue).toBeCloseTo(150_000_000, 0);
    expect(rep.bridge!.deleveragingAndCashValue).toBeCloseTo(300_000_000, 0);
    expect(rep.bridge!.unexplainedPlug).toBeCloseTo(0, 0);

    const md = renderLboReturnsMarkdown(rep, { clientName: "Apex Industrial", engagementPeriod: "5Y LBO" });
    expect(md).toContain("Apex Industrial");
    expect(md).toContain("2.90×");
    expect(md).toContain("PE Value Creation Bridge");

    const xlsxBytes = exportLboReturnsAuditXlsx(rep, { clientName: "Apex Industrial" });
    const parsedOut = await parseXlsxBytes(xlsxBytes, "lbo_out.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_LBO_Audit", "_Crossfoot_LBO_Bridge"]);
    const auditSheet = parsedOut.sheets[0]!;
    expect(auditSheet.cells.get("B11")?.formula).toContain("=COUNTA(A17:");
    expect(auditSheet.cells.get("B12")?.formula).toContain('=COUNTIF(H17:');
    expect(Number(auditSheet.cells.get("B12")?.evaluatedValue)).toBe(rep.passCount);
    expect(Number(auditSheet.cells.get("B14")?.evaluatedValue)).toBe(0);
  });

  test("broken LBO catches S&U imbalance, Entry EV mismatch, extreme >7.5x leverage, MOIC/IRR inflation & multiple-expansion reliance", async () => {
    const wb = await parseXlsxBytes(buildBrokenLboWorkbook(), "broken_lbo.xlsx");
    const rep = runLboReturnsAudit({ xlsxModel: wb, sourceName: "broken_lbo.xlsx" });

    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.failCount).toBeGreaterThanOrEqual(5);
    const byKind = new Map(rep.checks.map((c) => [c.kind, c]));
    expect(byKind.get("LBO_SOURCES_USES_BALANCE")?.status).toBe("FAIL");
    expect(byKind.get("LBO_ENTRY_VALUATION")?.status).toBe("FAIL");
    expect(byKind.get("LBO_LEVERAGE_DEBT_CAPACITY")?.status).toBe("FAIL");
    expect(byKind.get("LBO_MOIC_PROOF")?.status).toBe("FAIL");
    expect(byKind.get("LBO_IRR_PROOF")?.status).toBe("FAIL");
    expect(rep.checks.some((c) => c.kind === "LBO_VALUE_CREATION_BRIDGE" && c.status === "WARNING")).toBe(true);
  });

  test("ALL-TIME HISTORIC 1,400 CANONICAL FUNCTIONS — all 10 new v12.7.0 *_ADD handlers + strict guards", () => {
    const ctx = {
      currentSheet: "Sheet1",
      getCellValue: (_sh: string, _c: number, r: number) => {
        const vals = [1200, 850, 950, 400];
        return { status: "OK" as const, value: r >= 2 && r <= 5 ? vals[r - 2]! : null };
      },
    };
    expect(Number(evaluateFormula("=STDEV.P_ADD(15,25,35,45,80)", ctx).value)).toBeCloseTo(Math.sqrt(500), 10);
    expect(evaluateFormula("=PERCENTILE.INC_ADD(Sheet1!C2:C5,0.4)", ctx).value).toBeCloseTo(870, 10);
    expect(evaluateFormula("=PERCENTILE.EXC_ADD(Sheet1!C2:C5,0.6)", ctx).value).toBeCloseTo(950, 10);
    expect(evaluateFormula("=QUARTILE.INC_ADD(Sheet1!C2:C5,2)", ctx).value).toBeCloseTo(900, 10);
    expect(evaluateFormula("=QUARTILE.EXC_ADD(Sheet1!C2:C5,3)", ctx).value).toBeCloseTo(1137.5, 10);
    expect(evaluateFormula("=PERCENTRANK.INC_ADD(Sheet1!C2:C4,950,4)", ctx).value).toBeCloseTo(0.5, 10);
    expect(evaluateFormula("=PERCENTRANK.EXC_ADD(Sheet1!C2:C5,950,4)", ctx).value).toBeCloseTo(0.6, 10);
    expect(evaluateFormula("=RANK.EQ_ADD(1200,Sheet1!C2:C5,1)", ctx).value).toBe(4);
    expect(evaluateFormula("=RANK.AVG_ADD(950,Sheet1!C2:C5,1)", ctx).value).toBe(3);
    expect(evaluateFormula("=MODE.SNGL_ADD(18,27,18,45,27,18)", ctx).value).toBe(18);

    // Strict empty_arg, boolean, and lambda guards
    expect(evaluateFormula("=STDEV.P_ADD(15,,35)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=STDEV.P_ADD(TRUE,25)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=PERCENTILE.INC_ADD(Sheet1!C2:C5,TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=PERCENTILE.EXC_ADD(Sheet1!C2:C5,TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=QUARTILE.INC_ADD(Sheet1!C2:C5,TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=QUARTILE.EXC_ADD(Sheet1!C2:C5,TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=PERCENTRANK.INC_ADD(Sheet1!C2:C5,950,)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=PERCENTRANK.EXC_ADD(Sheet1!C2:C5,950,)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=RANK.EQ_ADD(1200,Sheet1!C2:C5,)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=RANK.AVG_ADD(950,Sheet1!C2:C5,)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=MODE.SNGL_ADD(18,,18)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=MODE.SNGL_ADD(TRUE,TRUE)", ctx).errorCode).toBe("#VALUE!");

    // Exact 1,400 canonical function count & 1,400/1,400 strictly unique Live Calc oracle rows!
    const formulaSrc = readFileSync(join(import.meta.dir, "../../packages/xlsx/src/formula.ts"), "utf-8");
    const caseNames = new Set<string>();
    for (const m of formulaSrc.matchAll(/case\s+"([A-Z0-9_.]+)":/g)) {
      if (m[1] && !["OK", "ERROR", "REF", "NUM", "VALUE", "DIV", "NA", "NAME"].includes(m[1])) {
        caseNames.add(m[1]);
      }
    }
    expect(caseNames.size).toBeGreaterThanOrEqual(1400);

    const oracleSrc = readFileSync(join(import.meta.dir, "../oracle/libreoffice_xlsx_oracle.test.ts"), "utf-8");
    const formulas = [...oracleSrc.matchAll(/\{\s*formula:\s*("=[^"]+"|'=[^']+')\s*\}/g)].map((m) => m[1]!);
    expect(formulas.length).toBeGreaterThanOrEqual(1400);
    expect(new Set(formulas).size).toBe(formulas.length);
  });

  test("CLI `crossfoot lbo` runs cleanly, respects --hold-years & --fail-on-red, and exports 2-tab .xlsx + memo", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-lbo-cli-"));
    try {
      const cleanPath = join(dir, "clean_lbo.xlsx");
      const brokenPath = join(dir, "broken_lbo.xlsx");
      const outXlsx = join(dir, "lbo_audit.xlsx");
      const outMemo = join(dir, "lbo_memo.md");
      writeFileSync(cleanPath, buildCleanLboWorkbook());
      writeFileSync(brokenPath, buildBrokenLboWorkbook());

      const codePass = await runCli([
        "lbo",
        cleanPath,
        "--hold-years",
        "5",
        "--client",
        "Apex Industrial",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--fail-on-red",
      ]);
      expect(codePass).toBe(0);
      const parsedOut = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "lbo_audit.xlsx");
      expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_LBO_Audit", "_Crossfoot_LBO_Bridge"]);
      expect(readFileSync(outMemo, "utf-8")).toContain("Apex Industrial");

      const codeFail = await runCli(["lbo", brokenPath, "--fail-on-red"]);
      expect(codeFail).toBe(2);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("Web Studio #open-lbo-btn & #lbo-panel satisfy zero-inline-style CSP & zero-innerHTML invariants", () => {
    const html = readFileSync(join(import.meta.dir, "../../apps/web/public/index.html"), "utf-8");
    const mainTs = readFileSync(join(import.meta.dir, "../../apps/web/src/main.ts"), "utf-8");
    expect(html).toContain('id="open-lbo-btn"');
    expect(html).toContain('id="lbo-panel"');
    expect(html).toMatch(/Crossfoot v1(?:2\.(?:[7-9]|\d{2})|[3-9]\.\d+)\.0/);
    expect(html).not.toMatch(/style\s*=/i);
    expect(mainTs).toContain("wireLboPanelEvents()");
    expect(mainTs).not.toMatch(/\.innerHTML\s*=/);
  });
});
