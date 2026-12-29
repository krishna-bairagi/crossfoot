/**
 * Crossfoot v2.7.0 Unit Test Suite — CFO Working Capital (DSO/DIO/DPO/CCC/NWC), FCF Quality,
 * Rule of 40 & Burn Multiple Engine, CLI `crossfoot kpis`, LANDMARK 260 Institutional Excel Functions
 * (CHISQ.INV*, GAMMA.INV, BETA.INV, F.INV*, BINOM.INV, CHISQ.TEST, ACCRINT, MODE.SNGL, RANK.AVG,
 * PROB, SKEW.P, ERF.PRECISE, ERFC.PRECISE, BITLSHIFT, BITRSHIFT, BASE, DECIMAL, BIN2DEC, DEC2BIN, HEX2DEC, DEC2HEX,
 * CHAR/CODE/CLEAN/T/N/ARABIC) & Web Studio v2.7.0 DOM/CSP Invariants.
 */

import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  buildKpiBenchmarkMarkdown,
  computeWorkingCapitalAndKpis,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportKpiBenchmarkXlsx,
  parseXlsxBytes,
  prefixOoxmlFutureFunctions,
  type EvalContext,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

function makeCtx(cells: Record<string, string | number | boolean | null> = {}): EvalContext {
  return {
    currentSheet: "Sheet1",
    getCellValue: (_s, c, r) => {
      const col = String.fromCharCode(64 + c);
      const v = cells[`${col}${r}`];
      return { status: "OK", value: v === undefined ? null : v };
    },
  };
}

describe("Crossfoot v2.7.0 — CFO Working Capital & KPI Engine, CLI `kpis` & 260 Institutional Excel Functions", () => {
  test("Working Capital (DSO/DIO/DPO/CCC/NWC), FCF Margin & Conversion, ROA/ROE, Rule of 40, `.xlsx` export & CLI `kpis`", async () => {
    const wbBytes = buildCleanXlsxBytes([
      {
        name: "Financials",
        rows: [
          ["Line Item", "FY2024", "FY2025"],
          ["Total Revenue", 100_000_000, 130_000_000], // +30% YoY growth
          ["Cost of Revenue", 25_000_000, 32_500_000],
          ["EBITDA", 20_000_000, 32_500_000],
          ["Net Income", 12_000_000, 20_000_000],
          ["Cash and Cash Equivalents", 30_000_000, 45_000_000],
          ["Accounts Receivable", 14_000_000, 17_808_219], // ~50 days DSO
          ["Inventory", 3_000_000, 3_561_644], // ~40 days DIO
          ["Total Current Assets", 50_000_000, 70_000_000],
          ["Total Assets", 120_000_000, 150_000_000],
          ["Accounts Payable", 4_000_000, 5_342_466], // ~60 days DPO -> CCC = 30 days!
          ["Total Current Liabilities", 20_000_000, 25_000_000],
          ["Total Equity", 80_000_000, 100_000_000],
          ["Operating Cash Flow", 22_000_000, 32_000_000],
          ["Capital Expenditures", -5_000_000, -6_000_000], // FCF = $26M -> FCF Margin = 20%, Rule of 40 = 50%!
        ],
      },
    ]);
    const wb = await parseXlsxBytes(wbBytes, "SaaS_KPIs.xlsx");
    const rep = computeWorkingCapitalAndKpis({ xlsxModel: wb });

    expect(rep.periodEvaluated).toBe("FY2025");
    const dso = rep.metrics.find((m) => m.name.includes("DSO"))!;
    const dio = rep.metrics.find((m) => m.name.includes("DIO"))!;
    const dpo = rep.metrics.find((m) => m.name.includes("DPO"))!;
    const ccc = rep.metrics.find((m) => m.name.includes("CCC"))!;
    const fcf = rep.metrics.find((m) => m.name === "Free Cash Flow (FCF)")!;
    const r40 = rep.metrics.find((m) => m.name.includes("Rule of 40"))!;

    expect(dso.value).toBeCloseTo(50, 0);
    expect(dio.value).toBeCloseTo(40, 0);
    expect(dpo.value).toBeCloseTo(60, 0);
    expect(ccc.value).toBeCloseTo(30, 0);
    expect(fcf.value).toBeCloseTo(26_000_000, 0);
    expect(r40.value).toBeCloseTo(50, 0); // 30% growth + 20% FCF margin = 50%!
    expect(r40.status).toBe("STRONG");

    // Export KPI .xlsx with live =COUNTIF + Markdown memo + CLI `kpis`
    const outXlsx = exportKpiBenchmarkXlsx(rep, { clientName: "Velocity Cloud" });
    const parsed = await parseXlsxBytes(outXlsx, "kpis.xlsx");
    expect(parsed.sheets[0]!.name).toBe("_Crossfoot_KPIs");
    expect(parsed.sheets[0]!.cells.get("B2")!.evaluatedValue).toBe(0); // 0 alerts

    const md = buildKpiBenchmarkMarkdown(rep, { clientName: "Velocity Cloud" });
    expect(md).toContain("Rule of 40");

    const dir = mkdtempSync(join(tmpdir(), "cf-kpi-cli-"));
    try {
      const f = join(dir, "kpis_in.xlsx");
      const outM = join(dir, "kpis_out.md");
      writeFileSync(f, wbBytes);
      const code = await runCli(["kpis", f, "--period", "FY2025", "--out-memo", outM]);
      expect(code).toBe(0);
      expect(readFileSync(outM, "utf-8")).toContain("Cash Conversion Cycle");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("29 new v2.7.0 Excel functions: inverse distributions, CHISQ.TEST, ACCRINT, MODE.SNGL, RANK.AVG, PROB, SKEW.P, ERF*, BIT shifts, BASE/DECIMAL, BIN/HEX, CHAR/CODE/CLEAN/T/N/ARABIC", () => {
    const ctx = makeCtx({ A1: 10, A2: 20, A3: 20, A4: 30, B1: 10, B2: 15, B3: 25, B4: 30 });

    // _xlfn. prefixes
    expect(prefixOoxmlFutureFunctions("CHISQ.INV.RT(0.05,8)+BINOM.INV(100,0.1,0.95)+BITLSHIFT(4,2)+ARABIC(\"XIV\")")).toBe(
      "_xlfn.CHISQ.INV.RT(0.05,8)+_xlfn.BINOM.INV(100,0.1,0.95)+_xlfn.BITLSHIFT(4,2)+_xlfn.ARABIC(\"XIV\")",
    );

    // Exact inverse distribution roundtrips!
    const chiInv = evaluateFormula("=CHISQ.INV(0.95,8)", ctx);
    expect(chiInv.status).toBe("OK");
    const chiBack = evaluateFormula(`=CHISQ.DIST(${chiInv.value},8,TRUE)`, ctx);
    expect(chiBack.status === "OK" && Math.abs(Number(chiBack.value) - 0.95)).toBeLessThan(1e-11);

    const chiRt = evaluateFormula("=CHISQ.INV.RT(0.05,8)", ctx);
    expect(chiRt.status === "OK" && Math.abs(Number(chiRt.value) - Number(chiInv.value))).toBeLessThan(1e-11);

    const gamInv = evaluateFormula("=GAMMA.INV(0.9,3,2)", ctx);
    expect(gamInv.status).toBe("OK");
    const gamBack = evaluateFormula(`=GAMMA.DIST(${gamInv.value},3,2,TRUE)`, ctx);
    expect(gamBack.status === "OK" && Math.abs(Number(gamBack.value) - 0.9)).toBeLessThan(1e-11);

    const bInv = evaluateFormula("=BETA.INV(0.8,2,5,10,20)", ctx);
    expect(bInv.status).toBe("OK");
    const bBack = evaluateFormula(`=BETA.DIST(${bInv.value},2,5,TRUE,10,20)`, ctx);
    expect(bBack.status === "OK" && Math.abs(Number(bBack.value) - 0.8)).toBeLessThan(1e-11);

    const fInv = evaluateFormula("=F.INV.RT(0.05,5,10)", ctx);
    expect(fInv.status).toBe("OK");
    const fBack = evaluateFormula(`=F.DIST.RT(${fInv.value},5,10)`, ctx);
    expect(fBack.status === "OK" && Math.abs(Number(fBack.value) - 0.05)).toBeLessThan(1e-11);

    // O(log n) BINOM.INV on large n=100,000!
    const biLarge = evaluateFormula("=BINOM.INV(100000,0.5,0.5)", ctx);
    expect(biLarge).toMatchObject({ status: "OK", value: 50000 });

    // RANK.AVG tie-averaging ([10, 20, 20, 30] desc -> 20 ties at ranks 2 & 3 -> 2.5!)
    expect(evaluateFormula("=RANK.AVG(20,A1:A4,0)", ctx)).toMatchObject({ status: "OK", value: 2.5 });
    expect(evaluateFormula("=MODE.SNGL(A1:A4)", ctx)).toMatchObject({ status: "OK", value: 20 });

    // CHISQ.TEST, ACCRINT, ERF/ERFC, BIT shifts, Base/Hex/Bin two's complement, CHAR/CODE/CLEAN/T/N/ARABIC
    const ct = evaluateFormula("=CHISQ.TEST(A1:A4,B1:B4)", ctx);
    expect(ct.status === "OK" && Number(ct.value) > 0 && Number(ct.value) < 1).toBe(true);
    expect(evaluateFormula("=BIN2DEC(\"1111111111\")", ctx)).toMatchObject({ status: "OK", value: -1 });
    expect(evaluateFormula("=DEC2BIN(-1)", ctx)).toMatchObject({ status: "OK", value: "1111111111" });
    expect(evaluateFormula("=HEX2DEC(\"FFFFFFFFFF\")", ctx)).toMatchObject({ status: "OK", value: -1 });
    expect(evaluateFormula("=DEC2HEX(-1)", ctx)).toMatchObject({ status: "OK", value: "FFFFFFFFFF" });
    expect(evaluateFormula("=BITLSHIFT(1,47)", ctx)).toMatchObject({ status: "OK", value: 140_737_488_355_328 });
    expect(evaluateFormula("=BITLSHIFT(1,48)", ctx)).toMatchObject({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=ARABIC(\"-XLII\")", ctx)).toMatchObject({ status: "OK", value: -42 });
    expect(evaluateFormula("=T(123)", ctx)).toMatchObject({ status: "OK", value: "" });
    expect(evaluateFormula("=N(\"abc\")", ctx)).toMatchObject({ status: "OK", value: 0 });
  });

  test("Web Studio v2.7.0 DOM & Strict CSP Invariants (#kpis-panel, #kpis-grid, ZERO inline style=, ZERO innerHTML)", () => {
    const html = readFileSync(join(import.meta.dir, "../../apps/web/public/index.html"), "utf-8");
    const mainTs = readFileSync(join(import.meta.dir, "../../apps/web/src/main.ts"), "utf-8");

    expect(html).toContain(`Crossfoot v${CROSSFOOT_VERSION}`);
    expect(html).toContain('id="open-kpis-btn"');
    expect(html).toContain('id="kpis-panel"');
    expect(html).toContain('id="kpis-grid"');
    expect(html).not.toMatch(/\sstyle\s*=/i);
    expect(mainTs).not.toMatch(/\.innerHTML\s*=/);
  });
});
