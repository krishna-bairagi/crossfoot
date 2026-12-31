/**
 * Crossfoot v12.8.0 — 1,410 CANONICAL FUNCTIONS! (100-Pillar IC Deal-Room [100×1%=100%])
 * Platform Super-Engine #6: Institutional Public Trading Comps, Precedent M&A Transactions &
 * Football-Field Valuation Matrix Audit Engine
 * + 10 Brand-New ODF/Calc `*_ADD` Normal/Lognormal/Fisher/Standardize/Confidence Handlers!
 */

import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  renderCompsFootballFieldMarkdown,
  runCompsFootballFieldAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportCompsFootballFieldAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

function buildCleanCompsWorkbook() {
  // 4 SaaS Trading Peers ($M):
  //   Alpha: MC 2000, Debt 400, Cash 200 -> EV 2200; Rev 400 (5.5x), EBITDA 110 (20.0x), NI 80 (P/E 25.0x)
  //   Beta:  MC 3000, Debt 500, Cash 300 -> EV 3200; Rev 500 (6.4x), EBITDA 160 (20.0x), NI 120 (P/E 25.0x)
  //   Gamma: MC 4000, Debt 600, Cash 400 -> EV 4200; Rev 600 (7.0x), EBITDA 200 (21.0x), NI 160 (P/E 25.0x)
  //   Delta: MC 5000, Debt 800, Cash 500 -> EV 5300; Rev 700 (7.571x), EBITDA 230 (23.043x), NI 200 (P/E 25.0x)
  // Mean EV/EBITDA = (20+20+21+23.0435)/4 = 21.01x; Median = 20.5x; P25 = 20.0x; P75 = 21.51x
  return buildCleanXlsxBytes([
    {
      name: "Public Comps",
      rows: [
        ["Enterprise SaaS Public Trading Comps ($ in millions)", "", "", "", "", "", "", "", "", ""],
        ["Company", "Market Cap", "Total Debt", "Cash", "Enterprise Value", "LTM Revenue", "LTM EBITDA", "Net Income", "EV / Revenue", "EV / EBITDA", "P / E"],
        ["Alpha Cloud", 2000, 400, 200, 2200, 400, 110, 80, 5.5, 20.0, 25.0],
        ["Beta Systems", 3000, 500, 300, 3200, 500, 160, 120, 6.4, 20.0, 25.0],
        ["Gamma Software", 4000, 600, 400, 4200, 600, 200, 160, 7.0, 21.0, 25.0],
        ["Delta Tech", 5000, 800, 500, 5300, 700, 230, 200, 7.57, 23.04, 25.0],
        ["Mean", "", "", "", "", "", "", "", 6.62, 21.01, 25.0],
        ["Median", "", "", "", "", "", "", "", 6.7, 20.5, 25.0],
        ["25th Percentile", "", "", "", "", "", "", "", 6.175, 20.0, 25.0],
        ["75th Percentile", "", "", "", "", "", "", "", 7.1425, 21.51, 25.0],
      ],
    },
    {
      name: "Precedent M&A",
      rows: [
        ["Precedent M&A Transactions ($ in millions, except per share)", "", "", "", "", "", ""],
        ["Target", "Unaffected Price", "Offer Price", "Control Premium %", "Transaction EV", "LTM EBITDA", "EV / EBITDA"],
        ["CloudCo / BigTech", 40.0, 52.0, "30.0%", 1800, 100, 18.0],
        ["DataCorp / PE Fund", 25.0, 35.0, "40.0%", 2200, 110, 20.0],
        ["Median", "", "", "35.0%", "", "", 19.0],
      ],
    },
    {
      name: "Football Field",
      rows: [
        ["Valuation Football-Field Summary (Implied Share Price $)", "", "", ""],
        ["Methodology", "Low Share Price", "Midpoint Share Price", "High Share Price"],
        ["Public Trading Comps (EV/EBITDA)", 42.0, 48.0, 54.0],
        ["Precedent M&A Transactions", 46.0, 53.0, 60.0],
        ["DCF Analysis (WACC 9.5%)", 44.0, 51.0, 58.0],
      ],
    },
  ]);
}

function buildBrokenCompsWorkbook() {
  return buildCleanXlsxBytes([
    {
      name: "Broken Comps",
      rows: [
        ["Broken Trading Comps ($ in millions)", "", "", "", "", "", "", ""],
        ["Company", "Market Cap", "Total Debt", "Cash", "Enterprise Value", "LTM EBITDA", "EV / EBITDA"],
        ["Peer A", 1000, 200, 100, 1300, 100, 13.0], // EV should be 1100 (+200 break!)
        ["Peer B", 2000, 300, 100, 2200, 200, 15.0], // EV/EBITDA should be 11.0x (not 15.0x!)
        ["Peer C", 3000, 200, 200, 3000, 100, 30.0], // Outlier > 2.5x median? Let's make Peer D huge!
        ["Peer D", 9000, 0, 0, 9000, 100, 90.0], // Huge outlier > 2.5x median!
        ["Median", "", "", "", "", "", 10.0], // Cherry-picked median (actual median = 22.5x!)
      ],
    },
    {
      name: "Football Field",
      rows: [
        ["Football Field ($/sh)", "", "", ""],
        ["Methodology", "Low Price", "Midpoint Price", "High Price"],
        ["Broken DCF", 65.0, 55.0, 50.0], // Inverted Low > High + wrong midpoint!
      ],
    },
  ]);
}

describe("Crossfoot v12.8.0 — 1,410 CANONICAL FUNCTIONS & Public Comps / Precedent M&A / Football-Field Engine", () => {
  test("clean Public Comps, Precedent M&A & Football-Field workbook passes all EV Bridge, Multiple, Mean/Median/Q1/Q3, Premium & Range checks", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^1(?:2\.(?:[89]|\d{2})|[3-9]\.\d+)\.0$/);
    const wb = await parseXlsxBytes(buildCleanCompsWorkbook(), "saas_comps.xlsx");
    const rep = runCompsFootballFieldAudit({ xlsxModel: wb, sourceName: "saas_comps.xlsx" });

    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBeGreaterThanOrEqual(35);
    expect(rep.metrics.compsScore).toBe(100);
    expect(rep.metrics.compsGrade).toBe("A+");
    expect(rep.metrics.peerCount).toBe(4);
    expect(rep.metrics.precedentCount).toBe(2);
    expect(rep.metrics.footballFieldCount).toBe(3);
    expect(rep.metrics.medianControlPremiumPct).toBeCloseTo(35.0, 2);

    const md = renderCompsFootballFieldMarkdown(rep, { clientName: "Project Horizon" });
    expect(md).toContain("Project Horizon");
    expect(md).toContain("4 Trading Peers");

    const xlsxBytes = exportCompsFootballFieldAuditXlsx(rep, { clientName: "Project Horizon" });
    const parsedOut = await parseXlsxBytes(xlsxBytes, "comps_out.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Comps_Audit", "_Crossfoot_Comps_Matrix"]);
    const auditSheet = parsedOut.sheets[0]!;
    expect(auditSheet.cells.get("B11")?.formula).toContain("=COUNTA(A17:");
    expect(auditSheet.cells.get("B12")?.formula).toContain('=COUNTIF(I17:');
    expect(Number(auditSheet.cells.get("B12")?.evaluatedValue)).toBe(rep.passCount);
    expect(Number(auditSheet.cells.get("B14")?.evaluatedValue)).toBe(0);
  });

  test("broken Comps & Football Field catches EV Bridge break, Multiple break, Cherry-Picked Median, Outlier Watch & Inverted Football-Field bar", async () => {
    const wb = await parseXlsxBytes(buildBrokenCompsWorkbook(), "broken_comps.xlsx");
    const rep = runCompsFootballFieldAudit({ xlsxModel: wb, sourceName: "broken_comps.xlsx" });

    expect(rep.overallStatus).toBe("FAIL");
    expect(rep.checks.some((c) => c.kind === "COMPS_EV_BRIDGE" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "COMPS_MULTIPLE_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "COMPS_SUMMARY_STATS" && c.status === "FAIL")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "COMPS_OUTLIER_WATCH" && c.status === "WARNING")).toBe(true);
    expect(rep.checks.some((c) => c.kind === "COMPS_FOOTBALL_FIELD_RANGE" && c.status === "FAIL")).toBe(true);
  });

  test("1,410 CANONICAL FUNCTIONS — all 10 new v12.8.0 *_ADD handlers + ARRAYFORMULA + strict guards", () => {
    const ctx = {
      currentSheet: "Sheet1",
      getCellValue: () => ({ status: "OK" as const, value: null }),
    };
    expect(Number(evaluateFormula("=NORM.S.DIST_ADD(1.35,TRUE)", ctx).value)).toBeCloseTo(0.91149200856, 6);
    expect(Number(evaluateFormula("=NORM.DIST_ADD(118,100,15,TRUE)", ctx).value)).toBeCloseTo(0.88493032978, 6);
    expect(Number(evaluateFormula("=NORM.S.INV_ADD(0.92)", ctx).value)).toBeCloseTo(1.4050715603, 5);
    expect(Number(evaluateFormula("=NORM.INV_ADD(0.84,100,15)", ctx).value)).toBeCloseTo(114.91686827, 5);
    expect(Number(evaluateFormula("=LOGNORM.DIST_ADD(4.5,1.2,0.5,TRUE)", ctx).value)).toBeCloseTo(0.728457593018, 6);
    expect(Number(evaluateFormula("=LOGNORM.INV_ADD(0.75,1.2,0.5)", ctx).value)).toBeCloseTo(4.6517564297, 5);
    expect(Number(evaluateFormula("=STANDARDIZE_ADD(127,100,15)", ctx).value)).toBeCloseTo(1.8, 10);
    expect(Number(evaluateFormula("=FISHER_ADD(0.65)", ctx).value)).toBeCloseTo(0.5 * Math.log(1.65 / 0.35), 10);
    expect(Number(evaluateFormula("=FISHERINV_ADD(0.85)", ctx).value)).toBeCloseTo(Math.tanh(0.85), 10);
    expect(Number(evaluateFormula("=CONFIDENCE.NORM_ADD(0.05,18,81)", ctx).value)).toBeCloseTo(3.919927969, 5);

    // ARRAYFORMULA vectorization + strict empty_arg/boolean/lambda guards
    const af = evaluateFormula("=ARRAYFORMULA(STANDARDIZE_ADD(HSTACK(115,130),100,15))", ctx);
    expect(af.status).toBe("OK");
    expect(Number(af.matrix?.[0]?.[0])).toBeCloseTo(1, 10);
    expect(Number(af.matrix?.[0]?.[1])).toBeCloseTo(2, 10);

    expect(evaluateFormula("=NORM.S.DIST_ADD(TRUE,TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=NORM.DIST_ADD(,100,15,TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=NORM.S.INV_ADD()", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=NORM.INV_ADD(0.5,TRUE,15)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=LOGNORM.DIST_ADD(4.5,,0.5,TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=LOGNORM.INV_ADD(0.5,,0.5)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=STANDARDIZE_ADD(127,TRUE,15)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=FISHER_ADD(TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=FISHERINV_ADD(TRUE)", ctx).errorCode).toBe("#VALUE!");
    expect(evaluateFormula("=CONFIDENCE.NORM_ADD(0.05,TRUE,81)", ctx).errorCode).toBe("#VALUE!");

    // Exact 1,410+ canonical function count & 1,410/1,410 strictly unique Live Calc oracle rows!
    const oracleSrc = readFileSync(join(import.meta.dir, "../oracle/libreoffice_xlsx_oracle.test.ts"), "utf-8");
    const formulas = [...oracleSrc.matchAll(/\{\s*formula:\s*("=[^"]+"|'=[^']+')\s*\}/g)].map((m) => m[1]!);
    expect(formulas.length).toBeGreaterThanOrEqual(1410);
    expect(new Set(formulas).size).toBe(formulas.length);
  });

  test("CLI `crossfoot comps` runs cleanly, respects --fail-on-red, and exports 2-tab .xlsx + memo", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-comps-cli-"));
    try {
      const cleanPath = join(dir, "clean_comps.xlsx");
      const brokenPath = join(dir, "broken_comps.xlsx");
      const outXlsx = join(dir, "comps_audit.xlsx");
      const outMemo = join(dir, "comps_memo.md");
      writeFileSync(cleanPath, buildCleanCompsWorkbook());
      writeFileSync(brokenPath, buildBrokenCompsWorkbook());

      const codePass = await runCli([
        "comps",
        cleanPath,
        "--client",
        "Project Horizon",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--fail-on-red",
      ]);
      expect(codePass).toBe(0);
      const parsedOut = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "comps_audit.xlsx");
      expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Comps_Audit", "_Crossfoot_Comps_Matrix"]);
      expect(readFileSync(outMemo, "utf-8")).toContain("Project Horizon");

      const codeFail = await runCli(["comps", brokenPath, "--fail-on-red"]);
      expect(codeFail).toBe(2);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("Web Studio #open-comps-btn & #comps-panel satisfy zero-inline-style CSP & zero-innerHTML invariants", () => {
    const html = readFileSync(join(import.meta.dir, "../../apps/web/public/index.html"), "utf-8");
    const mainTs = readFileSync(join(import.meta.dir, "../../apps/web/src/main.ts"), "utf-8");
    expect(html).toContain('id="open-comps-btn"');
    expect(html).toContain('id="comps-panel"');
    expect(html).toMatch(/Crossfoot v1(?:2\.(?:[89]|\d{2})|[3-9]\.\d+)\.0/);
    expect(html).not.toMatch(/style\s*=/i);
    expect(mainTs).toContain("wireCompsPanelEvents()");
    expect(mainTs).not.toMatch(/\.innerHTML\s*=/);
  });
});
