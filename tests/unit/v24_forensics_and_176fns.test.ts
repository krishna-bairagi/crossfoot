/**
 * Crossfoot v2.4.0 Unit Test Suite — Forensic & Benford's Law Anomaly Engine, CLI `crossfoot forensics`,
 * 176 Institutional Excel Functions (NORM*, LOGNORM*, STANDARDIZE, VDB, PRICEMAT, YIELDMAT, SUMX*,
 * FISHER*, PERMUT, QUOTIENT, GCD, LCM) & Web Studio v2.4.0 SVG/CSP Invariants.
 */

import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  buildForensicMemoMarkdown,
  runForensicAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportForensicReportXlsx,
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

describe("Crossfoot v2.4.0 — Forensic Benford Engine, CLI `forensics` & 176 Excel Functions", () => {
  test("Benford's Law conformity, small-sample INSUFFICIENT_SAMPLE guard, Round-Number Plug Cluster, Exact Duplicates & Log-MAD Outliers", async () => {
    // 1. Small dataset (<30 samples) -> honest INSUFFICIENT_SAMPLE (no false Benford RED!)
    const smallBytes = buildCleanXlsxBytes([
      { name: "Small", rows: [["Item", "Amt"], ["A", 125], ["B", 450], ["C", 890]] },
    ]);
    const smallWb = await parseXlsxBytes(smallBytes, "small.xlsx");
    const smallFor = runForensicAudit({ xlsxModel: smallWb });
    expect(smallFor.benford.conformity).toBe("INSUFFICIENT_SAMPLE");
    expect(smallFor.findings.some((f) => f.kind === "BENFORD_NONCONFORMING")).toBe(false);

    // 2. Natural Benford-conforming exponential ledger (100 rows: 100 * 1.12^i) -> CLOSE_CONFORMITY / ACCEPTABLE_CONFORMITY!
    const benfordRows: Array<Array<string | number>> = [["Account", "Balance"]];
    for (let i = 1; i <= 100; i++) {
      benfordRows.push([`Acct-${i}`, Math.round(103.17 * Math.pow(1.113, i) * 100) / 100]);
    }
    const cleanWb = await parseXlsxBytes(buildCleanXlsxBytes([{ name: "GL", rows: benfordRows }]), "clean_gl.xlsx");
    const cleanFor = runForensicAudit({ xlsxModel: cleanWb });
    expect(["CLOSE_CONFORMITY", "ACCEPTABLE_CONFORMITY"]).toContain(cleanFor.benford.conformity);
    expect(cleanFor.findings.some((f) => f.kind === "BENFORD_NONCONFORMING")).toBe(false);

    // 3. Adversarial fabricated ledger: 40 entries all starting with digit 9, mostly exact $1,000 plugs,
    //    4 exact non-round duplicates ($9,427.13), and 1 extreme 10,000x decimal typo ($940,000,000)!
    const susRows: Array<Array<string | number>> = [["Entry", "Amount"]];
    for (let i = 0; i < 35; i++) susRows.push([`Plug-${i}`, 9000 + i * 1000]);
    for (let i = 0; i < 4; i++) susRows.push([`Dup-${i}`, 9427.13]);
    susRows.push(["DecimalTypo", 940_000_000]);
    const susBytes = buildCleanXlsxBytes([{ name: "SusGL", rows: susRows }]);
    const susWb = await parseXlsxBytes(susBytes, "sus_gl.xlsx");
    const susFor = runForensicAudit({ xlsxModel: susWb });

    expect(susFor.benford.conformity).toBe("NONCONFORMING");
    expect(susFor.findings.some((f) => f.kind === "BENFORD_NONCONFORMING" && f.severity === "RED")).toBe(true);
    expect(susFor.findings.some((f) => f.kind === "ROUND_NUMBER_PLUG_CLUSTER")).toBe(true);
    expect(susFor.findings.some((f) => f.kind === "DUPLICATE_EXACT_AMOUNT")).toBe(true);
    expect(susFor.findings.some((f) => f.kind === "EXTREME_MAGNITUDE_OUTLIER")).toBe(true);

    // Export live =SUM / =COUNTIF Forensic .xlsx + Markdown memo + CLI `--fail-on-red` exits 2!
    const forXlsx = exportForensicReportXlsx(susFor, { clientName: "Apex Holdings" });
    const parsedForXlsx = await parseXlsxBytes(forXlsx, "forensic.xlsx");
    expect(parsedForXlsx.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Benford", "_Crossfoot_Forensics"]);
    expect(parsedForXlsx.sheets[0]!.cells.get("B2")!.evaluatedValue).toBe(40);
    expect(Number(parsedForXlsx.sheets[1]!.cells.get("B2")!.evaluatedValue)).toBeGreaterThanOrEqual(1);
    const md = buildForensicMemoMarkdown(susFor, { clientName: "Apex Holdings" });
    expect(md).toContain("NONCONFORMING");

    const dir = mkdtempSync(join(tmpdir(), "cf-for-cli-"));
    try {
      const inPath = join(dir, "sus.xlsx");
      const outXlsx = join(dir, "out_for.xlsx");
      const outMemo = join(dir, "out_for.md");
      writeFileSync(inPath, susBytes);
      const code = await runCli(["forensics", inPath, "--out-xlsx", outXlsx, "--out-memo", outMemo, "--fail-on-red"]);
      expect(code).toBe(2);
      expect(readFileSync(outMemo, "utf-8")).toContain("NONCONFORMING");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("18 new v2.4.0 Excel functions: NORM*, LOGNORM*, STANDARDIZE, VDB, PRICEMAT/YIELDMAT, SUMX*, FISHER*, PERMUT, QUOTIENT, GCD, LCM", () => {
    const ctx = makeCtx({ A1: 3, A2: 4, B1: 1, B2: 2 });

    // Distributions + _xlfn. prefixes
    expect(prefixOoxmlFutureFunctions("NORM.S.DIST(1.96,TRUE)+LOGNORM.INV(0.5,3,1)")).toBe(
      "_xlfn.NORM.S.DIST(1.96,TRUE)+_xlfn.LOGNORM.INV(0.5,3,1)",
    );
    expect(evaluateFormula("=NORM.S.INV(0)", ctx)).toMatchObject({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=NORM.S.INV(1)", ctx)).toMatchObject({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=NORM.DIST(10,10,0,TRUE)", ctx)).toMatchObject({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=LOGNORM.DIST(-1,0,1,TRUE)", ctx)).toMatchObject({ status: "ERROR", errorCode: "#NUM!" });
    const roundTrip = evaluateFormula("=NORM.DIST(NORM.INV(0.95,50,10),50,10,TRUE)", ctx);
    expect(roundTrip.status === "OK" && Math.abs(Number(roundTrip.value) - 0.95)).toBeLessThan(1e-12);
    expect(evaluateFormula("=STANDARDIZE(130,100,15)", ctx)).toMatchObject({ status: "OK", value: 2 });

    // VDB with straight-line switch vs no_switch=TRUE (factor=1.5: 2400*0.85^10 = 472.5 > 300 salvage!)
    const vdbSw = evaluateFormula("=VDB(2400,300,10,0,10,1.5,FALSE)", ctx);
    const vdbNo = evaluateFormula("=VDB(2400,300,10,0,10,1.5,TRUE)", ctx);
    expect(vdbSw.status === "OK" && Math.abs(Number(vdbSw.value) - 2100)).toBeLessThan(1e-6); // fully depreciates to salvage!
    expect(vdbNo.status === "OK" && Number(vdbNo.value)).toBeLessThan(2100); // declining balance without switch leaves > salvage!

    // PRICEMAT <-> YIELDMAT exact roundtrip
    const pm = evaluateFormula("=PRICEMAT(DATE(2025,4,1),DATE(2025,7,1),DATE(2025,1,1),0.06,0.055,2)", ctx);
    expect(pm.status).toBe("OK");
    const ym = evaluateFormula(`=YIELDMAT(DATE(2025,4,1),DATE(2025,7,1),DATE(2025,1,1),0.06,${pm.value},2)`, ctx);
    expect(ym.status === "OK" && Math.abs(Number(ym.value) - 0.055)).toBeLessThan(1e-10);

    // SUMX2MY2, SUMX2PY2, SUMXMY2 + mismatched length -> #N/A
    expect(evaluateFormula("=SUMX2MY2(A1:A2,B1:B2)", ctx)).toMatchObject({ status: "OK", value: 9 - 1 + (16 - 4) });
    expect(evaluateFormula("=SUMX2PY2(A1:A2,B1:B2)", ctx)).toMatchObject({ status: "OK", value: 9 + 1 + (16 + 4) });
    expect(evaluateFormula("=SUMXMY2(A1:A2,B1:B2)", ctx)).toMatchObject({ status: "OK", value: 4 + 4 });
    expect(evaluateFormula("=SUMXMY2(A1:A2,B1:B3)", ctx)).toMatchObject({ status: "ERROR", errorCode: "#N/A" });

    // FISHER/FISHERINV, PERMUT, QUOTIENT, GCD, LCM
    const f = evaluateFormula("=FISHERINV(FISHER(0.75))", ctx);
    expect(f.status === "OK" && Math.abs(Number(f.value) - 0.75)).toBeLessThan(1e-12);
    expect(evaluateFormula("=FISHER(1)", ctx)).toMatchObject({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=PERMUT(10,3)", ctx)).toMatchObject({ status: "OK", value: 720 });
    expect(evaluateFormula("=QUOTIENT(-23,5)", ctx)).toMatchObject({ status: "OK", value: -4 });
    expect(evaluateFormula("=QUOTIENT(5,0)", ctx)).toMatchObject({ status: "ERROR", errorCode: "#DIV/0!" });
    expect(evaluateFormula("=GCD(24,36,60)", ctx)).toMatchObject({ status: "OK", value: 12 });
    expect(evaluateFormula("=LCM(12,18,30)", ctx)).toMatchObject({ status: "OK", value: 180 });
    expect(evaluateFormula("=LCM(0,18)", ctx)).toMatchObject({ status: "OK", value: 0 });
  });

  test("Web Studio v2.4.0 DOM & Strict CSP Invariants (#forensics-panel, #benford-svg, ZERO inline style=, ZERO innerHTML)", () => {
    const html = readFileSync(join(import.meta.dir, "../../apps/web/public/index.html"), "utf-8");
    const mainTs = readFileSync(join(import.meta.dir, "../../apps/web/src/main.ts"), "utf-8");

    expect(html).toContain("Crossfoot v2.4.0");
    expect(html).toContain('id="open-forensics-btn"');
    expect(html).toContain('id="forensics-panel"');
    expect(html).toContain('id="benford-svg"');
    expect(html).not.toMatch(/\sstyle\s*=/i);
    expect(mainTs).not.toMatch(/\.innerHTML\s*=/);
  });
});
