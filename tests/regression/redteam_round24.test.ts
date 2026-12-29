import { describe, expect, test } from "bun:test";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  runExecutiveDiligenceSuite,
  runMergerModelAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateAst,
  parseFormulaAst,
  parseXlsxBytes,
  prefixOoxmlFutureFunctions,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Round 24 Staff Red-Team Regressions (RT24-01..RT24-22 — Crossfoot v3.4.0)", () => {
  test("RT24-01, RT24-02, RT24-03, RT24-13, RT24-14, RT24-15, RT24-16, RT24-19: ENCODEURL surrogate guard, TOCOL/TOROW error handling, collectRangeCells matrixErrors propagation, dynamic-array error remapping, LET lazy/duplicate guard, TEXTSPLIT #CALC! & _xlpm.", async () => {
    // RT24-01: Lone UTF-16 surrogate in ENCODEURL returns #VALUE! instead of crashing with uncaught URIError!
    const ctx = {
      currentSheet: "S1",
      currentRow: 1,
      currentCol: 1,
      getCellValue: (_s: string, c: number, r: number) =>
        c === 1 && r === 1 ? { status: "OK" as const, value: "\uD800" } : { status: "OK" as const, value: 1 },
    };
    const encRes = evaluateAst(parseFormulaAst("ENCODEURL(A1)").ast!, ctx);
    expect(encRes.status).toBe("ERROR");
    expect(encRes.errorCode).toBe("#VALUE!");

    // RT24-16: _xlpm. prefixing for LET parameters & references (nested, skipping string literals!)
    expect(prefixOoxmlFutureFunctions('LET(x,10,y,x*2,x+y+"x")')).toBe(
      '_xlfn.LET(_xlpm.x,10,_xlpm.y,_xlpm.x*2,_xlpm.x+_xlpm.y+"x")',
    );

    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Dyn365",
          rows: [
            ["A", "B", "Formula"],
            [10, 20, { formula: "=SUM(TOCOL(A2:B4,2))" }], // RT24-02: B4=1/0 skipped by ignore=2 -> 10+20+30+40+50 = 150!
            [30, 40, { formula: "=SUM(TOROW(A2:B4,3))" }], // RT24-02: B4=1/0 skipped -> 150!
            [50, { formula: "=1/0" }, { formula: "=ISNA(INDEX(TOCOL(VSTACK(A2:B2,A3),0),4,1))" }], // RT24-02: ignore=0 preserves #N/A pad at pos 4!
            [null, null, { formula: "=SUM(VSTACK(A2:B2,A3))" }], // RT24-03: #N/A pad propagates through SUM -> EVAL_ERROR!
            [null, null, { formula: "=ISNA(INDEX(TAKE(VSTACK(A2:B2,A3),2,2),2,2))" }], // RT24-13: TAKE preserves matrixErrors!
            [null, null, { formula: "=ISNA(INDEX(DROP(VSTACK(A2:B2,A3),1),1,2))" }], // RT24-13: DROP preserves matrixErrors!
            [null, null, { formula: "=ISNA(INDEX(CHOOSEROWS(VSTACK(A2:B2,A3),2),1,2))" }], // RT24-13: CHOOSEROWS preserves matrixErrors!
            [null, null, { formula: "=ISNA(INDEX(CHOOSECOLS(VSTACK(A2:B2,A3),2),2,1))" }], // RT24-13: CHOOSECOLS preserves matrixErrors!
            [null, null, { formula: "=ISNA(INDEX(SORTBY(VSTACK(A2:B2,A3),A2:A3,-1),1,2))" }], // RT24-13: SORTBY remaps matrixErrors (row 2 moves to row 1)!
            [null, null, { formula: "=ISNA(INDEX(EXPAND(VSTACK(A2:B2,A3),3,2,99),2,2))" }], // RT24-13: EXPAND preserves matrixErrors!
            [null, null, { formula: "=ARRAYTOTEXT(VSTACK(A2:B2,A3),1)" }], // RT24-13 & RT24-19: renders #N/A!
            [null, null, { formula: "=VALUETOTEXT(1/0)" }], // RT24-19: "#DIV/0!" text!
            [null, null, { formula: "=LET(x,B4,IFERROR(x,99))" }], // RT24-14: LET lazy errored cell -> IFERROR catches -> 99!
            [null, null, { formula: "=LET(r,A2:B4,SUM(TOCOL(r,2)))" }], // RT24-14: LET errored range -> TOCOL(r,2) -> 150!
            [null, null, { formula: "=LET(x,1,x,2,x)" }], // RT24-14: duplicate LET variable -> #VALUE!
            [null, null, { formula: '=TEXTSPLIT(",,,",",",,TRUE)' }], // RT24-15: 0 elements -> #CALC!
            [null, null, { formula: '=INDEX(TEXTSPLIT("a,b;c,d",",",";",FALSE,0,NA()),1,1)' }], // RT24-15: lazy pad_with not evaluated when rectangular -> "a"!
          ],
        },
      ]),
      "rt24_dyn.xlsx",
    );
    const sh = wb.sheets[0]!;
    const v = (r: number) => sh.cells.get(`C${r}`)!.evaluatedValue;
    const st = (r: number) => sh.cells.get(`C${r}`)!.staleCheckStatus;

    expect(v(2)).toBe(150);
    expect(v(3)).toBe(150);
    expect(v(4)).toBe(true);
    expect(st(5)).toBe("EVAL_ERROR"); // RT24-03 SUM(VSTACK with #N/A) -> #N/A!
    expect(v(6)).toBe(true);
    expect(v(7)).toBe(true);
    expect(v(8)).toBe(true);
    expect(v(9)).toBe(true);
    expect(v(10)).toBe(true);
    expect(v(11)).toBe(true);
    expect(v(12)).toBe("{10,20;30,#N/A}");
    expect(v(13)).toBe("#DIV/0!");
    expect(v(14)).toBe(99);
    expect(v(15)).toBe(150);
    expect(st(16)).toBe("EVAL_ERROR"); // duplicate LET var
    expect(st(17)).toBe("EVAL_ERROR"); // TEXTSPLIT 0 elements -> #CALC!
    expect(v(18)).toBe("a");
  });

  test("RT24-04, RT24-05, RT24-06, RT24-07, RT24-08, RT24-09, RT24-10, RT24-11, RT24-12, RT24-18, RT24-22: Merger PPA per-share materiality decoupling, Asset Deal 338(h)(10), signed DTA, raw shares, blended exchange ratio, dis-synergies, rollover mix, multi-col error scan & non-M&A Liquidity guard", async () => {
    // 1. RT24-04: Large dollar materiality ($50,000) MUST NOT hide broken EPS ($9,999 vs $5.00)!
    const brokenEpsWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Merger_Model",
          rows: [
            ["Merger Model ($ in millions)", "FY26E", "FY27E"],
            ["Acquirer Standalone Net Income", 250, 260],
            ["Acquirer Standalone Shares", 50, 50],
            ["Acquirer Standalone EPS", 9999, { formula: "=1/0" }], // Broken EPS + FY27E error (RT24-12!)
            ["Pro Forma Combined EPS", 5.5, 6.0],
          ],
        },
      ]),
      "bad_eps.xlsx",
    );
    const brokenEpsRep = runMergerModelAudit({ xlsxModel: brokenEpsWb }, { materiality: 50_000 });
    expect(brokenEpsRep.overallStatus).toBe("FAIL");
    expect(brokenEpsRep.checks.some((c) => c.kind === "MERGER_EVAL_ERROR" && c.refs[0]?.address === "C4")).toBe(true); // RT24-12 caught FY27E!

    // 2. RT24-05 (Asset Deal 338(h)(10)), RT24-07 (raw shares on $M sheet), RT24-08 (blended exchange ratio),
    //    RT24-09 (signed dis-synergies), RT24-10 (60/30/10 Rollover Mix), RT24-11 (Intangible Write-Up Amortization != Write-Up, bps != $)
    const assetBytes = buildCleanXlsxBytes([
      {
        name: "PPA_338h10",
        rows: [
          ["Section 338(h)(10) Asset Deal ($ in millions, except per share and share counts)", "Deal"],
          ["Offer Price Per Share", 50],
          ["Target Diluted Shares", 20_000_000], // Raw share count on $M sheet (RT24-07!)
          ["Purchase Equity Value", 1000],
          ["Cash Consideration", 600],
          ["Stock Consideration", 300],
          ["Rollover Equity", 100],
          ["Cash Mix %", { value: 0.6, styleIdx: 2 }],
          ["Stock Mix %", { value: 0.3, styleIdx: 2 }],
          ["Target Book Value of Equity", 300],
          ["Intangible Asset Write-Up", 200],
          ["Intangible Write-Up Amortization", 20], // RT24-11: MUST classify as INCREMENTAL_DA, NOT INTANGIBLE_WRITEUP!
          ["Marginal Tax Rate", { value: 0.25, styleIdx: 2 }],
          ["New DTL Created", 0], // RT24-05: Asset / 338(h)(10) -> $0 DTL is valid!
          ["New Goodwill Created", 500], // 1000 - 300 - 200 + 0 = 500!
          ["Acquirer Share Price", 100],
          ["Implied Exchange Ratio", 0.15], // RT24-08: Blended 30% * ($50/$100) = 0.15x!
          ["Acquirer Standalone Net Income", 250],
          ["Target Standalone Net Income", 60],
          ["Pre-Tax Revenue Dis-Synergies", -20], // RT24-09: Signed negative dis-synergy!
          ["Pro Forma Combined Net Income", 280], // 250 + 60 + (-20 - 20)*(1-0.25) = 310 - 30 = 280!
          ["EPS Accretion / (Dilution) (bps)", 500], // RT24-11: bps MUST NOT fail as $500!
        ],
      },
    ]);
    const assetWb = await parseXlsxBytes(assetBytes, "asset_338h10.xlsx");
    const assetRep = runMergerModelAudit({ xlsxModel: assetWb });
    expect(assetRep.overallStatus).toBe("PASS");
    expect(assetRep.failCount).toBe(0);
    expect(assetRep.metrics.dealStructure).toBe("ASSET");

    // 3. RT24-06: Net write-down -> Negative DTL (DTA = -$10M) ties cleanly!
    const dtaWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "PPA_WriteDown",
          rows: [
            ["Stock Deal Write-Down ($ in millions)", "Deal"],
            ["Purchase Equity Value", 1000],
            ["Target Book Value of Equity", 300],
            ["Intangible Write-Up", 20],
            ["PP&E Write-Up", -60], // Net write-down = -$40M -> DTA = -$10M
            ["Marginal Tax Rate", { value: 0.25, styleIdx: 2 }],
            ["New DTL Created", -10],
            ["New Goodwill Created", 730], // 1000 - 300 - (-40) + (-10) = 730!
          ],
        },
      ]),
      "dta.xlsx",
    );
    const dtaRep = runMergerModelAudit({ xlsxModel: dtaWb });
    expect(dtaRep.overallStatus).toBe("PASS");
    expect(dtaRep.failCount).toBe(0);

    // 4. RT24-11: Non-M&A Liquidity sheet with only Total Sources / Total Uses MUST stay NOT_APPLICABLE!
    const liqWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Liquidity",
          rows: [
            ["Liquidity Summary", "FY 2025"],
            ["Total Sources of Funds", 500],
            ["Total Uses of Funds", 500],
            ["Effective Tax Rate", { value: 0.25, styleIdx: 2 }],
          ],
        },
      ]),
      "liquidity.xlsx",
    );
    expect(runMergerModelAudit({ xlsxModel: liqWb }).overallStatus).toBe("INCOMPLETE");
    expect(runExecutiveDiligenceSuite({ xlsxModel: liqWb }).pillars.find((p) => p.id === "MERGER_PPA")!.status).toBe("NOT_APPLICABLE");

    // 5. RT24-05 CLI --deal-structure asset flag works cleanly!
    const dir = mkdtempSync(join(tmpdir(), "cf-rt24-cli-"));
    try {
      const p = join(dir, "asset.xlsx");
      writeFileSync(p, assetBytes);
      expect(await runCli(["merger", p, "--deal-structure", "asset", "--fail-on-red", "--json"])).toBe(0);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
