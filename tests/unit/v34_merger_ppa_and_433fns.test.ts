import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  buildMergerAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runMergerModelAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  exportMergerAuditXlsx,
  parseXlsxBytes,
  prefixOoxmlFutureFunctions,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v3.4.0 — Institutional M&A PPA (ASC 805 Goodwill/DTL) & EPS Accretion/Dilution Engine + 433 Institutional Excel Functions (+25 New!)", () => {
  test("all 25 new v3.4.0 Excel functions evaluate accurately (LET, TEXTBEFORE/AFTER/SPLIT, VALUETOTEXT/ARRAYTOTEXT, SEQUENCE, VSTACK/HSTACK, TAKE/DROP, TOCOL/TOROW, CHOOSEROWS/COLS, WRAPROWS/COLS, EXPAND, SORTBY, PERCENTOF, ENCODEURL, MODE.MULT, INFO, TODAY/NOW)", async () => {
    const xlsx = buildCleanXlsxBytes([
      {
        name: "Fn433",
        rows: [
          ["Fn", "Formula", "Name", "Rev", "Margin"],
          ["LET_CALC", { formula: "=LET(rev,D2:D4,tot,SUM(rev),tot/COUNT(rev))" }, "Alpha", 100, 0.2],
          ["TEXTBEFORE", { formula: '=TEXTBEFORE("FY2025-Q4-USD","-",2)' }, "Beta", 300, 0.4],
          ["TEXTAFTER", { formula: '=TEXTAFTER("FY2025-Q4-USD","-",-1)' }, "Gamma", 200, 0.3],
          ["TEXTSPLIT_22", { formula: '=INDEX(TEXTSPLIT("A,B;C,D",",",";"),2,2)' }],
          ["VALUETOTEXT_1", { formula: '=VALUETOTEXT("GAAP",1)' }],
          ["ARRAYTOTEXT_0", { formula: "=ARRAYTOTEXT(C2:C4,0)" }],
          ["SEQUENCE_SUM", { formula: "=SUM(SEQUENCE(5,1,10,10))" }],
          ["VSTACK_SUM", { formula: "=SUM(VSTACK(D2:D3,D4))" }],
          ["HSTACK_IDX", { formula: "=INDEX(HSTACK(C2:C4,D2:D4),2,2)" }],
          ["TAKE_LAST2", { formula: "=SUM(TAKE(D2:D4,-2))" }],
          ["DROP_FIRST1", { formula: "=SUM(DROP(D2:D4,1))" }],
          ["TOCOL_SUM", { formula: "=SUM(TOCOL(D2:E4,1))" }],
          ["TOROW_COLS", { formula: "=COLUMNS(TOROW(D2:E4))" }],
          ["CHOOSEROWS", { formula: "=SUM(CHOOSEROWS(D2:D4,1,-1))" }],
          ["CHOOSECOLS", { formula: "=INDEX(CHOOSECOLS(C2:E4,-1),2,1)" }],
          ["WRAPROWS", { formula: "=INDEX(WRAPROWS(SEQUENCE(6),3),2,2)" }],
          ["WRAPCOLS", { formula: "=INDEX(WRAPCOLS(SEQUENCE(6),2),2,3)" }],
          ["EXPAND_PAD", { formula: "=INDEX(EXPAND(D2:D3,3,2,99),3,2)" }],
          ["SORTBY_DESC", { formula: "=INDEX(SORTBY(C2:C4,D2:D4,-1),1,1)" }],
          ["PERCENTOF", { formula: "=PERCENTOF(D3,D2:D4)" }],
          ["ENCODEURL", { formula: '=ENCODEURL("M&A / PPA")' }],
          ["MODE_MULT_2", { formula: "=INDEX(MODE.MULT(5,10,10,20,20),2,1)" }],
          ["INFO_RECALC", { formula: '=INFO("recalc")' }],
          ["TODAY_VALID", { formula: "=IF(YEAR(TODAY())>=2025,1,0)" }],
          ["NOW_GE_TODAY", { formula: "=IF(NOW()>=TODAY(),1,0)" }],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(xlsx, "fn433.xlsx");
    const sh = wb.sheets[0]!;
    const v = (r: number) => sh.cells.get(`B${r}`)!.evaluatedValue;

    expect(v(2)).toBe(200); // LET mean(100,300,200) = 200
    expect(v(3)).toBe("FY2025-Q4");
    expect(v(4)).toBe("USD");
    expect(v(5)).toBe("D");
    expect(v(6)).toBe('"GAAP"');
    expect(v(7)).toBe("Alpha, Beta, Gamma");
    expect(v(8)).toBe(150); // 10+20+30+40+50
    expect(v(9)).toBe(600);
    expect(v(10)).toBe(300);
    expect(v(11)).toBe(500); // 300+200
    expect(v(12)).toBe(500); // 300+200
    expect(Number(v(13))).toBeCloseTo(600.9, 10);
    expect(v(14)).toBe(6);
    expect(v(15)).toBe(300); // 100+200
    expect(v(16)).toBe(0.4);
    expect(v(17)).toBe(5); // [[1,2,3],[4,5,6]] -> (2,2)=5
    expect(v(18)).toBe(6); // [[1,3,5],[2,4,6]] -> (2,3)=6
    expect(v(19)).toBe(99);
    expect(v(20)).toBe("Beta"); // Highest revenue 300
    expect(v(21)).toBe(0.5); // 300 / 600
    expect(v(22)).toBe("M%26A%20%2F%20PPA");
    expect(v(23)).toBe(20);
    expect(v(24)).toBe("Automatic");
    expect(v(25)).toBe(1);
    expect(v(26)).toBe(1);

    expect(prefixOoxmlFutureFunctions("LET(x,1,x)+ENCODEURL(A1)+MODE.MULT(A1:A5)+VSTACK(A1,B1)+TEXTBEFORE(A1,B1)")).toBe(
      "_xlfn.LET(_xlpm.x,1,_xlpm.x)+_xlfn.ENCODEURL(A1)+_xlfn.MODE.MULT(A1:A5)+_xlfn.VSTACK(A1,B1)+_xlfn.TEXTBEFORE(A1,B1)",
    );
  });

  test("runMergerModelAudit proves clean M&A ASC 805 PPA / Goodwill / DTL & Accretion-Dilution model & catches Missing DTL in Goodwill, Unbalanced S&U, Untaxed Synergies & EPS Breaks + Pillar 12 + CLI", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^(?:[3-9]|[1-9]\d+)\./);

    // 1. Clean Institutional M&A Deal Model ($ in millions, except per-share)
    // Offer Price = $50/sh, Target Diluted Shares = 20M -> Purchase Equity = $1,000M (50% Cash $500M / 50% Stock $500M)
    // Acquirer Share Price = $100/sh -> Exchange Ratio = 0.5000x, New Shares = 5M, Acquirer Shares = 50M -> PF Shares = 55M
    // Target Book Equity = $300M, Existing Goodwill = $50M, Intangible Write-Up = $200M, PP&E Write-Up = $40M, Tax Rate = 25%
    // -> New DTL = (200+40)*25% = $60M
    // -> New Goodwill = 1000 - 300 + 50 - 200 - 40 + 60 = $570M!
    // Acquirer NI = $250M (EPS $5.00), Target NI = $60M, Synergies = $40M, Inc Interest = $20M, Inc D&A = $20M -> Pre-Tax Adj = $0 -> PF NI = $310M
    // -> PF EPS = 310 / 55 = $5.6364 (+0.6364 / +12.73% ACCRETIVE!)
    const cleanBytes = buildCleanXlsxBytes([
      {
        name: "Merger_PPA_Model",
        rows: [
          ["Project Titan — M&A Sources & Uses, ASC 805 PPA & Accretion ($ in millions)", "Deal Value"],
          ["Total Sources", 1050],
          ["Total Uses", 1050],
          ["Offer Price Per Share", 50],
          ["Target Diluted Shares", 20],
          ["Purchase Equity Value", { formula: "=B4*B5" }],
          ["Cash Consideration", 500],
          ["Stock Consideration", 500],
          ["Cash Mix %", { value: 0.5, styleIdx: 2 }],
          ["Stock Mix %", { value: 0.5, styleIdx: 2 }],
          ["Target Book Value of Equity", 300],
          ["Existing Target Goodwill Written Off", 50],
          ["Intangible Asset Write-Up", 200],
          ["PP&E Write-Up", 40],
          ["Marginal Tax Rate", { value: 0.25, styleIdx: 2 }],
          ["New Deferred Tax Liability (DTL)", { formula: "=(B13+B14)*B15" }],
          ["New Goodwill Created", { formula: "=B6-B11+B12-B13-B14+B16" }],
          ["Acquirer Share Price", 100],
          ["Implied Exchange Ratio", { formula: "=B4/B18" }],
          ["Acquirer Standalone Shares", 50],
          ["New Acquirer Shares Issued", { formula: "=B8/B18" }],
          ["Pro Forma Diluted Shares", { formula: "=B20+B21" }],
          ["Acquirer Standalone Net Income", 250],
          ["Target Standalone Net Income", 60],
          ["Pre-Tax Cost Synergies", 40],
          ["Incremental Interest Expense", 20],
          ["Incremental D&A", 20],
          ["Pro Forma Combined Net Income", { formula: "=B23+B24+(B25-B26-B27)*(1-B15)" }],
          ["Acquirer Standalone EPS", { formula: "=B23/B20" }],
          ["Pro Forma Combined EPS", { formula: "=B28/B22" }],
          ["EPS Accretion / (Dilution) ($)", { formula: "=B30-B29" }],
          ["EPS Accretion / (Dilution) (%)", { formula: "=(B30-B29)/B29", styleIdx: 2 }],
        ],
      },
    ]);

    const cleanWb = await parseXlsxBytes(cleanBytes, "clean_merger.xlsx");
    const cleanRep = runMergerModelAudit({ xlsxModel: cleanWb });
    expect(cleanRep.overallStatus).toBe("PASS");
    expect(cleanRep.failCount).toBe(0);
    expect(cleanRep.passCount).toBeGreaterThanOrEqual(12);
    expect(cleanRep.metrics.verdictLabel).toBe("ACCRETIVE");

    // Pillar 12 activates inside 12-pillar Unified IC Deal-Room Suite (weights === 100%)!
    const drRep = runExecutiveDiligenceSuite({ xlsxModel: cleanWb });
    expect(drRep.pillars.length).toBeGreaterThanOrEqual(12);
    expect(drRep.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const ppaPillar = drRep.pillars.find((p) => p.id === "MERGER_PPA")!;
    expect(ppaPillar.status).toBe("PASS");
    expect(ppaPillar.score).toBe(100);

    // Export .xlsx with live =COUNTIF & Markdown memo
    const expBytes = exportMergerAuditXlsx(cleanRep, { clientName: "Project Titan" });
    const expWb = await parseXlsxBytes(expBytes, "merger_out.xlsx");
    expect(expWb.sheets.find((s) => s.name === "_Crossfoot_Merger_Audit")!.cells.get("F2")?.evaluatedValue).toBe(0);
    expect(buildMergerAuditMemoMarkdown(cleanRep)).toContain("ASC 805");

    // 2. Adversarial M&A Model:
    //    - Sources ($1,000M) != Uses ($1,050M) -> SOURCES_USES_BALANCE FAIL!
    //    - Forgot to add +$60M New DTL into New Goodwill ($510M instead of $570M) -> MISSING DTL IN GOODWILL FAIL!
    //    - Forgot to tax-effect $40M synergies in Pro Forma Net Income ($350M instead of $340M) -> UNTAXED MERGER ADJUSTMENTS FAIL!
    const badBytes = buildCleanXlsxBytes([
      {
        name: "PPA_Model",
        rows: [
          ["Broken Merger Model ($ in millions)", "Value"],
          ["Total Sources", 1000],
          ["Total Uses", 1050],
          ["Purchase Equity Value", 1000],
          ["Target Book Value of Equity", 300],
          ["Existing Target Goodwill", 50],
          ["Intangible Write-Up", 200],
          ["PP&E Write-Up", 40],
          ["Marginal Tax Rate", { value: 0.25, styleIdx: 2 }],
          ["New DTL Created", 60],
          ["New Goodwill Created", 510], // Omitted +$60M DTL!
          ["Acquirer Standalone Net Income", 250],
          ["Target Standalone Net Income", 60],
          ["Pre-Tax Synergies", 40],
          ["Pro Forma Combined Net Income", 350], // Added $40M pre-tax instead of $30M after-tax!
        ],
      },
    ]);
    const badWb = await parseXlsxBytes(badBytes, "bad_merger.xlsx");
    const badRep = runMergerModelAudit({ xlsxModel: badWb });
    expect(badRep.overallStatus).toBe("FAIL");
    expect(badRep.checks.some((c) => c.kind === "SOURCES_USES_BALANCE" && c.status === "FAIL")).toBe(true);
    expect(
      badRep.checks.some((c) => c.kind === "ASC805_GOODWILL_PROOF" && c.status === "FAIL" && c.detail.includes("MISSING DTL")),
    ).toBe(true);
    expect(
      badRep.checks.some((c) => c.kind === "PRO_FORMA_NET_INCOME" && c.status === "FAIL" && c.detail.includes("UNTAXED MERGER ADJUSTMENTS")),
    ).toBe(true);

    // CLI `crossfoot merger` exits 2 under --fail-on-red!
    const dir = mkdtempSync(join(tmpdir(), "cf-v34-cli-"));
    try {
      const p = join(dir, "bad_mna.xlsx");
      const outX = join(dir, "mna.xlsx");
      writeFileSync(p, badBytes);
      const code = await runCli(["merger", p, "--out-xlsx", outX, "--fail-on-red", "--json"]);
      expect(code).toBe(2);
      expect(readFileSync(outX).byteLength).toBeGreaterThan(500);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("Web Studio v3.4.0 DOM & Strict CSP Invariants (#merger-panel, 12-pillar Deal-Room, ZERO inline style=, ZERO innerHTML)", () => {
    const html = readFileSync(join(import.meta.dir, "../../apps/web/public/index.html"), "utf-8");
    const mainTs = readFileSync(join(import.meta.dir, "../../apps/web/src/main.ts"), "utf-8");
    expect(html).toContain(`Crossfoot v${CROSSFOOT_VERSION}`);
    expect(html).toContain('id="open-merger-btn"');
    expect(html).toContain('id="merger-panel"');
    expect(html).toContain('id="merger-summary-grid"');
    expect(html).toContain('id="merger-checks-tbody"');
    expect(html).toMatch(/(?:1[2-9]|[2-9]\d) Pillars/);
    expect(html).not.toMatch(/\sstyle\s*=/i);
    expect(mainTs).toContain("recomputeAndRenderMergerPanel");
    expect(mainTs).not.toMatch(/\.innerHTML\s*=/);
  });
});
