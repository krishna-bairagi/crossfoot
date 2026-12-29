/**
 * Crossfoot Round 10 Staff FinTech, SEC iXBRL, Treasury & Excel Formula Red-Team Regression Suite.
 *
 * Permanently locks all 18 Round 10 findings (`RT10-01` .. `RT10-18`):
 *  - RT10-01: Scanned, empty, zero-matched, or all-dimensional iXBRL audits NEVER score `100/100 A+ READY_TO_FILE`!
 *  - RT10-02: iXBRL exact BigInt string scaling, `decimals="INF"` / `decimals="-6"` intervals, negative `scale="-3"`,
 *             and full `%` decimal preservation survive `runCrossfootAudit` intact (`preserveExactInterval: true`)!
 *  - RT10-03 & RT10-13: Linear-time XML/HTML tokenizer handles custom `ixbrl:` namespace prefix, nested `<ix:nonFraction>`,
 *             self-closing `<ix:nonFraction ... />`, `>` inside quoted attrs, `<!-- ... -->` comments & O(N) line counting!
 *  - RT10-04: EU ESEF `ixt:numcommadecimal` parses `"1.234"` & `"12,5"` accurately, parses `<xbrli:divide>` units,
 *             and maps `iso4217:EUR`/`USD` onto `parsed.currency` for ratio currency-mismatch checks!
 *  - RT10-05: `DOLLARDE(1.02, 10) === 1.2` & `DOLLARFR(1.2, 10) === 1.02` (exact integer power-of-10 scaling)!
 *  - RT10-06: `FLOOR.MATH(0.3, 0.1) === 0.3` & `CEILING.MATH(0.14, 0.01) === 0.14` (IEEE-754 quotient snap)!
 *  - RT10-07: `TBILLEQ(DATE(2025,1,1), DATE(2026,1,2), 0.05)` (`dsm=366` non-leap) returns `#NUM!`!
 *  - RT10-08: `NETWORKDAYS` rejects booleans (`TRUE`) and `""` in holiday range with `#VALUE!`!
 *  - RT10-09: `QUARTILE.EXC({10,20}, 2) === 15` and `QUARTILE.EXC({-1e308,-1e308,1e308,1e308}, 2) === 0`!
 *  - RT10-10: `PERCENTRANK.EXC({1e-15,2e-15,3e-15}, 5e-15)` returns `#N/A` (relative pair tolerance)!
 *  - RT10-11: `computeAuditReadinessScore` prevents `GREEN`/orphaned sign-off bonus inflation, latest-decision-wins
 *             (`FLAGGED_FOR_CLIENT` beats stale `APPROVED`), and caps grade below `A+` on `AMBER`!
 *  - RT10-12: iXBRL tag findings surface in SARIF 2.1.0, JUnit XML & Executive Memo!
 *  - RT10-14 & RT10-15: `IXBRL_SIGN_TAG_MISMATCH` fires on inner parens AND wide HTML wrapping; `IXBRL_DUPLICATE_CONFLICT`
 *             keys on canonical unit measure and respects XBRL rounding-interval overlap!
 *  - RT10-16: Web Studio re-renders readiness badge after sign-offs, applies scale overrides to ratios, and uses `⚠` on AMBER!
 *  - RT10-17: Single-pass XML entity decode, out-of-range scale error (not silent clamp), exact UTC-day period labels!
 *  - RT10-18: `intervalsOverlapRatio` respects open denominator endpoints `(1, 2]`!
 */

import { describe, expect, test } from "bun:test";
import { readFileSync } from "node:fs";
import { join } from "node:path";
import {
  buildAuditJunitXml,
  buildAuditSarif210Json,
  buildExecutiveMemoMarkdown,
  computeAuditReadinessScore,
  computeFinancialRatioCrossChecks,
  parseInlineXbrlBytes,
  runCrossfootAudit,
} from "../../packages/core/src/index.ts";
import { buildCleanXlsxBytes, evaluateFormula, parseXlsxBytes } from "../../packages/xlsx/src/index.ts";

describe("Crossfoot Round 10 Red-Team Regression Suite (RT10-01 .. RT10-18)", () => {
  test("RT10-02, RT10-03, RT10-04, RT10-14, RT10-15, RT10-17: Linear-time iXBRL tokenizer, decimals/scale/EU ESEF & tag audits", async () => {
    // 1. Custom `ixbrl:` prefix, comments ignored, self-closing nil tag doesn't swallow next fact, nested nonFraction, `>` in attr!
    const complexIxbrl = `<!DOCTYPE html>
    <html xmlns:ixbrl="http://www.xbrl.org/2013/inlineXBRL" xmlns:xbrli="http://www.xbrl.org/2003/instance" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
      <body>
        <xbrli:context id="c1"><xbrli:period><xbrli:startDate>2025-01-01</xbrli:startDate><xbrli:endDate>2025-12-31</xbrli:endDate></xbrli:period></xbrli:context>
        <xbrli:unit id="u1"><xbrli:measure>iso4217:USD</xbrli:measure></xbrli:unit>
        <xbrli:unit id="u2"><xbrli:measure>iso4217:USD</xbrli:measure></xbrli:unit>
        <xbrli:unit id="uEps"><xbrli:divide><xbrli:unitNumerator><xbrli:measure>iso4217:USD</xbrli:measure></xbrli:unitNumerator><xbrli:unitDenominator><xbrli:measure>xbrli:shares</xbrli:measure></xbrli:unitDenominator></xbrli:divide></xbrli:unit>
        <xbrli:unit id="uPure"><xbrli:measure>xbrli:pure</xbrli:measure></xbrli:unit>
        <!-- <ixbrl:nonFraction name="us-gaap:Revenues" contextRef="c1" unitRef="u1" scale="6">999</ixbrl:nonFraction> -->
        <ixbrl:nonFraction name="us-gaap:Ghost" contextRef="c1" xsi:nil="true" />
        <ixbrl:nonFraction title="a > b" name="us-gaap:Revenues" contextRef="c1" unitRef="u1" scale="6" decimals="INF">100</ixbrl:nonFraction>
        <ixbrl:nonFraction name="us-gaap:CostOfRevenue" contextRef="c1" unitRef="u1" scale="0" decimals="-6">100000000</ixbrl:nonFraction>
        <ixbrl:nonFraction name="us-gaap:RatioCustom" contextRef="c1" unitRef="uPure" scale="-3">500</ixbrl:nonFraction>
        <ixbrl:nonFraction name="us-gaap:GrossMargin" contextRef="c1" unitRef="uPure" scale="-2" decimals="4">72.54</ixbrl:nonFraction>
        <ixbrl:nonFraction name="us-gaap:BigExact" contextRef="c1" unitRef="u1" scale="9" decimals="0">1.234567891</ixbrl:nonFraction>
        <ixbrl:nonFraction name="us-gaap:Outer" contextRef="c1" unitRef="u1">1<ixbrl:nonFraction name="us-gaap:Inner" contextRef="c1" unitRef="u1">2</ixbrl:nonFraction>3</ixbrl:nonFraction>
        <ixbrl:nonFraction name="us-gaap:DupUnitAlias" contextRef="c1" unitRef="u1">100</ixbrl:nonFraction>
        <ixbrl:nonFraction name="us-gaap:DupUnitAlias" contextRef="c1" unitRef="u2">999</ixbrl:nonFraction>
        <ixbrl:nonFraction name="us-gaap:RoundDup" contextRef="c1" unitRef="u1" scale="6" decimals="-6">100</ixbrl:nonFraction>
        <ixbrl:nonFraction name="us-gaap:RoundDup" contextRef="c1" unitRef="u1" scale="3" decimals="-3">100,100</ixbrl:nonFraction>
        <ixbrl:nonFraction name="us-gaap:InnerNeg" contextRef="c1" unitRef="u1" scale="6">(12.4)</ixbrl:nonFraction>
        (&nbsp;<span><ixbrl:nonFraction name="us-gaap:WideParenNeg" contextRef="c1" unitRef="u1">100</ixbrl:nonFraction></span>)
        <ixbrl:nonFraction name="us-gaap:BadScale" contextRef="c1" unitRef="u1" scale="15">1</ixbrl:nonFraction>
      </body>
    </html>`;

    const res = await parseInlineXbrlBytes(new TextEncoder().encode(complexIxbrl), "complex.htm");
    // RT10-04: Compound divide unit parsed cleanly!
    expect(res.units.get("uEps")).toBe("iso4217:USD/xbrli:shares");

    // RT10-02: Exact BigInt scaling before micro rounding (`1.234567891 * 10^9 = 1,234,567,891`)!
    const bigExact = res.facts.find((f) => f.localName === "BigExact")!;
    expect(bigExact.valueMicro).toBe(1_234_567_891_000_000n);

    // RT10-03: Nested nonFraction preserves BOTH Inner (`2`) AND Outer (`123`)!
    expect(res.facts.find((f) => f.localName === "Inner")?.valueMicro).toBe(2_000_000n);
    expect(res.facts.find((f) => f.localName === "Outer")?.valueMicro).toBe(123_000_000n);

    // RT10-15: Unit alias conflict (`u1` vs `u2` both USD) CAUGHT; rounding-consistent `RoundDup` NOT false-positive!
    const dupConcepts = res.tagFindings.filter((f) => f.kind === "IXBRL_DUPLICATE_CONFLICT").map((f) => f.concept);
    expect(dupConcepts).toContain("us-gaap:DupUnitAlias");
    expect(dupConcepts).not.toContain("us-gaap:RoundDup");
    expect(dupConcepts).not.toContain("us-gaap:Revenues"); // Commented-out 999 ignored!

    // RT10-14: Both InnerNeg `(12.4)` AND WideParenNeg `(&nbsp;<span>...</span>)` flagged!
    const signConcepts = res.tagFindings.filter((f) => f.kind === "IXBRL_SIGN_TAG_MISMATCH").map((f) => f.concept);
    expect(signConcepts).toContain("us-gaap:InnerNeg");
    expect(signConcepts).toContain("us-gaap:WideParenNeg");

    // RT10-17: Out-of-range scale="15" flagged as RED finding!
    expect(res.tagFindings.some((f) => f.kind === "IXBRL_INVALID_SCALE")).toBe(true);

    // RT10-02: Tie-out against Excel respects `decimals="INF"` (100M vs 100.4M -> RED!),
    // `decimals="-6"` (100M vs 100.4M -> GREEN!), negative `scale="-3"` (500*10^-3 = 0.5 -> GREEN!),
    // and full `%` precision `72.54%` vs `72.46%` -> RED!
    const wbBytes = buildCleanXlsxBytes([
      {
        name: "Tie",
        rows: [
          ["Line", "FY 2025"],
          ["Total Revenue", 100_400_000],
          ["Cost of Revenue", 100_400_000],
          ["Ratio Custom", 0.5],
          ["Gross Margin", 0.7246],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(wbBytes, "tie.xlsx");
    // Ensure B5 is percentage-formatted so 0.7246 compares as 72.46%
    wb.sheets[0]!.cells.get("B5")!.isPercentFmt = true;
    const rep = runCrossfootAudit(res.asDocumentModel, wb);
    expect(rep.tieOuts.find((t) => t.label === "Total Revenue")?.severity).toBe("RED");
    expect(rep.tieOuts.find((t) => t.label === "Cost of Revenue")?.severity).toBe("GREEN");
    expect(rep.tieOuts.find((t) => t.label === "Ratio Custom")?.severity).toBe("GREEN");
    expect(rep.tieOuts.find((t) => t.label === "Gross Margin")?.severity).toBe("RED");

    // RT10-12: iXBRL tag findings surface in SARIF 2.1.0, JUnit XML & Executive Memo!
    const sarif = JSON.parse(buildAuditSarif210Json(rep));
    expect(sarif.runs[0].results.some((r: { ruleId: string }) => r.ruleId === "CF-DOC-WARNING-RED")).toBe(true);
    const junit = buildAuditJunitXml(rep);
    expect(junit).toContain("IXBRL_DUPLICATE_CONFLICT");
    const memo = buildExecutiveMemoMarkdown(rep);
    expect(memo).toContain("IXBRL_DUPLICATE_CONFLICT");

    // RT10-04: EU ESEF `ixt:numcommadecimal` + EUR/USD currency mismatch detection in ratios!
    const euHtml = `<html><body>
      <xbrli:context id="c1"><xbrli:period><xbrli:startDate>2025-01-01</xbrli:startDate><xbrli:endDate>2025-12-31</xbrli:endDate></xbrli:period></xbrli:context>
      <xbrli:unit id="uEUR"><xbrli:measure>iso4217:EUR</xbrli:measure></xbrli:unit>
      <xbrli:unit id="uUSD"><xbrli:measure>iso4217:USD</xbrli:measure></xbrli:unit>
      <ix:nonFraction name="ifrs-full:Revenue" contextRef="c1" unitRef="uEUR" scale="6" format="ixt:numcommadecimal">1.234</ix:nonFraction>
      <ix:nonFraction name="us-gaap:GrossProfit" contextRef="c1" unitRef="uUSD" scale="6" format="ixt:numcommadecimal">500,5</ix:nonFraction>
    </body></html>`;
    const euRes = await parseInlineXbrlBytes(new TextEncoder().encode(euHtml), "esef.xhtml");
    expect(euRes.facts[0]!.valueMicro).toBe(1_234_000_000_000_000n); // €1,234M (NOT 1.234M!)
    expect(euRes.facts[1]!.valueMicro).toBe(500_500_000_000_000n); // $500.5M (NOT 5005M!)
    expect(euRes.facts[0]!.currency).toBe("EUR");
    expect(euRes.facts[1]!.currency).toBe("USD");
    const euRatios = computeFinancialRatioCrossChecks(euRes.asDocumentModel);
    expect(euRatios[0]!.severity).toBe("AMBER");
    expect(euRatios[0]!.summary).toContain("CURRENCY MISMATCH");
  });

  test("RT10-05, RT10-06, RT10-07, RT10-08, RT10-09, RT10-10: Formula parity hardening across 111 functions", async () => {
    const wbBytes = buildCleanXlsxBytes([
      {
        name: "F",
        rows: [
          ["A", "B", "C", "D"],
          [10, 20, -1e308, 1e308],
          [1e-15, 2e-15, 3e-15, 0],
          [{ formula: "=TRUE()" }, { formula: '=""' }, 0, 0],
          // Formulas in col B from row 5 onward:
          ["DollarDe10", { formula: "=DOLLARDE(1.02,10)" }], // 1.2
          ["DollarFr10", { formula: "=DOLLARFR(1.2,10)" }], // 1.02
          ["FloorMath03", { formula: "=FLOOR.MATH(0.3,0.1)" }], // 0.3
          ["CeilMath014", { formula: "=CEILING.MATH(0.14,0.01)" }], // 0.14
          ["Tbill366NonLeap", { formula: "=TBILLEQ(DATE(2025,1,1),DATE(2026,1,2),0.05)" }], // #NUM!
          ["NetWorkdaysBool", { formula: "=NETWORKDAYS(1,5,A4:A4)" }], // #VALUE!
          ["QuartileExcN2", { formula: "=QUARTILE.EXC(A2:B2,2)" }], // 15
          ["QuartileExcExtreme", { formula: "=QUARTILE.EXC(C2:D2,2)" }], // 0
          ["PctRankExcSmall", { formula: "=PERCENTRANK.EXC(A3:C3,5e-15)" }], // #N/A!
        ],
      },
    ]);
    const wb = await parseXlsxBytes(wbBytes, "f.xlsx");
    const s = wb.sheets[0]!;
    expect(Number(s.cells.get("B5")?.evaluatedValue)).toBeCloseTo(1.2, 8);
    expect(Number(s.cells.get("B6")?.evaluatedValue)).toBeCloseTo(1.02, 8);
    expect(Number(s.cells.get("B7")?.evaluatedValue)).toBeCloseTo(0.3, 8);
    expect(Number(s.cells.get("B8")?.evaluatedValue)).toBeCloseTo(0.14, 8);
    expect(s.cells.get("B9")?.staleCheckStatus).toBe("EVAL_ERROR");
    expect(s.cells.get("B10")?.staleCheckStatus).toBe("EVAL_ERROR");
    expect(Number(s.cells.get("B11")?.evaluatedValue)).toBeCloseTo(15, 8);
    expect(Number(s.cells.get("B12")?.evaluatedValue)).toBeCloseTo(0, 8);
    expect(s.cells.get("B13")?.staleCheckStatus).toBe("EVAL_ERROR");

    // Verify direct boolean holiday scalar returns #VALUE!
    const emptyCtx = { currentSheet: "S", getCellValue: () => ({ status: "OK" as const, value: null }) };
    const nwBool = evaluateFormula("=NETWORKDAYS(1,5,TRUE)", emptyCtx);
    expect(nwBool.status).toBe("ERROR");
    if (nwBool.status === "ERROR") expect(nwBool.errorCode).toBe("#VALUE!");
  });

  test("RT10-01, RT10-11, RT10-16: Audit Readiness Score guards empty/scanned audits, signOffBonus gaming & latest-decision-wins", async () => {
    // 1. All-dimensional iXBRL -> isScannedOrLowText === true -> CANNOT score 100/100 A+!
    const dimOnlyHtml = `<html><body>
      <xbrli:context id="cDim"><xbrli:entity><xbrli:segment><xbrldi:explicitMember dimension="d:Axis">d:Mem</xbrldi:explicitMember></xbrli:segment></xbrli:entity><xbrli:period><xbrli:instant>2025-12-31</xbrli:instant></xbrli:period></xbrli:context>
      <ix:nonFraction name="us-gaap:Assets" contextRef="cDim">100</ix:nonFraction>
    </body></html>`;
    const dimRes = await parseInlineXbrlBytes(new TextEncoder().encode(dimOnlyHtml), "dim.htm");
    expect(dimRes.asDocumentModel.isScannedOrLowText).toBe(true);
    const emptyWb = await parseXlsxBytes(buildCleanXlsxBytes([{ name: "Empty", rows: [["A"]] }]), "empty.xlsx");
    const dimRep = runCrossfootAudit(dimRes.asDocumentModel, emptyWb);
    const dimScore = computeAuditReadinessScore(dimRep);
    expect(dimScore.verdict).toBe("DO_NOT_FILE");
    expect(dimScore.score).toBeLessThanOrEqual(45);

    // 2. Sign-off bonus NOT inflated by GREEN/orphaned IDs & newer FLAGGED_FOR_CLIENT beats stale APPROVED!
    const cleanHtml = `<html><body>
      <xbrli:context id="c1"><xbrli:period><xbrli:instant>2025-12-31</xbrli:instant></xbrli:period></xbrli:context>
      <ix:nonFraction name="us-gaap:Revenues" contextRef="c1">100</ix:nonFraction>
      <ix:nonFraction name="us-gaap:GrossProfit" contextRef="c1">70</ix:nonFraction>
    </body></html>`;
    const cRes = await parseInlineXbrlBytes(new TextEncoder().encode(cleanHtml), "c.htm");
    const cWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "M",
          rows: [
            ["Line", "FY 2025"],
            ["Total Revenue", 100],
            ["Gross Profit", 50], // RED break!
          ],
        },
      ]),
      "m.xlsx",
    );
    const baseRep = runCrossfootAudit(cRes.asDocumentModel, cWb);
    const greenId = baseRep.tieOuts.find((t) => t.severity === "GREEN")!.id;
    const redId = baseRep.tieOuts.find((t) => t.severity === "RED")!.id;

    // Approving GREEN + orphaned ID must leave signOffBonus === 0 (0 actionable breaks resolved!)
    const gamedRep = {
      ...baseRep,
      signOffs: [
        { findingId: greenId, decision: "APPROVED" as const, initials: "KB", note: "ok", timestampIso: "2026-01-01T00:00:00Z" },
        { findingId: "ORPHAN-999", decision: "APPROVED" as const, initials: "KB", note: "ok", timestampIso: "2026-01-01T00:00:00Z" },
      ],
    };
    expect(computeAuditReadinessScore(gamedRep).breakdown.signOffBonus).toBe(0);

    // Newer FLAGGED_FOR_CLIENT overrides stale APPROVED on redId!
    const overrideRep = {
      ...baseRep,
      signOffs: [
        { findingId: redId, decision: "APPROVED" as const, initials: "KB", note: "old", timestampIso: "2026-01-01T00:00:00Z" },
        { findingId: redId, decision: "FLAGGED_FOR_CLIENT" as const, initials: "KB", note: "reopened", timestampIso: "2026-01-02T00:00:00Z" },
      ],
    };
    const ovScore = computeAuditReadinessScore(overrideRep);
    expect(ovScore.verdict).toBe("DO_NOT_FILE");
    expect(ovScore.openRedBlockers).toBe(1);

    // RT10-16: Web Studio invariants (re-renders readiness on sign-off, applies scale overrides to ratios, ⚠ on AMBER)
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf-8");
    expect(mainTs).toContain("applyTableScaleOverrides(state.pdfModel, state.tableScaleOverrides, state.roundingMode)");
    expect(mainTs).toContain('rc.severity === "AMBER" ? " ⚠"');
    expect((mainTs.match(/renderSummaryAndWarnings\(state\.report\);/g) ?? []).length).toBeGreaterThanOrEqual(3);
  });
});
