/**
 * Crossfoot v2.0.0 Test Suite — Inline XBRL (SEC 10-Q/10-K HTML) Parser & Tag Integrity Auditor,
 * Audit Readiness Score (`0..100`, `A+..F`), 111 Institutional Excel Functions & CLI `crossfoot ixbrl`.
 */

import { describe, expect, test } from "bun:test";
import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  computeAuditReadinessScore,
  parseInlineXbrlBytes,
  runCrossfootAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  parseXlsxBytes,
  prefixOoxmlFutureFunctions,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

const SAMPLE_SEC_IXBRL = `<!DOCTYPE html>
<html xmlns:ix="http://www.xbrl.org/2013/inlineXBRL" xmlns:xbrli="http://www.xbrl.org/2003/instance" xmlns:us-gaap="http://fasb.org/us-gaap/2025">
<head><title>Acme Corp 10-Q</title></head>
<body>
  <ix:header>
    <ix:resources>
      <xbrli:context id="c_fy2025">
        <xbrli:entity><xbrli:identifier scheme="http://www.sec.gov/CIK">0001234567</xbrli:identifier></xbrli:entity>
        <xbrli:period><xbrli:startDate>2025-01-01</xbrli:startDate><xbrli:endDate>2025-12-31</xbrli:endDate></xbrli:period>
      </xbrli:context>
      <xbrli:context id="c_fy2025_emea">
        <xbrli:entity>
          <xbrli:identifier scheme="http://www.sec.gov/CIK">0001234567</xbrli:identifier>
          <xbrli:segment><xbrldi:explicitMember dimension="srt:StatementGeographicalAxis">country:GB</xbrldi:explicitMember></xbrli:segment>
        </xbrli:entity>
        <xbrli:period><xbrli:startDate>2025-01-01</xbrli:startDate><xbrli:endDate>2025-12-31</xbrli:endDate></xbrli:period>
      </xbrli:context>
      <xbrli:context id="c_inst2025">
        <xbrli:entity><xbrli:identifier scheme="http://www.sec.gov/CIK">0001234567</xbrli:identifier></xbrli:entity>
        <xbrli:period><xbrli:instant>2025-12-31</xbrli:instant></xbrli:period>
      </xbrli:context>
      <xbrli:unit id="usd"><xbrli:measure>iso4217:USD</xbrli:measure></xbrli:unit>
    </ix:resources>
  </ix:header>
  <table>
    <tr><td>Total Revenue</td><td><ix:nonFraction name="us-gaap:Revenues" contextRef="c_fy2025" unitRef="usd" decimals="-6" scale="6">120.5</ix:nonFraction></td></tr>
    <tr><td>EMEA Segment Revenue</td><td><ix:nonFraction name="us-gaap:Revenues" contextRef="c_fy2025_emea" unitRef="usd" decimals="-6" scale="6">30.0</ix:nonFraction></td></tr>
    <tr><td>Gross Profit</td><td><ix:nonFraction name="us-gaap:GrossProfit" contextRef="c_fy2025" unitRef="usd" decimals="-6" scale="6">84.0</ix:nonFraction></td></tr>
    <tr><td>Net Income</td><td><ix:nonFraction name="us-gaap:NetIncomeLoss" contextRef="c_fy2025" unitRef="usd" decimals="-6" scale="6" sign="-">12.4</ix:nonFraction></td></tr>
    <tr><td>Cash</td><td><ix:nonFraction name="us-gaap:CashAndCashEquivalentsAtCarryingValue" contextRef="c_inst2025" unitRef="usd" decimals="-6" scale="6">45.0</ix:nonFraction></td></tr>
  </table>
</body>
</html>`;

describe("Crossfoot v2.0.0 — Inline XBRL (iXBRL), Audit Readiness Score & 111 Excel Functions", () => {
  test("parseInlineXbrlBytes parses SEC 10-Q/10-K HTML, isolates dimensional segments, ties to Excel & catches XBRL tag defects", async () => {
    const ixRes = await parseInlineXbrlBytes(new TextEncoder().encode(SAMPLE_SEC_IXBRL), "acme_10k.htm");
    expect(ixRes.contexts.size).toBe(3);
    expect(ixRes.facts.length).toBe(5);
    expect(ixRes.tagFindings.length).toBe(0);

    // Consolidated table must exclude dimensional EMEA segment (only 4 consolidated facts!)
    expect(ixRes.asDocumentModel.allNumericCells.length).toBe(4);
    const revFact = ixRes.facts.find((f) => f.localName === "Revenues" && !f.isDimensional)!;
    expect(revFact.valueMicro).toBe(120_500_000_000_000n); // $120.5M
    const netFact = ixRes.facts.find((f) => f.localName === "NetIncomeLoss")!;
    expect(netFact.valueMicro).toBe(-12_400_000_000_000n); // -$12.4M

    // Tie-out against Excel model with 1 seeded RED break on Gross Profit ($84.0M vs $79.0M)
    const wbBytes = buildCleanXlsxBytes([
      {
        name: "Consolidated",
        rows: [
          ["Line Item", "FY 2025"],
          ["Total Revenue", 120_500_000],
          ["Gross Profit", 79_000_000], // $5M break!
          ["Net Income", -12_400_000],
          ["Cash and Cash Equivalents", 45_000_000],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(wbBytes, "acme_model.xlsx");
    const rep = runCrossfootAudit(ixRes.asDocumentModel, wb);
    expect(rep.summary.greenVerified).toBe(3);
    expect(rep.summary.redBreaks).toBe(1);

    // Audit Readiness Score: 1 open RED break -> DO_NOT_FILE, < 90
    const scoreBefore = computeAuditReadinessScore(rep);
    expect(scoreBefore.verdict).toBe("DO_NOT_FILE");
    expect(scoreBefore.openRedBlockers).toBe(1);

    // Approve the single RED break -> score jumps to 100 (A+ · READY_TO_FILE)!
    const redId = rep.tieOuts.find((t) => t.severity === "RED")!.id;
    const repSigned = {
      ...rep,
      signOffs: [
        {
          findingId: redId,
          decision: "APPROVED" as const,
          initials: "KB",
          note: "Verified adjustment",
          timestampIso: "2026-12-29T00:00:00.000Z",
        },
      ],
    };
    const scoreAfter = computeAuditReadinessScore(repSigned);
    expect(scoreAfter.score).toBe(100);
    expect(scoreAfter.grade).toBe("A+");
    expect(scoreAfter.verdict).toBe("READY_TO_FILE");

    // Detect XBRL tag defects: duplicate conflicting fact + missing sign="-" on parens + invalid contextRef!
    const badIxbrl = SAMPLE_SEC_IXBRL.replace(
      "</table>",
      `<tr><td>DupRev</td><td><ix:nonFraction name="us-gaap:Revenues" contextRef="c_fy2025" unitRef="usd" scale="6">125.0</ix:nonFraction></td></tr>
       <tr><td>BadSign</td><td>(<ix:nonFraction name="us-gaap:OperatingIncomeLoss" contextRef="c_fy2025" unitRef="usd" scale="6">5.0</ix:nonFraction>)</td></tr>
       <tr><td>BadCtx</td><td><ix:nonFraction name="us-gaap:Assets" contextRef="c_missing" unitRef="usd" scale="6">99.0</ix:nonFraction></td></tr>
      </table>`,
    );
    const badRes = await parseInlineXbrlBytes(new TextEncoder().encode(badIxbrl), "bad_10q.htm");
    const kinds = badRes.tagFindings.map((f) => f.kind);
    expect(kinds).toContain("IXBRL_DUPLICATE_CONFLICT");
    expect(kinds).toContain("IXBRL_SIGN_TAG_MISMATCH");
    expect(kinds).toContain("IXBRL_INVALID_CONTEXT");
  });

  test("CLI `crossfoot ixbrl` ties SEC HTML filing to .xlsx and writes SARIF 2.1.0 + exits 2 under --fail-on-red", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v20-ixbrl-"));
    try {
      const ixPath = join(dir, "acme_10k.htm");
      const xlsxPath = join(dir, "model.xlsx");
      const sarifPath = join(dir, "out.sarif");
      writeFileSync(ixPath, SAMPLE_SEC_IXBRL, "utf-8");
      writeFileSync(
        xlsxPath,
        buildCleanXlsxBytes([
          {
            name: "Model",
            rows: [
              ["Line", "FY 2025"],
              ["Total Revenue", 120_500_000],
              ["Gross Profit", 79_000_000],
              ["Net Income", -12_400_000],
              ["Cash and Cash Equivalents", 45_000_000],
            ],
          },
        ]),
      );

      const origLog = console.log;
      console.log = () => {};
      let code = -1;
      try {
        code = await runCli(["ixbrl", ixPath, xlsxPath, "--out-sarif", sarifPath, "--fail-on-red"]);
      } finally {
        console.log = origLog;
      }
      expect(code).toBe(2);
      expect(existsSync(sarifPath)).toBe(true);
      expect(JSON.parse(readFileSync(sarifPath, "utf-8")).version).toBe("2.1.0");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("111-function Excel edge cases: TBILLEQ >182d quadratic, NETWORKDAYS holidays/reversed, CEILING.MATH/FLOOR.MATH & _xlfn.", async () => {
    expect(prefixOoxmlFutureFunctions("QUARTILE.EXC(A1:A5,1)")).toBe("_xlfn.QUARTILE.EXC(A1:A5,1)");
    expect(prefixOoxmlFutureFunctions("PERCENTRANK.EXC(A1:A5,3)")).toBe("_xlfn.PERCENTRANK.EXC(A1:A5,3)");
    expect(prefixOoxmlFutureFunctions("CEILING.MATH(4.2,1)")).toBe("_xlfn.CEILING.MATH(4.2,1)");
    expect(prefixOoxmlFutureFunctions("FLOOR.MATH(-4.2,1,1)")).toBe("_xlfn.FLOOR.MATH(-4.2,1,1)");

    const wbBytes = buildCleanXlsxBytes([
      {
        name: "F111",
        rows: [
          ["Case", "Formula"],
          ["TbillEqLong", { formula: "=TBILLEQ(45658,45931,0.05)" }], // 273 days > 182d quadratic branch!
          ["NetWorkdaysHol", { formula: "=NETWORKDAYS(45658,45664,45658)" }], // 2025-01-01 (Wed, holiday) to Tue 01-07 -> 5 - 1 = 4!
          ["NetWorkdaysRev", { formula: "=NETWORKDAYS(45664,45658)" }], // Reversed -> -5!
          ["CeilNegMode0", { formula: "=CEILING.MATH(-5.5,2,0)" }], // toward 0 -> -4
          ["CeilNegMode1", { formula: "=CEILING.MATH(-5.5,2,1)" }], // away from 0 -> -6
          ["FloorNegMode0", { formula: "=FLOOR.MATH(-5.5,2,0)" }], // away from 0 -> -6
          ["FloorNegMode1", { formula: "=FLOOR.MATH(-5.5,2,1)" }], // toward 0 -> -4
        ],
      },
    ]);
    const wb = await parseXlsxBytes(wbBytes, "f111.xlsx");
    const s = wb.sheets[0]!;
    expect(Number(s.cells.get("B2")?.evaluatedValue)).toBeGreaterThan(0.05);
    expect(Number(s.cells.get("B2")?.evaluatedValue)).toBeLessThan(0.06);
    expect(s.cells.get("B3")?.evaluatedValue).toBe(4);
    expect(s.cells.get("B4")?.evaluatedValue).toBe(-5);
    expect(s.cells.get("B5")?.evaluatedValue).toBe(-4);
    expect(s.cells.get("B6")?.evaluatedValue).toBe(-6);
    expect(s.cells.get("B7")?.evaluatedValue).toBe(-6);
    expect(s.cells.get("B8")?.evaluatedValue).toBe(-4);
  });
});
