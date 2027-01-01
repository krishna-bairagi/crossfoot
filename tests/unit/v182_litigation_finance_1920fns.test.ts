import { describe, expect, test } from "bun:test";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  detectRowScaleOverride,
  parseFinancialNumber,
  runLitigationFinanceAudit,
  renderLitigationFinanceMarkdown,
  type PdfExtractionResult,
  type PdfTableRow,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportLitigationFinanceAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

function buildCleanLitFinWorkbookBytes(): Uint8Array {
  return buildCleanXlsxBytes([
    {
      name: "Litigation Finance",
      rows: [
        ["Institutional Litigation Finance & Legal-Claim Portfolio Model ($ in millions)", "FY2025"],
        ["Total Commitments", 1_000],
        ["Deployed Capital", 700],
        ["Undrawn Commitments", 300],
        ["Active Case Cost Basis", 400],
        ["Realized Case Cost Basis", 300],
        ["Realized Losses", 45],
        ["Realized Proceeds", 525],
        ["Net Unrealized Gain", 300],
        ["Portfolio Fair Value", 700],
        ["Fair-Value Markup Multiple (x)", 1.75],
        ["DPI (x)", 0.75],
        ["RVPI (x)", 1.00],
        ["TVPI (x)", 1.75],
        ["Realized ROIC (%)", 75.0],
        ["Weighted-Average Case Duration (Years)", 2.5],
        ["Realized IRR (%)", 25.07],
        ["Realized Loss Rate (%)", 15.0],
        ["Gross Award / Settlement", 180],
        ["Counsel Contingency Fee", 36],
        ["ATE Insurance Premium", 9],
        ["Funder Priority Return", 54],
        ["Claimant Net Recovery", 81],
        ["Unrestricted Cash", 240],
        ["Undrawn Credit Facility", 210],
        ["Unfunded Commitment Coverage (%)", 150.0],
      ],
    },
    {
      name: "Case Docket",
      rows: [
        ["Litigation Case Docket & Matter Valuation Schedule ($ in millions)"],
        ["Matter Name", "Jurisdiction", "Law Firm", "Stage", "Deployed Cost", "Damages Claimed", "Win Prob (%)", "Fair Value"],
        ["Apex Antitrust v. MegaCorp", "S.D.N.Y.", "Quinn Emanuel", "Discovery", 65, 420, 68, 100],
        ["Helios Patent Infringement", "E.D. Tex.", "Susman Godfrey", "Trial", 55, 350, 72, 95],
        ["Borealis ICSID Treaty Claim", "ICSID", "Freshfields", "Merits", 50, 310, 65, 88],
        ["Orion Trade-Secrets Action", "Del. Ch.", "Boies Schiller", "Summary Judgment", 48, 280, 70, 86],
        ["Meridian Commercial Breach", "U.K. High Ct", "Herbert Smith", "Appeal", 44, 240, 78, 82],
        ["Vanguard Pharma IP Portfolio", "Fed. Cir.", "Kellogg Hansen", "Settlement", 42, 225, 74, 80],
        ["Atlas Energy Arbitration", "ICC Paris", "King & Spalding", "Award", 40, 210, 80, 76],
        ["Crestline Securities Opt-Out", "N.D. Cal.", "Bernstein Litowitz", "Discovery", 32, 195, 62, 55],
        ["Summit Infrastructure Claim", "LCIA", "Allen Overy", "Pleadings", 24, 150, 60, 38],
      ],
    },
  ]);
}

describe("Crossfoot v18.2.0 — Super-Engine #57 (Litigation Finance) & 1,920 Canonical Functions", () => {
  test("1. Clean Litigation Finance portfolio + 9-matter Case Docket scores 100/100 (A+) PASS & exports live-formula 2-tab .xlsx", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);
    const wb = await parseXlsxBytes(buildCleanLitFinWorkbookBytes(), "burford_clean_litfin.xlsx");
    const rep = runLitigationFinanceAudit(wb);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBeGreaterThanOrEqual(16);
    expect(rep.metrics.lfScore).toBe(100);
    expect(rep.metrics.lfGrade).toBe("A+");
    expect(rep.metrics.matterCount).toBe(9);
    expect(rep.metrics.markupMultipleX).toBeCloseTo(1.75, 2);
    expect(rep.metrics.tvpiX).toBeCloseTo(1.75, 2);
    expect(rep.metrics.unfundedCoveragePct).toBeCloseTo(150.0, 2);

    const md = renderLitigationFinanceMarkdown(rep, { clientName: "Sovereign Legal Fund IV" });
    expect(md).toContain("Sovereign Legal Fund IV");
    expect(md).toContain("100/100 (A+)");

    const outBytes = exportLitigationFinanceAuditXlsx(rep, { clientName: "Sovereign Legal Fund IV" });
    const parsedOut = await parseXlsxBytes(outBytes, "litfin_audit.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_LitFin_Audit", "_Crossfoot_LitFin_Docket"]);
    const auditSh = parsedOut.sheets[0]!;
    expect(auditSh.cells.get("B10")?.evaluatedValue).toBe(rep.checks.length);
    expect(auditSh.cells.get("B14")?.evaluatedValue).toBe("PASS");
    const docketSh = parsedOut.sheets[1]!;
    expect(docketSh.cells.get("E11")?.formula).toBe("=SUM(E2:E10)");
    expect(docketSh.cells.get("E11")?.evaluatedValue).toBe(400_000_000);
    expect(docketSh.cells.get("H11")?.formula).toBe("=SUM(H2:H10)");
    expect(docketSh.cells.get("H11")?.evaluatedValue).toBe(700_000_000);
  });

  test("2. Detects Level 3 over-marking (>4.0x), excessive loss rate (>45%), settlement waterfall break, unfunded liquidity deficit & FV > damages", async () => {
    const brokenBytes = buildCleanXlsxBytes([
      {
        name: "Litigation Finance",
        rows: [
          ["Litigation Finance Portfolio Valuation ($ in millions)", "FY2025"],
          ["Total Commitments", 500],
          ["Deployed Capital", 350],
          ["Undrawn Commitments", 100], // Break: 350 + 100 = 450 != 500
          ["Active Case Cost Basis", 150],
          ["Realized Case Cost Basis", 200],
          ["Realized Losses", 100], // 50% > 45% hard FAIL!
          ["Realized Proceeds", 160],
          ["Net Unrealized Gain", 525],
          ["Portfolio Fair Value", 675], // Markup = 4.50x > 4.0x hard FAIL!
          ["Fair-Value Markup Multiple (x)", 4.5],
          ["Realized Loss Rate (%)", 50.0],
          ["Gross Award / Settlement", 100],
          ["Counsel Contingency Fee", 25],
          ["ATE Insurance Premium", 10],
          ["Funder Priority Return", 35],
          ["Claimant Net Recovery", 40], // Sum = 110 != 100 FAIL!
          ["Unrestricted Cash", 40],
          ["Undrawn Credit Facility", 30], // 70 / 100 = 70% < 100% hard FAIL!
          ["Unfunded Commitment Coverage (%)", 70.0],
        ],
      },
      {
        name: "Case Docket",
        rows: [
          ["Litigation Case Docket ($ in millions)"],
          ["Matter Name", "Jurisdiction", "Law Firm", "Stage", "Deployed Cost", "Damages Claimed", "Win Prob (%)", "Fair Value"],
          ["Mega-Case Alpha", "S.D.N.Y.", "Alpha LLP", "Trial", 100, 300, 80, 400], // FV 400 > Damages 300 AND >30% single-case!
          ["Beta Claim", "ICC", "Alpha LLP", "Merits", 50, 400, 60, 275],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(brokenBytes, "broken_litfin.xlsx");
    const rep = runLitigationFinanceAudit(wb);
    expect(rep.overallStatus).toBe("FAIL");
    const failIds = new Set(rep.checks.filter((c) => c.status === "FAIL").map((c) => c.id));
    expect(failIds.has("LF-01")).toBe(true);
    expect(failIds.has("LF-04")).toBe(true);
    expect(failIds.has("LF-07")).toBe(true);
    expect(failIds.has("LF-08")).toBe(true);
    expect(failIds.has("LF-09")).toBe(true);
    expect(failIds.has("LF-10B")).toBe(true);
    expect(failIds.has("LF-10C")).toBe(true);
  });

  test("3. PDF extraction with $M banner preserves ratio/multiple/duration scales + strict domain exclusion rejects MSR workbooks", async () => {
    const mkRow = (rowIndex: number, label: string, rawText: string): PdfTableRow => {
      const ov = detectRowScaleOverride(label);
      const scale = ov ?? 1_000_000n;
      const parsed = parseFinancialNumber(rawText, { bannerScale: scale })!;
      return {
        rowIndex,
        label,
        isSubtotal: false,
        isTotal: false,
        underlineKind: "none",
        rowScaleOverride: ov,
        cells: [
          {
            id: `c-${rowIndex}`,
            page: 1,
            rowIndex,
            colIndex: 1,
            rowLabel: label,
            colHeader: "FY2025",
            rawText,
            parsed,
            appliedScale: scale,
            scaleSource: ov === 1n ? "row_override" : "banner",
            isSubtotal: false,
            isTotal: false,
            underlineKind: "none",
            extractionConfidence: "EXACT",
            bbox: { page: 1, x: 100, y: 100 + rowIndex * 14, w: 60, h: 10, pageWidth: 612, pageHeight: 792 },
          },
        ],
      };
    };
    const pdf: PdfExtractionResult = {
      fileName: "litfin_investor_letter.pdf",
      sha256Hex: "0".repeat(64),
      pageCount: 1,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      allNumericCells: [],
      warnings: [],
      tables: [
        {
          id: "t1",
          page: 1,
          title: "Litigation Finance Portfolio Valuation ($ in millions)",
          bannerScale: 1_000_000n,
          headers: ["Metric", "FY2025"],
          rows: [
            mkRow(0, "Total Commitments", "1,000.0"),
            mkRow(1, "Deployed Capital", "700.0"),
            mkRow(2, "Undrawn Commitments", "300.0"),
            mkRow(3, "Active Case Cost Basis", "400.0"),
            mkRow(4, "Realized Case Cost Basis", "300.0"),
            mkRow(5, "Net Unrealized Gain", "300.0"),
            mkRow(6, "Portfolio Fair Value", "700.0"),
            mkRow(7, "Fair-Value Markup Multiple (x)", "1.75"),
            mkRow(8, "Realized Proceeds", "525.0"),
            mkRow(9, "Realized ROIC (%)", "75.0%"),
            mkRow(10, "Weighted-Average Case Duration (Years)", "2.50"),
            mkRow(11, "Realized IRR (%)", "25.07%"),
          ],
        },
      ],
      narrativeClaims: [],
    };
    const rep = runLitigationFinanceAudit(pdf);
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.metrics.markupMultipleX).toBeCloseTo(1.75, 2);
    expect(rep.metrics.weightedAvgDurationYrs).toBeCloseTo(2.5, 2);
    expect(rep.metrics.portfolioFairValue).toBe(700_000_000);
    // Ensure monetary lines are NEVER stripped of $M banner by detectRowScaleOverride
    expect(detectRowScaleOverride("Realized Losses ($M)")).toBeUndefined();
    expect(detectRowScaleOverride("Unfunded Commitments ($M)")).toBeUndefined();
    expect(detectRowScaleOverride("Markup Multiple Bonus")).toBeUndefined();

    const msrWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "MSR Valuation",
          rows: [
            ["Mortgage-Servicing Rights (MSR) Valuation & FHFA Covenants ($M)", "FY2025"],
            ["Total Servicing UPB", 100_000],
            ["MSR Fair Value", 1_500],
          ],
        },
      ]),
      "msr_model.xlsx",
    );
    const excl = runLitigationFinanceAudit(msrWb);
    expect(excl.overallStatus).toBe("INCOMPLETE");
    expect(excl.checks.length).toBe(0);
  });

  test("4. CLI `crossfoot litfin` executes cleanly, exports .xlsx/.md, and rejects unknown flags & out-of-range bounds", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf_v182_litfin_"));
    try {
      const inPath = join(dir, "litfin.xlsx");
      const outXlsx = join(dir, "litfin_out.xlsx");
      const outMemo = join(dir, "litfin_out.md");
      writeFileSync(inPath, buildCleanLitFinWorkbookBytes());
      const code = await runCli([
        "litfin",
        inPath,
        "--max-loss-rate-pct",
        "20",
        "--max-markup-x",
        "2.2",
        "--max-single-case-pct",
        "18",
        "--min-unfunded-cov-pct",
        "130",
        "--client",
        "Burford Capital IV",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--json",
        "--fail-on-red",
      ]);
      expect(code).toBe(0);
      expect(await runCli(["litfin", inPath, "--bad-flag", "1"])).toBe(1);
      expect(await runCli(["litfin", inPath, "--max-markup-x", "6.0"])).toBe(1);
      expect(await runCli(["litfin", inPath, "--min-unfunded-cov-pct", "80"])).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("5. All 10 new v18.2.0 OASIS OpenFormula COM.MICROSOFT.* Financial handlers evaluate accurately & enforce strict single-pass guards", () => {
    const grid = new Map<string, number>([
      ["Sheet1!A1", -1000],
      ["Sheet1!A2", 400],
      ["Sheet1!A3", 500],
      ["Sheet1!A4", 600],
      ["Sheet1!B1", 45658], // 2025-01-01
      ["Sheet1!B2", 45748], // +90d
      ["Sheet1!B3", 45839], // +181d
      ["Sheet1!B4", 46023], // +365d
      ["Sheet1!C1", 0.09],
      ["Sheet1!C2", 0.11],
      ["Sheet1!C3", 0.10],
    ]);
    let defNameCalls = 0;
    const ctx = {
      currentSheet: "Sheet1",
      getCellValue: (sh: string, col: number, row: number) => {
        const colL = String.fromCharCode(64 + col);
        const v = grid.get(`${sh}!${colL}${row}`);
        return { status: "OK" as const, value: v ?? null };
      },
      resolveDefinedName: (name: string) => {
        if (name.toUpperCase() === "MYRATE") {
          defNameCalls++;
          return "0.11";
        }
        return undefined;
      },
    };
    expect(evaluateFormula("=COM.MICROSOFT.XNPV(MYRATE,A1:A4,B1:B4)", ctx).status).toBe("OK");
    expect(defNameCalls).toBe(1);
    const xirr = evaluateFormula("=COM.MICROSOFT.XIRR(A1:A4,B1:B4,0.25)", ctx);
    expect(xirr.status).toBe("OK");
    expect(Number(xirr.value)).toBeCloseTo(0.970748158, 6);
    expect(Number(evaluateFormula("=COM.MICROSOFT.CUMIPMT(0.075/12,180,250000,1,12,0)", ctx).value)).toBeLessThan(0);
    expect(Number(evaluateFormula("=COM.MICROSOFT.CUMPRINC(0.075/12,180,250000,1,12,0)", ctx).value)).toBeLessThan(0);
    expect(Number(evaluateFormula("=COM.MICROSOFT.EFFECT(0.095,12)", ctx).value)).toBeCloseTo(0.0992475842, 8);
    expect(Number(evaluateFormula("=COM.MICROSOFT.NOMINAL(0.09924758408100887,12)", ctx).value)).toBeCloseTo(0.095, 12);
    expect(Number(evaluateFormula("=COM.MICROSOFT.FVSCHEDULE(8000,C1:C3)", ctx).value)).toBeCloseTo(10647.12, 6);
    expect(Number(evaluateFormula("=COM.MICROSOFT.YEARFRAC(DATE(2026,2,10),DATE(2026,11,25),3)", ctx).value)).toBeCloseTo(288 / 365, 9);
    expect(evaluateFormula("=COM.MICROSOFT.EOMONTH(DATE(2026,4,10),5)", ctx).value).toBe(46295);
    expect(evaluateFormula("=COM.MICROSOFT.EDATE(DATE(2026,4,10),5)", ctx).value).toBe(46275);
    // Strict guards: reject booleans, 3D refs, and mismatched 2D shapes
    expect(evaluateFormula("=COM.MICROSOFT.EFFECT(TRUE,12)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=COM.MICROSOFT.XNPV(0.1,A1:B2,A1:A4)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=COM.MICROSOFT.FVSCHEDULE(1000,Sheet1:Sheet2!C1:C3)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
  });
});
