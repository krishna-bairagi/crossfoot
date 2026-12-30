import { describe, expect, test } from "bun:test";
import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  buildRevRecAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runRevRecAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  exportRevRecAuditXlsx,
  parseXlsxBytes,
  prefixOoxmlFutureFunctions,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v3.6.0 — Institutional ASC 606 / IFRS 15 RevRec, Deferred Revenue & RPO Engine + 475 Institutional Excel Functions (+20 New!)", () => {
  test("all 20 new v3.6.0 Excel functions evaluate accurately (PERMUTA, DBCS, EUROCONVERT, GROUPBY, PIVOTBY, RAWSUBTRACT, ROUNDSIG, REGEX, CHISQDIST/INV, ECMA.CEILING, CEILING/FLOOR.XCL, USDOLLAR, PHONETIC, IMTANH/COTH/ASIN/ACOS/ATAN)", async () => {
    const rawBytes = buildCleanXlsxBytes([
      {
        name: "Sales",
        rows: [
          ["Region", "Product", "Amount"],
          ["US", "Core", 100],
          ["US", "Pro", 250],
          ["EU", "Core", 150],
          ["EU", "Pro", 300],
          ["US", "Core", 200],
        ],
      },
      {
        name: "Model",
        rows: [
          ["Fn", "Formula"],
          ["PERMUTA", { formula: "=PERMUTA(4,3)" }],
          ["DBCS", { formula: '=DBCS("ABC123")' }],
          ["EURO_DEM_EUR", { formula: '=EUROCONVERT(100,"DEM","EUR")' }],
          ["EURO_FRF_DEM", { formula: '=EUROCONVERT(100,"FRF","DEM",TRUE,4)' }],
          ["RAWSUB", { formula: "=RAWSUBTRACT(100,35.5,14.5)" }],
          ["ROUNDSIG_BIG", { formula: "=ROUNDSIG(1234.567,3)" }],
          ["ROUNDSIG_SM", { formula: "=ROUNDSIG(0.012345,2)" }],
          ["REGEX_EXT", { formula: '=REGEX("FY2025 Q4","[0-9]{4}")' }],
          ["REGEX_REP", { formula: '=REGEX("USD 120 EUR 80","[0-9]+","99","g")' }],
          ["CHISQDIST_CDF", { formula: "=CHISQDIST(18.307,10)" }],
          ["CHISQINV_95", { formula: "=CHISQINV(0.95,10)" }],
          ["ECMA_CEIL", { formula: "=ECMA.CEILING(-4.3,2)" }],
          ["CEIL_XCL", { formula: "=CEILING.XCL(-4.3,-2)" }],
          ["FLOOR_XCL", { formula: "=FLOOR.XCL(-4.3,-2)" }],
          ["USDOLLAR_FMT", { formula: "=USDOLLAR(1234.56,2)" }],
          ["PHONETIC_CAT", { formula: "=PHONETIC(Sales!A2:A4)" }],
          ["IMTANH_1", { formula: '=IMREAL(IMTANH("1+0i"))' }],
          ["IMCOTH_1", { formula: '=IMREAL(IMCOTH("1+0i"))' }],
          ["IMASIN_05", { formula: '=IMREAL(IMASIN("0.5"))' }],
          ["IMACOS_05", { formula: '=IMREAL(IMACOS("0.5"))' }],
          ["IMATAN_1", { formula: '=IMREAL(IMATAN("1"))' }],
          ["GROUPBY_EU", { formula: "=INDEX(GROUPBY(Sales!A1:A6,Sales!C1:C6,SUM,3,1),2,2)" }],
          ["GROUPBY_TOT", { formula: "=INDEX(GROUPBY(Sales!A1:A6,Sales!C1:C6,SUM,3,1),4,2)" }],
          ["PIVOTBY_US_CORE", { formula: "=INDEX(PIVOTBY(Sales!A1:A6,Sales!B1:B6,Sales!C1:C6,SUM,3,1),3,2)" }],
          ["PIVOTBY_GRAND", { formula: "=INDEX(PIVOTBY(Sales!A1:A6,Sales!B1:B6,Sales!C1:C6,SUM,3,1),4,4)" }],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(rawBytes, "v36_475fns.xlsx");
    const m = wb.sheets.find((s) => s.name === "Model")!;
    expect(m.cells.get("B2")!.evaluatedValue).toBe(64);
    expect(m.cells.get("B3")!.evaluatedValue).toBe("ＡＢＣ１２３");
    expect(m.cells.get("B4")!.evaluatedValue).toBe(51.13);
    // RT26-08: triangulation_precision = 4 rounds intermediate EUR (15.24490...) to 4 SIGNIFICANT digits = 15.24!
    expect(Math.abs(Number(m.cells.get("B5")!.evaluatedValue) - 15.24 * 1.95583)).toBeLessThan(1e-6);
    expect(m.cells.get("B6")!.evaluatedValue).toBe(50);
    expect(m.cells.get("B7")!.evaluatedValue).toBe(1230);
    expect(m.cells.get("B8")!.evaluatedValue).toBe(0.012);
    expect(m.cells.get("B9")!.evaluatedValue).toBe("2025");
    expect(m.cells.get("B10")!.evaluatedValue).toBe("USD 99 EUR 99");
    expect(Math.abs(Number(m.cells.get("B11")!.evaluatedValue) - (1 - 0.05000058909139826))).toBeLessThan(1e-5);
    expect(Math.abs(Number(m.cells.get("B12")!.evaluatedValue) - 18.307038053275146)).toBeLessThan(1e-4);
    expect(m.cells.get("B13")!.evaluatedValue).toBe(-4);
    expect(m.cells.get("B14")!.evaluatedValue).toBe(-6);
    expect(m.cells.get("B15")!.evaluatedValue).toBe(-4);
    expect(m.cells.get("B16")!.evaluatedValue).toBe("$1,234.56");
    expect(m.cells.get("B17")!.evaluatedValue).toBe("USUSEU");
    expect(Math.abs(Number(m.cells.get("B18")!.evaluatedValue) - Math.tanh(1))).toBeLessThan(1e-9);
    expect(Math.abs(Number(m.cells.get("B19")!.evaluatedValue) - 1 / Math.tanh(1))).toBeLessThan(1e-9);
    expect(Math.abs(Number(m.cells.get("B20")!.evaluatedValue) - Math.asin(0.5))).toBeLessThan(1e-9);
    expect(Math.abs(Number(m.cells.get("B21")!.evaluatedValue) - Math.acos(0.5))).toBeLessThan(1e-9);
    expect(Math.abs(Number(m.cells.get("B22")!.evaluatedValue) - Math.atan(1))).toBeLessThan(1e-9);
    expect(m.cells.get("B23")!.evaluatedValue).toBe(450); // EU = 150 + 300
    expect(m.cells.get("B24")!.evaluatedValue).toBe(1000); // Grand total = 1000
    expect(m.cells.get("B25")!.evaluatedValue).toBe(300); // US x Core = 100 + 200
    expect(m.cells.get("B26")!.evaluatedValue).toBe(1000); // Pivot grand total = 1000

    expect(prefixOoxmlFutureFunctions("PERMUTATIONA(3,2)+ECMA.CEILING(4.3,2)+GROUPBY(A1:A5,B1:B5,SUM)")).toBe(
      "_xlfn.PERMUTATIONA(3,2)+ECMA.CEILING(4.3,2)+_xlfn.GROUPBY(A1:A5,B1:B5,SUM)",
    );
  });

  test("runRevRecAudit proves clean ASC 606 Deferred Revenue, Billings, RPO/cRPO, Unbilled Backlog, Contract Asset & Multi-Element SSP Allocation, catches material breaks + 14-pillar Deal-Room + CLI", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^(?:[3-9]|[1-9]\d+)\./);

    const cleanBytes = buildCleanXlsxBytes([
      {
        name: "ASC606_RevRec",
        rows: [
          ["ASC 606 Revenue Recognition, Deferred Revenue & RPO Schedule ($ in millions)", ""],
          [],
          [
            "Period",
            "Beginning Deferred Revenue",
            "Billings",
            "Recognized Revenue",
            "Ending Deferred Revenue",
            "Current Deferred Revenue",
            "Non-Current Deferred Revenue",
            "Beginning RPO",
            "New Bookings",
            "Ending RPO",
            "Current RPO (cRPO)",
            "Non-Current RPO",
            "Unbilled Backlog",
          ],
          ["Q1 2025", 100, 60, 50, 110, 90, 20, 200, 80, 230, 140, 90, 120],
          ["Q2 2025", 110, 70, 55, 125, 100, 25, 230, 95, 270, 165, 105, 145],
          ["Total", null, 130, 105, 125, null, null, null, 175, 270, null, null, null],
          [],
          ["Total Transaction Price", 100],
          ["Performance Obligation", "Standalone Selling Price (SSP)", "Allocated Transaction Price"],
          ["SaaS Subscription", 90, 75],
          ["Implementation Services", 30, 25],
          ["Total", 120, 100],
        ],
      },
    ]);

    const cleanWb = await parseXlsxBytes(cleanBytes, "clean_revrec.xlsx");
    const cleanRep = runRevRecAudit({ xlsxModel: cleanWb });
    expect(cleanRep.overallStatus).toBe("PASS");
    expect(cleanRep.failCount).toBe(0);
    expect(cleanRep.passCount).toBeGreaterThanOrEqual(15);
    expect(cleanRep.metrics.sspObligationCount).toBe(2);
    expect(cleanRep.metrics.latestEndingDeferredRev).toBe(125_000_000);
    expect(cleanRep.metrics.latestEndingRpo).toBe(270_000_000);

    // 14+ Pillar Deal-Room integration & weights sum strictly to 100%!
    const drRep = runExecutiveDiligenceSuite({ xlsxModel: cleanWb });
    expect(drRep.pillars.length).toBeGreaterThanOrEqual(14);
    expect(drRep.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const rrPillar = drRep.pillars.find((p) => p.id === "REV_REC_ASC606")!;
    expect(rrPillar.status).toBe("PASS");
    expect(rrPillar.score).toBe(100);

    // Export RevRec Audit .xlsx & Memo Markdown
    const expBytes = exportRevRecAuditXlsx(cleanRep, { clientName: "CloudCore SaaS" });
    const expWb = await parseXlsxBytes(expBytes, "revrec_out.xlsx");
    expect(expWb.sheets.map((s) => s.name)).toEqual(["_Crossfoot_RevRec_Audit", "_Crossfoot_RevRec_Schedule"]);
    const memo = buildRevRecAuditMemoMarkdown(cleanRep, { clientName: "CloudCore SaaS" });
    expect(memo).toContain("ASC 606 / IFRS 15");
    expect(memo).toContain("Deferred Revenue");

    // Broken ASC 606 schedule: inflated Billings (+15M), RPO BELOW Deferred Revenue (impossible!), wrong SSP allocation (80/20 instead of 75/25)!
    const badBytes = buildCleanXlsxBytes([
      {
        name: "ASC606_Broken",
        rows: [
          ["ASC 606 Revenue Schedule ($ in millions)", ""],
          [],
          [
            "Period",
            "Beginning Deferred Revenue",
            "Billings",
            "Recognized Revenue",
            "Ending Deferred Revenue",
            "Beginning RPO",
            "New Bookings",
            "Ending RPO",
          ],
          ["Q1 2025", 100, 75, 50, 110, 200, 80, 95], // Billings inflated by +15M & Ending RPO (95M) < Ending DefRev (110M)!
          [],
          ["Total Transaction Price", 100],
          ["Performance Obligation", "Standalone Selling Price (SSP)", "Allocated Transaction Price"],
          ["SaaS Subscription", 90, 80], // Wrong! Should be 75!
          ["Implementation Services", 30, 20], // Wrong! Should be 25!
          ["Total", 120, 100],
        ],
      },
    ]);
    const badWb = await parseXlsxBytes(badBytes, "bad_revrec.xlsx");
    const badRep = runRevRecAudit({ xlsxModel: badWb });
    expect(badRep.overallStatus).toBe("FAIL");
    expect(badRep.checks.some((c) => c.kind === "BILLINGS_RECONCILIATION" && c.status === "FAIL")).toBe(true);
    expect(badRep.checks.some((c) => c.kind === "RPO_WATERFALL_BRIDGE" && c.title.includes("Floor") && c.status === "FAIL")).toBe(true);
    expect(badRep.checks.some((c) => c.kind === "ASC606_SSP_ALLOCATION" && c.status === "FAIL")).toBe(true);

    // CLI `crossfoot revrec` end-to-end
    const dir = mkdtempSync(join(tmpdir(), "cf-revrec-cli-"));
    try {
      const cleanPath = join(dir, "clean_revrec.xlsx");
      const badPath = join(dir, "bad_revrec.xlsx");
      const outXlsx = join(dir, "audit.xlsx");
      const outMemo = join(dir, "memo.md");
      writeFileSync(cleanPath, cleanBytes);
      writeFileSync(badPath, badBytes);

      const okCode = await runCli(["revrec", cleanPath, "--out-xlsx", outXlsx, "--out-memo", outMemo, "--fail-on-red"]);
      expect(okCode).toBe(0);
      expect(existsSync(outXlsx)).toBe(true);
      expect(existsSync(outMemo)).toBe(true);

      const failCode = await runCli(["revrec", badPath, "--fail-on-red", "--json"]);
      expect(failCode).toBe(2);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("Web Studio v3.6.0 DOM & Strict CSP Invariants (#revrec-panel, 14-pillar Deal-Room, ZERO inline style=, ZERO innerHTML)", () => {
    const html = readFileSync(join(import.meta.dir, "../../apps/web/public/index.html"), "utf-8");
    const mainTs = readFileSync(join(import.meta.dir, "../../apps/web/src/main.ts"), "utf-8");
    expect(html).toContain(`Crossfoot v${CROSSFOOT_VERSION}`);
    expect(html).toContain('id="open-revrec-btn"');
    expect(html).toContain('id="revrec-panel"');
    expect(html).toContain('id="revrec-summary-grid"');
    expect(html).toContain('id="revrec-checks-tbody"');
    expect(html).toMatch(/(?:1[4-9]|[2-9]\d) Pillars/);
    expect(html).not.toMatch(/\sstyle\s*=/i);
    expect(mainTs).not.toMatch(/\.innerHTML\s*=/);
    expect(mainTs).toContain("recomputeAndRenderRevRecPanel");
  });
});
