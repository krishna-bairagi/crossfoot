import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  buildSecuritizationAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runSecuritizationAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportSecuritizationAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v5.6.0 — ASC 860 / IFRS 9 AR Factoring, Securitization & ASU 2022-04 Supplier Finance Engine, 34-Pillar Deal-Room & 690 Canonical Functions (+10 New)", () => {
  test("Institutional ASC 860 Factoring Proceeds/Loss-on-Sale, Borrowing Base Compliance, ASU 2022-04 Supplier Finance Rollforward, 34-Pillar Deal-Room & CLI", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^(?:[5-9]|[1-9]\d+)\.\d+\.\d+$/);

    // Clean 2-year Fortune 500 Corporate Treasury Model (USD in millions)
    // FY 2024:
    //   Receivables Sold = $400M, Cash Proceeds = $360M, DPP = $34M, Recourse Liab = $2M (0.5% <= 10%), Servicing Liab = $1M
    //   -> Loss on Sale = 400 - 360 - 34 + 2 + 1 = $9M; Factoring Fee = 400 - 360 - 34 = $6M
    //   Beg Factored AR = $80M + Sold $400M - Collections $380M - Charge-Offs $5M = End Factored AR $95M (On-BS AR = $405M -> Intensity 19% <= 25%!)
    //   Facility Commitment = $200M, Eligible Pool = $220M, Advance Rate = 80% -> BB = $176M; Drawn = $120M <= $176M, Availability = $56M
    //   ASU 2022-04 Supplier Finance: Beg $50M + Confirmed $220M - Paid $210M = End $60M (Total AP = $300M -> 20% <= 25%!)
    // FY 2025:
    //   Receivables Sold = $450M, Cash Proceeds = $405M, DPP = $38M, Recourse Liab = $2.5M, Servicing Liab = $1.5M
    //   -> Loss on Sale = 450 - 405 - 38 + 2.5 + 1.5 = $11M; Factoring Fee = 450 - 405 - 38 = $7M
    //   Beg Factored AR = $95M + Sold $450M - Collections $430M - Charge-Offs $5M = End Factored AR $110M (On-BS AR = $440M -> Intensity 20% <= 25%!)
    //   Facility Commitment = $250M, Eligible Pool = $250M, Advance Rate = 80% -> BB = $200M; Drawn = $140M <= $200M, Availability = $60M
    //   ASU 2022-04 Supplier Finance: Beg $60M + Confirmed $250M - Paid $240M = End $70M (Total AP = $350M -> 20% <= 25%!)
    const cleanBytes = buildCleanXlsxBytes([
      {
        name: "ASC860_Factoring_SuppFin",
        rows: [
          ["ASC 860 AR Factoring, Securitization & ASU 2022-04 Supplier Finance (USD in millions)", "FY 2024", "FY 2025"],
          ["Receivables Sold During Period", 400, 450],
          ["Cash Proceeds Received", 360, 405],
          ["Deferred Purchase Price (DPP)", 34, 38],
          ["Recourse Liability", 2, 2.5],
          ["Servicing Liability", 1, 1.5],
          ["Factoring Fee", 6, 7],
          ["Loss on Sale of Receivables", 9, 11],
          ["Beginning Factored Receivables", 80, 95],
          ["Collections Remitted to Factor", 380, 430],
          ["Factored Receivables Charge-Offs", 5, 5],
          ["Ending Factored Receivables", 95, 110],
          ["On-Balance-Sheet Accounts Receivable", 405, 440],
          ["Securitization Facility Commitment Limit", 200, 250],
          ["Eligible Receivables Pool", 220, 250],
          ["Securitization Advance Rate", 0.80, 0.80],
          ["Drawn Securitization Balance", 120, 140],
          ["Borrowing Base Availability", 56, 60],
          ["Beginning Supplier Finance Obligations", 50, 60],
          ["Supplier Finance Invoices Confirmed", 220, 250],
          ["Supplier Finance Invoices Paid", 210, 240],
          ["Ending Supplier Finance Obligations", 60, 70],
          ["Total Accounts Payable", 300, 350],
        ],
      },
    ]);

    const cleanModel = await parseXlsxBytes(cleanBytes, "sec_clean.xlsx");
    const cleanRep = runSecuritizationAudit({ xlsxModel: cleanModel });
    expect(cleanRep.overallStatus).toBe("PASS");
    expect(cleanRep.failCount).toBe(0);
    expect(cleanRep.warningCount).toBe(0);
    expect(cleanRep.metrics.standardLabel).toBe("ASC 860 / ASC 405-50");
    expect(cleanRep.metrics.hasFactoringSecuritization).toBe(true);
    expect(cleanRep.metrics.hasSupplierFinance).toBe(true);
    expect(cleanRep.metrics.hasFacilityCompliance).toBe(true);
    expect(cleanRep.checks.length).toBeGreaterThanOrEqual(16);

    // 34-Pillar IC Deal-Room integration & EXACT 100% normalized weights!
    const dr = runExecutiveDiligenceSuite({ xlsxModel: cleanModel });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(34);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const secPillar = dr.pillars.find((p) => p.id === "SECURITIZATION_ASC860");
    expect(secPillar).toBeDefined();
    expect(secPillar!.status).toBe("PASS");
    expect(secPillar!.score).toBe(100);

    // 2-Tab XLSX Export with live =COUNTIF & Memo
    const expBytes = exportSecuritizationAuditXlsx(cleanRep, {
      clientName: "Meridian Industrial Treasury",
      engagementPeriod: "FY 2025",
      preparedBy: "KB",
      reviewer: "VP Treasury",
    });
    const expModel = await parseXlsxBytes(expBytes, "exp_sec.xlsx");
    expect(expModel.sheets.map((s) => s.name)).toContain("_Crossfoot_Securitize_Audit");
    expect(expModel.sheets.map((s) => s.name)).toContain("_Crossfoot_Securitize_Sched");
    expect(expModel.sheets[0]!.cells.get("B2")!.evaluatedValue).toBe(cleanRep.passCount);
    const memo = buildSecuritizationAuditMemoMarkdown(cleanRep, {
      clientName: "Meridian Industrial Treasury",
      engagementPeriod: "FY 2025",
      reviewer: "VP Treasury",
    });
    expect(memo).toContain("ASC 860");
    expect(memo).toContain("Meridian Industrial Treasury");
    expect(memo).toContain("**Reviewer:** VP Treasury");

    // 2. Broken IFRS 9 / IAS 7 Schedule: Loss-on-Sale Break + Borrowing Base Over-Advance + Supplier Finance Rollforward Break + 3 AMBER Watches!
    const brokenBytes = buildCleanXlsxBytes([
      {
        name: "IFRS9_Broken_Factoring",
        rows: [
          ["IFRS 9 Receivables Factoring & IAS 7 Supplier Finance (EUR in millions)", "FY 2025"],
          ["Receivables Sold During Period", 200],
          ["Cash Proceeds Received", 160],
          ["Deferred Purchase Price (DPP)", 10],
          ["Recourse Liability", 25], // 12.5% > 10% AMBER true-sale risk!
          ["Loss on Sale of Receivables", 40], // Exp: 200 - 160 - 10 + 25 = 55 != 40!
          ["Beginning Factored Receivables", 100],
          ["Collections Remitted to Factor", 150],
          ["Ending Factored Receivables", 150], // 100 + 200 - 150 = 150 PASS
          ["On-Balance-Sheet Accounts Receivable", 300], // Intensity 150/450 = 33.3% > 25% AMBER!
          ["Securitization Facility Commitment Limit", 200],
          ["Eligible Receivables Pool", 150],
          ["Securitization Advance Rate", 0.80], // BB = 120
          ["Drawn Securitization Balance", 140], // OVER-ADVANCE (> 120) FAIL!
          ["Beginning Supplier Finance Obligations", 60],
          ["Supplier Finance Invoices Confirmed", 140],
          ["Supplier Finance Invoices Paid", 100],
          ["Ending Supplier Finance Obligations", 110], // Break: 60+140-100=100 != 110!
          ["Total Accounts Payable", 300], // 110/300 = 36.7% > 25% AMBER!
        ],
      },
    ]);
    const brokenModel = await parseXlsxBytes(brokenBytes, "sec_broken.xlsx");
    const brokenRep = runSecuritizationAudit({ xlsxModel: brokenModel });
    expect(brokenRep.currency).toBe("EUR");
    expect(brokenRep.metrics.standardLabel).toBe("IFRS 9 / IAS 7");
    expect(brokenRep.overallStatus).toBe("FAIL");
    expect(brokenRep.checks.some((c) => c.accountKey === "SEC_LOSS_ON_SALE" && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.accountKey === "SEC_BORROWING_BASE_CAP" && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.accountKey === "SUPP_FIN_ROLLFORWARD" && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.accountKey === "SEC_FACTORING_INTENSITY_WATCH" && c.status === "WARNING")).toBe(true);
    expect(brokenRep.checks.some((c) => c.accountKey === "SEC_RECOURSE_DERECOGNITION_WATCH" && c.status === "WARNING")).toBe(true);
    expect(brokenRep.checks.some((c) => c.accountKey === "SUPP_FIN_CONCENTRATION_WATCH" && c.status === "WARNING")).toBe(true);

    // 3. CLI `crossfoot securitize` E2E
    const dir = mkdtempSync(join(tmpdir(), "cf-v56-sec-"));
    try {
      const cleanPath = join(dir, "clean_sec.xlsx");
      const brokenPath = join(dir, "broken_sec.xlsx");
      const outXlsx = join(dir, "out_sec.xlsx");
      const outMemo = join(dir, "out_sec.md");
      writeFileSync(cleanPath, cleanBytes);
      writeFileSync(brokenPath, brokenBytes);

      const okCode = await runCli([
        "securitize",
        cleanPath,
        "--client",
        "Meridian Industrial Treasury",
        "--period",
        "FY 2025",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--fail-on-red",
      ]);
      expect(okCode).toBe(0);
      expect(readFileSync(outMemo, "utf8")).toContain("Meridian Industrial Treasury");
      const failCode = await runCli(["securitize", brokenPath, "--fail-on-red"]);
      expect(failCode).toBe(2);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("690 Canonical Institutional Excel, Sheets & ODF Functions (+10 New ODF LEGACY.* Descriptive Statistics Functions)", () => {
    const evalF = (f: string) =>
      evaluateFormula(f, {
        currentSheet: "Fin690",
        getCellValue: (_sheet, col, row) => {
          const vals: Record<string, number> = {
            "1,1": 1200,
            "1,2": 850,
            "1,3": 950,
            "1,4": 400,
            "2,1": 2,
            "2,2": 3,
            "2,3": 1,
            "2,4": 4,
          };
          return { status: "OK" as const, value: vals[`${col},${row}`] ?? null };
        },
      });

    expect(Number(evalF("=LEGACY.CRITBINOM(10,0.4,0.75)").value)).toBe(5);
    expect(Number(evalF("=LEGACY.CONFIDENCE(0.1,4,64)").value)).toBeCloseTo((1.6448536269514722 * 4) / 8, 8);
    expect(Number(evalF("=LEGACY.COVAR(A1:A4,B1:B4)").value)).toBeCloseTo(-250, 8);
    expect(Number(evalF("=LEGACY.MODE(10,20,20,30,40)").value)).toBe(20);
    expect(Number(evalF("=LEGACY.PERCENTILE(A1:A4,0.25)").value)).toBeCloseTo(737.5, 8);
    expect(Number(evalF("=LEGACY.PERCENTRANK(A1:A4,950,4)").value)).toBeCloseTo(0.6666, 8);
    expect(Number(evalF("=LEGACY.QUARTILE(A1:A4,3)").value)).toBeCloseTo(1012.5, 8);
    expect(Number(evalF("=LEGACY.RANK(950,A1:A4,0)").value)).toBe(2);
    expect(Number(evalF("=LEGACY.STDEV(10,20,30,40,50)").value)).toBeCloseTo(Math.sqrt(250), 8);
    expect(Number(evalF("=LEGACY.VAR(10,20,30,40,50)").value)).toBeCloseTo(250, 8);

    // Boolean guards on LEGACY.CONFIDENCE & LEGACY.CRITBINOM
    expect(evalF("=LEGACY.CONFIDENCE(TRUE,4,64)").errorCode).toBe("#VALUE!");
    expect(evalF("=LEGACY.CRITBINOM(10,TRUE,0.75)").errorCode).toBe("#VALUE!");
  });

  test("Web Studio v5.6.0 DOM & Strict CSP Invariants (#open-sec-btn, #sec-panel, 34 Pillars, Crossfoot v5.6.0, ZERO inline style=, ZERO innerHTML)", () => {
    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(html).toContain('id="open-sec-btn"');
    expect(html).toContain('id="sec-panel"');
    expect(html).toContain('id="sec-summary-grid"');
    expect(html).toContain('id="sec-checks-tbody"');
    expect(html).toMatch(/\b(?:3[4-9]|[4-9]\d)\s+Pillars\b/);
    expect(html).toMatch(/Crossfoot v(?:[5-9]|[1-9]\d+)\.\d+\.\d+/);
    expect(html).not.toMatch(/\sstyle\s*=/i);
    expect(mainTs).not.toMatch(/\.innerHTML\s*=/);
  });
});
