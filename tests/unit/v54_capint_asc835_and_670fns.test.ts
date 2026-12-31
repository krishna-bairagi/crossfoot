import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  buildCapitalizedInterestAuditMemoMarkdown,
  runCapitalizedInterestAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportCapitalizedInterestAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v5.4.0 — ASC 835-20 / IAS 23 Capitalized Interest & CIP Borrowing Costs Engine, 32-Pillar Deal-Room & 670 Canonical Functions (+10 New)", () => {
  test("Institutional ASC 835-20 / IAS 23 Capitalized Interest, WAAE, Avoidable Interest Ceiling, P&L Interest Bridge, CIP Rollforward, 32-Pillar Deal-Room & CLI", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^(?:[5-9]|[1-9]\d+)\.\d+\.\d+$/);

    // Clean 2-year Hyperscaler AI Data Center Construction-in-Progress & Capitalized Interest Model (USD in millions)
    // FY 2024: Total WAAE = $300M (Specific WAAE = $200M at 6% -> $12M; General WAAE = $100M at 8% -> $8M; Total Avoidable = $20M)
    //          Actual Interest Incurred = $96M (>= Specific $12M + General $80M = $92M!) -> CapInt = min(20, 96) = $20M (20.8% <= 35% clean!), Net Interest Expense = $76M
    //          Beg CIP = $100M + Additions $350M + CapInt $20M - Transfers to PP&E $120M = End CIP $350M!
    // FY 2025: Total WAAE = $500M (Specific WAAE = $200M at 6% -> $12M; General WAAE = $300M at 8% -> $24M; Total Avoidable = $36M)
    //          Actual Interest Incurred = $120M (>= Specific $12M + General $96M = $108M!) -> CapInt = min(36, 120) = $36M (30% <= 35% clean!), Net Interest Expense = $84M
    //          Beg CIP = $350M (ties to FY24 End!) + Additions $400M + CapInt $36M - Transfers to PP&E $250M = End CIP $536M!
    const cleanBytes = buildCleanXlsxBytes([
      {
        name: "CapInt_ASC835_CIP",
        rows: [
          ["ASC 835-20 Capitalized Interest & Construction-in-Progress Schedule (USD in millions)", "FY 2024", "FY 2025"],
          ["Specific Borrowing WAAE", 200, 200],
          ["General Borrowing WAAE", 100, 300],
          ["Total Weighted-Average Accumulated Expenditures (WAAE)", 300, 500],
          ["Specific Borrowing Principal", 200, 200],
          ["Specific Borrowing Rate", 0.06, 0.06],
          ["General Borrowing Principal", 1000, 1200],
          ["General Borrowing Interest", 80, 96],
          ["General Borrowing Capitalization Rate", 0.08, 0.08],
          ["Specific Borrowing Avoidable Interest", 12, 12],
          ["General Borrowing Avoidable Interest", 8, 24],
          ["Total Avoidable Interest", 20, 36],
          ["Total Actual Interest Incurred", 96, 120],
          ["Capitalized Interest", 20, 36],
          ["Net Interest Expense", 76, 84],
          ["Beginning Construction-in-Progress (CIP)", 100, 350],
          ["CIP Additions", 350, 400],
          ["Transfers to In-Service PP&E", 120, 250],
          ["Ending Construction-in-Progress (CIP)", 350, 536],
        ],
      },
    ]);

    const cleanModel = await parseXlsxBytes(cleanBytes, "capint_clean.xlsx");
    const cleanRep = runCapitalizedInterestAudit({ xlsxModel: cleanModel });
    expect(cleanRep.overallStatus).toBe("PASS");
    expect(cleanRep.failCount).toBe(0);
    expect(cleanRep.warningCount).toBe(0);
    expect(cleanRep.metrics.hasAvoidableCap).toBe(true);
    expect(cleanRep.metrics.hasInterestBridge).toBe(true);
    expect(cleanRep.metrics.hasCipRollforward).toBe(true);
    expect(cleanRep.checks.length).toBeGreaterThanOrEqual(17);

    // 32-Pillar IC Deal-Room integration & EXACT 100% normalized weights!
    const dr = runExecutiveDiligenceSuite({ xlsxModel: cleanModel });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(32);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const ciPillar = dr.pillars.find((p) => p.id === "CAP_INTEREST_ASC835");
    expect(ciPillar).toBeDefined();
    expect(ciPillar!.status).toBe("PASS");
    expect(ciPillar!.score).toBe(100);

    // 2-Tab XLSX Export with live =COUNTIF & Memo
    const expBytes = exportCapitalizedInterestAuditXlsx(cleanRep, {
      clientName: "Meridian Hyperscale Infrastructure",
      engagementPeriod: "FY 2025",
    });
    const expModel = await parseXlsxBytes(expBytes, "exp_capint.xlsx");
    expect(expModel.sheets.map((s) => s.name)).toContain("_Crossfoot_CapInt_Audit");
    expect(expModel.sheets.map((s) => s.name)).toContain("_Crossfoot_CapInt_Sched");
    expect(expModel.sheets[0]!.cells.get("B2")!.evaluatedValue).toBe(cleanRep.passCount);
    const memo = buildCapitalizedInterestAuditMemoMarkdown(cleanRep, {
      clientName: "Meridian Hyperscale Infrastructure",
      engagementPeriod: "FY 2025",
    });
    expect(memo).toContain("ASC 835-20");
    expect(memo).toContain("Meridian Hyperscale Infrastructure");
    expect(memo).toContain("**Period:** FY 2025");

    // 2. Broken IAS 23 Schedule: Illegal Over-Capitalization Above Actual Interest + Missing Temp Inv Income Offset + CIP Break + >35% Intensity Watch!
    const brokenBytes = buildCleanXlsxBytes([
      {
        name: "IAS23_Broken_CapInt",
        rows: [
          ["IAS 23 Borrowing Costs & CIP Schedule (EUR in millions)", "FY 2025"],
          ["Total WAAE", 400],
          ["Specific Borrowing Principal", 200],
          ["Specific Borrowing Rate", 0.05],
          ["Temporary Investment Income", 2], // Specific Avoidable = 200*5% - 2 = 8 (wrongly reported 10!)
          ["Specific Borrowing Avoidable Interest", 10],
          ["General Borrowing Capitalization Rate", 0.08],
          ["General Borrowing Avoidable Interest", 16], // 200 * 8% = 16
          ["Total Avoidable Interest", 26],
          ["Total Actual Interest Incurred", 22], // Ceiling = min(26, 22) = 22!
          ["Capitalized Interest", 25], // ILLEGAL OVER-CAPITALIZATION (> 22 Actual AND >35% intensity)!
          ["Net Interest Expense", 0], // 22 - 25 = -3 != 0
          ["Beginning CIP", 100],
          ["CIP Additions", 80],
          ["Ending CIP", 220], // 100 + 80 + 25 = 205 != 220!
        ],
      },
    ]);
    const brokenModel = await parseXlsxBytes(brokenBytes, "capint_broken.xlsx");
    const brokenRep = runCapitalizedInterestAudit({ xlsxModel: brokenModel });
    expect(brokenRep.currency).toBe("EUR");
    expect(brokenRep.metrics.standardLabel).toBe("IAS 23");
    expect(brokenRep.overallStatus).toBe("FAIL");
    expect(brokenRep.checks.some((c) => c.title.includes("Illegal Over-Capitalization") && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.accountKey === "AVOID_SPECIFIC" && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.accountKey === "CIP_ROLLFORWARD" && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.kind === "CAPINT_QUALITY_WATCH" && c.status === "WARNING")).toBe(true);

    // 3. CLI `crossfoot capint` E2E
    const dir = mkdtempSync(join(tmpdir(), "cf-v54-capint-"));
    try {
      const cleanPath = join(dir, "clean_capint.xlsx");
      const brokenPath = join(dir, "broken_capint.xlsx");
      const outXlsx = join(dir, "out_capint.xlsx");
      const outMemo = join(dir, "out_capint.md");
      writeFileSync(cleanPath, cleanBytes);
      writeFileSync(brokenPath, brokenBytes);

      const okCode = await runCli([
        "capint",
        cleanPath,
        "--client",
        "Meridian Hyperscale Infrastructure",
        "--period",
        "FY 2025",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--fail-on-red",
      ]);
      expect(okCode).toBe(0);
      expect(readFileSync(outMemo, "utf8")).toContain("Meridian Hyperscale Infrastructure");
      const failCode = await runCli(["capint", brokenPath, "--fail-on-red"]);
      expect(failCode).toBe(2);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("670 Canonical Institutional Excel, Sheets & ODF Functions (+10 New ODF IM* Inverse & LEGACY.NORM/LOG* Functions)", () => {
    const evalF = (f: string) =>
      evaluateFormula(f, {
        currentSheet: "Fin670",
        getCellValue: () => ({ status: "OK" as const, value: null }),
      });

    expect(Number(evalF('=IMREAL(IMASIN_ADD("0.5+0i"))').value)).toBeCloseTo(Math.asin(0.5), 8);
    expect(Number(evalF('=IMREAL(IMACOS_ADD("0.5+0i"))').value)).toBeCloseTo(Math.acos(0.5), 8);
    expect(Number(evalF('=IMREAL(IMATAN_ADD("1+0i"))').value)).toBeCloseTo(Math.atan(1), 8);
    expect(Number(evalF('=IMREAL(IMASINH_ADD("1+0i"))').value)).toBeCloseTo(Math.asinh(1), 8);
    expect(Number(evalF('=IMREAL(IMACOSH_ADD("2+0i"))').value)).toBeCloseTo(Math.acosh(2), 8);
    expect(Number(evalF('=IMREAL(IMATANH_ADD("0.5+0i"))').value)).toBeCloseTo(Math.atanh(0.5), 8);
    expect(Number(evalF("=LEGACY.NORMDIST(1.96,0,1,TRUE)").value)).toBeCloseTo(0.9750021048517796, 8);
    expect(Number(evalF("=LEGACY.NORMINV(0.975,100,15)").value)).toBeCloseTo(100 + 15 * 1.959963984540054, 6);
    expect(Number(evalF("=LEGACY.LOGNORMDIST(4,3.5,1.2)").value)).toBeCloseTo(0.0390835557068005, 8);
    expect(Number(evalF("=LEGACY.LOGINV(0.5,3.5,1.2)").value)).toBeCloseTo(Math.exp(3.5), 8);
  });

  test("Web Studio v5.4.0 DOM & Strict CSP Invariants (#open-capint-btn, #capint-panel, 32 Pillars, Crossfoot v5.4.0, ZERO inline style=, ZERO innerHTML)", () => {
    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(html).toContain('id="open-capint-btn"');
    expect(html).toContain('id="capint-panel"');
    expect(html).toContain('id="capint-summary-grid"');
    expect(html).toContain('id="capint-checks-tbody"');
    expect(html).toMatch(/\b(?:\d{2,3})\s+Pillars/);
    expect(html).toMatch(/Crossfoot v(?:[5-9]|[1-9]\d+)\.\d+\.\d+/);
    expect(html).not.toMatch(/\sstyle\s*=/i);
    expect(mainTs).not.toMatch(/\.innerHTML\s*=/);
  });
});
