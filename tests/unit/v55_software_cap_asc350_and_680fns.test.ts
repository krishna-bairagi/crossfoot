import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  buildSoftwareCapAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runSoftwareCapAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportSoftwareCapAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v5.5.0 — ASC 350-40 / IAS 38 Software Capitalization & ASC 340-40 Deferred Commissions Engine, 33-Pillar Deal-Room & 680 Canonical Functions (+10 New)", () => {
  test("Institutional ASC 350-40 Software Capitalization, R&D Bridge, Gross/Accum/NBV Rollforwards, ASC 340-40 Deferred Commissions, 33-Pillar Deal-Room & CLI", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^(?:[5-9]|[1-9]\d+)\.\d+\.\d+$/);

    // 1. Clean 2-year SaaS Cloud AI Model (USD in millions)
    // FY 2024:
    //   Gross R&D = $200M, Cap Software Additions = $50M (25% <= 35% clean!), Net P&L R&D Expense = $150M
    //   Beg Gross SW = $120M + Add $50M - Retirements $10M = End Gross SW $160M
    //   Beg Accum Amort = $40M + SW Amort $35M - Retirements $10M = End Accum Amort $65M (Avg Gross 140 / 35 = 4.0 yrs <= 7 yrs!)
    //   Beg Net SW = $80M + Add $50M - Amort $35M = End Net SW $95M (= 160 - 65!)
    //   ASC 340-40: Beg Def Comm = $60M + Cap Comm $30M - Comm Amort $20M = End Def Comm $70M (Avg 65 / 20 = 3.25 yrs <= 6 yrs!)
    //               Gross Comm = $45M - Cap $30M + Amort $20M = Net Comm Expense $35M
    // FY 2025:
    //   Gross R&D = $250M, Cap Software Additions = $65M (26% <= 35% clean!), Net P&L R&D Expense = $185M
    //   Beg Gross SW = $160M + Add $65M - Retirements $15M = End Gross SW $210M
    //   Beg Accum Amort = $65M + SW Amort $45M - Retirements $15M = End Accum Amort $95M (Avg Gross 185 / 45 = 4.11 yrs!)
    //   Beg Net SW = $95M + Add $65M - Amort $45M = End Net SW $115M (= 210 - 95!)
    //   ASC 340-40: Beg Def Comm = $70M + Cap Comm $36M - Comm Amort $24M = End Def Comm $82M (Avg 76 / 24 = 3.17 yrs!)
    //               Gross Comm = $52M - Cap $36M + Amort $24M = Net Comm Expense $40M
    const cleanBytes = buildCleanXlsxBytes([
      {
        name: "SwCap_ASC350_Comm",
        rows: [
          ["ASC 350-40 Internal-Use Software & ASC 340-40 Deferred Commissions (USD in millions)", "FY 2024", "FY 2025"],
          ["Gross R&D Spend", 200, 250],
          ["Capitalized Software Development Costs", 50, 65],
          ["P&L R&D Expense", 150, 185],
          ["Software Capitalization Rate", 0.25, 0.26],
          ["Beginning Gross Capitalized Software", 120, 160],
          ["Software Retirements", 10, 15],
          ["Ending Gross Capitalized Software", 160, 210],
          ["Beginning Accumulated Amortization - Software", 40, 65],
          ["Software Amortization Expense", 35, 45],
          ["Ending Accumulated Amortization - Software", 65, 95],
          ["Beginning Net Capitalized Software", 80, 95],
          ["Ending Net Capitalized Software", 95, 115],
          ["Software Useful Life (Years)", 4, 4],
          ["Gross Sales Commissions Incurred", 45, 52],
          ["Capitalized Sales Commissions", 30, 36],
          ["Commission Amortization Expense", 20, 24],
          ["Net Sales Commission Expense", 35, 40],
          ["Beginning Deferred Commissions", 60, 70],
          ["Ending Deferred Commissions", 70, 82],
        ],
      },
    ]);

    const cleanModel = await parseXlsxBytes(cleanBytes, "swcap_clean.xlsx");
    const cleanRep = runSoftwareCapAudit({ xlsxModel: cleanModel });
    expect(cleanRep.overallStatus).toBe("PASS");
    expect(cleanRep.failCount).toBe(0);
    expect(cleanRep.warningCount).toBe(0);
    expect(cleanRep.metrics.standardLabel).toBe("ASC 350-40 / ASC 340-40");
    expect(cleanRep.metrics.hasSoftwareCap).toBe(true);
    expect(cleanRep.metrics.hasDeferredCommissions).toBe(true);
    expect(cleanRep.metrics.hasRdBridge).toBe(true);
    expect(cleanRep.checks.length).toBeGreaterThanOrEqual(20);

    // 33-Pillar IC Deal-Room integration & EXACT 100% normalized weights!
    const dr = runExecutiveDiligenceSuite({ xlsxModel: cleanModel });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(33);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const swPillar = dr.pillars.find((p) => p.id === "SOFTWARE_CAP_ASC350");
    expect(swPillar).toBeDefined();
    expect(swPillar!.status).toBe("PASS");
    expect(swPillar!.score).toBe(100);

    // 2-Tab XLSX Export with live =COUNTIF & Memo
    const expBytes = exportSoftwareCapAuditXlsx(cleanRep, {
      clientName: "Meridian AI Cloud",
      engagementPeriod: "FY 2025",
    });
    const expModel = await parseXlsxBytes(expBytes, "exp_swcap.xlsx");
    expect(expModel.sheets.map((s) => s.name)).toContain("_Crossfoot_SwCap_Audit");
    expect(expModel.sheets.map((s) => s.name)).toContain("_Crossfoot_SwCap_Sched");
    expect(expModel.sheets[0]!.cells.get("B2")!.evaluatedValue).toBe(cleanRep.passCount);
    const memo = buildSoftwareCapAuditMemoMarkdown(cleanRep, {
      clientName: "Meridian AI Cloud",
      engagementPeriod: "FY 2025",
    });
    expect(memo).toContain("ASC 350-40");
    expect(memo).toContain("Meridian AI Cloud");
    expect(memo).toContain("R&D Capitalization Rate:");
    expect(memo).toContain("26.00%");

    // 2. Broken IAS 38 / IFRS 15 Schedule: R&D Bridge Break + NBV Break + Aggressive >35% Cap Rate + >7yr SW Life + >6yr Comm Life!
    const brokenBytes = buildCleanXlsxBytes([
      {
        name: "IAS38_Broken_SwCap",
        rows: [
          ["IAS 38 Development Costs & IFRS 15 Deferred Commissions (EUR in millions)", "FY 2025"],
          ["Gross R&D Spend", 100],
          ["Development Costs Capitalized", 45], // 45% > 35% AMBER watch!
          ["P&L R&D Expense", 60], // Break: 100 - 45 = 55 != 60!
          ["Beginning Gross Capitalized Software", 200],
          ["Ending Gross Capitalized Software", 245],
          ["Beginning Accumulated Amortization - Software", 50],
          ["Software Amortization Expense", 25], // Avg Gross 222.5 / 25 = 8.9 yrs > 7 yrs AMBER watch!
          ["Ending Accumulated Amortization - Software", 75],
          ["Ending Net Capitalized Software", 180], // Break: 245 - 75 = 170 != 180!
          ["Beginning Deferred Commissions", 70],
          ["Capitalized Sales Commissions", 20],
          ["Commission Amortization Expense", 10], // Avg Def Comm 75 / 10 = 7.5 yrs > 6 yrs AMBER watch!
          ["Ending Deferred Commissions", 80],
        ],
      },
    ]);
    const brokenModel = await parseXlsxBytes(brokenBytes, "swcap_broken.xlsx");
    const brokenRep = runSoftwareCapAudit({ xlsxModel: brokenModel });
    expect(brokenRep.currency).toBe("EUR");
    expect(brokenRep.metrics.standardLabel).toBe("IAS 38 / IFRS 15");
    expect(brokenRep.overallStatus).toBe("FAIL");
    expect(brokenRep.checks.some((c) => c.accountKey === "RD_CAP_BRIDGE" && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.accountKey === "SW_NBV_GROSS_NET" && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.accountKey === "SW_CAP_RATE_WATCH" && c.status === "WARNING")).toBe(true);
    expect(brokenRep.checks.some((c) => c.accountKey === "SW_LIFE_WATCH" && c.status === "WARNING")).toBe(true);
    expect(brokenRep.checks.some((c) => c.accountKey === "COMM_LIFE_WATCH" && c.status === "WARNING")).toBe(true);

    // 3. CLI `crossfoot swcap` E2E
    const dir = mkdtempSync(join(tmpdir(), "cf-v55-swcap-"));
    try {
      const cleanPath = join(dir, "clean_swcap.xlsx");
      const brokenPath = join(dir, "broken_swcap.xlsx");
      const outXlsx = join(dir, "out_swcap.xlsx");
      const outMemo = join(dir, "out_swcap.md");
      writeFileSync(cleanPath, cleanBytes);
      writeFileSync(brokenPath, brokenBytes);

      const okCode = await runCli([
        "swcap",
        cleanPath,
        "--client",
        "Meridian AI Cloud",
        "--period",
        "FY 2025",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--fail-on-red",
      ]);
      expect(okCode).toBe(0);
      expect(readFileSync(outMemo, "utf8")).toContain("Meridian AI Cloud");
      const failCode = await runCli(["swcap", brokenPath, "--fail-on-red"]);
      expect(failCode).toBe(2);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("680 Canonical Institutional Excel, Sheets & ODF Functions (+10 New ODF LEGACY.* Statistical Distribution Functions)", () => {
    const evalF = (f: string) =>
      evaluateFormula(f, {
        currentSheet: "Fin680",
        getCellValue: () => ({ status: "OK" as const, value: null }),
      });

    expect(Number(evalF("=LEGACY.GAMMADIST(4,2,3,TRUE)").value)).toBeCloseTo(1 - (1 + 4 / 3) * Math.exp(-4 / 3), 8);
    expect(Number(evalF("=LEGACY.GAMMAINV(0.5,2,3)").value)).toBeCloseTo(5.035040970049981, 8);
    expect(Number(evalF("=LEGACY.BETADIST(0.4,2,5)").value)).toBeCloseTo(0.76672, 8);
    expect(Number(evalF("=LEGACY.BETAINV(0.5,2,5)").value)).toBeCloseTo(0.26444998329566, 6);
    expect(Number(evalF("=LEGACY.BINOMDIST(3,10,0.4,TRUE)").value)).toBeCloseTo(0.3822806016, 8);
    expect(Number(evalF("=LEGACY.EXPONDIST(2,0.5,TRUE)").value)).toBeCloseTo(1 - Math.exp(-1), 8);
    expect(Number(evalF("=LEGACY.HYPGEOMDIST(2,5,4,10)").value)).toBeCloseTo(10 / 21, 8);
    expect(Number(evalF("=LEGACY.NEGBINOMDIST(4,3,0.5)").value)).toBeCloseTo(15 / 128, 8);
    expect(Number(evalF("=LEGACY.POISSON(3,4,TRUE)").value)).toBeCloseTo((1 + 4 + 8 + 32 / 3) * Math.exp(-4), 8);
    expect(Number(evalF("=LEGACY.WEIBULL(3,2,4,TRUE)").value)).toBeCloseTo(1 - Math.exp(-Math.pow(3 / 4, 2)), 8);

    // Boolean rejection on LEGACY.GAMMAINV / LEGACY.BETAINV
    expect(evalF("=LEGACY.GAMMAINV(TRUE,2,3)").errorCode).toBe("#VALUE!");
    expect(evalF("=LEGACY.BETAINV(0.5,TRUE,5)").errorCode).toBe("#VALUE!");
  });

  test("Web Studio v5.5.0 DOM & Strict CSP Invariants (#open-swcap-btn, #swcap-panel, 33 Pillars, Crossfoot v5.5.0, ZERO inline style=, ZERO innerHTML)", () => {
    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(html).toContain('id="open-swcap-btn"');
    expect(html).toContain('id="swcap-panel"');
    expect(html).toContain('id="swcap-summary-grid"');
    expect(html).toContain('id="swcap-checks-tbody"');
    expect(html).toMatch(/\b(?:\d{2,3})\s+Pillars/);
    expect(html).toMatch(/Crossfoot v(?:[5-9]|[1-9]\d+)\.\d+\.\d+/);
    expect(html).not.toMatch(/\sstyle\s*=/i);
    expect(mainTs).not.toMatch(/\.innerHTML\s*=/);
  });
});
