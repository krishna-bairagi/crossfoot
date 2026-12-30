import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  buildSaasAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runSaasCohortAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  exportSaasCohortAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v3.1.0 — SaaS ARR Waterfall / NDR / GRR / CAC Payback Cohort Engine & 359 Institutional Excel Functions (+28 New)", () => {
  test("all 28 new classic native Excel functions evaluate accurately (12 D*, 8 *A/COUNTBLANK, 6 Time/Date, LOOKUP, MDETERM)", async () => {
    const xlsx = buildCleanXlsxBytes([
      {
        name: "DB",
        rows: [
          ["Dept", "Region", "ARR", "Seats", "Dept", "Region", "Dept", "Region"],
          ["Enterprise", "US", 1200, 10, "Enterprise", null, "Enterprise", "US"],
          ["MidMarket", "US", 600, 5, null, null, null, null],
          ["Enterprise", "EU", 800, 8, null, null, null, null],
          ["SMB", "EU", 200, 2, null, null, null, null],
        ],
      },
      {
        name: "Test",
        rows: [
          ["Fn", "Val", "Mat1", "Mat2", "Mat3", "LookupK", "LookupV", "MixA", "BlankCol"],
          ["DSUM", { formula: '=DSUM(DB!A1:D5,"ARR",DB!E1:F2)' }, 2, 1, 3, 0, "Tier0", 10, 1],
          ["DAVERAGE", { formula: '=DAVERAGE(DB!A1:D5,"ARR",DB!E1:F2)' }, 1, 0, 2, 100, "Tier1", true, ""],
          ["DCOUNT", { formula: '=DCOUNT(DB!A1:D5,"ARR",DB!E1:F2)' }, 4, 1, 8, 500, "Tier2", "abc", null],
          ["DCOUNTA", { formula: '=DCOUNTA(DB!A1:D5,"Dept",DB!E1:F2)' }, "", "", "", 1000, "Tier3", 30, 9],
          ["DMAX", { formula: '=DMAX(DB!A1:D5,"ARR",DB!E1:F2)' }],
          ["DMIN", { formula: '=DMIN(DB!A1:D5,"ARR",DB!E1:F2)' }],
          ["DGET", { formula: '=DGET(DB!A1:D5,"ARR",DB!G1:H2)' }],
          ["DPRODUCT", { formula: '=DPRODUCT(DB!A1:D5,"Seats",DB!E1:F2)' }],
          ["DSTDEV", { formula: '=DSTDEV(DB!A1:D5,"ARR",DB!E1:F2)' }],
          ["DSTDEVP", { formula: '=DSTDEVP(DB!A1:D5,"ARR",DB!E1:F2)' }],
          ["DVAR", { formula: '=DVAR(DB!A1:D5,"ARR",DB!E1:F2)' }],
          ["DVARP", { formula: '=DVARP(DB!A1:D5,"ARR",DB!E1:F2)' }],
          ["COUNTBLANK", { formula: "=COUNTBLANK(I2:I5)" }],
          ["AVERAGEA", { formula: "=AVERAGEA(H2:H5)" }],
          ["MAXA", { formula: "=MAXA(H2:H5)" }],
          ["MINA", { formula: "=MINA(H2:H5)" }],
          ["STDEVA", { formula: "=STDEVA(H2:H5)" }],
          ["STDEVPA", { formula: "=STDEVPA(H2:H5)" }],
          ["VARA", { formula: "=VARA(H2:H5)" }],
          ["VARPA", { formula: "=VARPA(H2:H5)" }],
          ["TIME", { formula: "=TIME(27,30,0)" }],
          ["HOUR", { formula: '=HOUR("14:45:30")' }],
          ["MINUTE", { formula: '=MINUTE("14:45:30")' }],
          ["SECOND", { formula: '=SECOND("14:45:30")' }],
          ["TIMEVALUE", { formula: '=TIMEVALUE("2:30 PM")' }],
          ["DATEVALUE", { formula: '=DATEVALUE("2025-07-01")' }],
          ["LOOKUP_VEC", { formula: "=LOOKUP(750,F2:F5,G2:G5)" }],
          ["LOOKUP_ARR", { formula: "=LOOKUP(250,F2:G5)" }],
          ["MDETERM_3X3", { formula: "=MDETERM(C2:E4)" }],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(xlsx, "fn359.xlsx");
    const sh = wb.sheets.find((s) => s.name === "Test")!;
    const v = (r: number) => sh.cells.get(`B${r}`)!.evaluatedValue;

    expect(v(2)).toBe(2000); // DSUM: 1200 + 800
    expect(v(3)).toBe(1000); // DAVERAGE
    expect(v(4)).toBe(2); // DCOUNT
    expect(v(5)).toBe(2); // DCOUNTA
    expect(v(6)).toBe(1200); // DMAX
    expect(v(7)).toBe(800); // DMIN
    expect(v(8)).toBe(1200); // DGET (Enterprise + US)
    expect(v(9)).toBe(80); // DPRODUCT (10 * 8)
    expect(Number(v(10))).toBeCloseTo(Math.sqrt(80000), 9); // DSTDEV
    expect(v(11)).toBe(200); // DSTDEVP
    expect(v(12)).toBe(80000); // DVAR
    expect(v(13)).toBe(40000); // DVARP
    expect(v(14)).toBe(2); // COUNTBLANK: "" + null
    expect(v(15)).toBe(10.25); // AVERAGEA([10, 1, 0, 30])
    expect(v(16)).toBe(30); // MAXA
    expect(v(17)).toBe(0); // MINA
    expect(Number(v(18))).toBeCloseTo(Math.sqrt(Number(v(20))), 10); // STDEVA
    expect(Number(v(19))).toBeCloseTo(Math.sqrt(Number(v(21))), 10); // STDEVPA
    expect(Number(v(22))).toBeCloseTo(3.5 / 24, 10); // TIME(27,30,0) wraps to 03:30
    expect(v(23)).toBe(14);
    expect(v(24)).toBe(45);
    expect(v(25)).toBe(30);
    expect(Number(v(26))).toBeCloseTo(14.5 / 24, 10); // TIMEVALUE("2:30 PM")
    expect(v(27)).toBe(45839); // DATEVALUE("2025-07-01")
    expect(v(28)).toBe("Tier2"); // LOOKUP vector form
    expect(v(29)).toBe("Tier1"); // LOOKUP array form
    // det([[2,1,3],[1,0,2],[4,1,8]]) = 2*(0-2) - 1*(8-8) + 3*(1-0) = -4 + 0 + 3 = -1!
    expect(Number(v(30))).toBeCloseTo(-1, 9);
  });

  test("runSaasCohortAudit ties clean SaaS ARR waterfall & catches NDR New-Logo Contamination, GRR > 100%, CAC Payback GM Omission + Pillar 9 Deal-Room + CLI", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^(?:[3-9]|[1-9]\d+)\./);

    // 1. Clean multi-period institutional SaaS model ($M)
    const cleanBytes = buildCleanXlsxBytes([
      {
        name: "SaaS_Cohort",
        rows: [
          ["Metric ($ in millions)", "FY 2024", "FY 2025"],
          ["Beginning ARR", 80.0, { formula: "=B8" }],
          ["New Logo ARR", 24.0, 32.0],
          ["Expansion ARR", 18.0, 26.0],
          ["Contraction ARR", -3.0, -4.0],
          ["Churned ARR", -5.0, -6.0],
          ["Net New ARR", { formula: "=B3+B4+B5+B6" }, { formula: "=C3+C4+C5+C6" }],
          ["Ending ARR", { formula: "=B2+B7" }, { formula: "=C2+C7" }],
          ["Gross Revenue Retention (GRR)", { value: 0.90, styleIdx: 2 }, { value: 0.9123, styleIdx: 2 }],
          ["Net Dollar Retention (NDR)", { value: 1.125, styleIdx: 2 }, { value: 1.1404, styleIdx: 2 }],
          ["Sales & Marketing Expense", 36.0, 48.0],
          ["Gross Margin %", { value: 0.80, styleIdx: 2 }, { value: 0.80, styleIdx: 2 }],
          // FY25 GM-Adj CAC Payback = 48 / ((32+26)/12 * 0.80) = 48 / 3.8667 = 12.41 mo
          ["CAC Payback (Months)", 12.86, 12.41],
          // FY25 Magic Number = 48 / 48 = 1.00x
          ["SaaS Magic Number", 0.94, 1.00],
          ["Beginning Customers", 400, 480],
          ["New Customers", 110, 140],
          ["Churned Customers", -30, -36],
          ["Ending Customers", { formula: "=B15+B16+B17" }, { formula: "=C15+C16+C17" }],
          ["Gross Logo Retention", { value: 0.925, styleIdx: 2 }, { value: 0.925, styleIdx: 2 }],
        ],
      },
    ]);
    const cleanWb = await parseXlsxBytes(cleanBytes, "clean_saas.xlsx");
    const cleanRep = runSaasCohortAudit({ xlsxModel: cleanWb });
    expect(cleanRep.overallStatus).toBe("PASS");
    expect(cleanRep.failCount).toBe(0);
    expect(cleanRep.passCount).toBeGreaterThanOrEqual(7);
    expect(cleanRep.periodEvaluated).toBe("FY 2025");

    // Verify exported .xlsx has live =COUNTIF formulas
    const expXlsx = exportSaasCohortAuditXlsx(cleanRep, { clientName: "CloudScale SaaS" });
    const expWb = await parseXlsxBytes(expXlsx, "saas_audit.xlsx");
    const auditSh = expWb.sheets.find((s) => s.name === "_Crossfoot_SaaS_Audit")!;
    expect(auditSh.cells.get("F2")?.evaluatedValue).toBe(0);
    expect(buildSaasAuditMemoMarkdown(cleanRep)).toContain("ARR Waterfall Bridge");

    // Verify Pillar 9 activates inside Unified IC Deal-Room Suite!
    const drRep = runExecutiveDiligenceSuite({ xlsxModel: cleanWb });
    expect(drRep.pillars.length).toBeGreaterThanOrEqual(9);
    const saasPillar = drRep.pillars.find((p) => p.id === "SAAS_COHORT")!;
    expect(saasPillar.status).toBe("PASS");
    expect(saasPillar.score).toBe(100);

    // 2. Adversarial SaaS pitch deck:
    //    - Broken ARR Waterfall (Ending ARR plugged +$10M!)
    //    - Impossible GRR = 108% (> 100% ceiling!)
    //    - NDR contaminated with New Logo ARR (reported 142.1% = Ending/Beginning instead of true 114.0%!)
    //    - CAC Payback omits 80% Gross Margin (reported 9.93 mo = unadjusted instead of 12.41 mo!)
    const badBytes = buildCleanXlsxBytes([
      {
        name: "ARR",
        rows: [
          ["Metric ($M)", "FY 2025"],
          ["Beginning ARR", 100.0],
          ["New Logo ARR", 30.0],
          ["Expansion ARR", 20.0],
          ["Contraction ARR", 5.0],
          ["Churned ARR", 5.0],
          ["Ending ARR", 150.0], // True = 140.0 -> $10M break!
          ["GRR", { value: 1.08, styleIdx: 2 }], // Impossible > 100%!
          ["NDR", { value: 1.40, styleIdx: 2 }], // Contaminated with $30M New Logo ARR (true NDR = 110%)!
          ["Sales & Marketing", 50.0],
          ["Gross Margin %", { value: 0.75, styleIdx: 2 }],
          // Unadjusted payback = 50 / (50/12) = 12.0 mo; true GM-adj = 50 / (50/12 * 0.75) = 16.0 mo!
          ["CAC Payback", 12.0],
        ],
      },
    ]);
    const badWb = await parseXlsxBytes(badBytes, "bad_saas.xlsx");
    const badRep = runSaasCohortAudit({ xlsxModel: badWb });
    expect(badRep.overallStatus).toBe("FAIL");
    expect(badRep.checks.some((c) => c.kind === "ARR_WATERFALL_BRIDGE" && c.status === "FAIL")).toBe(true);
    expect(badRep.checks.some((c) => c.kind === "GRR_CEILING" && c.status === "FAIL")).toBe(true);
    expect(badRep.checks.some((c) => c.kind === "NDR_NEW_LOGO_CONTAMINATION" && c.status === "FAIL")).toBe(true);
    expect(badRep.checks.some((c) => c.kind === "CAC_PAYBACK_GM_OMISSION" && c.status === "FAIL")).toBe(true);

    // CLI `crossfoot saas` exit 2 under --fail-on-red!
    const dir = mkdtempSync(join(tmpdir(), "cf-v31-cli-"));
    try {
      const p = join(dir, "bad_saas.xlsx");
      const outX = join(dir, "out.xlsx");
      writeFileSync(p, badBytes);
      const code = await runCli(["saas", p, "--out-xlsx", outX, "--fail-on-red", "--json"]);
      expect(code).toBe(2);
      expect(readFileSync(outX).byteLength).toBeGreaterThan(500);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("Web Studio v3.1.0 DOM & Strict CSP Invariants (#saas-panel, 9-pillar Deal-Room, ZERO inline style=, ZERO innerHTML)", () => {
    const html = readFileSync(join(import.meta.dir, "../../apps/web/public/index.html"), "utf-8");
    const mainTs = readFileSync(join(import.meta.dir, "../../apps/web/src/main.ts"), "utf-8");
    expect(html).toContain(`Crossfoot v${CROSSFOOT_VERSION}`);
    expect(html).toContain('id="open-saas-btn"');
    expect(html).toContain('id="saas-panel"');
    expect(html).toContain('id="saas-metrics-grid"');
    expect(html).toContain('id="saas-checks-tbody"');
    expect(html).toContain("Pillars");
    expect(html).not.toMatch(/\sstyle\s*=/i);
    expect(mainTs).toContain("recomputeAndRenderSaasPanel");
    expect(mainTs).not.toMatch(/\.innerHTML\s*=/);
  });
});
