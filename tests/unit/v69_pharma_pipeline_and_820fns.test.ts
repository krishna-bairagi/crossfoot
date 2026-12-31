import { describe, expect, test } from "bun:test";
import { readFileSync, mkdtempSync, rmSync, writeFileSync, existsSync } from "node:fs";
import { join } from "node:path";
import { spawnSync } from "node:child_process";
import { tmpdir } from "node:os";
import {
  buildPharmaPipelineAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runPharmaPipelineAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportPharmaPipelineAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot v6.9.0 — Commercial Engine #47 Pharma/Biotech Pipeline, GTN & rNPV + 47-Pillar Deal-Room + 820 Canonical Functions", () => {
  test("Institutional Biopharma GTN Bridge, Royalty Revenue, R&D Intensity, Clinical PoS/LOA, Peak Sales, rNPV, Patent Cliff & Cash Runway (2-Period PASS)", async () => {
    const cleanBytes = buildCleanXlsxBytes([
      {
        name: "Biopharma_GTN_Pipeline",
        rows: [
          ["Meridian BioPharma Inc. — ASC 730 / FDA Clinical Pipeline & Gross-to-Net ($ in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Gross Product Sales", 12000, 14000],
          ["Medicaid & Commercial Rebates", 2800, 3200],
          ["Wholesaler Chargebacks", 1200, 1400],
          ["Co-Pay & 340B Discounts", 800, 1000],
          ["Total Gross-to-Net Deductions", 4800, 5600],
          ["Net Product Sales", 7200, 8400],
          ["Gross-to-Net Discount Rate", { value: 0.4, styleIdx: 4 }, { value: 0.4, styleIdx: 4 }],
          ["Collaboration and Licensing Revenue", 600, 750],
          ["Partner Net Sales", 2000, 2500],
          ["Effective Royalty Rate", { value: 0.1, styleIdx: 4 }, { value: 0.1, styleIdx: 4 }],
          ["Royalty Revenue", 200, 250],
          ["Total Revenue", 8000, 9400],
          ["Cost of Product Sales (COGS)", 1080, 1260],
          ["Product Gross Margin", { value: 0.85, styleIdx: 4 }, { value: 0.85, styleIdx: 4 }],
          ["R&D Expense", 2000, 2350],
          ["R&D Intensity", { value: 0.25, styleIdx: 4 }, { value: 0.25, styleIdx: 4 }],
          ["Phase I PoS", { value: 0.5, styleIdx: 4 }, { value: 0.5, styleIdx: 4 }],
          ["Phase II PoS", { value: 0.4, styleIdx: 4 }, { value: 0.4, styleIdx: 4 }],
          ["Phase III PoS", { value: 0.6, styleIdx: 4 }, { value: 0.6, styleIdx: 4 }],
          ["FDA Approval PoS", { value: 0.85, styleIdx: 4 }, { value: 0.85, styleIdx: 4 }],
          ["Cumulative PoS (LOA)", { value: 0.102, styleIdx: 4 }, { value: 0.102, styleIdx: 4 }],
          ["Unadjusted Peak Sales", 5000, 6000],
          ["Risk-Adjusted Peak Sales", 510, 612],
          ["Unrisked NPV", 8000, 10000],
          ["Risk-Adjusted R&D Cost", 150, 180],
          ["Pipeline rNPV", 666, 840],
          ["LOE Expiring Product Sales", 1440, 1680],
          ["Patent Cliff Exposure", { value: 0.2, styleIdx: 4 }, { value: 0.2, styleIdx: 4 }],
          ["Cash and Cash Equivalents", 1200, 1500],
          ["Marketable Securities", 1800, 2100],
          ["Total Cash and Marketable Securities", 3000, 3600],
          ["Operating Cash Burn", 1000, 1200],
          ["Cash Runway (Years)", 3.0, 3.0],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(cleanBytes, "meridian_biopharma.xlsx");
    const rep = runPharmaPipelineAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBe(26); // 13 proofs * 2 periods!
    expect(rep.metrics.latestNetProductSales).toBe(8400e6);
    expect(rep.metrics.latestGtnDiscountRatePct).toBeCloseTo(0.4, 6);
    expect(rep.metrics.latestPipelineRnpv).toBe(840e6);

    // 48-Pillar IC Deal-Room Suite — weights MUST sum to 100% EXACT!
    const dr = runExecutiveDiligenceSuite({ xlsxModel: wb });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(48);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const pPillar = dr.pillars.find((p) => p.id === "PHARMA_PIPELINE_ECON");
    expect(pPillar?.status).toBe("PASS");
    expect(pPillar?.score).toBe(100);

    // 2-tab live =COUNTIF .xlsx export & Markdown memo with EngagementMetadata
    const outBytes = exportPharmaPipelineAuditXlsx(rep, {
      clientName: "Meridian BioPharma",
      engagementPeriod: "FY 2025",
      preparedBy: "KB",
      reviewer: "IC",
    });
    const parsedOut = await parseXlsxBytes(outBytes, "pharma_out.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Pharma_Audit", "_Crossfoot_Pharma_Sched"]);
    const md = buildPharmaPipelineAuditMemoMarkdown(rep, {
      clientName: "Meridian BioPharma",
      engagementPeriod: "FY 2025",
      preparedBy: "KB",
      reviewer: "IC",
    });
    expect(md).toContain("Meridian BioPharma");
    expect(md).toContain("Pipeline rNPV");
    expect(md).toContain("Gross-to-Net");
  });

  test("4 Independent AMBER Pharma Watches (Cash Runway < 1.5y, Patent Cliff > 35%, GTN Erosion > 50%, R&D Intensity > 40%) + Non-Pharma Rejection", async () => {
    const stressBytes = buildCleanXlsxBytes([
      {
        name: "BiotechStress",
        rows: [
          ["Helix Therapeutics — Biotech Clinical Pipeline ($ in millions)"],
          ["Metric", "Q2 2025"],
          ["Gross Product Sales", 1000],
          ["Total Gross-to-Net Deductions", 580],
          ["Net Product Sales", 420],
          ["Gross-to-Net Discount Rate", { value: 0.58, styleIdx: 4 }],
          ["R&D Expense", 210],
          ["R&D Intensity", { value: 0.5, styleIdx: 4 }],
          ["LOE Expiring Product Sales", 210],
          ["Patent Cliff Exposure", { value: 0.5, styleIdx: 4 }],
          ["Total Cash and Marketable Securities", 300],
          ["Operating Cash Burn", 75], // Q2 -> 4x = 300/yr -> 1.0 yr runway = 12 mos!
          ["Cash Runway (Months)", 12.0],
        ],
      },
    ]);
    const rep = runPharmaPipelineAudit({ xlsxModel: await parseXlsxBytes(stressBytes, "stress.xlsx") });
    expect(rep.overallStatus).toBe("WARNING");
    expect(rep.failCount).toBe(0);
    const wKeys = new Set(rep.checks.filter((c) => c.status === "WARNING").map((c) => c.accountKey));
    expect(wKeys.has("PHARMA_RUNWAY_WATCH")).toBe(true);
    expect(wKeys.has("PHARMA_PATENT_CLIFF_WATCH")).toBe(true);
    expect(wKeys.has("PHARMA_GTN_EROSION_WATCH")).toBe(true);
    expect(wKeys.has("PHARMA_RD_INTENSITY_WATCH")).toBe(true);

    // Generic SaaS company with R&D Expense + Cash + Revenue MUST return INCOMPLETE!
    const saasBytes = buildCleanXlsxBytes([
      {
        name: "CloudSaaS",
        rows: [
          ["CloudSaaS Inc. — SaaS ARR & Metrics ($ in millions)"],
          ["Metric", "FY 2025"],
          ["Total Revenue", 500],
          ["R&D Expense", 100],
          ["R&D Intensity", { value: 0.2, styleIdx: 4 }],
          ["Cash and Cash Equivalents", 200],
          ["Operating Cash Burn", 50],
          ["Cash Runway (Years)", 4.0],
        ],
      },
    ]);
    expect(runPharmaPipelineAudit({ xlsxModel: await parseXlsxBytes(saasBytes, "saas.xlsx") }).overallStatus).toBe("INCOMPLETE");
  });

  test("820 Canonical Functions: +10 new LEGACY.* reciprocal-trig/hyperbolic/roman/arabic handlers + ARRAYFORMULA + 820/820 strictly unique Oracle rows", () => {
    const ctx = {
      currentSheet: "S1",
      getCellValue: (_s: string, col: number, row: number) => ({
        status: "OK" as const,
        value: col === 1 && row === 1 ? true : null,
      }),
    };
    expect(evaluateFormula("=LEGACY.SEC(0.5)", ctx).value).toBeCloseTo(1 / Math.cos(0.5), 12);
    expect(evaluateFormula("=LEGACY.CSC(0.8)", ctx).value).toBeCloseTo(1 / Math.sin(0.8), 12);
    expect(evaluateFormula("=LEGACY.COT(0.7)", ctx).value).toBeCloseTo(Math.cos(0.7) / Math.sin(0.7), 12);
    expect(evaluateFormula("=LEGACY.SECH(0.5)", ctx).value).toBeCloseTo(1 / Math.cosh(0.5), 12);
    expect(evaluateFormula("=LEGACY.CSCH(0.5)", ctx).value).toBeCloseTo(1 / Math.sinh(0.5), 12);
    expect(evaluateFormula("=LEGACY.COTH(1.5)", ctx).value).toBeCloseTo(Math.cosh(1.5) / Math.sinh(1.5), 12);
    expect(evaluateFormula("=LEGACY.ACOT(1.5)", ctx).value).toBeCloseTo(Math.atan(1 / 1.5), 12);
    expect(evaluateFormula("=LEGACY.ACOTH(2.5)", ctx).value).toBeCloseTo(0.5 * Math.log(3.5 / 1.5), 12);
    expect(evaluateFormula('=LEGACY.ARABIC("MCMLXXXIV")', ctx).value).toBe(1984);
    expect(evaluateFormula("=LEGACY.ROMAN(1984, 0)", ctx).value).toBe("MCMLXXXIV");

    // Strict empty_arg, boolean, domain & ARRAYFORMULA broadcast checks
    expect(evaluateFormula("=LEGACY.SEC()", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.SEC(TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.SEC(A1)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.CSC(0)", ctx)).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });
    expect(evaluateFormula("=LEGACY.ACOTH(0.5)", ctx)).toEqual({ status: "ERROR", errorCode: "#NUM!" });
    expect(evaluateFormula("=LEGACY.ROMAN(10,)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.ARABIC(TRUE)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=ARRAYFORMULA(LEGACY.ROMAN(VSTACK(4, 9), 0))", ctx).matrix).toEqual([["IV"], ["IX"]]);
    expect(evaluateFormula('=ARRAYFORMULA(LEGACY.ARABIC(VSTACK("IV", "IX")))', ctx).matrix).toEqual([[4], [9]]);

    // 820/820 strictly unique Oracle rows
    const oracleSrc = readFileSync(join(import.meta.dir, "..", "oracle", "libreoffice_xlsx_oracle.test.ts"), "utf8");
    const rowRe = /\["([A-Z0-9_]+)",\s*\{\s*formula:\s*(?:"([^"]+)"|'([^']+)')\s*\}\]/g;
    const seenLabels = new Set<string>();
    const seenFormulas = new Set<string>();
    const dupLabels: string[] = [];
    const dupFormulas: string[] = [];
    let m: RegExpExecArray | null;
    while ((m = rowRe.exec(oracleSrc)) !== null) {
      const lbl = m[1]!;
      const f = m[2] ?? m[3]!;
      if (seenLabels.has(lbl)) dupLabels.push(lbl);
      if (seenFormulas.has(f)) dupFormulas.push(f);
      seenLabels.add(lbl);
      seenFormulas.add(f);
    }
    expect(seenLabels.size).toBeGreaterThanOrEqual(820);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot pharma` end-to-end & Web Studio v6.9.0 CSP/DOM invariants", () => {
    const dir = mkdtempSync(join(tmpdir(), "crossfoot-v69-cli-"));
    try {
      const inPath = join(dir, "pharma.xlsx");
      const outXlsx = join(dir, "pharma_out.xlsx");
      const outMemo = join(dir, "pharma_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "Novo_GTN",
            rows: [
              ["Nordic Pharma A/S — Gross-to-Net (DKK in millions)"],
              ["Metric", "FY 2025"],
              ["Gross Product Sales", 100000],
              ["Total Gross-to-Net Deductions", 35000],
              ["Net Product Sales", 65000],
              ["Gross-to-Net Discount Rate", { value: 0.35, styleIdx: 4 }],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        ["run", "packages/cli/src/index.ts", "pharma", inPath, "--out-xlsx", outXlsx, "--out-memo", outMemo, "--json", "--fail-on-red"],
        { cwd: process.cwd(), encoding: "utf8" },
      );
      expect(res.status).toBe(0);
      const parsed = JSON.parse(res.stdout);
      expect(parsed.overallStatus).toBe("PASS");
      expect(parsed.currency).toBe("DKK");
      expect(parsed.passCount).toBe(2);
      expect(existsSync(outXlsx)).toBe(true);
      expect(existsSync(outMemo)).toBe(true);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }

    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
    expect(html).toContain('id="open-pharma-btn"');
    expect(html).toContain('id="pharma-panel"');
    expect(html).toMatch(/\b(?:\d{2,3})\s+Pillars/);
    expect(html).toMatch(/Crossfoot v(?:[7-9]|[1-9]\d+)\./);
    expect(html).not.toMatch(/\sstyle=/i);
    const mainSrc = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(mainSrc).not.toMatch(/\.innerHTML\b|\.outerHTML\b/);
  });
});
