import { describe, expect, test } from "bun:test";
import { spawnSync } from "node:child_process";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  buildDefenseAeroAuditMemoMarkdown,
  CROSSFOOT_VERSION,
  runDefenseAeroAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportDefenseAeroAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Crossfoot HISTORIC v7.2.0 — Commercial Engine #50 Defense, Aerospace & Gov Contracting + 50-Pillar Deal-Room (50×2%=100%) + 850 Canonical Functions", () => {
  test("Institutional Prime Defense Contractor (Lockheed/RTX/Northrop): Funded/Unfunded Backlog Bridge, Rollforward/Carryforward, Book-to-Bill, Coverage, Contract Mix, ASC 606 Cost-to-Cost EAC, Op Margin, FCF Bridge/Conversion & 50-Pillar Deal-Room (50×2%=100% EXACT!)", async () => {
    const cleanBytes = buildCleanXlsxBytes([
      {
        name: "Defense_Prime_Model",
        rows: [
          ["Vanguard Aerospace & Defense Corp ($ in millions)"],
          ["Line Item", "FY 2024", "FY 2025"],
          ["Beginning Total Backlog", 150000, 160000],
          ["New Contract Orders", 80000, 86400],
          ["Defense Revenue", 70000, 72000],
          ["Funded Backlog", 99200, 108128],
          ["Unfunded Backlog", 60800, 66272],
          ["Total Ending Backlog", 160000, 174400],
          ["Book-to-Bill Ratio", 80000 / 70000, 86400 / 72000],
          ["Backlog-to-Revenue Coverage (yrs)", 160000 / 70000, 174400 / 72000],
          ["Funded Backlog Share", 99200 / 160000, 108128 / 174400],
          ["Fixed-Price (FFP) Contract Mix", 0.5, 0.52],
          ["Cost-Plus Contract Mix", 0.42, 0.4],
          ["Time & Materials (T&M) Contract Mix", 0.08, 0.08],
          ["Total Contract Value", 10000, 12000],
          ["Cumulative Costs Incurred", 3600, 6300],
          ["Total Estimated EAC Cost", 9000, 10500],
          ["Program Percent Complete", 0.4, 0.6],
          ["Cumulative Program Revenue Recognized", 4000, 7200],
          ["Program EAC Margin", 0.1, 0.125],
          ["Defense Operating Income", 7700, 8280],
          ["Defense Operating Margin", 0.11, 0.115],
          ["Operating Cash Flow", 7200, 7900],
          ["Capital Expenditures", 1400, 1500],
          ["Free Cash Flow", 5800, 6400],
          ["GAAP Net Income", 6000, 6500],
          ["FCF Conversion", 5800 / 6000, 6400 / 6500],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(cleanBytes, "vanguard_defense.xlsx");
    const rep = runDefenseAeroAudit({ xlsxModel: wb });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.warningCount).toBe(0);
    expect(rep.passCount).toBe(25); // 12 proofs/period × 2 + 1 carryforward = 25!
    expect(rep.metrics.latestTotalBacklog).toBe(174_400_000_000);
    expect(rep.metrics.latestBookToBill).toBeCloseTo(1.2, 4);
    expect(rep.metrics.latestFundedSharePct).toBeCloseTo(0.62, 4);

    // HISTORIC 50-PILLAR DEAL-ROOM VERIFICATION: 50 pillars × 2% = 100% EXACT across ALL 3 branches!
    const deal = runExecutiveDiligenceSuite({ xlsxModel: wb });
    expect(deal.pillars.length).toBe(50);
    expect(deal.pillars.every((p) => p.weight === 2)).toBe(true);
    expect(deal.pillars.reduce((s, p) => s + p.weight, 0)).toBe(100);
    const defPillar = deal.pillars.find((p) => p.id === "DEFENSE_AERO_CONTRACTS")!;
    expect(defPillar.status).toBe("PASS");
    expect(defPillar.score).toBe(100);

    // Also verify PDF-only (empty) branch has exact 50 pillars × 2% = 100%
    const emptyDeal = runExecutiveDiligenceSuite({});
    expect(emptyDeal.pillars.length).toBe(50);
    expect(emptyDeal.pillars.reduce((s, p) => s + p.weight, 0)).toBe(100);

    // 2-tab live =COUNTIF .xlsx exporter + Markdown memo
    const xlsxOut = exportDefenseAeroAuditXlsx(rep, { clientName: "Vanguard Defense", engagementPeriod: "FY 2025" });
    const expWb = await parseXlsxBytes(xlsxOut, "defense_out.xlsx");
    expect(expWb.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Defense_Audit", "_Crossfoot_Defense_Sched"]);
    expect(buildDefenseAeroAuditMemoMarkdown(rep)).toContain("Defense, Aerospace & Government Contracting Audit Memo");
  });

  test("ASC 605-35 Forward-Loss Reserve Proof + All 5 Independent AMBER Defense Watches + Non-Defense Rejection", async () => {
    const stressBytes = buildCleanXlsxBytes([
      {
        name: "Defense_Stress",
        rows: [
          ["Boeing Defense Stress Program ($ in millions)"],
          ["Metric", "FY 2025"],
          ["New Contract Orders", 8000],
          ["Defense Revenue", 10000],
          ["Book-to-Bill Ratio", 0.8], // < 1.0x -> DEF_BTB_CONTRACTION_WATCH
          ["Funded Backlog", 9000],
          ["Unfunded Backlog", 11000],
          ["Total Ending Backlog", 20000],
          ["Funded Backlog Share", 0.45], // < 50% -> DEF_UNFUNDED_HEAVY_WATCH
          ["Fixed-Price (FFP) Contract Mix", 0.72], // > 60% -> DEF_FFP_RISK_WATCH
          ["Cost-Plus Contract Mix", 0.28],
          ["Total Contract Value", 5000],
          ["Cumulative Costs Incurred", 2750],
          ["Total Estimated EAC Cost", 5500],
          ["Program Percent Complete", 0.5],
          ["Cumulative Program Revenue Recognized", 2500],
          ["Program EAC Margin", -0.1], // < 0% -> DEF_EAC_LOSS_WATCH
          ["Forward-Loss Reserve", 250], // Remaining unincurred loss: 500 total - (2750 - 2500) = 250!
          ["Operating Cash Flow", 600],
          ["Capital Expenditures", 200],
          ["Free Cash Flow", 400],
          ["GAAP Net Income", 800],
          ["FCF Conversion", 0.5], // < 80% -> DEF_LOW_FCF_CONV_WATCH
        ],
      },
    ]);
    const rep = runDefenseAeroAudit({ xlsxModel: await parseXlsxBytes(stressBytes, "stress.xlsx") });
    expect(rep.overallStatus).toBe("WARNING");
    expect(rep.failCount).toBe(0);
    expect(rep.checks.find((c) => c.accountKey === "DEF_FWD_LOSS_PROOF")?.status).toBe("PASS");
    const watchKeys = new Set(rep.checks.filter((c) => c.status === "WARNING").map((c) => c.accountKey));
    expect(watchKeys.has("DEF_BTB_CONTRACTION_WATCH")).toBe(true);
    expect(watchKeys.has("DEF_UNFUNDED_HEAVY_WATCH")).toBe(true);
    expect(watchKeys.has("DEF_FFP_RISK_WATCH")).toBe(true);
    expect(watchKeys.has("DEF_EAC_LOSS_WATCH")).toBe(true);
    expect(watchKeys.has("DEF_LOW_FCF_CONV_WATCH")).toBe(true);

    // Non-defense semiconductor sheet with generic Book-to-Bill & Backlog MUST be rejected
    const semiBytes = buildCleanXlsxBytes([
      {
        name: "TSMC_Semi",
        rows: [
          ["Semiconductor Foundry Model ($ in millions)"],
          ["Metric", "FY 2025"],
          ["New Orders", 12000],
          ["Total Revenue", 10000],
          ["Book-to-Bill Ratio", 1.2],
          ["Total Backlog", 15000],
        ],
      },
    ]);
    expect(runDefenseAeroAudit({ xlsxModel: await parseXlsxBytes(semiBytes, "semi.xlsx") }).overallStatus).toBe("INCOMPLETE");
  });

  test("HISTORIC 850 Canonical Functions: +10 new LEGACY.IM* complex handlers + ARRAYFORMULA broadcast + strict empty_arg/boolean guards + 850/850 strictly unique Oracle rows", () => {
    const emptyCtx = { currentSheet: "S", getCellValue: () => ({ status: "OK" as const, value: null }) };
    expect(evaluateFormula('=LEGACY.IMREAL("8-15i")', emptyCtx)).toEqual({ status: "OK", value: 8 });
    expect(evaluateFormula('=LEGACY.IMAGINARY("8-15i")', emptyCtx)).toEqual({ status: "OK", value: -15 });
    expect(evaluateFormula('=LEGACY.IMABS("8-15i")', emptyCtx)).toEqual({ status: "OK", value: 17 });
    const argRes = evaluateFormula('=LEGACY.IMARGUMENT("0-1i")', emptyCtx);
    expect(argRes.status).toBe("OK");
    expect(Number(argRes.value)).toBeCloseTo(-Math.PI / 2, 12);
    expect(evaluateFormula('=LEGACY.IMCONJUGATE("8-15i")', emptyCtx)).toEqual({ status: "OK", value: "8+15i" });
    expect(evaluateFormula('=LEGACY.IMSUM("7+2i","5-9i")', emptyCtx)).toEqual({ status: "OK", value: "12-7i" });
    expect(evaluateFormula('=LEGACY.IMSUB("9+4i","2+7i")', emptyCtx)).toEqual({ status: "OK", value: "7-3i" });
    expect(evaluateFormula('=LEGACY.IMPRODUCT("4+3i","2+5i")', emptyCtx)).toEqual({ status: "OK", value: "-7+26i" });
    expect(evaluateFormula('=LEGACY.IMDIV("-7+26i","2+5i")', emptyCtx)).toEqual({ status: "OK", value: "4+3i" });
    expect(evaluateFormula('=LEGACY.IMPOWER("2+i",3)', emptyCtx)).toEqual({ status: "OK", value: "2+11i" });

    // Strict empty_arg & boolean rejection on LEGACY.IM*
    expect(evaluateFormula("=LEGACY.IMREAL()", emptyCtx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.IMABS(TRUE)", emptyCtx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEGACY.IMSUM("1+i",)', emptyCtx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEGACY.IMPOWER("2+i",TRUE)', emptyCtx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });

    // ARRAYFORMULA broadcast on LEGACY.IMABS & LEGACY.IMSUB
    const arr1 = evaluateFormula('=SUM(ARRAYFORMULA(LEGACY.IMABS(VSTACK("3+4i","8-15i"))))', emptyCtx);
    expect(arr1).toEqual({ status: "OK", value: 22 });
    const arr2 = evaluateFormula('=INDEX(ARRAYFORMULA(LEGACY.IMSUB(VSTACK("5+2i","9+4i"),"2+1i")),2,1)', emptyCtx);
    expect(arr2).toEqual({ status: "OK", value: "7+3i" });

    // Verify 850/850 strictly unique oracle rows in tests/oracle/libreoffice_xlsx_oracle.test.ts!
    const oracleSrc = readFileSync(join(process.cwd(), "tests/oracle/libreoffice_xlsx_oracle.test.ts"), "utf8");
    const rowRe = /^\s*\["([A-Z0-9_]+)",\s*\{\s*formula:\s*(?:"([^"]+)"|'([^']+)')\s*\}\],/gm;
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
    expect(seenLabels.size).toBe(850);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot defense` end-to-end & Web Studio HISTORIC v7.2.0 CSP/DOM invariants", () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-def-cli-"));
    try {
      const inPath = join(dir, "defense.xlsx");
      const outXlsx = join(dir, "out.xlsx");
      const outMemo = join(dir, "out.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "Defense_Model",
            rows: [
              ["Lockheed Prime Defense ($ in millions)"],
              ["Line Item", "FY 2025"],
              ["Funded Backlog", 100000],
              ["Unfunded Backlog", 60000],
              ["Total Ending Backlog", 160000],
              ["New Contract Orders", 78000],
              ["Defense Revenue", 70000],
              ["Book-to-Bill Ratio", 78000 / 70000],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        ["run", "packages/cli/src/index.ts", "defense", inPath, "--out-xlsx", outXlsx, "--out-memo", outMemo, "--json", "--fail-on-red"],
        { cwd: process.cwd(), encoding: "utf8" },
      );
      expect(res.status).toBe(0);
      const parsed = JSON.parse(res.stdout);
      expect(parsed.overallStatus).toBe("PASS");
      expect(parsed.passCount).toBe(2);
      expect(readFileSync(outMemo, "utf8")).toContain("Crossfoot Defense, Aerospace & Government Contracting Audit Memo");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }

    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(CROSSFOOT_VERSION).toMatch(/^7\.2\./);
    expect(html).toContain('id="open-defense-btn"');
    expect(html).toContain('id="defense-panel"');
    expect(html).toContain("50 Pillars");
    expect(html).not.toMatch(/\sstyle=/i);
    expect(mainTs).not.toMatch(/\.innerHTML\b|\.outerHTML\b/);
  });
});
