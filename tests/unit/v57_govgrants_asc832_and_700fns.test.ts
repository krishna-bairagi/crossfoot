import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  buildGovGrantsAuditMemoMarkdown,
  runExecutiveDiligenceSuite,
  runGovGrantsAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportGovGrantsAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v5.7.0 — ASC 832 / IAS 20 Government Grants & IRA §45X/§48E Transferable Tax Credits Engine, 35-Pillar Deal-Room & 700 Canonical Functions (+10 New)", () => {
  test("Institutional ASC 832 / IAS 20 Deferred Grants, Grant Receivable, Net-of-Asset Offset, IRC §6418 Tax Credit Monetization, 35-Pillar Deal-Room & CLI", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^(?:[5-9]|[1-9]\d+)\.\d+\.\d+$/);

    // Clean 2-year Semiconductor / Clean-Energy CHIPS Act & IRA §45X Model (USD in millions)
    // FY 2024:
    //   Deferred Grant: Beg 100 + Deferred 80 - Recognized 40 - Clawback 0 = End 140
    //   Grant Receivable: Beg 30 + Awarded 90 - Collected 85 = End 35
    //   Asset Offset (IAS 20.24): Gross 500 - Offset 120 = Net 380
    //   IRC §6418 Credits: Face Sold 100, Cash Proceeds 93, Broker Fees 2 -> Total Transfer Loss = 100 - 93 + 2 = 9 (Realization 93% >= 80%)
    //   Operating Income = 400 -> Grant Income 40 / 400 = 10% <= 20%
    // FY 2025:
    //   Deferred Grant: Beg 140 + Deferred 120 - Recognized 60 = End 200
    //   Grant Receivable: Beg 35 + Awarded 130 - Collected 115 = End 50
    //   Asset Offset: Gross 650 - Offset 180 = Net 470
    //   IRC §6418 Credits: Face Sold 150, Cash Proceeds 138, Broker Fees 3 -> Total Transfer Loss = 150 - 138 + 3 = 15 (Realization 92% >= 80%)
    //   Operating Income = 500 -> Grant Income 60 / 500 = 12% <= 20%
    const cleanBytes = buildCleanXlsxBytes([
      {
        name: "ASC832_CHIPS_IRA_Grants",
        rows: [
          ["ASC 832 Government Grants & IRA §45X Transferable Tax Credits (USD in millions)", "FY 2024", "FY 2025"],
          ["Beginning Deferred Government Grants", 100, 140],
          ["Government Grants Deferred During Period", 80, 120],
          ["Government Grant Income Recognized", 40, 60],
          ["Ending Deferred Government Grants", 140, 200],
          ["Beginning Government Grant Receivable", 30, 35],
          ["Government Grants Awarded", 90, 130],
          ["Cash Grants Collected", 85, 115],
          ["Ending Government Grant Receivable", 35, 50],
          ["Gross Grant-Funded Asset Cost", 500, 650],
          ["Capital Grant Asset Offset", 120, 180],
          ["Net Grant-Funded Asset Carrying Cost", 380, 470],
          ["Face Value of Tax Credits Sold", 100, 150],
          ["Cash Proceeds from Tax Credit Sales", 93, 138],
          ["Tax Credit Transfer Broker Fees", 2, 3],
          ["Discount on Sale of Tax Credits", 9, 15],
          ["Operating Income", 400, 500],
        ],
      },
    ]);

    const cleanModel = await parseXlsxBytes(cleanBytes, "govgrants_clean.xlsx");
    const cleanRep = runGovGrantsAudit({ xlsxModel: cleanModel });
    expect(cleanRep.overallStatus).toBe("PASS");
    expect(cleanRep.failCount).toBe(0);
    expect(cleanRep.warningCount).toBe(0);
    expect(cleanRep.metrics.standardLabel).toBe("ASC 832 / IRC §6418");
    expect(cleanRep.metrics.hasDeferredGrant).toBe(true);
    expect(cleanRep.metrics.hasGrantReceivable).toBe(true);
    expect(cleanRep.metrics.hasAssetOffset).toBe(true);
    expect(cleanRep.metrics.hasTaxCreditTransfer).toBe(true);
    expect(cleanRep.metrics.latestEndDeferredGrant).toBe(200_000_000);
    expect(cleanRep.metrics.latestGrantOpIncPct).toBeCloseTo(0.12, 6);
    expect(cleanRep.metrics.latestCreditRealizationPct).toBeCloseTo(0.92, 6);
    expect(cleanRep.checks.length).toBeGreaterThanOrEqual(10);

    // 35-Pillar IC Deal-Room integration & EXACT 100% normalized weights!
    const dr = runExecutiveDiligenceSuite({ xlsxModel: cleanModel });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(35);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const ggPillar = dr.pillars.find((p) => p.id === "GOV_GRANTS_ASC832");
    expect(ggPillar).toBeDefined();
    expect(ggPillar!.status).toBe("PASS");
    expect(ggPillar!.score).toBe(100);

    // 2-Tab XLSX Export with live =COUNTIF & Memo
    const expBytes = exportGovGrantsAuditXlsx(cleanRep, {
      clientName: "Helios Foundry & Solar Corp",
      engagementPeriod: "FY 2025",
      preparedBy: "KB",
      reviewer: "Audit Partner",
    });
    const expModel = await parseXlsxBytes(expBytes, "exp_gg.xlsx");
    expect(expModel.sheets.map((s) => s.name)).toContain("_Crossfoot_GovGrants_Audit");
    expect(expModel.sheets.map((s) => s.name)).toContain("_Crossfoot_GovGrants_Sched");
    expect(expModel.sheets[0]!.cells.get("B2")!.evaluatedValue).toBe(cleanRep.passCount);
    const memo = buildGovGrantsAuditMemoMarkdown(cleanRep, {
      clientName: "Helios Foundry & Solar Corp",
      engagementPeriod: "FY 2025",
      reviewer: "Audit Partner",
    });
    expect(memo).toContain("ASC 832");
    expect(memo).toContain("Helios Foundry & Solar Corp");
    expect(memo).toContain("**Reviewer:** Audit Partner");

    // Broken IAS 20 Model: Deferred Grant Break + Asset Offset Break + Tax Credit Transfer Loss Break + 3 AMBER Watches!
    const brokenBytes = buildCleanXlsxBytes([
      {
        name: "IAS20_Broken_Grants",
        rows: [
          ["IAS 20 Government Grants & Clean Energy Credits (EUR in millions)", "FY 2025"],
          ["Beginning Deferred Government Grants", 100],
          ["Government Grants Deferred During Period", 60],
          ["Government Grant Income Recognized", 50],
          ["Grant Repayment Clawback", 10], // AMBER clawback event watch
          ["Ending Deferred Government Grants", 125], // Exp: 100 + 60 - 50 - 10 = 100 != 125!
          ["Gross Grant-Funded Asset Cost", 200],
          ["Capital Grant Asset Offset", 50],
          ["Net Grant-Funded Asset Carrying Cost", 160], // Exp: 150 != 160!
          ["Face Value of Tax Credits Sold", 100],
          ["Cash Proceeds from Tax Credit Sales", 72], // 72% < 80% AMBER realization watch!
          ["Tax Credit Transfer Broker Fees", 3],
          ["Discount on Sale of Tax Credits", 18], // Exp: 100 - 72 - 3 = 25 != 18!
          ["Operating Income", 150], // 50 / 150 = 33.3% > 20% AMBER concentration watch!
          ["Grant Clawback Exposure", 30], // 30 / 125 = 24% > 10% AMBER exposure watch!
        ],
      },
    ]);
    const brokenModel = await parseXlsxBytes(brokenBytes, "govgrants_broken.xlsx");
    const brokenRep = runGovGrantsAudit({ xlsxModel: brokenModel });
    expect(brokenRep.overallStatus).toBe("FAIL");
    expect(brokenRep.currency).toBe("EUR");
    expect(brokenRep.metrics.standardLabel).toBe("IAS 20");
    expect(brokenRep.failCount).toBeGreaterThanOrEqual(3);
    expect(brokenRep.warningCount).toBeGreaterThanOrEqual(4);

    // CLI `crossfoot govgrants` E2E
    const dir = mkdtempSync(join(tmpdir(), "cf-v57-gg-"));
    try {
      const cleanPath = join(dir, "clean.xlsx");
      const brokenPath = join(dir, "broken.xlsx");
      const outXlsx = join(dir, "out.xlsx");
      const outMemo = join(dir, "out.md");
      writeFileSync(cleanPath, cleanBytes);
      writeFileSync(brokenPath, brokenBytes);
      const okCode = await runCli([
        "govgrants",
        cleanPath,
        "--currency",
        "USD",
        "--client",
        "Helios Foundry & Solar Corp",
        "--period",
        "FY 2025",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--fail-on-red",
      ]);
      expect(okCode).toBe(0);
      expect(readFileSync(outMemo, "utf8")).toContain("Helios Foundry & Solar Corp");
      const failCode = await runCli(["govgrants", brokenPath, "--fail-on-red"]);
      expect(failCode).toBe(2);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("700 CANONICAL Institutional Excel, Sheets & ODF Functions (+10 New: ROUNDBANK, EFFECTIVE, EFFECTIVE_ADD, FORMULA, LEGACY.STDEVP, LEGACY.VARP, DAYS_ADD, EUROCONVERT_ADD, GAMMA.LN, CHISQ.DIST.LT)", () => {
    const evalF = (f: string) =>
      evaluateFormula(f, {
        currentSheet: "Fin700",
        getCellValue: (_sheet, col, row) => {
          const vals: Record<string, number> = {
            "1,1": 10,
            "1,2": 20,
            "1,3": 30,
            "1,4": 40,
            "1,5": 50,
          };
          return { status: "OK" as const, value: vals[`${col},${row}`] ?? null };
        },
        getCellFormula: (_sheet, col, row) => (col === 2 && row === 1 ? "=SUM(A1:A5)" : undefined),
      });

    // ROUNDBANK (IEEE 754 Banker's Rounding half-to-even!)
    expect(Number(evalF("=ROUNDBANK(2.5,0)").value)).toBe(2);
    expect(Number(evalF("=ROUNDBANK(3.5,0)").value)).toBe(4);
    expect(Number(evalF("=ROUNDBANK(-2.5,0)").value)).toBe(-2);
    expect(Number(evalF("=ROUNDBANK(-3.5,0)").value)).toBe(-4);
    expect(Number(evalF("=ROUNDBANK(2.25,1)").value)).toBeCloseTo(2.2, 10);
    expect(Number(evalF("=ROUNDBANK(2.35,1)").value)).toBeCloseTo(2.4, 10);
    expect(Number(evalF("=ROUNDBANK(25,-1)").value)).toBe(20);
    expect(Number(evalF("=ROUNDBANK(35,-1)").value)).toBe(40);

    expect(Number(evalF("=EFFECTIVE(0.12,12)").value)).toBeCloseTo(Math.pow(1.01, 12) - 1, 10);
    expect(Number(evalF("=EFFECTIVE_ADD(0.12,12)").value)).toBeCloseTo(Math.pow(1.01, 12) - 1, 10);
    expect(evalF("=FORMULA(B1)").value).toBe("=SUM(A1:A5)");
    expect(evalF("=FORMULA(A1)").errorCode).toBe("#N/A");
    expect(Number(evalF("=LEGACY.STDEVP(A1:A5)").value)).toBeCloseTo(Math.sqrt(200), 10);
    expect(Number(evalF("=LEGACY.VARP(A1:A5)").value)).toBeCloseTo(200, 10);
    expect(Number(evalF("=DAYS_ADD(DATE(2025,12,31),DATE(2025,1,1))").value)).toBe(364);
    expect(Number(evalF('=EUROCONVERT_ADD(100,"DEM","EUR")').value)).toBeCloseTo(51.13, 2);
    expect(Number(evalF("=GAMMA.LN(5)").value)).toBeCloseTo(Math.log(24), 10);
    expect(Number(evalF("=CHISQ.DIST.LT(3.84145882,1)").value)).toBeCloseTo(0.95, 6);

    // Boolean guard on ROUNDBANK / DAYS_ADD / LEGACY.STDEVP
    expect(evalF("=ROUNDBANK(TRUE,0)").errorCode).toBe("#VALUE!");
    expect(evalF("=LEGACY.STDEVP(TRUE,10,20)").errorCode).toBe("#VALUE!");
  });

  test("Web Studio v5.7.0 DOM & Strict CSP Invariants (#open-govgrants-btn, #govgrants-panel, 35 Pillars, Crossfoot v5.7.0, ZERO inline style=, ZERO innerHTML)", () => {
    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(html).toContain('id="open-govgrants-btn"');
    expect(html).toContain('id="govgrants-panel"');
    expect(html).toContain('id="govgrants-summary-grid"');
    expect(html).toContain('id="govgrants-checks-tbody"');
    expect(html).toMatch(/\b(?:3[5-9]|[4-9]\d)\s+Pillars\b/);
    expect(html).toMatch(/Crossfoot v(?:[5-9]|[1-9]\d+)\.\d+\.\d+/);
    expect(html).not.toMatch(/\sstyle\s*=/i);
    expect(mainTs).not.toMatch(/\.innerHTML\s*=/);
  });
});
