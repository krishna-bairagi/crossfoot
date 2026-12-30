import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  buildDebtAmortAuditMemoMarkdown,
  runDebtAmortAudit,
  runExecutiveDiligenceSuite,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportDebtAmortAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v5.1.0 — ASC 835-30 / IFRS 9 Debt Issuance Costs, Bond Discount/Premium & EIR Amortization Engine, 29-Pillar Deal-Room & 638 Canonical Functions (+12 New)", () => {
  test("Institutional ASC 835-30 EIR Amortization Audit verifies Carrying Value Bridge, Effective Interest, Cash Coupon, Amortization Bridge, Unamortized Rollforwards, Maturity Par, 29-Pillar Deal-Room & CLI", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^(?:[5-9]|[1-9]\d+)\.\d+\.\d+$/);

    // Construct an exact 3-period annual bond: Principal = $100M, Stated Coupon = 6.0%, Effective Interest Rate = 8.0%!
    // Present Value at 8% for 3 annual periods of $6M coupon + $100M par:
    //   PV = 6/1.08 + 6/1.08^2 + 106/1.08^3 = 5.555556 + 5.144033 + 84.146207 = 94.845806M (Unamortized Discount = 5.154194M!)
    const pv0 = 6 / 1.08 + 6 / 1.08 ** 2 + 106 / 1.08 ** 3;
    const disc0 = 100 - pv0;
    const eff1 = pv0 * 0.08;
    const am1 = eff1 - 6;
    const cv1 = pv0 + am1;
    const disc1 = disc0 - am1;

    const eff2 = cv1 * 0.08;
    const am2 = eff2 - 6;
    const cv2 = cv1 + am2;
    const disc2 = disc1 - am2;

    const eff3 = cv2 * 0.08;
    const am3 = eff3 - 6;
    const cv3 = cv2 + am3; // = 100.000000M exact!
    const disc3 = disc2 - am3; // = 0.000000M exact!

    const cleanBytes = buildCleanXlsxBytes([
      {
        name: "EIR_Amort_ASC835",
        rows: [
          ["ASC 835-30 Effective Interest Rate Bond Amortization Schedule (USD in millions)", "", "", "", "", "", ""],
          ["Principal Face Value", 100, "Stated Coupon Rate", 0.06, "Effective Interest Rate", 0.08, ""],
          ["Payment Frequency", "Annual", "", "", "", "", ""],
          ["Period", "Beginning Carrying Value", "Cash Coupon", "Effective Interest Expense", "Discount Amortization", "Unamortized Discount", "Ending Net Carrying Value"],
          ["Issuance", pv0, "", "", "", disc0, pv0],
          ["Year 1", pv0, 6, eff1, am1, disc1, cv1],
          ["Year 2", cv1, 6, eff2, am2, disc2, cv2],
          ["Year 3 (Maturity)", cv2, 6, eff3, am3, disc3, cv3],
        ],
      },
      {
        name: "Debt_Footnote_10K",
        rows: [
          ["ASC 835-30 Long-Term Debt Carrying Value Footnote (USD in millions)", "FY 2024", "FY 2025"],
          ["Principal Face Value", 500, 500],
          ["Unamortized Discount", -12, -9],
          ["Unamortized Debt Issuance Costs", -6, -4.5],
          ["Unamortized Premium", 2, 1.5],
          ["Long-Term Debt, Net", 484, 488],
        ],
      },
    ]);

    const cleanModel = await parseXlsxBytes(cleanBytes, "eir_clean.xlsx");
    const cleanRep = runDebtAmortAudit({ xlsxModel: cleanModel });
    expect(cleanRep.overallStatus).toBe("PASS");
    expect(cleanRep.failCount).toBe(0);
    expect(cleanRep.warningCount).toBe(0);
    expect(cleanRep.metrics.hasEirTable).toBe(true);
    expect(cleanRep.metrics.hasFootnoteSchedule).toBe(true);
    expect(cleanRep.checks.some((c) => c.kind === "EIR_CARRYING_VALUE_PROOF" && c.status === "PASS")).toBe(true);
    expect(cleanRep.checks.some((c) => c.kind === "EIR_INTEREST_EXPENSE_PROOF" && c.status === "PASS")).toBe(true);
    expect(cleanRep.checks.some((c) => c.kind === "EIR_AMORTIZATION_BRIDGE" && c.status === "PASS")).toBe(true);
    expect(cleanRep.checks.some((c) => c.kind === "EIR_ROLLFORWARD_PROOF" && c.status === "PASS")).toBe(true);
    expect(cleanRep.checks.some((c) => c.kind === "EIR_MATURITY_PAR_PROOF" && c.status === "PASS")).toBe(true);

    // 29-Pillar IC Deal-Room integration & EXACT 100% normalized weights!
    const dr = runExecutiveDiligenceSuite({ xlsxModel: cleanModel });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(29);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const eirPillar = dr.pillars.find((p) => p.id === "DEBT_AMORT_ASC835");
    expect(eirPillar).toBeDefined();
    expect(eirPillar!.status).toBe("PASS");
    expect(eirPillar!.score).toBe(100);

    // 2-Tab XLSX Export with live =COUNTIF & Memo
    const expBytes = exportDebtAmortAuditXlsx(cleanRep, { clientName: "Meridian Credit Holdings", engagementPeriod: "FY 2025" });
    const expModel = await parseXlsxBytes(expBytes, "exp_eir.xlsx");
    expect(expModel.sheets.map((s) => s.name)).toContain("_Crossfoot_EIR_Audit");
    expect(expModel.sheets.map((s) => s.name)).toContain("_Crossfoot_EIR_Schedule");
    expect(expModel.sheets[0]!.cells.get("B2")!.evaluatedValue).toBe(cleanRep.passCount);
    const memo = buildDebtAmortAuditMemoMarkdown(cleanRep, { clientName: "Meridian Credit Holdings", engagementPeriod: "FY 2025" });
    expect(memo).toContain("ASC 835-30");
    expect(memo).toContain("Meridian Credit Holdings");
    expect(memo).toContain("**Period:** FY 2025");

    // 2. Broken IFRS 9 Schedule: Wrong Effective Interest + Amortization Bridge Break + Negative Unamortized Discount + Maturity Par Break + Rate Order Watch!
    const brokenBytes = buildCleanXlsxBytes([
      {
        name: "IFRS9_Broken_EIR",
        rows: [
          ["IFRS 9 Effective Interest Rate Schedule (EUR in millions)", "", "", "", "", "", ""],
          ["Principal Face Value", 100, "Stated Coupon Rate", 0.08, "Effective Interest Rate", 0.06, ""], // Discount bond with EIR < Coupon WATCH!
          ["Period", "Beginning Carrying Value", "Cash Coupon", "Effective Interest Expense", "Discount Amortization", "Unamortized Discount", "Ending Net Carrying Value"],
          ["Issuance", 95, "", "", "", 5, 95],
          ["Year 1 (Maturity)", 95, 8, 12, 6, -1, 98], // Eff Int (95*6%=5.7 != 12), Amort (12-8=4 != 6), Neg Unamort Disc (-1 < 0), Carrying Value (100-1 != 98), Maturity Par Break!
        ],
      },
    ]);
    const brokenModel = await parseXlsxBytes(brokenBytes, "eir_broken.xlsx");
    const brokenRep = runDebtAmortAudit({ xlsxModel: brokenModel });
    expect(brokenRep.currency).toBe("EUR");
    expect(brokenRep.metrics.standardLabel).toBe("IFRS 9");
    expect(brokenRep.overallStatus).toBe("FAIL");
    expect(brokenRep.checks.some((c) => c.title.includes("Effective Interest Expense Break") && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.title.includes("Amortization Break") && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.title.includes("Over-Amortized Negative Unamortized Discount") && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.title.includes("Maturity Par Convergence Break") && c.status === "FAIL")).toBe(true);
    expect(brokenRep.checks.some((c) => c.title.includes("Discount Bond EIR Below Stated Coupon Watch") && c.status === "WARNING")).toBe(true);

    // 3. CLI `crossfoot bondamort` E2E
    const dir = mkdtempSync(join(tmpdir(), "cf-v51-eir-"));
    try {
      const cleanPath = join(dir, "clean_eir.xlsx");
      const brokenPath = join(dir, "broken_eir.xlsx");
      const outXlsx = join(dir, "out_eir.xlsx");
      const outMemo = join(dir, "out_eir.md");
      writeFileSync(cleanPath, cleanBytes);
      writeFileSync(brokenPath, brokenBytes);

      const okCode = await runCli([
        "bondamort",
        cleanPath,
        "--client",
        "Meridian Credit Holdings",
        "--period",
        "FY 2025",
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--fail-on-red",
      ]);
      expect(okCode).toBe(0);
      expect(readFileSync(outMemo, "utf8")).toContain("Meridian Credit Holdings");
      const failCode = await runCli(["bondamort", brokenPath, "--fail-on-red"]);
      expect(failCode).toBe(2);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("638 Canonical Institutional Excel, Sheets & ODF Functions (+12 New ODF Financial *_ADD Functions)", async () => {
    const wb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "Fin638",
          rows: [[0.09], [0.11], [0.1]],
        },
      ]),
      "fin638.xlsx",
    );
    const sh = wb.sheets[0]!;
    const evalF = (f: string) =>
      evaluateFormula(f, {
        currentSheet: "Fin638",
        getCellValue: (_s, col, row) => {
          const c = sh.cells.get(`${String.fromCharCode(64 + col)}${row}`);
          return { status: "OK" as const, value: (c?.evaluatedValue ?? c?.cachedValue ?? null) as number | null };
        },
      });

    expect(Number(evalF("=DISC_ADD(DATE(2025,1,1),DATE(2025,7,1),97.5,100,0)").value)).toBeCloseTo(0.05, 8);
    expect(Number(evalF("=INTRATE_ADD(DATE(2025,1,1),DATE(2025,7,1),97500,100000,0)").value)).toBeCloseTo(0.05128205128205128, 8);
    expect(Number(evalF("=RECEIVED_ADD(DATE(2025,1,1),DATE(2025,7,1),97500,0.05,0)").value)).toBeCloseTo(100000, 6);
    expect(Number(evalF("=PRICEDISC_ADD(DATE(2025,1,1),DATE(2025,7,1),0.05,100,0)").value)).toBeCloseTo(97.5, 8);
    expect(Number(evalF("=DURATION_ADD(DATE(2025,1,1),DATE(2035,1,1),0.06,0.05,2,0)").value)).toBeCloseTo(7.761793618242711, 8);
    expect(Number(evalF("=MDURATION_ADD(DATE(2025,1,1),DATE(2035,1,1),0.06,0.05,2,0)").value)).toBeCloseTo(7.5724815787733775, 8);
    expect(Number(evalF("=PRICE_ADD(DATE(2025,1,1),DATE(2035,1,1),0.06,0.05,100,2,0)").value)).toBeCloseTo(107.7945811428234, 8);
    expect(Number(evalF("=FVSCHEDULE_ADD(5000,A1:A3)").value)).toBeCloseTo(6654.45, 6);
    expect(Number(evalF("=ODDLPRICE_ADD(DATE(2025,3,15),DATE(2025,6,1),DATE(2025,1,1),0.05,0.06,100,2,0)").value)).toBeCloseTo(99.77867383512546, 8);
    expect(Number(evalF("=ODDLYIELD_ADD(DATE(2025,3,15),DATE(2025,6,1),DATE(2025,1,1),0.05,99.77867383512546,100,2,0)").value)).toBeCloseTo(0.06, 8);
    const oddfP = Number(evalF("=ODDFPRICE_ADD(DATE(2008,11,11),DATE(2021,3,1),DATE(2008,10,15),DATE(2009,3,1),0.0785,0.0625,100,2,1)").value);
    expect(oddfP).toBeCloseTo(113.597717474079, 5);
    expect(Number(evalF(`=ODDFYIELD_ADD(DATE(2008,11,11),DATE(2021,3,1),DATE(2008,10,15),DATE(2009,3,1),0.0785,${oddfP},100,2,1)`).value)).toBeCloseTo(0.0625, 6);
  });

  test("Web Studio v5.1.0 DOM & Strict CSP Invariants (#open-eir-btn, #eir-panel, 29 Pillars, Crossfoot v5.1.0, ZERO inline style=, ZERO innerHTML)", () => {
    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(html).toContain('id="open-eir-btn"');
    expect(html).toContain('id="eir-panel"');
    expect(html).toContain('id="eir-summary-grid"');
    expect(html).toContain('id="eir-checks-tbody"');
    expect(html).toMatch(/\b(29|[3-9]\d)\s+Pillars\b/);
    expect(html).toMatch(/Crossfoot v(?:[5-9]|[1-9]\d+)\.\d+\.\d+/);
    expect(html).not.toMatch(/\sstyle\s*=/i);
    expect(mainTs).not.toMatch(/\.innerHTML\s*=/);
  });
});
