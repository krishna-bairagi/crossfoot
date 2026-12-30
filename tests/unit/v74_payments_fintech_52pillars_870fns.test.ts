import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "fs";
import { tmpdir } from "os";
import { join } from "path";
import { spawnSync } from "child_process";
import {
  buildCleanXlsxBytes,
  exportPaymentsFintechAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import {
  buildPaymentsFintechAuditMemoMarkdown,
  CROSSFOOT_VERSION,
  runExecutiveDiligenceSuite,
  runPaymentsFintechAudit,
} from "../../packages/core/src/index.ts";

describe("Crossfoot v7.4.0 — Commercial Engine #52 Payments, FinTech & Merchant Acquiring + 52-Pillar Deal-Room + 870 Canonical Functions", () => {
  test("Institutional Merchant Acquirer / PSP Model (Stripe/Adyen/PayPal/Block): 2-period PASS across all 13 proofs + Carryforward + Breaks + 5 AMBER Watches", async () => {
    const cleanBytes = buildCleanXlsxBytes([
      {
        name: "Stripe_Acquirer_Model",
        rows: [
          ["Stripe Global Payments Acquiring Model ($ in millions, Transactions in millions, Merchants in thousands)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Processed Transactions", 2000, 2500],
          ["Average Ticket Size ($)", 50, 52],
          ["Total Payment Volume (TPV)", 100000, 130000],
          ["Cross-Border Payment Volume", 22000, 31200],
          ["Cross-Border Volume Share (%)", 0.22, 0.24],
          ["Gross Processing Revenue", 2500, 3250],
          ["Interchange and Scheme Fees", 1600, 2080],
          ["Net Processing Revenue", 900, 1170],
          ["Gross Take Rate (bps)", 250, 250],
          ["Net Take Rate (bps)", 90, 90],
          ["Transaction Processing Costs", 270, 351],
          ["Processing Gross Profit", 630, 819],
          ["Processing Gross Margin (%)", 0.7, 0.7],
          ["Fraud and Chargeback Losses", 150, 195],
          ["Fraud and Chargeback Loss Rate (bps)", 15, 15],
          ["Beginning Active Merchants", 400, 450],
          ["New Active Merchants Added", 90, 110],
          ["Churned Active Merchants", 40, 45],
          ["Ending Active Merchants", 450, 515],
          ["Merchant Churn Rate (%)", 0.1, 0.1],
          ["TPV per Active Merchant ($)", 222222.22, 252427.18],
          ["Average Customer Funds Held", 10000, 12500],
          ["Float Interest Income", 450, 500],
          ["Customer Funds Float Yield (%)", 0.045, 0.04],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(cleanBytes, "stripe_model.xlsx");
    const r = runPaymentsFintechAudit({ xlsxModel: wb });
    expect(r.overallStatus).toBe("PASS");
    expect(r.failCount).toBe(0);
    expect(r.warningCount).toBe(0);
    expect(r.passCount).toBe(25); // 12 proofs × 2 periods + 1 merchant carryforward = 25!
    expect(r.metrics.latestTpv).toBe(130e9);
    expect(r.metrics.latestNetTakeRatePct).toBeCloseTo(0.009, 6);
    expect(r.metrics.latestLossRatePct).toBeCloseTo(0.0015, 6);
    expect(r.metrics.latestActiveMerchants).toBe(515000);

    // Export 2-tab live =COUNTIF .xlsx and verify reload
    const outXlsx = exportPaymentsFintechAuditXlsx(r, { clientName: "Stripe Inc." });
    const parsedOut = await parseXlsxBytes(outXlsx, "out.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Payments_Audit", "_Crossfoot_Payments_Sched"]);
    expect(parsedOut.sheets[0]!.cells.get("B6")?.evaluatedValue).toBe(25);

    // Test breaks + all 5 independent AMBER Risk Watches
    const stressedBytes = buildCleanXlsxBytes([
      {
        name: "Stressed_Acquirer",
        rows: [
          ["Stressed Merchant Acquirer ($ in millions, Transactions in millions, Merchants in thousands)"],
          ["Metric", "FY 2025"],
          ["Processed Transactions", 1000],
          ["Average Ticket Size ($)", 100],
          ["Total Payment Volume (TPV)", 110000], // BREAK: expected 100,000!
          ["Gross Processing Revenue", 1000],
          ["Interchange and Scheme Fees", 850], // 85% > 75% WATCH_INTERCHANGE_DRAG!
          ["Net Processing Revenue", 150],
          ["Net Take Rate (bps)", 13.636], // 13.6 bps < 20 bps WATCH_THIN_TAKE_RATE!
          ["Transaction Processing Costs", 120],
          ["Processing Gross Profit", 30],
          ["Processing Gross Margin (%)", 0.2], // 20% < 30% WATCH_LOW_GROSS_MARGIN!
          ["Fraud and Chargeback Losses", 1045],
          ["Fraud and Chargeback Loss Rate (bps)", 95], // 95 bps >= 90 bps Visa VAMP WATCH!
          ["Beginning Active Merchants", 100],
          ["New Active Merchants Added", 25],
          ["Churned Active Merchants", 20],
          ["Ending Active Merchants", 105],
          ["Merchant Churn Rate (%)", 0.2], // 20% > 15% WATCH_MERCHANT_CHURN!
        ],
      },
    ]);
    const rStress = runPaymentsFintechAudit({ xlsxModel: await parseXlsxBytes(stressedBytes, "stress.xlsx") });
    expect(rStress.overallStatus).toBe("FAIL");
    expect(rStress.checks.some((c) => c.accountKey === "PAY_TPV_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "PAY_WATCH_VAMP_LOSS" && c.status === "WARNING" && c.label.includes("VAMP"))).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "PAY_WATCH_THIN_TAKE_RATE" && c.status === "WARNING")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "PAY_WATCH_MERCHANT_CHURN" && c.status === "WARNING")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "PAY_WATCH_INTERCHANGE_DRAG" && c.status === "WARNING")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "PAY_WATCH_LOW_GROSS_MARGIN" && c.status === "WARNING")).toBe(true);
  });

  test("Card Network Model (Visa/Mastercard) + 52-Pillar IC Deal-Room Exact 100% Weights (48×2% + 4×1% = 100%)", async () => {
    const visaBytes = buildCleanXlsxBytes([
      {
        name: "Visa_Network",
        rows: [
          ["Visa Card Network Payments Volume (TPV in billions, $ in millions, Transactions in billions)"],
          ["Metric", "FY 2025"],
          ["Processed Transactions", 240],
          ["Average Ticket Size ($)", 62.5],
          ["Total Payment Volume (TPV)", 15000], // $15T = 240B × $62.50
          ["Cross-Border Payment Volume", 2250],
          ["Cross-Border Volume Share (%)", 0.15],
          ["Network Revenue", 36000], // $36B / $15T = 24 bps (Card Network normal!)
          ["Net Take Rate (bps)", 24],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(visaBytes, "visa.xlsx");
    const r = runPaymentsFintechAudit({ xlsxModel: wb });
    expect(r.overallStatus).toBe("PASS");
    expect(r.failCount).toBe(0);
    expect(r.warningCount).toBe(0); // 24 bps is healthy for a Card Network!

    const dr = runExecutiveDiligenceSuite({ xlsxModel: wb });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(52);
    const totalWeight = dr.pillars.reduce((acc, p) => acc + p.weight, 0);
    expect(totalWeight).toBe(100);
    const payPillar = dr.pillars.find((p) => p.id === "PAYMENTS_FINTECH");
    expect(payPillar?.status).toBe("PASS");
    expect(payPillar?.weight).toBe(1);
    const benPillar = dr.pillars.find((p) => p.id === "BENFORD_FORENSICS");
    expect(benPillar?.weight).toBe(1);
  });

  test("870 Canonical Functions: 10 new v7.4.0 LEGACY.IM* Reciprocal & Inverse Complex handlers + ARRAYFORMULA broadcast + strict empty_arg guards", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Fns870",
        rows: [
          ["Fn", "Val"],
          ["IMCSC", { formula: '=LEGACY.IMCSC("0.5+1i")' }],
          ["IMSEC", { formula: '=LEGACY.IMSEC("0.5+1i")' }],
          ["IMCOT", { formula: '=LEGACY.IMCOT("0.5+1i")' }],
          ["IMCSCH", { formula: '=LEGACY.IMCSCH("0.5+1i")' }],
          ["IMSECH", { formula: '=LEGACY.IMSECH("0.5+1i")' }],
          ["IMTANH", { formula: '=LEGACY.IMTANH("0.5+1i")' }],
          ["IMCOTH", { formula: '=LEGACY.IMCOTH("0.5+1i")' }],
          ["IMASIN", { formula: '=LEGACY.IMASIN("0.5+0.5i")' }],
          ["IMACOS", { formula: '=LEGACY.IMACOS("0.5+0.5i")' }],
          ["IMATAN", { formula: '=LEGACY.IMATAN("0.5+0.5i")' }],
          ["ARR_IMCSC", { formula: '=INDEX(ARRAYFORMULA(LEGACY.IMCSC(VSTACK("1+0i","0.5+1i"))),1,1)' }],
          ["ARR_IMASIN", { formula: '=INDEX(ARRAYFORMULA(LEGACY.IMASIN(VSTACK("0","0.5"))),1,1)' }],
          ["EMPTY_IMCSC", { formula: "=LEGACY.IMCSC()" }],
          ["EMPTY_IMASIN", { formula: "=LEGACY.IMASIN()" }],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(bytes, "fns870.xlsx");
    const sh = wb.sheets[0]!;
    for (let r = 2; r <= 11; r++) {
      expect(typeof sh.cells.get(`B${r}`)?.evaluatedValue).toBe("string");
      expect(sh.cells.get(`B${r}`)?.staleCheckStatus).not.toBe("EVAL_ERROR");
    }
    expect(Number(sh.cells.get("B12")?.evaluatedValue)).toBeCloseTo(1 / Math.sin(1), 12);
    expect(sh.cells.get("B13")?.evaluatedValue).toBe("0");
    expect(sh.cells.get("B14")?.staleCheckStatus).toBe("EVAL_ERROR");
    expect(sh.cells.get("B15")?.staleCheckStatus).toBe("EVAL_ERROR");

    // Verify 870/870 strictly unique Live Calc Oracle rows!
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
    expect(seenLabels.size).toBeGreaterThanOrEqual(870);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot payments` end-to-end + Web Studio v7.4.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v74-"));
    try {
      const inPath = join(dir, "adyen.xlsx");
      const outXlsx = join(dir, "adyen_audit.xlsx");
      const outMemo = join(dir, "adyen_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "Adyen_EUR",
            rows: [
              ["Adyen Acquiring (€ in millions, Transactions in millions)"],
              ["Metric", "FY 2025"],
              ["Processed Transactions", 10000],
              ["Average Ticket Size (€)", 100],
              ["Total Payment Volume (TPV)", 1000000],
              ["Net Revenue", 2000],
              ["Net Take Rate (bps)", 20],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "payments",
          inPath,
          "--client",
          "Adyen N.V.",
          "--out-xlsx",
          outXlsx,
          "--out-memo",
          outMemo,
          "--json",
          "--fail-on-red",
        ],
        { encoding: "utf-8" },
      );
      expect(res.status).toBe(0);
      const parsed = JSON.parse(res.stdout);
      expect(parsed.overallStatus).toBe("PASS");
      expect(parsed.currency).toBe("EUR");
      expect(parsed.passCount).toBe(2);
      expect(readFileSync(outMemo, "utf8")).toContain("Crossfoot Payments, FinTech & Merchant Acquiring Audit Memo");
      expect(buildPaymentsFintechAuditMemoMarkdown(parsed)).toContain("Adyen");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }

    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(CROSSFOOT_VERSION).toMatch(/^(?:[7-9]|\d{2,})\./);
    expect(html).toContain('id="open-payments-btn"');
    expect(html).toContain('id="payments-panel"');
    expect(html).toMatch(/(?:5[2-9]|[6-9]\d) Pillars/);
    expect(html).not.toMatch(/\sstyle=/i);
    expect(mainTs).not.toMatch(/\.innerHTML\b|\.outerHTML\b/);
  });
});
