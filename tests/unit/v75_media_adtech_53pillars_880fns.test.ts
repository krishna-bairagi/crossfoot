import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "fs";
import { tmpdir } from "os";
import { join } from "path";
import { spawnSync } from "child_process";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportMediaAdtechAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import {
  buildMediaAdtechAuditMemoMarkdown,
  CROSSFOOT_VERSION,
  runExecutiveDiligenceSuite,
  runMediaAdtechAudit,
} from "../../packages/core/src/index.ts";

describe("Crossfoot v7.5.0 — Commercial Engine #53 Media, Streaming, Gaming & Digital Advertising + 53-Pillar Deal-Room + 880 Canonical Functions", () => {
  test("Institutional Streaming & AdTech Model (Netflix/Meta/Trade Desk/Roblox): 2-period PASS across all 13 proofs + Carryforward + Breaks + 5 AMBER Watches", async () => {
    const cleanBytes = buildCleanXlsxBytes([
      {
        name: "Netflix_Meta_Model",
        rows: [
          ["Netflix & Meta Streaming/AdTech Model ($ in millions, Subscribers in millions, Impressions in billions, Clicks in millions)"],
          ["Metric", "FY 2024", "FY 2025"],
          ["Beginning Paid Subscribers", 260, 290],
          ["Gross Paid Subscriber Additions", 90, 96],
          ["Churned Paid Subscribers", 60, 66],
          ["Net Paid Subscriber Additions", 30, 30],
          ["Ending Paid Subscribers", 290, 320],
          ["Monthly Paid Subscriber Churn (%)", 0.01818, 0.01803], // 60/(275*12)=1.818%, 66/(305*12)=1.803%
          ["Monthly Streaming ARM ($)", 12.0, 12.5],
          ["Streaming Revenue", 39600, 45750], // 275*12*12=39600, 305*12.5*12=45750
          ["Ad Impressions", 500, 600], // 500B, 600B
          ["Effective CPM ($)", 10.0, 11.0],
          ["Digital Advertising Revenue", 5000, 6600], // 500M*10=5000M, 600M*11=6600M
          ["Ad Clicks", 10000, 13200], // 10B, 13.2B
          ["Click-Through Rate (CTR %)", 0.02, 0.022],
          ["Cost Per Click (CPC $)", 0.5, 0.5],
          ["Gross Media Spend", 25000, 33000],
          ["AdTech Net Revenue", 5000, 6600],
          ["AdTech Take Rate (%)", 0.2, 0.2],
          ["Daily Active Users (DAU)", 210, 240],
          ["Monthly Active Users (MAU)", 350, 380],
          ["DAU/MAU Stickiness (%)", 0.6, 0.6316],
          ["Cash Content Spend", 17000, 18000],
          ["Content Amortization", 15000, 16000],
          ["Content Amortization % of Revenue", 0.3788, 0.3497], // 15000/39600=37.88%, 16000/45750=34.97%
          ["Content Cash-to-Amort Ratio (x)", 1.133, 1.125],
          ["GAAP Gaming Revenue", 3000, 3600],
          ["Change in Deferred Revenue", 500, 600],
          ["Gross Bookings", 3500, 4200],
          ["Total Revenue", 47600, 55950],
          ["Media Gross Profit", 23800, 29094],
          ["Media Gross Margin (%)", 0.5, 0.52],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(cleanBytes, "media_model.xlsx");
    const r = runMediaAdtechAudit({ xlsxModel: wb });
    expect(r.overallStatus).toBe("PASS");
    expect(r.failCount).toBe(0);
    expect(r.warningCount).toBe(0);
    expect(r.passCount).toBe(27); // 13 checks × 2 periods + 1 sub carryforward = 27!
    expect(r.metrics.latestEndSubs).toBe(320e6);
    expect(r.metrics.latestMonthlyArm).toBe(12.5);
    expect(r.metrics.latestEcpm).toBe(11.0);
    expect(r.metrics.latestGrossBookings).toBe(4200e6);

    // Export 2-tab live =COUNTIF .xlsx and verify reload
    const outXlsx = exportMediaAdtechAuditXlsx(r, { clientName: "Netflix Inc." });
    const parsedOut = await parseXlsxBytes(outXlsx, "media_out.xlsx");
    expect(parsedOut.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Media_Audit", "_Crossfoot_Media_Sched"]);
    expect(parsedOut.sheets[0]!.cells.get("B6")?.evaluatedValue).toBe(27);

    // Stress test: breaks + all 5 independent AMBER Risk Watches
    const stressedBytes = buildCleanXlsxBytes([
      {
        name: "Stressed_Media",
        rows: [
          ["Stressed Streaming & AdTech ($ in millions, Subscribers in millions, Impressions in billions)"],
          ["Metric", "FY 2025"],
          ["Beginning Paid Subscribers", 100],
          ["Gross Paid Subscriber Additions", 80],
          ["Churned Paid Subscribers", 72],
          ["Ending Paid Subscribers", 105], // BREAK: expected 108!
          ["Monthly Paid Subscriber Churn (%)", 0.06], // > 5% WATCH_HIGH_CHURN!
          ["Cash Content Spend", 2400],
          ["Content Amortization", 1500],
          ["Content Cash-to-Amort Ratio (x)", 1.6], // > 1.40x WATCH_CONTENT_BURN!
          ["DAU", 20],
          ["MAU", 100],
          ["DAU/MAU Stickiness (%)", 0.2], // < 25% WATCH_LOW_STICKINESS!
          ["Gross Media Spend", 10000],
          ["AdTech Net Revenue", 800],
          ["AdTech Take Rate (%)", 0.08], // < 10% WATCH_THIN_ADTECH_TAKE!
          ["Total Revenue", 2000],
          ["Media Gross Profit", 600],
          ["Media Gross Margin (%)", 0.3], // < 35% WATCH_LOW_GROSS_MARGIN!
        ],
      },
    ]);
    const rStress = runMediaAdtechAudit({ xlsxModel: await parseXlsxBytes(stressedBytes, "stress_media.xlsx") });
    expect(rStress.overallStatus).toBe("FAIL");
    expect(rStress.checks.some((c) => c.accountKey === "MEDIA_SUB_ROLLFORWARD_PROOF" && c.status === "FAIL")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "MEDIA_WATCH_HIGH_CHURN" && c.status === "WARNING")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "MEDIA_WATCH_CONTENT_BURN" && c.status === "WARNING")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "MEDIA_WATCH_LOW_STICKINESS" && c.status === "WARNING")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "MEDIA_WATCH_THIN_ADTECH_TAKE" && c.status === "WARNING")).toBe(true);
    expect(rStress.checks.some((c) => c.accountKey === "MEDIA_WATCH_LOW_GROSS_MARGIN" && c.status === "WARNING")).toBe(true);
  });

  test("53-Pillar IC Deal-Room Exact 100% Weights (47×2% + 6×1% = 100%) + Non-Media Telecom/Bank Rejection", async () => {
    const spotBytes = buildCleanXlsxBytes([
      {
        name: "Spotify_EUR",
        rows: [
          ["Spotify Audio Streaming (€ in millions, Subscribers in millions)"],
          ["Metric", "FY 2025"],
          ["Beginning Paid Subscribers", 236],
          ["Ending Paid Subscribers", 263],
          ["Net Paid Subscriber Additions", 27],
          ["Monthly Streaming ARM (€)", 4.6],
          ["Streaming Revenue", 13772.4], // avg(236,263)=249.5 * 4.6 * 12 = 13772.4
        ],
      },
    ]);
    const wb = await parseXlsxBytes(spotBytes, "spotify.xlsx");
    const dr = runExecutiveDiligenceSuite({ xlsxModel: wb });
    expect(dr.pillars.length).toBeGreaterThanOrEqual(53);
    expect(dr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);
    const medPillar = dr.pillars.find((p) => p.id === "MEDIA_ADTECH");
    expect(medPillar?.status).toBe("PASS");
    expect(medPillar?.weight).toBe(1);
    const covPillar = dr.pillars.find((p) => p.id === "DEBT_COVENANTS");
    expect(covPillar?.weight).toBe(1);

    // Empty Deal-Room also sums to 100% exact
    const emptyDr = runExecutiveDiligenceSuite({});
    expect(emptyDr.pillars.length).toBeGreaterThanOrEqual(53);
    expect(emptyDr.pillars.reduce((acc, p) => acc + p.weight, 0)).toBe(100);

    // Non-Media Telecom Carrier sheet MUST be rejected (INCOMPLETE)
    const telecomBytes = buildCleanXlsxBytes([
      {
        name: "Verizon_Wireless",
        rows: [
          ["Verizon Wireless Postpaid Telecom Model ($ in millions, Subscribers in millions)"],
          ["Metric", "FY 2025"],
          ["Beginning Subscribers", 90],
          ["Ending Subscribers", 92],
          ["Net Adds", 2],
        ],
      },
    ]);
    const rTel = runMediaAdtechAudit({ xlsxModel: await parseXlsxBytes(telecomBytes, "tel.xlsx") });
    expect(rTel.overallStatus).toBe("INCOMPLETE");
  });

  test("880 Canonical Functions: 10 new v7.5.0 LEGACY.* Complex/Bessel/Convert/Hex2Bin handlers + ARRAYFORMULA + strict empty_arg + 880/880 unique Oracle rows", () => {
    const emptyCtx = { currentSheet: "S", getCellValue: () => ({ status: "OK" as const, value: null }) };
    expect(evaluateFormula('=LEGACY.IMASINH("0")', emptyCtx)).toEqual({ status: "OK", value: "0" });
    expect(evaluateFormula('=LEGACY.IMACOSH("1")', emptyCtx)).toEqual({ status: "OK", value: "0" });
    expect(evaluateFormula('=LEGACY.IMATANH("0")', emptyCtx)).toEqual({ status: "OK", value: "0" });
    expect(evaluateFormula('=LEGACY.IMLOG("100",10)', emptyCtx)).toEqual({ status: "OK", value: "2" });
    expect(Number(evaluateFormula("=LEGACY.BESSELI(2.5,1)", emptyCtx).value)).toBeCloseTo(2.516716244722854, 8);
    expect(Number(evaluateFormula("=LEGACY.BESSELJ(2.5,1)", emptyCtx).value)).toBeCloseTo(0.497094102464274, 8);
    expect(Number(evaluateFormula("=LEGACY.BESSELK(2.5,1)", emptyCtx).value)).toBeCloseTo(0.07389081634774709, 8);
    expect(Number(evaluateFormula("=LEGACY.BESSELY(3.5,1)", emptyCtx).value)).toBeCloseTo(0.4101884178875121, 8);
    expect(Number(evaluateFormula('=LEGACY.CONVERT(100,"km","mi")', emptyCtx).value)).toBeCloseTo(100 / 1.609344, 10);
    expect(evaluateFormula('=LEGACY.HEX2BIN("2F",8)', emptyCtx)).toEqual({ status: "OK", value: "00101111" });

    // Strict empty_arg & ARRAYFORMULA broadcast
    expect(evaluateFormula("=LEGACY.BESSELI(,1)", emptyCtx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=LEGACY.CONVERT(,"km","mi")', emptyCtx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.HEX2BIN()", emptyCtx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula("=LEGACY.IMASINH()", emptyCtx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
    expect(evaluateFormula('=INDEX(ARRAYFORMULA(LEGACY.HEX2BIN(VSTACK("A","F"),4)),2,1)', emptyCtx)).toEqual({
      status: "OK",
      value: "1111",
    });

    // Verify 880/880 strictly unique Live Calc Oracle rows!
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
    expect(seenLabels.size).toBeGreaterThanOrEqual(880);
    expect(dupLabels).toEqual([]);
    expect(dupFormulas).toEqual([]);
  });

  test("CLI `crossfoot media` end-to-end + Web Studio v7.5.0 DOM & Strict CSP invariants", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v75-"));
    try {
      const inPath = join(dir, "ttd.xlsx");
      const outXlsx = join(dir, "ttd_audit.xlsx");
      const outMemo = join(dir, "ttd_memo.md");
      writeFileSync(
        inPath,
        buildCleanXlsxBytes([
          {
            name: "TradeDesk_AdTech",
            rows: [
              ["The Trade Desk DSP ($ in millions)"],
              ["Metric", "FY 2025"],
              ["Gross Media Spend", 12000],
              ["AdTech Net Revenue", 2400],
              ["AdTech Take Rate (%)", 0.2],
            ],
          },
        ]),
      );
      const res = spawnSync(
        "bun",
        [
          "run",
          "packages/cli/src/index.ts",
          "media",
          inPath,
          "--client",
          "The Trade Desk",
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
      expect(parsed.passCount).toBe(1);
      expect(readFileSync(outMemo, "utf8")).toContain("Crossfoot Media, Streaming, Gaming & Digital Advertising Audit Memo");
      expect(readFileSync(outMemo, "utf8")).toContain("The Trade Desk");
      expect(buildMediaAdtechAuditMemoMarkdown(parsed, { clientName: "The Trade Desk" })).toContain("The Trade Desk");
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }

    const html = readFileSync(join(process.cwd(), "apps/web/public/index.html"), "utf8");
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(CROSSFOOT_VERSION).toMatch(/^(?:[7-9]|\d{2,})\./);
    expect(html).toContain('id="open-media-btn"');
    expect(html).toContain('id="media-panel"');
    expect(html).toMatch(/(?:5[3-9]|[6-9]\d) Pillars/);
    expect(html).not.toMatch(/\sstyle=/i);
    expect(mainTs).not.toMatch(/\.innerHTML\b|\.outerHTML\b/);
  });
});
