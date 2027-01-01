import { describe, expect, test } from "bun:test";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import {
  CROSSFOOT_VERSION,
  detectRowScaleOverride,
  parseFinancialNumber,
  renderCriticalMineralsMarkdown,
  runCriticalMineralsAudit,
  type PdfExtractionResult,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  exportCriticalMineralsAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";
import { runCli } from "../../packages/cli/src/index.ts";

describe("Crossfoot v19.6.0 — 71st Enterprise Super-Engine (Critical-Minerals, Lithium/Copper & Strategic-Metal Offtake/Streaming) + 2,060 Canonical Functions", () => {
  test("1. Clean Institutional Lithium-Brine / Hydromet Project Finance (Thacker Pass / Albemarle style) achieves 100/100 (A+) PASS & 2-tab live-formula .xlsx export", async () => {
    expect(CROSSFOOT_VERSION).toMatch(/^\d+\.\d+\.\d+$/);

    const bytes = buildCleanXlsxBytes([
      {
        name: "Lithium_Project_Model",
        rows: [
          ["Nevada Lithium Hydromet & Battery-Grade LCE Project ($M)", "FY2028"],
          ["Annual Ore Throughput (Mtpa)", 4.0], // 4,000,000 t
          ["Head Grade (%)", 1.25], // 1.25% -> 50,000 t contained
          ["Metallurgical Recovery Rate (%)", 88.0], // 50,000 * 0.88 = 44,000 t LCE!
          ["Annual Payable Lithium Carbonate Output (ktpa)", 44.0], // 44,000 t exact!
          ["Mine & Concentrator CapEx ($M)", 700.0],
          ["Refinery & Hydromet CapEx ($M)", 950.0],
          ["Infrastructure & Contingency CapEx ($M)", 350.0],
          ["Total Project CapEx ($M)", { formula: "=SUM(B6:B8)", cachedValue: 2000.0 }],
          ["DOE LPO Loan ($M)", 1100.0],
          ["DOE Grant ($M)", 150.0],
          ["OEM Prepayment & Stream Deposit ($M)", 300.0],
          ["Sponsor Equity ($M)", 450.0],
          ["Total Funding Sources ($M)", { formula: "=SUM(B10:B13)", cachedValue: 2000.0 }],
          ["Realized Offtake Price ($/t)", 18500],
          ["All-In Sustaining Cost (AISC) ($/t)", 8200],
          ["Net Unit Margin ($/t)", { formula: "=B15-B16", cachedValue: 10300 }],
          ["Stream & Royalty Burden (%)", 6.5],
          ["Contracted Take-or-Pay OEM Offtake Share (%)", 85.0],
          ["Offtake Contract WALT (Years)", 9.5],
          ["Proven & Probable Reserve Life (LOM) (Years)", 24.0],
          ["Project CFADS ($M)", 280.0],
          ["Annual Debt Service ($M)", 160.0],
          ["Project DSCR (x)", { formula: "=B22/B23", cachedValue: 1.75 }],
          ["Project LLCR (x)", 2.15],
        ],
      },
      {
        name: "OEM_Offtakers",
        rows: [
          ["OEM Buyer", "OEM Group", "Credit Rating", "Annual Volume (ktpa)", "Annual Revenue ($M)", "Allocation Share (%)", "Contract Term (Yrs)"],
          ["General Motors Ultium", "GM", "BBB", 16.5, 305.25, 37.5, 10.0],
          ["LG Energy Solution", "LGES", "BBB+", 11.0, 203.50, 25.0, 9.0],
          ["Panasonic Energy", "Toyota / Panasonic", "A-", 9.9, 183.15, 22.5, 9.5],
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "nevada_lithium_project_2028.xlsx");
    const report = runCriticalMineralsAudit(wb);

    expect(report.overallStatus).toBe("PASS");
    expect(report.failCount).toBe(0);
    expect(report.warningCount).toBe(0);
    expect(report.metrics.mineralsScore).toBe(100);
    expect(report.metrics.mineralsGrade).toBe("A+");
    expect(report.metrics.payableMetalTonnes).toBeCloseTo(44_000, 0);
    expect(report.metrics.totalProjectCapex).toBeCloseTo(2_000_000_000, 0);
    expect(report.metrics.aiscPerTonne).toBeCloseTo(8200, 1);
    expect(report.metrics.projectDscrX).toBeCloseTo(1.75, 2);
    expect(report.metrics.offtakerCount).toBe(3);
    expect(report.metrics.maxOfftakerSharePct).toBeCloseTo(37.5, 2);

    const md = renderCriticalMineralsMarkdown(report);
    expect(md).toContain("100/100 (A+)");
    expect(md).toContain("General Motors Ultium");

    const expBytes = exportCriticalMineralsAuditXlsx(report);
    const expWb = await parseXlsxBytes(expBytes, "minerals_audit.xlsx");
    expect(expWb.sheets.map((s) => s.name)).toEqual(["_Crossfoot_Minerals_Audit", "_Crossfoot_Minerals_OEMs"]);
    const auditSheet = expWb.sheets[0]!;
    expect(auditSheet.cells.get("B10")!.evaluatedValue).toBe(report.checks.length);
    expect(auditSheet.cells.get("B14")!.evaluatedValue).toBe("PASS");
    const oemSheet = expWb.sheets[1]!;
    expect(oemSheet.cells.get("D5")!.formula).toBe("=SUM(D2:D4)");
    expect(oemSheet.cells.get("D5")!.evaluatedValue).toBeCloseTo(37_400, 0);
  });

  test("2. Distressed Critical-Minerals Project catches Mass-Balance break, Recovery < 65%, CapEx Deficit, AISC Squeeze > 85%, Stream Burden > 25%, Unhedged Spot < 45%, LOM Cliff, DSCR < 1.15x, OEM Concentration > 65% & #REF!", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Distressed_Spodumene",
        rows: [
          ["High-Cost Spodumene Lithium Project ($M)", "FY2028"],
          ["Annual Ore Throughput (Mtpa)", 2.0],
          ["Head Grade (%)", 1.0],
          ["Metallurgical Recovery Rate (%)", 58.0], // < 65% FAIL! (implied output 11,600 t)
          ["Annual Payable Lithium Output (ktpa)", 22.0], // Mass-balance break: 22kt vs 11.6kt FAIL!
          ["Mine & Concentrator CapEx ($M)", 500.0],
          ["Refinery CapEx ($M)", 600.0],
          ["Total Project CapEx ($M)", 1100.0],
          ["Total Funding Sources ($M)", 850.0], // $250M unfunded deficit FAIL!
          ["Realized Offtake Price ($/t)", 12000],
          ["All-In Sustaining Cost (AISC) ($/t)", 10800], // 90% AISC/Price > 85% FAIL!
          ["Stream & Royalty Burden (%)", 28.5], // > 25% FAIL!
          ["Contracted Take-or-Pay OEM Offtake Share (%)", 35.0], // < 45% FAIL!
          ["Offtake Contract WALT (Years)", 1.8], // < 2.5 FAIL!
          ["Reserve Life (LOM) (Years)", 5.5], // < 7.0 FAIL!
          ["Project CFADS ($M)", 55.0],
          ["Annual Debt Service ($M)", 52.0],
          ["Project DSCR (x)", 1.06], // < 1.15x FAIL!
          ["Project LLCR (x)", 1.10], // < 1.20x FAIL!
          ["Broken Formula", { formula: "=A1+#REF!" }],
        ],
      },
      {
        name: "Offtakers",
        rows: [
          ["OEM Buyer", "Annual Volume (ktpa)", "Allocation Share (%)"],
          ["Single Giant Buyer", 25.0, 75.0], // Over-allocation > 22kt AND > 65% concentration FAIL!
        ],
      },
    ]);

    const wb = await parseXlsxBytes(bytes, "distressed_minerals.xlsx");
    const rep = runCriticalMineralsAudit(wb);
    expect(rep.overallStatus).toBe("FAIL");
    const failIds = new Set(rep.checks.filter((c) => c.status === "FAIL").map((c) => c.id));
    expect(failIds.has("MIN-ERR")).toBe(true);
    expect(failIds.has("MIN-01A")).toBe(true);
    expect(failIds.has("MIN-01B")).toBe(true);
    expect(failIds.has("MIN-02B")).toBe(true);
    expect(failIds.has("MIN-02C")).toBe(true);
    expect(failIds.has("MIN-03")).toBe(true);
    expect(failIds.has("MIN-04")).toBe(true);
    expect(failIds.has("MIN-04B")).toBe(true);
    expect(failIds.has("MIN-04C")).toBe(true);
    expect(failIds.has("MIN-05")).toBe(true);
    expect(failIds.has("MIN-05B")).toBe(true);
    expect(failIds.has("MIN-06A")).toBe(true);
    expect(failIds.has("MIN-06B")).toBe(true);
  });

  test("3. PDF Copper-Smelter Streaming Feasibility Extraction, detectRowScaleOverride exemptions & Non-Minerals False-Positive Rejection", async () => {
    expect(detectRowScaleOverride("Head Grade (%)")).toBe(1n);
    expect(detectRowScaleOverride("Metallurgical Recovery Rate (%)")).toBe(1n);
    expect(detectRowScaleOverride("All-In Sustaining Cost ($/t)")).toBe(1n);
    expect(detectRowScaleOverride("Reserve Life (Years)")).toBe(1n);
    expect(detectRowScaleOverride("Project LLCR (x)")).toBe(1n);
    expect(detectRowScaleOverride("Total Project CapEx")).toBeUndefined();
    expect(detectRowScaleOverride("OEM Prepayment & Stream Deposit")).toBeUndefined();

    const bbox = { page: 1, x: 50, y: 100, w: 80, h: 12, pageWidth: 612, pageHeight: 792 };
    const mkRow = (idx: number, label: string, rawText: string, scale: bigint) => ({
      rowIndex: idx,
      label,
      isSubtotal: false,
      isTotal: false,
      underlineKind: "none" as const,
      cells: [
        {
          id: `c-${idx}`,
          page: 1,
          rowIndex: idx,
          colIndex: 1,
          rowLabel: label,
          colHeader: "FY2028",
          rawText,
          parsed: parseFinancialNumber(rawText, { bannerScale: scale, allowYearLikeNumber: true })!,
          bbox,
          appliedScale: scale,
          scaleSource: scale > 1n ? ("banner" as const) : ("none" as const),
          isSubtotal: false,
          isTotal: false,
          underlineKind: "none" as const,
          extractionConfidence: "EXACT" as const,
        },
      ],
    });

    const pdf: PdfExtractionResult = {
      fileName: "kamoa_copper_smelter_2028.pdf",
      sha256Hex: "0".repeat(64),
      pageCount: 2,
      isScannedOrLowText: false,
      scannedPages: [],
      brokenCmapPages: [],
      detectedLocale: "US",
      tables: [
        {
          id: "t1",
          page: 1,
          title: "Kamoa Copper Smelter & Cathode Streaming Project ($ in millions) FY2028",
          bannerScale: 1_000_000n,
          bannerText: "($ in millions)",
          headers: ["Metric", "FY2028"],
          rows: [
            mkRow(1, "Metallurgical Recovery Rate (%)", "91.5%", 1n),
            mkRow(2, "Realized Offtake Price ($/t)", "9500", 1n),
            mkRow(3, "All-In Sustaining Cost ($/t)", "4200", 1n),
            mkRow(4, "Stream & Royalty Burden (%)", "8.0%", 1n),
            mkRow(5, "Contracted Take-or-Pay OEM Offtake Share (%)", "80.0%", 1n),
            mkRow(6, "Offtake Contract WALT (Years)", "8.5", 1n),
            mkRow(7, "Reserve Life (Years)", "19.0", 1n),
            mkRow(8, "Project DSCR (x)", "1.90x", 1n),
            mkRow(9, "Project LLCR (x)", "2.30x", 1n),
          ],
        },
      ],
      narrativeClaims: [],
      allNumericCells: [],
      warnings: [],
    };

    const pdfRep = runCriticalMineralsAudit(pdf);
    expect(pdfRep.overallStatus).toBe("PASS");
    expect(pdfRep.metrics.mineralsScore).toBe(100);

    // Non-minerals SaaS workbook must return INCOMPLETE!
    const saasWb = await parseXlsxBytes(
      buildCleanXlsxBytes([
        {
          name: "SaaS",
          rows: [
            ["Metric", "FY2028"],
            ["ARR ($M)", 120],
            ["Net Dollar Retention (%)", 118],
          ],
        },
      ]),
      "saas.xlsx",
    );
    expect(runCriticalMineralsAudit(saasWb).overallStatus).toBe("INCOMPLETE");
  });

  test("4. CLI `crossfoot minerals` end-to-end execution, `--out-xlsx`, `--out-memo`, `--fail-on-red` & strict flag validation", async () => {
    const dir = mkdtempSync(join(tmpdir(), "cf-v196-cli-"));
    try {
      const modelPath = join(dir, "minerals.xlsx");
      const outXlsx = join(dir, "minerals_audit.xlsx");
      const outMemo = join(dir, "minerals_memo.md");
      writeFileSync(
        modelPath,
        buildCleanXlsxBytes([
          {
            name: "RareEarth_Project",
            rows: [
              ["MP Rare Earth NdPr Hydromet Project ($M)", "FY2028"],
              ["Metallurgical Recovery Rate (%)", 86.0],
              ["Total Project CapEx ($M)", 1000.0],
              ["Total Funding Sources ($M)", 1000.0],
              ["Realized Offtake Price ($/t)", 85000],
              ["All-In Sustaining Cost (AISC) ($/t)", 42000],
              ["Stream & Royalty Burden (%)", 5.0],
              ["Contracted Take-or-Pay OEM Offtake Share (%)", 82.0],
              ["Offtake Contract WALT (Years)", 8.0],
              ["Reserve Life (LOM) (Years)", 20.0],
              ["Project CFADS ($M)", 180.0],
              ["Annual Debt Service ($M)", 100.0],
              ["Project DSCR (x)", 1.80],
              ["Project LLCR (x)", 2.10],
            ],
          },
        ]),
      );

      const code = await runCli([
        "minerals",
        modelPath,
        "--out-xlsx",
        outXlsx,
        "--out-memo",
        outMemo,
        "--fail-on-red",
      ]);
      expect(code).toBe(0);
      expect(readFileSync(outMemo, "utf-8")).toContain("100/100 (A+)");
      const parsedOut = await parseXlsxBytes(new Uint8Array(readFileSync(outXlsx)), "out.xlsx");
      expect(parsedOut.sheets[0]!.name).toBe("_Crossfoot_Minerals_Audit");

      expect(await runCli(["minerals", modelPath, "--bogus", "1"])).toBe(1);
      expect(await runCli(["minerals", modelPath, "--min-recovery-pct", "120"])).toBe(1);
      expect(await runCli(["minerals", modelPath, "--out-xlsx", modelPath])).toBe(1);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });

  test("5. 2,060 Canonical Functions: ALL 10 new v19.6.0 COM.MICROSOFT.{STDEVP,VARP,AVEDEV,DEVSQ,GEOMEAN,HARMEAN,KURT,SKEW,MINVERSE,MMULT} handlers + direct-bool & single-pass error semantics", async () => {
    const wbBytes = buildCleanXlsxBytes([
      {
        name: "M",
        rows: [
          [4, 7],
          [2, 6],
          [1, 3],
          [5, 2],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(wbBytes, "m.xlsx");
    const colToA1 = (col: number) => String.fromCharCode(64 + col);
    const ctx = {
      currentSheet: "M",
      getCellValue: (s: string, col: number, row: number) => {
        const sh = wb.sheets.find((x) => x.name.toLowerCase() === s.toLowerCase());
        const c = sh?.cells.get(`${colToA1(col)}${row}`);
        if (!c) return { status: "OK" as const, value: null };
        return { status: "OK" as const, value: c.evaluatedValue ?? c.cachedValue ?? null };
      },
    };

    expect(Number(evaluateFormula("=COM.MICROSOFT.STDEVP(14,22,30,38,46)", ctx).value)).toBeCloseTo(Math.sqrt(128), 10);
    expect(evaluateFormula("=COM.MICROSOFT.VARP(14,22,30,38,46)", ctx)).toEqual({ status: "OK", value: 128 });
    expect(evaluateFormula("=COM.MICROSOFT.AVEDEV(14,22,30,38,46)", ctx)).toEqual({ status: "OK", value: 9.6 });
    expect(evaluateFormula("=COM.MICROSOFT.DEVSQ(14,22,30,38,46)", ctx)).toEqual({ status: "OK", value: 640 });
    expect(Number(evaluateFormula("=COM.MICROSOFT.GEOMEAN(4,16,64)", ctx).value)).toBeCloseTo(16, 10);
    expect(Number(evaluateFormula("=COM.MICROSOFT.HARMEAN(6,12,24)", ctx).value)).toBeCloseTo(72 / 7, 10);
    expect(evaluateFormula("=COM.MICROSOFT.KURT(11,15,21,29,44,68)", ctx).status).toBe("OK");
    expect(evaluateFormula("=COM.MICROSOFT.SKEW(11,15,21,29,44,68)", ctx).status).toBe("OK");
    expect(Number(evaluateFormula("=INDEX(COM.MICROSOFT.MINVERSE(M!A1:B2),1,1)", ctx).value)).toBeCloseTo(0.6, 10);
    expect(evaluateFormula("=INDEX(COM.MICROSOFT.MMULT(M!A1:B2,M!A3:B4),1,1)", ctx)).toEqual({ status: "OK", value: 39 });

    // Direct boolean coercion + clean error objects
    expect(evaluateFormula("=COM.MICROSOFT.VARP(TRUE,3)", ctx)).toEqual({ status: "OK", value: 1 });
    expect(evaluateFormula("=COM.MICROSOFT.DEVSQ(TRUE,3)", ctx)).toEqual({ status: "OK", value: 2 });
    const errRes = evaluateFormula("=COM.MICROSOFT.GEOMEAN(1/0,4)", ctx);
    expect(errRes).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });
    expect("values" in errRes).toBe(false);
    expect("matrix" in errRes).toBe(false);

    // MINVERSE singular & MMULT dimension mismatch -> #NUM! / #VALUE!
    expect(evaluateFormula("=COM.MICROSOFT.MMULT(M!A1:B3,M!A1:B1)", ctx)).toEqual({ status: "ERROR", errorCode: "#VALUE!" });
  });
});
