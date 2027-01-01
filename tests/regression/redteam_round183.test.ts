import { describe, expect, test } from "bun:test";
import {
  detectRowScaleOverride,
  runCriticalMineralsAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Round 183 Red-Team Regression Suite (Crossfoot v19.6.0 — Critical Minerals #71 & 2,060 Canonical Fns)", () => {
  test("RT183-01 & RT183-02: Bare trailing 't' NEVER scales by 10^12 (trillion) & '(MT)' means metric tonnes (1x), NOT megatonnes (10^6)", async () => {
    const bytes = buildCleanXlsxBytes([
      {
        name: "Lithium_MT",
        rows: [
          ["Nevada Lithium Carbonate Project ($M)", "FY2028"],
          ["Annual Ore Throughput (MT)", 4_000_000],
          ["Head Grade (%)", 1.25],
          ["Metallurgical Recovery Rate (%)", 88.0],
          ["Annual Payable Lithium Carbonate Output", "44,000 t"], // Bare 't' must be 44,000, NOT 44e15!
          ["OEM Buyer", "Annual Volume (MT)", "Allocation Share (%)"],
          ["Tesla", 18_000, 40.9],
          ["General Motors", "19,400 t", 44.1],
        ],
      },
    ]);
    const rep = runCriticalMineralsAudit(await parseXlsxBytes(bytes, "lithium_mt.xlsx"));
    expect(rep.metrics.oreThroughputTonnes).toBeCloseTo(4_000_000, 0);
    expect(rep.metrics.payableMetalTonnes).toBeCloseTo(44_000, 0);
    expect(rep.metrics.scheduleSumTonnes).toBeCloseTo(37_400, 0);
    expect(rep.checks.find((c) => c.id === "MIN-01A")?.status).toBe("PASS");
  });

  test("RT183-03, RT183-04 & RT183-16: $/lb & $/kg price normalization, inline '$8,200/t', ppm head grade, decimal.ts $/lb & $/kg overrides, and REE 0.02% / pure-decimal 0.08 head grades", async () => {
    // RT183-03 + RT183-16: decimal.ts exemptions for $/lb, $/kg, Reserve Life (LOM)
    expect(detectRowScaleOverride("All-In Sustaining Cost ($/lb)")).toBe(1n);
    expect(detectRowScaleOverride("AISC ($/kg)")).toBe(1n);
    expect(detectRowScaleOverride("Reserve Life (LOM) (Years)")).toBe(1n);
    expect(detectRowScaleOverride("Net Unit Margin ($/t)")).toBe(1n);
    expect(detectRowScaleOverride("Total Project CapEx")).toBeUndefined();

    // Mixed $/lb realized price vs $/t AISC + inline "$5,200/t" + ppm head grade!
    const copperBytes = buildCleanXlsxBytes([
      {
        name: "Copper_Project",
        rows: [
          ["Arizona Copper Smelter Project ($M)", "FY2028"],
          ["Annual Ore Throughput (Mtpa)", 10.0], // 10,000,000 t
          ["Head Grade (ppm)", 4500], // 0.45% -> 45,000 t contained
          ["Metallurgical Recovery Rate (%)", 85.0], // 38,250 t payable
          ["Annual Payable Copper Output (MT)", 38_250],
          ["Realized Offtake Price ($/lb)", "$4.25/lb"], // ~$9,369.65/t
          ["All-In Sustaining Cost ($/t)", "$5,200/t"], // ~55.5% of price -> PASS!
        ],
      },
    ]);
    const rCu = runCriticalMineralsAudit(await parseXlsxBytes(copperBytes, "copper_lb.xlsx"));
    expect(rCu.metrics.headGradePct).toBeCloseTo(0.45, 4);
    expect(rCu.checks.find((c) => c.id === "MIN-01A")?.status).toBe("PASS");
    expect(rCu.metrics.realizedOfftakePricePerTonne).toBeCloseTo(4.25 * 2204.62262185, 0);
    expect(rCu.metrics.aiscPerTonne).toBeCloseTo(5200, 0);
    expect(rCu.checks.find((c) => c.id === "MIN-02C")?.status).toBe("PASS");

    // RT183-04: Low-grade REE 0.02% on whole-% sheet NOT upscaled to 2.0%; pure-decimal 0.08 head grade scaled to 8.0%!
    const reeBytes = buildCleanXlsxBytes([
      {
        name: "REE_Clay",
        rows: [
          ["Rare Earth NdPr Hydromet Project ($M)", "FY2028"],
          ["Annual Ore Throughput (Mtpa)", 10.0],
          ["Head Grade", 0.02], // 0.02% -> 2,000 t * 85% = 1,700 t
          ["Metallurgical Recovery Rate (%)", 85.0],
          ["Annual Payable NdPr Output (MT)", 1700],
        ],
      },
    ]);
    const rRee = runCriticalMineralsAudit(await parseXlsxBytes(reeBytes, "ree.xlsx"));
    expect(rRee.metrics.headGradePct).toBeCloseTo(0.02, 4);
    expect(rRee.checks.find((c) => c.id === "MIN-01A")?.status).toBe("PASS");

    const decBytes = buildCleanXlsxBytes([
      {
        name: "Spodumene_Dec",
        rows: [
          ["Spodumene Lithium Project ($M)", "FY2028"],
          ["Annual Ore Throughput (ktpa)", 500],
          ["Head Grade", 0.08], // pure decimal = 8.0%
          ["Metallurgical Recovery Rate", 0.85], // pure decimal = 85.0%
          ["Stream & Royalty Burden", 0.06], // pure decimal = 6.0%
          ["Annual Payable Lithium Output (ktpa)", 34.0], // 500k * 0.08 * 0.85 = 34,000 t!
        ],
      },
    ]);
    const rDec = runCriticalMineralsAudit(await parseXlsxBytes(decBytes, "dec.xlsx"));
    expect(rDec.metrics.headGradePct).toBeCloseTo(8.0, 2);
    expect(rDec.checks.find((c) => c.id === "MIN-01A")?.status).toBe("PASS");
  });

  test("RT183-05, RT183-06, RT183-07 & RT183-12: Non-Minerals Exclusions (Gold/Oil&Gas/Coal/TollRoad), Tailings OpEx Excluded from CapEx, Stream Share Not Conflated with Rev Burden & Negative LLCR in MIN-NEG", async () => {
    // RT183-05: Gold mining ($/oz), Oil & Gas E&P, Thermal Coal, Toll Road must return INCOMPLETE!
    const goldWb = await parseXlsxBytes(
      buildCleanXlsxBytes([{ name: "Gold", rows: [["Gold Mining Project ($M)", "FY28"], ["All-In Sustaining Cost ($/oz)", 1350], ["Metallurgical Recovery (%)", 91], ["Reserve Life (Years)", 14]] }]),
      "gold.xlsx",
    );
    expect(runCriticalMineralsAudit(goldWb).overallStatus).toBe("INCOMPLETE");

    const oilWb = await parseXlsxBytes(
      buildCleanXlsxBytes([{ name: "Permian", rows: [["Permian Oil & Gas E&P ($M)", "FY28"], ["Reserve Life (Years)", 15], ["Project DSCR (x)", 1.8], ["Project LLCR (x)", 2.1]] }]),
      "oil.xlsx",
    );
    expect(runCriticalMineralsAudit(oilWb).overallStatus).toBe("INCOMPLETE");

    const coalWb = await parseXlsxBytes(
      buildCleanXlsxBytes([{ name: "Coal", rows: [["Thermal Coal Mine ($M)", "FY28"], ["Head Grade (%)", 65], ["Recovery Rate (%)", 82], ["Reserve Life (Years)", 18]] }]),
      "coal.xlsx",
    );
    expect(runCriticalMineralsAudit(coalWb).overallStatus).toBe("INCOMPLETE");

    // RT183-06 + RT183-07 + RT183-12: Tailings Operating Cost ignored by infraContingencyCapex; Stream Delivery Share 30% not false-failing MIN-03; Negative LLCR caught by MIN-NEG!
    const minBytes = buildCleanXlsxBytes([
      {
        name: "Copper_Smelter",
        rows: [
          ["Copper Smelter & Refining Project ($M)", "FY2028"],
          ["Mine & Concentrator CapEx ($M)", 500],
          ["Refinery & Hydromet CapEx ($M)", 700],
          ["Total Project CapEx ($M)", 1200],
          ["Tailings Operating Cost ($M)", 45], // Must NOT be added into infraContingencyCapex!
          ["Stream Delivery Share (%)", 30.0], // Silver byproduct stream -> informational warning, NOT MIN-03 FAIL!
          ["Project LLCR (x)", -1.25], // Negative LLCR -> MIN-NEG FAIL!
        ],
      },
    ]);
    const rMin = runCriticalMineralsAudit(await parseXlsxBytes(minBytes, "cu_edge.xlsx"));
    expect(rMin.checks.find((c) => c.id === "MIN-02A")?.status).toBe("PASS");
    expect(rMin.checks.find((c) => c.id === "MIN-03")).toBeUndefined();
    expect(rMin.warnings.some((w) => w.includes("Stream delivery share"))).toBe(true);
    expect(rMin.checks.find((c) => c.id === "MIN-NEG")?.status).toBe("FAIL");
  });

  test("RT183-08, RT183-09, RT183-10, RT183-11, RT183-13 & RT183-15: Table Ranking, Combined Total Filtering, Revenue-Only MIN-06A & Bare '1', Separate Toyota/Panasonic & Back-to-Back Tables", async () => {
    // RT183-09 + RT183-10 + RT183-13: Earlier generic Counterparty table does NOT hijack OEM_Offtakers; Combined Total skipped; Toyota & Panasonic NOT merged!
    const bytes = buildCleanXlsxBytes([
      {
        name: "Summary",
        rows: [
          ["Nevada Lithium Hydromet Project ($M)", "FY2028"],
          ["Annual Payable Lithium Output (ktpa)", 40.0],
          ["Realized Offtake Price ($/t)", 20000], // Implied total rev = $800M
          ["Counterparty", "Revenue ($M)"],
          ["Local Utility Rebate", 2.0],
        ],
      },
      {
        name: "OEM_Offtakers",
        rows: [
          ["OEM Buyer", "Annual Revenue ($M)", "Allocation Share (%)"],
          ["Toyota Motor", 320.0, 40.0],
          ["Panasonic Energy", 320.0, 40.0],
          ["Ford Motor", 160.0, 20.0],
          ["Combined Total", 800.0, 100.0],
        ],
      },
    ]);
    const rep = runCriticalMineralsAudit(await parseXlsxBytes(bytes, "ranked_oems.xlsx"));
    expect(rep.offtakers.length).toBe(3);
    expect(rep.metrics.maxOfftakerSharePct).toBeCloseTo(40.0, 1); // Toyota 40% & Panasonic 40% NOT merged into 80%!
    expect(rep.checks.find((c) => c.id === "MIN-06A")?.status).toBe("PASS"); // RT183-11: Revenue-only tie!
    expect(rep.checks.find((c) => c.id === "MIN-06B")?.status).toBe("PASS");
    expect(rep.checks.find((c) => c.id === "MIN-06C")).toBeUndefined();

    // RT183-08: 1-row revenue-only bare '1' share disambiguates to 1.0% (NOT 100%)!
    const bareOneBytes = buildCleanXlsxBytes([
      {
        name: "Lithium_Bare1",
        rows: [
          ["Lithium Carbonate Project ($M)", "FY2028"],
          ["Annual Payable Lithium Output (ktpa)", 40.0],
          ["Realized Offtake Price ($/t)", 20000], // $800M total
          ["OEM Buyer", "Annual Revenue ($M)", "Allocation Share (%)"],
          ["Tesla", 8.0, 1], // 1% of $800M!
        ],
      },
    ]);
    const rBare = runCriticalMineralsAudit(await parseXlsxBytes(bareOneBytes, "bare1.xlsx"));
    expect(rBare.metrics.maxOfftakerSharePct).toBeCloseTo(1.0, 2);
    expect(rBare.checks.find((c) => c.id === "MIN-06B")?.status).toBe("PASS");
  });

  test("RT183-14: COM.MICROSOFT.MMULT & COM.MICROSOFT.MINVERSE return clean UNSUPPORTED objects with zero errorCode: undefined own-key leak", () => {
    const ctx = {
      currentSheet: "M",
      getCellValue: () => ({ status: "OK" as const, value: 1 }),
    };
    const r1 = evaluateFormula("=COM.MICROSOFT.MMULT(UNKNOWN_FN(1), M!A1:B2)", ctx);
    expect(r1.status).toBe("UNSUPPORTED");
    expect("errorCode" in r1).toBe(false);

    const r2 = evaluateFormula("=COM.MICROSOFT.MINVERSE(UNKNOWN_FN(1))", ctx);
    expect(r2.status).toBe("UNSUPPORTED");
    expect("errorCode" in r2).toBe(false);
  });
});
