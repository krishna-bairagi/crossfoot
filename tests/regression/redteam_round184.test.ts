import { describe, expect, test } from "bun:test";
import {
  detectRowScaleOverride,
  runLngLiquefactionAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  evaluateFormula,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

describe("Round 184 Red-Team Regression Suite (Crossfoot v19.7.0 — LNG Liquefaction #72 & 2,070 Canonical Fns)", () => {
  test("RT184-01 & RT184-12: Inline '1.5 Bcf/d' & '13,500,000 tpa' convert cleanly to MTPA, and trailing text target ('90%') never overwrites actual numeric value", async () => {
    const bcfdBytes = buildCleanXlsxBytes([
      {
        name: "LNG_Bcfd",
        rows: [
          ["Port Arthur LNG Liquefaction Terminal ($M)", "FY2029"],
          ["Nameplate Liquefaction Capacity (Bcf/d)", "1.5 Bcf/d"], // ~11.407 MTPA
          ["Plant Availability (%)", 94.0, "90%"], // RT184-12: trailing "90%" target must NOT overwrite 94.0!
        ],
      },
    ]);
    const rBcf = runLngLiquefactionAudit(await parseXlsxBytes(bcfdBytes, "bcfd.xlsx"));
    expect(rBcf.metrics.nameplateCapacityMtpa).toBeCloseTo(1.5 / 0.1315, 2);
    expect(rBcf.metrics.plantAvailabilityPct).toBeCloseTo(94.0, 2);

    const tpaBytes = buildCleanXlsxBytes([
      {
        name: "LNG_Tpa",
        rows: [
          ["Sabine Pass LNG Liquefaction Terminal ($M)", "FY2029"],
          ["Nameplate Liquefaction Capacity", "13,500,000 tpa"], // 13.5 MTPA, NOT 13.5M MTPA!
          ["Plant Availability (%)", 95.0],
        ],
      },
    ]);
    const rTpa = runLngLiquefactionAudit(await parseXlsxBytes(tpaBytes, "tpa.xlsx"));
    expect(rTpa.metrics.nameplateCapacityMtpa).toBeCloseTo(13.5, 2);
  });

  test("RT184-02 & RT184-06: COM.MICROSOFT.COUNTBLANK single-pass volatile guard (randCalls=1) + LET() support, and RANK/QUARTILE return clean error objects without values:[] leak", async () => {
    const wbBytes = buildCleanXlsxBytes([
      {
        name: "M",
        rows: [
          [100, null],
          [200, ""],
          [300, 42],
          [400, { formula: "=1/0" }],
        ],
      },
    ]);
    const wb = await parseXlsxBytes(wbBytes, "rt184_cb.xlsx");
    const colToA1 = (col: number) => String.fromCharCode(64 + col);
    let randCalls = 0;
    const origRand = Math.random;
    Math.random = () => {
      randCalls++;
      return 0.25;
    };
    try {
      const ctx = {
        currentSheet: "M",
        getCellValue: (s: string, col: number, row: number) => {
          const sh = wb.sheets.find((x) => x.name.toLowerCase() === s.toLowerCase());
          const c = sh?.cells.get(`${colToA1(col)}${row}`);
          if (!c) return { status: "OK" as const, value: null };
          if (c.staleCheckStatus === "EVAL_ERROR" || c.rawType === "error") {
            return { status: "ERROR" as const, errorCode: "#DIV/0!" };
          }
          return { status: "OK" as const, value: c.evaluatedValue ?? c.cachedValue ?? null };
        },
      };

      // RT184-02: Single-pass volatile failing refs execute RAND() AT MOST ONCE!
      randCalls = 0;
      const failOff = evaluateFormula("=COM.MICROSOFT.COUNTBLANK(OFFSET(M!B1,IF(RAND()<0.5,-100,-100),0))", ctx);
      expect(failOff).toEqual({ status: "ERROR", errorCode: "#REF!" });
      expect(randCalls).toBe(1);

      randCalls = 0;
      const failDiv = evaluateFormula("=COM.MICROSOFT.COUNTBLANK(IF(RAND()<0.5,1/0,2/0))", ctx);
      expect(failDiv).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });
      expect(randCalls).toBe(1);

      // LET() binding a range works cleanly (B1=null, B2="", B3=42, B4=#DIV/0! -> 2 blanks!)
      expect(evaluateFormula("=COM.MICROSOFT.COUNTBLANK(LET(r,M!B1:B4,r))", ctx)).toEqual({ status: "OK", value: 2 });

      // RT184-06: COM.MICROSOFT.RANK & COM.MICROSOFT.QUARTILE return clean error objects (no values: [] leak!)
      const rkErr = evaluateFormula("=COM.MICROSOFT.RANK(500,M!B4:B4,0)", ctx);
      expect(rkErr).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });
      expect("values" in rkErr).toBe(false);

      const qErr = evaluateFormula("=COM.MICROSOFT.QUARTILE(M!B4:B4,1)", ctx);
      expect(qErr).toEqual({ status: "ERROR", errorCode: "#DIV/0!" });
      expect("values" in qErr).toBe(false);
    } finally {
      Math.random = origRand;
    }
  });

  test("RT184-03, RT184-04, RT184-07 & RT184-11: Non-USD JPY FSRU skips USD $1,400/tpa benchmark, Henry Hub pass-through CFADS reconciles, standalone Contingency Reserve ignored & decimal.ts JPY/KRW overrides", async () => {
    expect(detectRowScaleOverride("Unit Liquefaction CapEx (JPY/tpa)")).toBe(1n);
    expect(detectRowScaleOverride("Fixed Liquefaction Fee (JPY/MMBtu)")).toBe(1n);
    expect(detectRowScaleOverride("Unit Liquefaction CapEx (KRW/tpa)")).toBe(1n);

    // RT184-03: JPY FSRU model does NOT false-fail LNG-02C on USD $1,400/tpa ceiling!
    const jpyBytes = buildCleanXlsxBytes([
      {
        name: "Japan_FSRU",
        rows: [
          ["Japan FSRU LNG Terminal (JPY M)", "FY2029"],
          ["Nameplate Regasification Capacity (MTPA)", 5.0],
          ["Total Project CapEx (JPY M)", 60_000], // 12,000 JPY/tpa (~$80/tpa!)
          ["FSRU Availability (%)", 96.0],
        ],
      },
    ]);
    const rJpy = runLngLiquefactionAudit(await parseXlsxBytes(jpyBytes, "japan_fsru.xlsx"));
    expect(rJpy.currency).toBe("JPY");
    expect(rJpy.checks.find((c) => c.id === "LNG-02C")).toBeUndefined();
    expect(rJpy.warnings.some((w) => w.includes("JPY"))).toBe(true);
    expect(rJpy.overallStatus).toBe("PASS");

    // RT184-04 + RT184-07: Henry Hub feedgas pass-through CFADS reconciles to Fixed Toll − O&M & Contingency Reserve excluded from ownersIdcCapex!
    const hhBytes = buildCleanXlsxBytes([
      {
        name: "US_LNG",
        rows: [
          ["Corpus Christi LNG Liquefaction Terminal ($M)", "FY2029"],
          ["EPC LSTK CapEx ($M)", 8000],
          ["Pipeline & Marine Jetty CapEx ($M)", 2000],
          ["Total Project CapEx ($M)", 10000],
          ["Contingency Reserve ($M)", 500], // RT184-07: must NOT break LNG-02A!
          ["Annual Fixed Liquefaction Toll Revenue ($M)", 1163.25],
          ["Total Terminal Revenue ($M)", 2500.0], // Includes 115% Henry Hub feedgas pass-through!
          ["Annual O&M Expense ($M)", 300.0],
          ["Project CFADS ($M)", 863.25], // 1163.25 - 300.0 = 863.25!
        ],
      },
    ]);
    const rHh = runLngLiquefactionAudit(await parseXlsxBytes(hhBytes, "hh_passthrough.xlsx"));
    expect(rHh.checks.find((c) => c.id === "LNG-02A")?.status).toBe("PASS");
    expect(rHh.checks.find((c) => c.id === "LNG-03B")?.status).toBe("PASS");
  });

  test("RT184-05, RT184-08, RT184-09 & RT184-10: Non-LNG Exclusions (Crude Oil Pipeline / LNG Carrier Fleet), LNG-04A SPA Coverage Tie, Derived IG Buyer Rating Share & Revenue-Only LNG-06A", async () => {
    // RT184-05: Crude Oil Pipeline & LNG Carrier Shipping Fleet must return INCOMPLETE!
    const oilPipeWb = await parseXlsxBytes(
      buildCleanXlsxBytes([{ name: "OilPipe", rows: [["Midstream Crude Oil Pipeline ($M)", "FY29"], ["Annual Throughput (MTPA)", 10], ["Fixed Tariff ($/MMBtu)", 1.5], ["Project DSCR (x)", 1.8]] }]),
      "oil_pipe.xlsx",
    );
    expect(runLngLiquefactionAudit(oilPipeWb).overallStatus).toBe("INCOMPLETE");

    const shipFleetWb = await parseXlsxBytes(
      buildCleanXlsxBytes([{ name: "Ships", rows: [["LNG Carrier Shipping Fleet ($M)", "FY29"], ["LNG Transport Volume (MTPA)", 5], ["Charter Rate ($/MMBtu)", 1.2], ["Project DSCR (x)", 1.6]] }]),
      "lng_ships.xlsx",
    );
    expect(runLngLiquefactionAudit(shipFleetWb).overallStatus).toBe("INCOMPLETE");

    // RT184-08 + RT184-09 + RT184-10: Contradicting SPA Coverage % caught by LNG-04A, sub-IG buyer ratings trigger LNG-04C FAIL, and revenue-only SPA schedule gap caught by LNG-06A!
    const auditBytes = buildCleanXlsxBytes([
      {
        name: "LNG_Checks",
        rows: [
          ["Plaquemines LNG Liquefaction Terminal ($M)", "FY2029"],
          ["Nameplate Liquefaction Capacity (MTPA)", 10.0],
          ["Contracted Long-Term SPA Volume (MTPA)", 8.5], // 85% implied
          ["Contracted SPA Coverage (%)", 40.0], // 45-pp contradiction -> LNG-04A FAIL!
          ["Annual Fixed Liquefaction Toll Revenue ($M)", 1034.0],
        ],
      },
      {
        name: "SPA_Buyers",
        rows: [
          ["SPA Buyer", "Credit Rating", "Annual Toll Revenue ($M)"],
          ["Junk Buyer A", "B+", 400.0],
          ["Junk Buyer B", "BB-", 300.0], // Sum = $700M vs $1,034M -> LNG-06A FAIL, 0% IG -> LNG-04C FAIL!
        ],
      },
    ]);
    const rAud = runLngLiquefactionAudit(await parseXlsxBytes(auditBytes, "lng_aud.xlsx"));
    expect(rAud.checks.find((c) => c.id === "LNG-04A")?.status).toBe("FAIL");
    expect(rAud.checks.find((c) => c.id === "LNG-04C")?.status).toBe("FAIL");
    expect(rAud.metrics.igOfftakerSharePct).toBeCloseTo(0, 1);
    expect(rAud.checks.find((c) => c.id === "LNG-06A")?.status).toBe("FAIL");
  });
});
