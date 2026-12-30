import { describe, expect, test } from "bun:test";
import { readFileSync } from "node:fs";
import { join } from "node:path";
import {
  runExecutiveDiligenceSuite,
  runGroceryPharmacyAudit,
} from "../../packages/core/src/index.ts";
import {
  buildCleanXlsxBytes,
  exportGroceryPharmacyAuditXlsx,
  parseXlsxBytes,
} from "../../packages/xlsx/src/index.ts";

const mkWb = async (name: string, rows: Array<Array<string | number | boolean | null>>) =>
  parseXlsxBytes(buildCleanXlsxBytes([{ name, rows }]), `${name}.xlsx`);

describe("Round 87 Red-Team Regression Suite (RT87-01 .. RT87-23)", () => {
  test("RT87-01: Oracle row B1100 uses Calc-24.2-native BINOM.DIST difference instead of _xlfn.BINOM.DIST.RANGE", () => {
    const oracleSrc = readFileSync(join(process.cwd(), "tests/oracle/libreoffice_xlsx_oracle.test.ts"), "utf8");
    expect(oracleSrc).toContain('["BINOMRANGE_V97_GROC", { formula: "=BINOM.DIST(5,10,0.4,TRUE)-BINOM.DIST(2,10,0.4,TRUE)" }]');
    expect(oracleSrc).not.toContain('formula: "=BINOM.DIST.RANGE(');
  });

  test("RT87-02, RT87-07 & RT87-17: COUNT_KEYS inline scale override (no 1e12/1e18 double-scaling), standalone (M)/(B)/(K) count suffixes & explicit $ in cents/gal row", async () => {
    const rep = runGroceryPharmacyAudit({
      xlsxModel: await mkWb("Costco_Scale", [
        ["Costco Wholesale — Warehouse Club ($ in millions)"],
        ["Metric", "FY 2025"],
        ["Net sales ($M)", 249625],
        ["Membership fees ($M)", 4828],
        ["Total revenue ($M)", 254453],
        ["Paid household members (in millions)", "75M"], // RT87-02: inline M must override, not multiply 1e6*1e6
        ["Membership ARPU ($)", 4828 / 75],
        ["Retail fuel gallons sold (in billions)", "4.0B"], // RT87-02: inline B must override, not multiply 1e9*1e9
        ["Fuel margin (cents/gal)", "$0.35"], // RT87-17: explicit $ currency must NOT divide by 100!
        ["Fuel gross profit ($M)", 1400],
      ]),
    });
    expect(rep.overallStatus).toBe("PASS");
    expect(rep.failCount).toBe(0);
    expect(rep.checks.some((c) => c.accountKey === "GROC_MEMBERSHIP_ARPU_PROOF" && c.status === "PASS")).toBe(true);
    expect(rep.checks.some((c) => c.accountKey === "GROC_FUEL_GROSS_PROFIT_PROOF" && c.status === "PASS")).toBe(true);

    // RT87-07: Standalone (M) suffix on Paid members and Prescriptions filled
    const repM = runGroceryPharmacyAudit({
      xlsxModel: await mkWb("CVS_Club_M", [
        ["CVS Health & Club ($ in millions)"],
        ["Metric", "FY 2025"],
        ["Membership fees ($M)", 4828],
        ["Paid household members (M)", 76.2],
        ["Membership ARPU ($)", 4828 / 76.2],
        ["Pharmacy & Consumer Wellness revenues ($M)", 128000],
        ["Prescriptions filled (M)", 1600],
        ["Pharmacy revenue per script ($)", 80.0],
      ]),
    });
    expect(repM.overallStatus).toBe("PASS");
    expect(repM.checks.some((c) => c.accountKey === "GROC_MEMBERSHIP_ARPU_PROOF" && c.status === "PASS")).toBe(true);
    expect(repM.checks.some((c) => c.accountKey === "GROC_PHARMACY_REV_PER_SCRIPT_PROOF" && c.status === "PASS")).toBe(true);
  });

  test("RT87-03, RT87-04 & RT87-05: Couche-Tard comp revenue isolation, Net Sales non-additive (DG/Acme/HomeDepot) & Walmart GMV / Ahold ADR rescue", async () => {
    // RT87-03: Couche-Tard "Same-store merchandise revenues" must classify as COMP_SALES_PCT, NOT revenue
    const atd = runGroceryPharmacyAudit({
      xlsxModel: await mkWb("ATD_CStore", [
        ["Alimentation Couche-Tard (ATD) — Convenience Store ($ in millions)"],
        ["Metric", "FY 2025"],
        ["Merchandise and service revenues ($M)", 18000],
        ["Road transportation fuel revenues ($M)", 52000],
        ["Total revenue ($M)", 70000],
        ["Same-store merchandise revenues (%)", 0.032],
        ["Road transportation fuel volume (in billions of liters)", 50.0],
        ["Road transportation fuel gross margin (cents/liter)", 12.0],
        ["Fuel gross profit ($M)", 6000],
        ["Cost of sales ($M)", 57750],
        ["Gross profit ($M)", 12250],
        ["Gross margin (%)", 0.175], // RT87-10: 17.5% GM is healthy for 74% fuel c-store (tier 10%!)
      ]),
    });
    expect(atd.overallStatus).toBe("PASS");
    expect(atd.failCount).toBe(0);
    expect(atd.warningCount).toBe(0);
    expect(atd.checks.some((c) => c.accountKey === "GROC_REV_MIX_PROOF" && c.status === "PASS")).toBe(true);
    expect(atd.checks.some((c) => c.accountKey === "GROC_FUEL_GROSS_PROFIT_PROOF" && c.status === "PASS")).toBe(true);

    // RT87-04A: Non-grocery Acme Industrial / Home Depot with bare "Net sales" must be REJECTED (INCOMPLETE)
    const acme = runGroceryPharmacyAudit({
      xlsxModel: await mkWb("Acme_Industrial", [
        ["Acme Industrial Components Corp. ($ in millions)"],
        ["Metric", "FY 2025"],
        ["Net sales ($M)", 12000],
        ["Cost of sales ($M)", 8000],
        ["Gross profit ($M)", 4000],
        ["SG&A expense ($M)", 2200],
        ["Operating income ($M)", 1800],
      ]),
    });
    expect(acme.overallStatus).toBe("INCOMPLETE");

    // RT87-04B & RT87-06: Dollar General Consumables + Seasonal + Home products + Apparel = Net sales (no double-count!)
    const dg = runGroceryPharmacyAudit({
      xlsxModel: await mkWb("Dollar_General", [
        ["Dollar General Corporation (DG) ($ in millions)"],
        ["Metric", "FY 2025"],
        ["Consumables sales ($M)", 32000],
        ["Seasonal sales ($M)", 4200],
        ["Home products sales ($M)", 2300],
        ["Apparel sales ($M)", 1100],
        ["Net sales ($M)", 39600],
        ["Cost of goods sold ($M)", 27720],
        ["Gross profit ($M)", 11880],
        ["Gross margin (%)", 0.30],
      ]),
    });
    expect(dg.overallStatus).toBe("PASS");
    expect(dg.checks.some((c) => c.accountKey === "GROC_REV_MIX_PROOF" && c.status === "PASS")).toBe(true);

    // RT87-05 & RT87-11: Walmart with "Marketplace GMV" & "Sam's Club membership fees" is NOT rejected, AND Sam's Club data row does NOT lower Walmart's 20% GM threshold!
    const wmt = runGroceryPharmacyAudit({
      xlsxModel: await mkWb("Walmart_10K", [
        ["Walmart Inc. (WMT) — Consolidated ($ in millions)"],
        ["Metric", "FY 2025"],
        ["Net sales ($M)", 674500],
        ["Membership and other income ($M)", 6500],
        ["Total revenues ($M)", 681000],
        ["Sam's Club membership fees ($M)", 2200], // data row must NOT trigger warehouse-club 11% GM tier!
        ["Marketplace GMV ($M)", 85000],
        ["Cost of sales ($M)", 558420],
        ["Gross profit ($M)", 122580],
        ["Gross margin (%)", 0.18], // < 20.0% AMBER for consolidated Walmart!
      ]),
    });
    expect(wmt.overallStatus).toBe("WARNING");
    expect(wmt.failCount).toBe(0);
    expect(wmt.checks.some((c) => c.accountKey === "GROC_REV_MIX_PROOF" && c.status === "PASS")).toBe(true);
    expect(wmt.checks.some((c) => c.accountKey === "GROC_WATCH_LOW_GROSS_MARGIN" && c.status === "WARNING")).toBe(true);

    // RT87-05 & RT87-08: Ahold Delhaize ADR (not hotel ADR!) + EU 3-decimal Sales per store & Fuel gallons
    const ad = runGroceryPharmacyAudit({
      xlsxModel: await mkWb("Ahold_Delhaize_ADR", [
        ["Ahold Delhaize ADR — European Supermarket Retail (€ in millions)"],
        ["Metric", "FY 2025"],
        ["Ending stores (stores)", 2000],
        ["Grocery sales (€M)", 49000],
        ["Total revenue (€M)", 49000],
        ["Sales per store (€M)", "€24.500"], // RT87-08: €24.5M, NOT €24.5B!
        ["Retail fuel gallons sold (in billions)", "4.250"], // RT87-08: 4.25B, NOT 4,250B!
        ["Fuel margin (€/gal)", 0.35],
        ["Fuel gross profit (€M)", 1487.5],
      ]),
    });
    expect(ad.overallStatus).toBe("PASS");
    expect(ad.checks.some((c) => c.accountKey === "GROC_SALES_PER_STORE_PROOF" && c.status === "PASS")).toBe(true);
    expect(ad.checks.some((c) => c.accountKey === "GROC_FUEL_GROSS_PROFIT_PROOF" && c.status === "PASS")).toBe(true);
  });

  test("RT87-06, RT87-12 & RT87-13: Kroger/Target 10-K labels, Costco ex-fee Sales/Warehouse & GP/GM, and 53-week FY dual-candidate", async () => {
    // RT87-06: Kroger 10-K ("Sales", "Merchandise costs", "LIFO charge", "Operating, general and administrative", "Rent", "D&A")
    const kr = runGroceryPharmacyAudit({
      xlsxModel: await mkWb("KR_10K", [
        ["The Kroger Co. (KR) — Supermarket 10-K ($ in millions)"],
        ["Metric", "FY 2025"],
        ["Sales ($M)", 150000],
        ["Merchandise costs ($M)", 115000],
        ["LIFO charge ($M)", 150],
        ["Operating, general and administrative ($M)", 26000],
        ["Rent ($M)", 900],
        ["Depreciation and amortization ($M)", 3200],
        ["Operating profit ($M)", 4750], // 150000 - 115000 - 150 - 26000 - 900 - 3200 = 4750
        ["Operating margin (%)", 4750 / 150000],
      ]),
    });
    expect(kr.overallStatus).toBe("PASS");
    expect(kr.checks.some((c) => c.accountKey === "GROC_EBIT_BRIDGE_PROOF" && c.status === "PASS")).toBe(true);

    // RT87-06, RT87-12 & RT87-13: Costco 53-week FY with ex-fee Net Sales base + Preopening expenses + Worldwide renewal rate
    const cost = runGroceryPharmacyAudit({
      xlsxModel: await mkWb("Costco_53W", [
        ["Costco Wholesale — Warehouse Club ($ in millions)"],
        ["Metric", "FY2024 (53-week)"],
        ["Ending warehouses (warehouses)", 890],
        ["Net sales ($M)", 249625],
        ["Membership fees ($M)", 4828],
        ["Total revenue ($M)", 254453],
        ["Sales per warehouse ($M)", 249625 / 890], // ex-fee & unadjusted 53-week!
        ["Worldwide renewal rate (%)", 0.905],
        ["Merchandise costs ($M)", 222358],
        ["Gross profit ($M)", 27267], // ex-fee GP = 249625 - 222358
        ["Gross margin (%)", 27267 / 249625], // 10.92% ex-fee -> watch only < 11% check cleanly!
        ["Selling, general and administrative ($M)", 22740],
        ["Preopening expenses ($M)", 70],
        ["Operating income ($M)", 27267 + 4828 - 22740 - 70], // 9285!
      ]),
    });
    expect(cost.failCount).toBe(0);
    expect(cost.checks.some((c) => c.accountKey === "GROC_SALES_PER_STORE_PROOF" && c.status === "PASS")).toBe(true);
    expect(cost.checks.some((c) => c.accountKey === "GROC_GROSS_PROFIT_PROOF" && c.status === "PASS")).toBe(true);
    expect(cost.checks.some((c) => c.accountKey === "GROC_GROSS_MARGIN_PROOF" && c.status === "PASS")).toBe(true);
    expect(cost.checks.some((c) => c.accountKey === "GROC_EBIT_BRIDGE_PROOF" && c.status === "PASS")).toBe(true);
  });

  test("RT87-14, RT87-15, RT87-16, RT87-19, RT87-20, RT87-22 & RT87-23: Omitted OtherOpEx & sign-flip SG&A caught, additive ccy mismatch, tight pctTol, exact store tol, EBITDA<=0 negative leverage & otherRetailRevCcy export", async () => {
    // RT87-14A: Omitted Restructuring charge must FAIL EBIT bridge
    const omitOth = runGroceryPharmacyAudit({
      xlsxModel: await mkWb("Kroger_OmitRestruct", [
        ["Kroger Supermarket ($ in millions)"],
        ["Metric", "FY 2025"],
        ["Grocery sales ($M)", 100000],
        ["Total revenue ($M)", 100000],
        ["Cost of goods sold ($M)", 70000],
        ["Gross profit ($M)", 30000],
        ["SG&A expense ($M)", 20000],
        ["Restructuring charges ($M)", 500],
        ["Operating income ($M)", 10000], // forgot to deduct $500M restructuring!
      ]),
    });
    expect(omitOth.checks.some((c) => c.accountKey === "GROC_EBIT_BRIDGE_PROOF" && c.status === "FAIL")).toBe(true);

    // RT87-14B: Sign-flipped SG&A (-20B when COGS is +75B) must FAIL EBIT bridge
    const signFlip = runGroceryPharmacyAudit({
      xlsxModel: await mkWb("Kroger_SignFlip", [
        ["Kroger Supermarket ($ in millions)"],
        ["Metric", "FY 2025"],
        ["Grocery sales ($M)", 100000],
        ["Total revenue ($M)", 100000],
        ["Cost of goods sold ($M)", 75000],
        ["Gross profit ($M)", 25000],
        ["SG&A expense ($M)", -20000], // sign-flip against positive COGS!
        ["Operating income ($M)", 5000],
      ]),
    });
    expect(signFlip.checks.some((c) => c.accountKey === "GROC_EBIT_BRIDGE_PROOF" && c.status === "FAIL")).toBe(true);

    // RT87-15: Additive rows with mismatched currencies emit GROC_CURRENCY_MISMATCH
    const addCcy = runGroceryPharmacyAudit({
      xlsxModel: await mkWb("NorthAm_Grocery", [
        ["North America Supermarket ($ in millions)"],
        ["Metric", "FY 2025"],
        ["U.S. Grocery sales (USD $M)", 10000],
        ["Canada Grocery sales (CAD C$M)", 5000],
        ["Pharmacy sales (USD $M)", 2000],
        ["Total revenue (USD $M)", 17000],
      ]),
    });
    expect(addCcy.checks.some((c) => c.accountKey === "GROC_CURRENCY_MISMATCH" && c.status === "FAIL")).toBe(true);

    // RT87-16, RT87-19 & RT87-22: 1-store rollforward break, 24bps margin break, and EBITDA<=0 negative net leverage
    const tight = runGroceryPharmacyAudit({
      xlsxModel: await mkWb("Tight_Grocery", [
        ["Supermarket Chain ($ in millions)"],
        ["Metric", "FY 2025"],
        ["Beginning stores (stores)", 860],
        ["New store openings (stores)", 30],
        ["Store closures (stores)", 0],
        ["Ending stores (stores)", 891], // 1-store break MUST FAIL (tol 0.01)!
        ["Grocery sales ($M)", 270200],
        ["Total revenue ($M)", 275200], // +$5B typo -> GM shifts 24 bps
        ["Gross profit ($M)", 35200],
        ["Gross margin (%)", 35200 / 270200], // 13.03% vs 12.79% = 24 bps > 10 bps MUST FAIL!
        ["Adjusted EBITDA ($M)", -500],
        ["Total debt ($M)", 4000],
        ["Cash and cash equivalents ($M)", 1000],
        ["Net leverage (x)", -2.0], // EBITDA <= 0 with Net Debt > 0 -> N/M DOMAIN ERR!
      ]),
    });
    expect(tight.checks.some((c) => c.accountKey === "GROC_STORE_ROLLFORWARD" && c.status === "FAIL")).toBe(true);
    expect(tight.checks.some((c) => c.accountKey === "GROC_GROSS_MARGIN_PROOF" && c.status === "FAIL")).toBe(true);
    expect(tight.checks.some((c) => c.accountKey === "GROC_NET_LEVERAGE_DOMAIN_ERR" && c.status === "FAIL")).toBe(true);

    // RT87-20 & RT87-23: Single-KPI CAD fuel margin & otherRetailRevCcy in schedule/export
    const cadCstore = runGroceryPharmacyAudit({
      xlsxModel: await mkWb("CAD_CStore", [
        ["Circle K Convenience Store"],
        ["Metric", "FY 2025"],
        ["Other retail revenue (CAD C$M)", 500],
        ["Fuel margin (C$/gal)", 0.45],
      ]),
    });
    expect(cadCstore.schedule[0]?.currency).toBe("CAD");
    expect(cadCstore.schedule[0]?.otherRetailRevCcy).toBe("CAD");
    const xlsxOut = exportGroceryPharmacyAuditXlsx(cadCstore);
    expect((await parseXlsxBytes(xlsxOut, "cad.xlsx")).sheets[1]!.colCount).toBe(46);
  });

  test("RT87-09 & RT87-18: Pillar 68 Deal-Room single-typo cascade dedup (score=75 on Rev, GP+DA, COGS, BegStores) & Web Studio card wiring", async () => {
    // 1. Single Total Revenue typo (no explicit GP row) -> 1 CRITICAL root fail, score = 75 (NOT 0!)
    const drRevNoGp = runExecutiveDiligenceSuite({
      xlsxModel: await mkWb("Costco_RevTypo_NoGP", [
        ["Costco Wholesale — Warehouse Club ($ in millions)"],
        ["Metric", "FY 2025"],
        ["Ending warehouses (warehouses)", 920],
        ["Merchandise sales ($M)", 212000],
        ["Pharmacy sales ($M)", 22000],
        ["Fuel sales ($M)", 31000],
        ["Membership fee revenue ($M)", 5200],
        ["Total revenue ($M)", 290200], // +$20B single-cell typo (true = 270200)
        ["Sales per warehouse ($M)", 270200 / 920],
        ["Cost of merchandise sold ($M)", 235000],
        ["Gross margin (%)", 35200 / 270200],
        ["SG&A expense ($M)", 24700],
        ["SG&A ratio (%)", 24700 / 270200],
        ["Operating income ($M)", 10500],
        ["Operating margin (%)", 10500 / 270200],
      ]),
    });
    const pRev = drRevNoGp.pillars.find((p) => p.id === "GROCERY_PHARMACY_CLUBS")!;
    expect(pRev.score).toBe(75);

    // 2. Single GP typo with D&A & Other OpEx present -> score = 75 (NOT 42!)
    const drGpDa = runExecutiveDiligenceSuite({
      xlsxModel: await mkWb("Kroger_GPTypo_DA", [
        ["Kroger Supermarket ($ in millions)"],
        ["Metric", "FY 2025"],
        ["Grocery sales ($M)", 100000],
        ["Total revenue ($M)", 100000],
        ["Cost of goods sold ($M)", 70000],
        ["Gross profit ($M)", 33000], // +$3B typo (true = 30000)
        ["Gross margin (%)", 0.30],
        ["SG&A expense ($M)", 20000],
        ["Depreciation and amortization ($M)", 3000],
        ["Rent ($M)", 1000],
        ["Operating income ($M)", 6000],
      ]),
    });
    expect(drGpDa.pillars.find((p) => p.id === "GROCERY_PHARMACY_CLUBS")!.score).toBe(75);

    // 3. Single COGS typo -> Gross Profit + Inv Turnover + DIO deduped -> score = 75 (NOT 50!)
    const drCogs = runExecutiveDiligenceSuite({
      xlsxModel: await mkWb("Kroger_CogsTypo", [
        ["Kroger Supermarket ($ in millions)"],
        ["Metric", "FY 2025"],
        ["Grocery sales ($M)", 100000],
        ["Total revenue ($M)", 100000],
        ["Cost of goods sold ($M)", 75000], // +$5B typo (true = 70000)
        ["Gross profit ($M)", 30000],
        ["Merchandise inventory ($M)", 10000],
        ["Inventory turnover (x)", 7.0],
        ["Days inventory outstanding (days)", (10000 / 70000) * 365],
      ]),
    });
    expect(drCogs.pillars.find((p) => p.id === "GROCERY_PHARMACY_CLUBS")!.score).toBe(75);

    // 4. Single FY25 Beginning Stores typo -> Carryforward deduped from Rollforward -> score = 75 (NOT 50!)
    const drBegSt = runExecutiveDiligenceSuite({
      xlsxModel: await mkWb("Costco_BegStTypo", [
        ["Costco Wholesale — Warehouse Club ($ in millions)"],
        ["Metric", "FY 2024", "FY 2025"],
        ["Beginning warehouses (warehouses)", 860, 900], // +10 typo in FY25 Beg Stores (FY24 End = 890)
        ["New warehouse openings (warehouses)", 30, 30],
        ["Warehouse closures (warehouses)", 0, 0],
        ["Ending warehouses (warehouses)", 890, 920],
        ["Membership fee revenue ($M)", 4800, 5200],
      ]),
    });
    expect(drBegSt.pillars.find((p) => p.id === "GROCERY_PHARMACY_CLUBS")!.score).toBe(75);

    // RT87-18: Web Studio main.ts maps GROCERY/OTHER_RETAIL/PAID_MEMBERS into storeChecks and Inv Turns / DIO in 3rd card
    const mainTs = readFileSync(join(process.cwd(), "apps/web/src/main.ts"), "utf8");
    expect(mainTs).toContain("PAID_MEMBERS|RENEWAL|FUEL|PHARMACY|SCRIPT|GROCERY|OTHER_RETAIL|NET_SALES");
  });
});
