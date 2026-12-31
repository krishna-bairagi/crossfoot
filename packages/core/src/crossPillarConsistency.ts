/**
 * Crossfoot v12.3.0 (100-Pillar IC Deal-Room [100×1%=100% EXACT!!] · 1,360 Canonical Functions!)
 * Platform Super-Engine: Institutional Cross-Pillar Financial Consistency & Contradiction Engine
 *
 * Automatically harvests normalized period-level financial facts from active Deal-Room engines
 * (Valuation EV/DCF, LBO Debt Schedule, ASC 230 Cash Flow, ASC 280 Segments, and 60 institutional Sector Engines)
 * and detects:
 *  1. XPILLAR_CURRENCY_SCALE_TIE — Conflicting reporting currencies (USD vs EUR/GBP/CAD) & 1,000× / 1,000,000× unit-scale drift across tabs
 *  2. XPILLAR_REVENUE_TIE        — Total Revenue contradictions across active pillars for the same fiscal period
 *  3. XPILLAR_GROSS_PROFIT_TIE   — Gross Profit & Gross Margin % contradictions across active pillars
 *  4. XPILLAR_OP_INCOME_TIE      — Operating Income (EBIT) contradictions across active pillars
 *  5. XPILLAR_EBITDA_TIE         — Adj. EBITDA & EBITDA Margin % contradictions across Valuation & Sector pillars
 *  6. XPILLAR_FCF_TIE            — Operating Cash Flow, CapEx & Free Cash Flow contradictions across ASC 230 & Sector pillars
 *  7. XPILLAR_DEBT_CASH_TIE      — Total Debt, Unrestricted Cash & Net Debt contradictions across EV Bridge, Debt Schedule, ASC 230 & Sector pillars
 *  8. XPILLAR_LEVERAGE_COV_TIE   — Interest Expense, Net Leverage (Net Debt / EBITDA) & Interest Coverage contradictions across active pillars
 */

import type { EngagementMetadata } from "./types.ts";

export type CrossPillarCheckKind =
  | "XPILLAR_CURRENCY_SCALE_TIE"
  | "XPILLAR_REVENUE_TIE"
  | "XPILLAR_GROSS_PROFIT_TIE"
  | "XPILLAR_OP_INCOME_TIE"
  | "XPILLAR_EBITDA_TIE"
  | "XPILLAR_FCF_TIE"
  | "XPILLAR_DEBT_CASH_TIE"
  | "XPILLAR_LEVERAGE_COV_TIE";

export interface CrossPillarRef {
  sheet: string;
  address: string;
  label?: string;
}

export type PeriodBasis = "ACTUAL" | "ESTIMATE" | "UNSPECIFIED";

export interface CrossPillarSnapshot {
  pillarId: string;
  pillarName: string;
  period: string;
  normPeriod: string;
  periodBasis: PeriodBasis;
  currency: string;
  metricCurrencies?: Partial<Record<string, string>>;
  totalRevenue?: number;
  grossProfit?: number;
  grossMarginPct?: number;
  operatingIncome?: number;
  adjEbitda?: number;
  adjEbitdaMarginPct?: number;
  operatingCashFlow?: number;
  capex?: number;
  freeCashFlow?: number;
  totalDebt?: number;
  cash?: number;
  netDebt?: number;
  interestExpense?: number;
  netLeverageX?: number;
  interestCoverageX?: number;
}

export interface CrossPillarCheck {
  id: string;
  kind: CrossPillarCheckKind;
  status: "PASS" | "WARNING" | "FAIL";
  severity: "CRITICAL" | "HIGH" | "MEDIUM" | "INFO";
  period: string;
  metricName: string;
  currency: string;
  unit: "MONEY" | "PCT" | "RATIO" | "TEXT";
  pillarA: string;
  pillarB: string;
  valueA?: number | string;
  valueB?: number | string;
  variance?: number;
  scaleDriftFactor?: number;
  title: string;
  detail: string;
  refs: CrossPillarRef[];
}

export interface CrossPillarConsistencyReport {
  sourceName: string;
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  activePillarsHarvested: number;
  comparableMetricPairs: number;
  passCount: number;
  warningCount: number;
  failCount: number;
  scaleDriftCount: number;
  currencyConflictCount: number;
  snapshots: CrossPillarSnapshot[];
  checks: CrossPillarCheck[];
  warnings: string[];
}

export interface CrossPillarOptions {
  materiality?: number;
}

function parseCrossPeriod(raw: string | undefined): { normPeriod: string; basis: PeriodBasis } {
  if (!raw) return { normPeriod: "", basis: "UNSPECIFIED" };
  const s = raw.trim().toUpperCase().replace(/\s+/g, " ");
  let basis: PeriodBasis = "UNSPECIFIED";
  if (/[A]\s*$/.test(s) && /\d/.test(s)) basis = "ACTUAL";
  else if (/[EFP]\s*$/.test(s) && /\d/.test(s)) basis = "ESTIMATE";

  // RT113-13: Handle Q1 2025, 1Q25, 4Q 2024, FY25 Q1, 2025Q1, H1 2025, 1H25, FY 2025
  const q1 = s.match(/^Q([1-4])\s*['’]?(?:FY\s*)?(\d{2,4})[AEFP]?$/);
  if (q1) {
    const yr = Number(q1[2]) < 100 ? 2000 + Number(q1[2]) : Number(q1[2]);
    return { normPeriod: `Q${q1[1]} ${yr}`, basis };
  }
  const qNumFirst = s.match(/^([1-4])Q\s*['’]?(?:FY\s*)?(\d{2,4})[AEFP]?$/);
  if (qNumFirst) {
    const yr = Number(qNumFirst[2]) < 100 ? 2000 + Number(qNumFirst[2]) : Number(qNumFirst[2]);
    return { normPeriod: `Q${qNumFirst[1]} ${yr}`, basis };
  }
  const q2 = s.match(/^(?:FY\s*)?['’]?(\d{2,4})\s*Q([1-4])[AEFP]?$/);
  if (q2) {
    const yr = Number(q2[1]) < 100 ? 2000 + Number(q2[1]) : Number(q2[1]);
    return { normPeriod: `Q${q2[2]} ${yr}`, basis };
  }
  const h1 = s.match(/^(?:([12])H|H([12]))\s*['’]?(?:FY\s*)?(\d{2,4})[AEFP]?$/);
  if (h1) {
    const yr = Number(h1[3]) < 100 ? 2000 + Number(h1[3]) : Number(h1[3]);
    return { normPeriod: `H${h1[1] ?? h1[2]} ${yr}`, basis };
  }
  const fy = s.match(/^(?:FY|CY)?\s*['’]?(\d{2,4})[AEFP]?$/);
  if (fy) {
    const yr = Number(fy[1]) < 100 ? 2000 + Number(fy[1]) : Number(fy[1]);
    if (yr >= 1990 && yr <= 2100) return { normPeriod: `FY ${yr}`, basis };
  }
  return { normPeriod: s.replace(/[AEFP]$/, "").trim(), basis };
}

export function formatCrossPillarCurrencySymbol(ccy: string): string {
  const c = (ccy || "USD").toUpperCase();
  if (c === "USD") return "$";
  if (c === "EUR") return "€";
  if (c === "GBP") return "£";
  if (c === "JPY") return "¥";
  if (c === "CAD") return "C$";
  if (c === "AUD") return "A$";
  if (c === "CHF") return "CHF ";
  if (c === "HKD") return "HK$";
  if (c === "INR") return "₹";
  return `${c} `;
}

export function formatCrossPillarMoney(val: number, ccy = "USD"): string {
  const sym = formatCrossPillarCurrencySymbol(ccy);
  const abs = Math.abs(val);
  const sign = val < 0 ? "-" : "";
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e4) return `${sign}${sym}${(abs / 1e3).toFixed(1)}K`;
  return `${sign}${sym}${abs.toLocaleString("en-US", { minimumFractionDigits: 2, maximumFractionDigits: 2 })}`;
}

function finiteNum(v: unknown): number | undefined {
  return typeof v === "number" && Number.isFinite(v) ? v : undefined;
}

/** RT113-12: Convert percentage unconditionally according to the source module's declared unit contract (so -1.5 = -150% converts to -150.0, not -1.5!). */
function pctToPoints(v: number | undefined, storedAsDecimal: boolean): number | undefined {
  if (v === undefined) return undefined;
  return storedAsDecimal ? v * 100 : v;
}

interface GenericAuditBag {
  sourceName?: string;
  valuation?: {
    overallStatus?: string;
    periodEvaluated?: string;
    currency?: string;
    evBridge?: Array<{ label: string; value: number }>;
    multiples?: Array<{ name: string; denominatorValue?: number }>;
  };
  debtSchedule?: {
    overallStatus?: string;
    periodEvaluated?: string;
    currency?: string;
    metrics?: {
      totalEndingDebt?: number;
      totalInterestExpense?: number;
    };
  };
  cashFlowAudit?: {
    overallStatus?: string;
    currency?: string;
    schedule?: Array<{
      period?: string;
      cfo?: number;
      operatingCashFlow?: number;
      capex?: number;
      reportedFcf?: number;
      computedFcf?: number;
      freeCashFlow?: number;
      fcf?: number;
      endUnrestrictedCash?: number;
      endCash?: number;
    }>;
  };
  segmentAudit?: {
    overallStatus?: string;
    currency?: string;
    metrics?: {
      consolidatedRevenue?: number;
      consolidatedProfit?: number;
    };
    segments?: Array<{ period?: string }>;
  };
  [key: string]: unknown;
}

const SECTOR_PILLAR_META: Array<[string, string, string, boolean]> = [
  ["reitAudit", "REIT_NAREIT_FFO", "NAREIT / EPRA REIT", true],
  ["bankAudit", "BANK_BASEL3_CAPITAL", "Basel III Bank Capital", true],
  ["airlineAudit", "AIRLINE_FLEET_ECONOMICS", "DOT / IATA Aviation", true],
  ["telecomAudit", "TELECOM_SUBSCRIBER_ECONOMICS", "FCC / IFRS Telecom", true],
  ["retailAudit", "RETAIL_HOSPITALITY_UNIT_ECON", "Retail & Hospitality", true],
  ["utilityAudit", "UTILITY_RATE_BASE", "FERC Regulated Utilities", true],
  ["pharmaAudit", "PHARMA_PIPELINE_ECON", "Pharma & Biotech", true],
  ["semiAudit", "SEMICONDUCTOR_AI_INFRA", "Semiconductors & AI Infra", true],
  ["autoAudit", "AUTO_EV_OEM_ECON", "Auto & EV OEMs", true],
  ["defenseAudit", "DEFENSE_AERO_CONTRACTS", "Defense & Aerospace", true],
  ["logisticsAudit", "SHIPPING_LOGISTICS", "Shipping & Logistics", true],
  ["paymentsAudit", "PAYMENTS_FINTECH", "Payments & FinTech", true],
  ["mediaAudit", "MEDIA_ADTECH", "Media, Streaming & AdTech", true],
  ["healthcareAudit", "HEALTHCARE_HOSPITAL_PAYER", "Healthcare & Payers", true],
  ["agriCpgAudit", "AGRI_CPG_ECON", "Agri & Consumer CPG", true],
  ["industrialAudit", "INDUSTRIAL_EQUIP_MRO", "Industrial Equip & MRO", true],
  ["wealthAudit", "WEALTH_BROKERAGE", "Wealth & Brokerage", true],
  ["chemAudit", "CHEM_REFINING_MATERIALS", "Chemicals & Refining", true],
  ["marketplaceAudit", "MARKETPLACE_GIG_ECON", "Marketplaces & Gig", true],
  ["entertainmentAudit", "SPORTS_ENTERTAINMENT_VENUE", "Live Entertainment & Venues", true],
  ["consultingAudit", "STAFFING_CONSULTING_PRO", "Consulting & Staffing", true],
  ["wasteAudit", "WASTE_ENV_CIRCULAR", "Waste & Circular Recycling", true],
  ["edtechAudit", "EDTECH_HIGHER_ED", "EdTech & Higher Ed", true],
  ["cloudAudit", "CLOUD_CYBER_AI", "Cloud & AI Infrastructure", true],
  ["lendingAudit", "CONSUMER_LENDING_BNPL", "Consumer Lending & BNPL", true],
  ["dataCenterAudit", "DATA_CENTER_DIGITAL_INFRA", "Data Centers & Digital Infra", true],
  ["privateCreditAudit", "PRIVATE_CREDIT_BDC", "Private Credit & BDC", true],
  ["cleanEnergyAudit", "CLEAN_ENERGY_RENEWABLES", "Clean Energy & Renewables", true],
  ["lifeSciencesAudit", "LIFE_SCIENCES_CRO_CDMO", "Life Sciences CRO / CDMO", true],
  ["equipmentLessorAudit", "EQUIPMENT_LESSOR_FLEET", "Equipment Lessors & Fleet", true],
  ["packagingAudit", "PACKAGING_PAPER_CONTAINERS", "Packaging & Containers", true],
  ["homebuilderAudit", "HOMEBUILDER_RESIDENTIAL", "Homebuilders & Residential", true],
  ["luxuryApparelAudit", "LUXURY_APPAREL_BRANDS", "Luxury & Apparel Brands", true],
  ["restaurantQsrAudit", "RESTAURANT_QSR_FRANCHISE", "Restaurants & QSR", true],
  ["groceryPharmacyAudit", "GROCERY_PHARMACY_CLUBS", "Grocery & Pharmacy", true],
  ["autoDealershipAudit", "AUTO_DEALERSHIPS_AFTERMARKET", "Auto Dealerships", true],
  ["infoServicesRatingsAudit", "INFO_SERVICES_RATINGS", "Info Services & Ratings", true],
  ["exchangesMarketInfraAudit", "EXCHANGES_MARKET_INFRA", "Exchanges & Market Infra", true],
  ["medtechDevicesAudit", "MEDTECH_DEVICES_DIAG", "MedTech & Surgical Devices", true],
  ["epcConstructionAudit", "EPC_CONSTRUCTION_AGGREGATES", "EPC & Aggregates", true],
  ["insuranceBrokerAudit", "INSURANCE_BROKERS_MGA", "Insurance Brokers & MGA", true],
  ["transportInfraAudit", "AIRPORTS_TOLLROADS_INFRA", "Airports & Toll Roads", true],
  ["miningMetalsAudit", "MINING_METALS_ROYALTIES", "Mining & Metals", true],
  ["distributionAudit", "SPECIALTY_DISTRIBUTION_WHOLESALE", "Specialty Distribution", false],
  ["lifeAnnuityAudit", "LIFE_ANNUITY_REINSURANCE", "Life & Annuity Reinsurance", false],
  ["timberForestryAudit", "TIMBER_FORESTRY_REITS", "Timberland & Forestry", false],
  ["ofsDrillingAudit", "OILFIELD_SERVICES_DRILLING", "Oilfield Services & Drilling", false],
  ["storageReitAudit", "SELF_STORAGE_COLD_REITS", "Self-Storage & Cold REITs", false],
  ["homeImpAudit", "HOME_IMPROVEMENT_HARDLINES", "Home Improvement Retail", false],
  ["aeroMroAudit", "AEROSPACE_MRO_ENGINES", "Aerospace MRO & Engines", false],
  ["indGasAudit", "SPECIALTY_CHEMICALS_GASES", "Industrial Gases & Materials", false],
  ["ticAudit", "TIC_INSPECTION_LABS", "TIC & Inspection Labs", false],
  ["bldgSysAudit", "BUILDING_SYSTEMS_HVAC", "Building Systems & HVAC", false],
  ["waterAudit", "WATER_UTILITIES_TREATMENT", "Water Utilities & Treatment", false],
  ["spaceAudit", "SPACE_SATELLITES_GEOSPATIAL", "Space & Satellites", false],
  ["cyberAudit", "CYBERSECURITY_OBSERVABILITY", "Cybersecurity & Observability", false],
  ["hospAudit", "HOSPITALITY_CRUISE_RESORTS", "Hotels, Cruise & Casinos", false],
  ["railAudit", "RAILCAR_INTERMODAL_TERMINALS", "Railcar, Intermodal & Ports", false],
  ["diagAudit", "CLINICAL_DIAGNOSTICS_LABS", "Clinical Diagnostics & Labs", false],
  ["nucAudit", "NUCLEAR_POWER_STORAGE", "Nuclear, Uranium & Grid BESS", false],
];

function pickNumWithCcy(
  obj: Record<string, unknown>,
  keys: string[],
): { val?: number; ccy?: string } {
  for (const k of keys) {
    const v = finiteNum(obj[k]);
    if (v !== undefined) {
      const ccyRaw = obj[`${k}Ccy`];
      const ccy = typeof ccyRaw === "string" && ccyRaw.trim() ? ccyRaw.trim().toUpperCase() : undefined;
      return { val: v, ccy };
    }
  }
  return {};
}

function harvestSnapshots(bag: GenericAuditBag): CrossPillarSnapshot[] {
  const snapshots: CrossPillarSnapshot[] = [];
  const seenKey = new Set<string>();
  const pushSnap = (s: CrossPillarSnapshot) => {
    // RT113-14: Include ALL harvested metrics (including interestExpense, capex, grossMarginPct, adjEbitdaMarginPct) in hasAnyMetric!
    const hasAnyMetric =
      s.totalRevenue !== undefined ||
      s.grossProfit !== undefined ||
      s.grossMarginPct !== undefined ||
      s.operatingIncome !== undefined ||
      s.adjEbitda !== undefined ||
      s.adjEbitdaMarginPct !== undefined ||
      s.operatingCashFlow !== undefined ||
      s.capex !== undefined ||
      s.freeCashFlow !== undefined ||
      s.totalDebt !== undefined ||
      s.cash !== undefined ||
      s.netDebt !== undefined ||
      s.interestExpense !== undefined ||
      s.netLeverageX !== undefined ||
      s.interestCoverageX !== undefined;
    if (!hasAnyMetric || !s.normPeriod) return;
    const dedupKey = `${s.pillarId}|${s.normPeriod}`;
    if (seenKey.has(dedupKey)) return;
    seenKey.add(dedupKey);
    snapshots.push(s);
  };

  // 1. Valuation & EV/DCF Pillar (RT113-02 & RT113-11: exclude Restricted Cash, support LT/ST debt fallback, read denominatorValue!)
  if (bag.valuation && bag.valuation.overallStatus !== "INCOMPLETE") {
    const v = bag.valuation;
    const p = v.periodEvaluated || "";
    const { normPeriod, basis } = parseCrossPeriod(p);
    let totalDebt: number | undefined;
    let summedComponentDebt = 0;
    let hasComponentDebt = false;
    let cash: number | undefined;
    for (const line of v.evBridge ?? []) {
      const low = line.label.toLowerCase();
      if (/\btotal\s+debt\b|\bgross\s+debt\b/i.test(low)) {
        totalDebt = Math.abs(line.value);
      } else if (/\b(?:long-?term|short-?term|current\s+portion\s+of)\s+debt\b/i.test(low)) {
        summedComponentDebt += Math.abs(line.value);
        hasComponentDebt = true;
      } else if (/\bcash\b/i.test(low) && !/\brestricted\b/i.test(low.replace(/\bunrestricted\b/gi, ""))) {
        cash = Math.abs(line.value);
      }
    }
    if (totalDebt === undefined && hasComponentDebt) totalDebt = summedComponentDebt;
    let totalRevenue: number | undefined;
    let adjEbitda: number | undefined;
    let operatingIncome: number | undefined;
    for (const m of v.multiples ?? []) {
      const low = m.name.toLowerCase();
      if (m.denominatorValue !== undefined && Number.isFinite(m.denominatorValue)) {
        if (/\bev\s*\/\s*rev/i.test(low)) totalRevenue = m.denominatorValue;
        else if (/\bev\s*\/\s*(?:adj\.?\s*)?ebitda/i.test(low)) adjEbitda = m.denominatorValue;
        else if (/\bev\s*\/\s*ebit\b/i.test(low)) operatingIncome = m.denominatorValue;
      }
    }
    const netDebt = totalDebt !== undefined && cash !== undefined ? totalDebt - cash : undefined;
    pushSnap({
      pillarId: "VALUATION_DCF",
      pillarName: "DCF & EV Valuation",
      period: p,
      normPeriod,
      periodBasis: basis,
      currency: (v.currency || "USD").toUpperCase(),
      totalRevenue,
      operatingIncome,
      adjEbitda,
      totalDebt,
      cash,
      netDebt,
    });
  }

  // 2. LBO & Multi-Tranche Debt Schedule Pillar (RT113-02: aligned to real DebtScheduleSummaryMetrics fields!)
  if (bag.debtSchedule && bag.debtSchedule.overallStatus !== "INCOMPLETE") {
    const d = bag.debtSchedule;
    const p = d.periodEvaluated || "";
    const { normPeriod, basis } = parseCrossPeriod(p);
    const m = d.metrics ?? {};
    pushSnap({
      pillarId: "DEBT_SCHEDULE",
      pillarName: "LBO & Debt Schedule",
      period: p,
      normPeriod,
      periodBasis: basis,
      currency: (d.currency || "USD").toUpperCase(),
      totalDebt: finiteNum(m.totalEndingDebt),
      interestExpense: finiteNum(m.totalInterestExpense),
    });
  }

  // 3. ASC 230 Cash Flow Pillar (RT113-02: map reportedFcf ?? computedFcf AND endUnrestrictedCash ?? endCash!)
  if (bag.cashFlowAudit && bag.cashFlowAudit.overallStatus !== "INCOMPLETE") {
    const cf = bag.cashFlowAudit;
    const ccy = (cf.currency || "USD").toUpperCase();
    for (const row of cf.schedule ?? []) {
      const p = row.period || "";
      const { normPeriod, basis } = parseCrossPeriod(p);
      pushSnap({
        pillarId: "CASHFLOW_ASC230",
        pillarName: "ASC 230 Cash Flow",
        period: p,
        normPeriod,
        periodBasis: basis,
        currency: ccy,
        operatingCashFlow: finiteNum(row.operatingCashFlow ?? row.cfo),
        capex: row.capex !== undefined && Number.isFinite(row.capex) ? Math.abs(row.capex) : undefined,
        freeCashFlow: finiteNum(row.reportedFcf ?? row.computedFcf ?? row.freeCashFlow ?? row.fcf),
        cash: finiteNum(row.endUnrestrictedCash ?? row.endCash),
      });
    }
  }

  // 4. All Institutional Sector Pillars (RT113-05: complete real-world aliases, per-metric *Ccy, NO EBITA->EBITDA or Non-GAAP->GAAP conflation!)
  const observedPeriods = new Set<string>();
  for (const [propKey, pillarId, pillarName, pctDecimal] of SECTOR_PILLAR_META) {
    const rep = bag[propKey] as Record<string, unknown> | undefined;
    if (!rep || rep.overallStatus === "INCOMPLETE") continue;
    const metrics = (rep.metrics as Record<string, unknown> | undefined) ?? {};
    const sched = Array.isArray(rep.schedule) ? (rep.schedule as Array<Record<string, unknown>>) : [];
    const fallbackCcy = String(metrics.currency ?? rep.currency ?? "USD").toUpperCase();

    for (const row of sched) {
      const p = String(row.period ?? "");
      const { normPeriod, basis } = parseCrossPeriod(p);
      if (!normPeriod) continue;
      observedPeriods.add(normPeriod);
      const ccy = String(row.currency ?? fallbackCcy).toUpperCase();
      const mc: Partial<Record<string, string>> = {};
      const bindCcy = (field: string, c?: string) => {
        if (c) mc[field] = c;
      };

      const rev = pickNumWithCcy(row, [
        "totalRevenue",
        "totalNetRevenue",
        "totalNetSales",
        "netSales",
        "netRevenue",
        "grossRevenue",
        "totalAutoRev",
        "totalNetRev",
        "netProcRev",
        "totalDcRev",
        "revenue",
        "totalRev",
      ]);
      const gp = pickNumWithCcy(row, ["grossProfit", "nonGaapGrossProfit"]);
      const gmRaw = pickNumWithCcy(row, ["grossMarginPct", "nonGaapGrossMarginPct"]).val;
      const ebit = pickNumWithCcy(row, ["operatingIncome", "ebit", "opIncome", "adjOperatingIncome"]);
      const ebitda = pickNumWithCcy(row, ["adjEbitda", "ebitda", "adjPropertyEbitda", "fourWallEbitda"]);
      const ebitdaMgnRaw = pickNumWithCcy(row, ["adjEbitdaMarginPct", "ebitdaMarginPct", "adjPropertyEbitdaMarginPct"]).val;
      const cfo = pickNumWithCcy(row, ["operatingCashFlow", "cfo", "ocf"]);
      const capex = pickNumWithCcy(row, ["totalCapex", "capex", "grossCapex", "totalGrossCapex"]);
      const fcf = pickNumWithCcy(row, ["freeCashFlow", "fcf", "fcfFcad", "holdcoFcf"]);
      const debt = pickNumWithCcy(row, ["totalDebt", "grossDebt"]);
      const cash = pickNumWithCcy(row, ["unrestrictedCash", "corporateCash", "cash", "cashEquiv", "cashAndEquivalents"]);
      const netDebt = pickNumWithCcy(row, ["netDebt"]);
      const intExp = pickNumWithCcy(row, ["interestExpense", "cashInterestExpense"]);
      const lev = pickNumWithCcy(row, ["netDebtToEbitda", "netLeverageX", "netLeverage"]).val;
      const icov = pickNumWithCcy(row, ["interestCoverage", "interestCoverageX"]).val;

      bindCcy("totalRevenue", rev.ccy);
      bindCcy("grossProfit", gp.ccy);
      bindCcy("operatingIncome", ebit.ccy);
      bindCcy("adjEbitda", ebitda.ccy);
      bindCcy("operatingCashFlow", cfo.ccy);
      bindCcy("capex", capex.ccy);
      bindCcy("freeCashFlow", fcf.ccy);
      bindCcy("totalDebt", debt.ccy);
      bindCcy("cash", cash.ccy);
      bindCcy("netDebt", netDebt.ccy);
      bindCcy("interestExpense", intExp.ccy);

      pushSnap({
        pillarId,
        pillarName,
        period: p,
        normPeriod,
        periodBasis: basis,
        currency: ccy,
        metricCurrencies: Object.keys(mc).length > 0 ? mc : undefined,
        totalRevenue: rev.val,
        grossProfit: gp.val,
        grossMarginPct: pctToPoints(gmRaw, pctDecimal),
        operatingIncome: ebit.val,
        adjEbitda: ebitda.val,
        adjEbitdaMarginPct: pctToPoints(ebitdaMgnRaw, pctDecimal),
        operatingCashFlow: cfo.val,
        capex: capex.val !== undefined ? Math.abs(capex.val) : undefined,
        freeCashFlow: fcf.val,
        totalDebt: debt.val,
        cash: cash.val,
        netDebt: netDebt.val,
        interestExpense: intExp.val !== undefined ? Math.abs(intExp.val) : undefined,
        netLeverageX: lev,
        interestCoverageX: icov,
      });
    }
  }

  // 5. ASC 280 Segment Reporting Pillar (RT113-02: read metrics.consolidatedRevenue & consolidatedProfit aligned to SegmentAuditReport!)
  if (bag.segmentAudit && bag.segmentAudit.overallStatus !== "INCOMPLETE") {
    const sg = bag.segmentAudit;
    const segPeriodRaw =
      sg.segments?.find((x) => x.period)?.period ??
      bag.valuation?.periodEvaluated ??
      [...observedPeriods].sort().pop() ??
      "";
    const { normPeriod, basis } = parseCrossPeriod(segPeriodRaw);
    if (normPeriod && sg.metrics) {
      pushSnap({
        pillarId: "SEGMENT_ASC280",
        pillarName: "ASC 280 Segments",
        period: segPeriodRaw,
        normPeriod,
        periodBasis: basis,
        currency: (sg.currency || "USD").toUpperCase(),
        totalRevenue: finiteNum(sg.metrics.consolidatedRevenue),
        operatingIncome: finiteNum(sg.metrics.consolidatedProfit),
      });
    }
  }

  return snapshots;
}

function detectScaleDriftFactor(a: number, b: number): number | undefined {
  const absA = Math.abs(a);
  const absB = Math.abs(b);
  if (absA <= 1e-6 || absB <= 1e-6) return undefined;
  const ratio = Math.max(absA, absB) / Math.min(absA, absB);
  for (const factor of [1e3, 1e6, 1e9]) {
    if (Math.abs(ratio - factor) / factor <= 0.05) return factor;
  }
  return undefined;
}

/**
 * Execute Institutional Cross-Pillar Financial Consistency & Contradiction Audit across active Deal-Room pillars!
 */
export function runCrossPillarConsistencyAudit(
  dealRoomReport: GenericAuditBag,
  options: CrossPillarOptions = {},
): CrossPillarConsistencyReport {
  const sourceName = dealRoomReport.sourceName || "cross_pillar_pack";
  const evaluatedAtIso = new Date().toISOString();
  const safeMat =
    options.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0
      ? options.materiality
      : undefined;

  const snapshots = harvestSnapshots(dealRoomReport);
  const uniquePillars = new Set(snapshots.map((s) => s.pillarId));

  if (uniquePillars.size < 2) {
    return {
      sourceName,
      evaluatedAtIso,
      overallStatus: "INCOMPLETE",
      activePillarsHarvested: uniquePillars.size,
      comparableMetricPairs: 0,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      scaleDriftCount: 0,
      currencyConflictCount: 0,
      snapshots,
      checks: [],
      warnings: ["Cross-pillar consistency requires at least 2 active Deal-Room pillars with overlapping fiscal periods."],
    };
  }

  const checks: CrossPillarCheck[] = [];
  const warnings: string[] = [];
  let seq = 1;
  let scaleDriftCount = 0;
  let currencyConflictCount = 0;

  const byPeriod = new Map<string, CrossPillarSnapshot[]>();
  for (const s of snapshots) {
    if (!byPeriod.has(s.normPeriod)) byPeriod.set(s.normPeriod, []);
    byPeriod.get(s.normPeriod)!.push(s);
  }

  // RT113-06: Honor explicit options.materiality directly; apply 0.5% rounding floor ONLY when materiality is omitted!
  const moneyTol = (mag: number) => {
    if (safeMat !== undefined) {
      return safeMat === 0 ? Math.max(1e-6, Math.abs(mag) * 1e-9) : Math.max(safeMat, 1e-6);
    }
    return Math.max(Math.abs(mag) * 0.005, 1.0);
  };
  const pctTol = () => (safeMat === 0 ? 1e-4 : 0.35);
  const ratioTol = () => (safeMat === 0 ? 1e-4 : 0.08);

  const METRIC_SPECS: Array<{
    key: keyof CrossPillarSnapshot;
    kind: CrossPillarCheckKind;
    name: string;
    unit: "MONEY" | "PCT" | "RATIO";
  }> = [
    { key: "totalRevenue", kind: "XPILLAR_REVENUE_TIE", name: "Total Revenue", unit: "MONEY" },
    { key: "grossProfit", kind: "XPILLAR_GROSS_PROFIT_TIE", name: "Gross Profit", unit: "MONEY" },
    { key: "grossMarginPct", kind: "XPILLAR_GROSS_PROFIT_TIE", name: "Gross Margin %", unit: "PCT" },
    { key: "operatingIncome", kind: "XPILLAR_OP_INCOME_TIE", name: "Operating Income (EBIT)", unit: "MONEY" },
    { key: "adjEbitda", kind: "XPILLAR_EBITDA_TIE", name: "Adj. EBITDA", unit: "MONEY" },
    { key: "adjEbitdaMarginPct", kind: "XPILLAR_EBITDA_TIE", name: "Adj. EBITDA Margin %", unit: "PCT" },
    { key: "operatingCashFlow", kind: "XPILLAR_FCF_TIE", name: "Operating Cash Flow", unit: "MONEY" },
    { key: "capex", kind: "XPILLAR_FCF_TIE", name: "Total CapEx", unit: "MONEY" },
    { key: "freeCashFlow", kind: "XPILLAR_FCF_TIE", name: "Free Cash Flow", unit: "MONEY" },
    { key: "totalDebt", kind: "XPILLAR_DEBT_CASH_TIE", name: "Total Debt", unit: "MONEY" },
    { key: "cash", kind: "XPILLAR_DEBT_CASH_TIE", name: "Unrestricted Cash", unit: "MONEY" },
    { key: "netDebt", kind: "XPILLAR_DEBT_CASH_TIE", name: "Net Debt", unit: "MONEY" },
    { key: "interestExpense", kind: "XPILLAR_LEVERAGE_COV_TIE", name: "Interest Expense", unit: "MONEY" },
    { key: "netLeverageX", kind: "XPILLAR_LEVERAGE_COV_TIE", name: "Net Debt / Adj. EBITDA", unit: "RATIO" },
    { key: "interestCoverageX", kind: "XPILLAR_LEVERAGE_COV_TIE", name: "Interest Coverage Ratio", unit: "RATIO" },
  ];

  for (const [normPeriod, snaps] of byPeriod.entries()) {
    if (snaps.length < 2) continue;

    // RT113-05 & RT113-10: Collect ALL currencies across snapshots AND per-metric *Ccy fields; emit a check per distinct conflicting currency!
    const ccyToPillar = new Map<string, string>();
    for (const s of snaps) {
      if (s.currency && !ccyToPillar.has(s.currency)) ccyToPillar.set(s.currency, s.pillarName);
      for (const mc of Object.values(s.metricCurrencies ?? {})) {
        if (mc && !ccyToPillar.has(mc)) ccyToPillar.set(mc, s.pillarName);
      }
    }
    const distinctCcys = [...ccyToPillar.keys()];
    if (distinctCcys.length > 1) {
      const anchorCcy = distinctCcys[0]!;
      const anchorPillar = ccyToPillar.get(anchorCcy)!;
      for (let ci = 1; ci < distinctCcys.length; ci++) {
        const peerCcy = distinctCcys[ci]!;
        const peerPillar = ccyToPillar.get(peerCcy)!;
        currencyConflictCount++;
        checks.push({
          id: `XP-${seq++}`,
          kind: "XPILLAR_CURRENCY_SCALE_TIE",
          status: "FAIL",
          severity: "CRITICAL",
          period: normPeriod,
          metricName: "Reporting Currency",
          currency: anchorCcy,
          unit: "TEXT",
          pillarA: anchorPillar,
          pillarB: peerPillar,
          valueA: anchorCcy,
          valueB: peerCcy,
          title: `Cross-Pillar Currency Mismatch (${anchorCcy} vs ${peerCcy}) in ${normPeriod}`,
          detail: `${anchorPillar} reports in ${anchorCcy} while ${peerPillar} reports in ${peerCcy} for ${normPeriod} (all detected currencies: ${distinctCcys.join(", ")}).`,
          refs: [],
        });
      }
    } else {
      checks.push({
        id: `XP-${seq++}`,
        kind: "XPILLAR_CURRENCY_SCALE_TIE",
        status: "PASS",
        severity: "INFO",
        period: normPeriod,
        metricName: "Reporting Currency",
        currency: distinctCcys[0] || "USD",
        unit: "TEXT",
        pillarA: snaps[0]!.pillarName,
        pillarB: snaps[1]!.pillarName,
        valueA: distinctCcys[0] || "USD",
        valueB: distinctCcys[0] || "USD",
        title: `Cross-Pillar Currency Alignment (${distinctCcys[0] || "USD"}) in ${normPeriod}`,
        detail: `All ${snaps.length} active pillars for ${normPeriod} consistently report in ${distinctCcys[0] || "USD"}.`,
        refs: [],
      });
    }

    // RT113-03: For MONEY metrics, group by effective metric currency so a EUR anchor NEVER swallows USD-vs-USD contradictions or 1,000x scale drifts!
    for (const spec of METRIC_SPECS) {
      const reporters = snaps.filter((s) => finiteNum(s[spec.key]) !== undefined);
      if (reporters.length < 2) continue;

      const groups: CrossPillarSnapshot[][] = [];
      if (spec.unit === "MONEY") {
        const byCcy = new Map<string, CrossPillarSnapshot[]>();
        for (const r of reporters) {
          const effCcy = (r.metricCurrencies?.[String(spec.key)] ?? r.currency ?? "USD").toUpperCase();
          if (!byCcy.has(effCcy)) byCcy.set(effCcy, []);
          byCcy.get(effCcy)!.push(r);
        }
        for (const grp of byCcy.values()) {
          if (grp.length >= 2) groups.push(grp);
        }
      } else {
        groups.push(reporters);
      }

      for (const grp of groups) {
        const anchor = grp[0]!;
        const effCcy = (anchor.metricCurrencies?.[String(spec.key)] ?? anchor.currency ?? "USD").toUpperCase();
        const valA = finiteNum(anchor[spec.key])!;

        for (let i = 1; i < grp.length; i++) {
          const peer = grp[i]!;
          const valB = finiteNum(peer[spec.key])!;
          const diff = valB - valA;
          const absDiff = Math.abs(diff);
          const tol =
            spec.unit === "MONEY"
              ? moneyTol(Math.max(Math.abs(valA), Math.abs(valB)))
              : spec.unit === "PCT"
                ? pctTol()
                : ratioTol();
          const ok = absDiff <= tol;
          const drift = !ok && spec.unit === "MONEY" ? detectScaleDriftFactor(valA, valB) : undefined;
          if (drift) scaleDriftCount++;

          // RT113-13: Downgrade Actual-vs-Estimate mismatches (e.g. FY 2025A vs FY 2025E) to WARNING instead of false FAIL!
          const isActualVsEstimate =
            !ok &&
            !drift &&
            anchor.periodBasis !== "UNSPECIFIED" &&
            peer.periodBasis !== "UNSPECIFIED" &&
            anchor.periodBasis !== peer.periodBasis;

          const fmtVal = (v: number) =>
            spec.unit === "MONEY"
              ? formatCrossPillarMoney(v, effCcy)
              : spec.unit === "PCT"
                ? `${v.toFixed(2)}%`
                : `${v.toFixed(2)}×`;

          const status: CrossPillarCheck["status"] = ok ? "PASS" : isActualVsEstimate ? "WARNING" : "FAIL";
          const severity: CrossPillarCheck["severity"] =
            ok ? "INFO" : isActualVsEstimate ? "MEDIUM" : drift || spec.unit === "MONEY" ? "CRITICAL" : "HIGH";

          // RT113-09: ALWAYS preserve the true metric kind (XPILLAR_REVENUE_TIE, etc.) and carry scaleDriftFactor so BOTH Scale Drift & P&L/Debt cards reflect 1,000x drifts!
          checks.push({
            id: `XP-${seq++}`,
            kind: spec.kind,
            status,
            severity,
            period: normPeriod,
            metricName: spec.name,
            currency: effCcy,
            unit: spec.unit,
            pillarA: anchor.pillarName,
            pillarB: peer.pillarName,
            valueA: valA,
            valueB: valB,
            variance: diff,
            scaleDriftFactor: drift,
            title: drift
              ? `Cross-Pillar ${drift.toLocaleString("en-US")}× Scale Drift in ${spec.name} (${normPeriod})`
              : isActualVsEstimate
                ? `Actual vs Estimate Difference in ${spec.name} (${anchor.period} vs ${peer.period})`
                : `Cross-Pillar ${spec.name} Tie: ${anchor.pillarName} vs ${peer.pillarName} (${normPeriod})`,
            detail: drift
              ? `${anchor.pillarName} reports ${spec.name} = ${fmtVal(valA)} while ${peer.pillarName} reports ${fmtVal(valB)} (~${drift.toLocaleString("en-US")}× unit scale mismatch between tabs).`
              : `${anchor.pillarName} (${anchor.period}: ${fmtVal(valA)}) vs ${peer.pillarName} (${peer.period}: ${fmtVal(valB)}) — variance ${fmtVal(diff)}.`,
            refs: [],
          });
        }
      }
    }
  }

  // RT113-15: Emit explicit warning when >=2 pillars are active but share 0 overlapping fiscal periods!
  if (checks.length === 0) {
    warnings.push(
      `Harvested ${uniquePillars.size} active pillars (${[...byPeriod.keys()].join(", ")}), but no two pillars shared an overlapping fiscal period for cross-reconciliation.`,
    );
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: CrossPillarConsistencyReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  return {
    sourceName,
    evaluatedAtIso,
    overallStatus,
    activePillarsHarvested: uniquePillars.size,
    comparableMetricPairs: checks.length,
    passCount,
    warningCount,
    failCount,
    scaleDriftCount,
    currencyConflictCount,
    snapshots,
    checks,
    warnings,
  };
}

export function renderCrossPillarConsistencyMarkdown(
  report: CrossPillarConsistencyReport,
  engagement?: EngagementMetadata,
): string {
  // RT113-16: Escape pipes, backticks, angle brackets & newlines!
  const escMd = (v: unknown): string =>
    String(v ?? "")
      .replace(/[\r\n]+/g, " ")
      .replace(/\\/g, "\\\\")
      .replace(/\|/g, "\\|")
      .replace(/`/g, "\\`")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .trim();

  const lines: string[] = [
    "# Crossfoot Institutional Cross-Pillar Consistency & Contradiction Memo",
    "",
    `- **Client / Target:** ${escMd(engagement?.clientName || report.sourceName)}`,
  ];
  // RT113-15: Include engagementPeriod, preparedBy, reviewer when provided!
  if (engagement?.engagementPeriod) lines.push(`- **Period / Scope:** ${escMd(engagement.engagementPeriod)}`);
  if (engagement?.preparedBy) lines.push(`- **Prepared By:** ${escMd(engagement.preparedBy)}`);
  if (engagement?.reviewer) lines.push(`- **Reviewer:** ${escMd(engagement.reviewer)}`);
  lines.push(
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail across ${report.activePillarsHarvested} active pillars)`,
    `- **Scale Drift Alerts:** ${report.scaleDriftCount} · **Currency Conflicts:** ${report.currencyConflictCount}`,
    "",
    "## Cross-Pillar Reconciliation Matrix",
    "| ID | Period | Metric | Pillar A | Value A | Pillar B | Value B | Status |",
    "| --- | --- | --- | --- | ---: | --- | ---: | :---: |",
  );

  const fmtCell = (v: number | string | undefined, unit: CrossPillarCheck["unit"], ccy: string) => {
    if (v === undefined) return "—";
    if (typeof v === "string") return escMd(v);
    if (!Number.isFinite(v)) return "—";
    if (unit === "PCT") return `${v.toFixed(2)}%`;
    if (unit === "RATIO") return `${v.toFixed(2)}×`;
    return formatCrossPillarMoney(v, ccy);
  };

  for (const c of report.checks) {
    lines.push(
      `| ${escMd(c.id)} | ${escMd(c.period)} | ${escMd(c.metricName)} | ${escMd(c.pillarA)} | ${fmtCell(c.valueA, c.unit, c.currency)} | ${escMd(c.pillarB)} | ${fmtCell(c.valueB, c.unit, c.currency)} | **${c.status}** |`,
    );
  }
  if (report.warnings.length > 0) {
    lines.push("", "## Warnings", "");
    for (const w of report.warnings) lines.push(`- ${escMd(w)}`);
  }
  return lines.join("\n");
}
