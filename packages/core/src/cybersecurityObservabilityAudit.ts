import type { EngagementMetadata, PdfExtractionResult, XlsxWorkbookModel } from "./types.ts";

/**
 * Crossfoot v11.8.0 — Commercial Engine #96:
 * Institutional Cybersecurity, Zero-Trust Identity, Cloud Security & Enterprise Observability Infrastructure Audit Engine.
 *
 * Covers global cybersecurity platforms, zero-trust identity/PAM, CNAPP/SIEM, and enterprise observability/APM leaders:
 *   - Next-Gen Network Security & SASE / Firewall Platforms (Palo Alto Networks, Fortinet,
 *     Check Point, Zscaler, Cloudflare, Cisco Security, F5 Networks, Akamai Security)
 *   - Endpoint, Cloud-Native (CNAPP), SIEM & Identity Security (CrowdStrike, SentinelOne,
 *     Okta, CyberArk, SailPoint, Rapid7, Tenable, Qualys, Rubrik, Varonis, Gen Digital, Wiz)
 *   - Enterprise Observability, APM & Log/Data Telemetry (Datadog, Dynatrace, Elastic,
 *     Splunk, New Relic, Sumo Logic, Grafana Labs, JFrog, Confluent Observability)
 *
 * 16 Institutional Mathematical Proofs + 5 Subsector-Tiered AMBER Watches:
 *   1. CYBER_REV_MIX_PROOF             — Subscription/SaaS + Product/Appliance + Support/Services = Total Revenue + Subscription Mix %
 *   2. CYBER_ARR_ROLLFORWARD_PROOF     — Beg ARR + Net New ARR (or New Logo + Expansion − Churn/Contraction) = Ending ARR (+ ARR Growth %)
 *   3. CYBER_ARR_CARRYFORWARD_PROOF    — Strict FY/Q/H consecutive Prior Ending ARR = Current Beginning ARR
 *   4. CYBER_BILLINGS_DEFERRED_PROOF   — Calculated Billings = Total Revenue + ΔDeferred Revenue (End Deferred − Beg Deferred)
 *   5. CYBER_RPO_SPLIT_PROOF           — Current RPO (cRPO) + Non-Current RPO = Total RPO (+ cRPO Share % of Total RPO)
 *   6. CYBER_NRR_GRR_PROOF             — NRR = (Beg ARR + Expansion − Churn/Contraction) ÷ Beg ARR + GRR = (Beg ARR − Churn) ÷ Beg ARR
 *   7. CYBER_LARGE_CUST_ARR_PROOF      — Enterprise Customers × Avg ARR per Customer = Ending ARR (+ $100K+ / $1M+ Customer Tier & Multi-Module Adoption %)
 *   8. CYBER_GROSS_MARGIN_PROOF        — Gross Profit (Rev − COGS) + Subscription Gross Margin % + Total Gross Margin %
 *   9. CYBER_OPEX_RATIO_PROOF          — R&D % of Rev + S&M % of Rev + SaaS Magic Number (Net New ARR ÷ S&M)
 *  10. CYBER_RULE_OF_40_PROOF          — Rule of 40 = Revenue Growth % (or ARR Growth %) + FCF Margin % (or Non-GAAP Op Margin %)
 *  11. CYBER_NONGAAP_BRIDGE_PROOF      — Non-GAAP Operating Income (GAAP OpInc + SBC + Amort/Acq Adj) + Non-GAAP Op Margin %
 *  12. CYBER_SBC_INTENSITY_PROOF       — SBC % of Revenue = Stock-Based Compensation ÷ Total Revenue
 *  13. CYBER_FCF_MARGIN_PROOF          — Free Cash Flow (CFO − CapEx) + FCF Margin % + FCF ex-SBC Margin % = (FCF − SBC) ÷ Total Revenue
 *  14. CYBER_NET_CASH_DEBT_PROOF       — Net Debt (Total Debt − Cash & Marketable Securities) + Net Leverage (Net Debt ÷ Annualized Adj. EBITDA / FCF)
 *  15. CYBER_DOMAIN_PROOF              — Non-negative guards, [0%, 100%] bounds (GRR, Sub Mix, Module Adoption, GM), GRR <= NRR, cRPO <= Total RPO
 *  16. CYBER_EVAL_ERROR                — Formula evaluation error halt
 *   + 5 Independent Subsector-Tiered AMBER Watches:
 *     - CYBER_WATCH_NRR                — NRR < 110% (Observability & Endpoint/Identity) / < 105% (Network/SASE)
 *     - CYBER_WATCH_RULE_OF_40         — Rule of 40 < 40.0%
 *     - CYBER_WATCH_SBC_DILUTION       — SBC % of Revenue > 20.0%
 *     - CYBER_WATCH_MAGIC_NUMBER       — SaaS Magic Number < 0.70×
 *     - CYBER_WATCH_FCF_EX_SBC         — FCF ex-SBC Margin < 0.0%
 */

export type CyberSubsector =
  | "NETWORK_SASE_SECURITY"
  | "ENDPOINT_CLOUD_IDENTITY"
  | "ENTERPRISE_OBSERVABILITY_APM"
  | "GENERAL_CYBER_INFRA";

export type CyberAuditCheckKind =
  | "CYBER_REV_MIX_PROOF"
  | "CYBER_ARR_ROLLFORWARD_PROOF"
  | "CYBER_ARR_CARRYFORWARD_PROOF"
  | "CYBER_BILLINGS_DEFERRED_PROOF"
  | "CYBER_RPO_SPLIT_PROOF"
  | "CYBER_NRR_GRR_PROOF"
  | "CYBER_LARGE_CUST_ARR_PROOF"
  | "CYBER_GROSS_MARGIN_PROOF"
  | "CYBER_OPEX_RATIO_PROOF"
  | "CYBER_RULE_OF_40_PROOF"
  | "CYBER_NONGAAP_BRIDGE_PROOF"
  | "CYBER_SBC_INTENSITY_PROOF"
  | "CYBER_FCF_MARGIN_PROOF"
  | "CYBER_NET_CASH_DEBT_PROOF"
  | "CYBER_DOMAIN_PROOF"
  | "CYBER_EVAL_ERROR"
  | "CYBER_WATCH_NRR"
  | "CYBER_WATCH_RULE_OF_40"
  | "CYBER_WATCH_SBC_DILUTION"
  | "CYBER_WATCH_MAGIC_NUMBER"
  | "CYBER_WATCH_FCF_EX_SBC";

export interface CyberAuditRef {
  sheet: string;
  address: string;
  label: string;
}

export interface CyberAuditCheck {
  id: string;
  kind: CyberAuditCheckKind;
  status: "PASS" | "WARNING" | "FAIL";
  sheetName: string;
  period: string;
  currency: string;
  title: string;
  detail: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit?: "MONEY" | "PCT" | "RATIO" | "COUNT";
  refs: CyberAuditRef[];
}

export interface CyberPeriodSchedule {
  sheetName: string;
  period: string;
  currency: string;
  subsector: CyberSubsector;
  moneyScale: number;
  annualizationFactor: number;
  seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM";
  seqStep: number;
  seq: number;
  isYtdOrPartial: boolean;
  // Revenue Mix
  subscriptionRevenue?: number;
  productApplianceRevenue?: number;
  supportServicesRevenue?: number;
  totalRevenue?: number;
  subscriptionMixPct?: number;
  revenueGrowthPct?: number;
  // ARR Rollforward & Retention
  begArr?: number;
  newLogoArr?: number;
  expansionArr?: number;
  churnContractionArr?: number;
  netNewArr?: number;
  endArr?: number;
  arrGrowthPct?: number;
  nrrPct?: number;
  grrPct?: number;
  // Billings, Deferred Revenue & RPO
  begDeferredRev?: number;
  endDeferredRev?: number;
  changeDeferredRev?: number;
  calculatedBillings?: number;
  currentRpo?: number;
  nonCurrentRpo?: number;
  totalRpo?: number;
  crpoSharePct?: number;
  // Enterprise Customers & Module Adoption
  enterpriseCustomers?: number;
  largeCustomers100k?: number;
  megaCustomers1m?: number;
  avgArrPerCustomer?: number;
  multiModuleAdoptionPct?: number;
  // Margins, OpEx, Magic Number & Rule of 40
  cogs?: number;
  grossProfit?: number;
  grossMarginPct?: number;
  subGrossMarginPct?: number;
  rdExpense?: number;
  rdPctRev?: number;
  smExpense?: number;
  smPctRev?: number;
  magicNumber?: number;
  ruleOf40Pct?: number;
  // Non-GAAP Bridge, SBC, FCF & Net Cash/Debt
  gaapOpIncome?: number;
  sbcExpense?: number;
  sbcPctRev?: number;
  nonGaapAdj?: number;
  nonGaapOpIncome?: number;
  nonGaapOpMarginPct?: number;
  operatingCashFlow?: number;
  totalCapex?: number;
  freeCashFlow?: number;
  fcfMarginPct?: number;
  fcfExSbcMarginPct?: number;
  adjEbitda?: number;
  totalDebt?: number;
  cashAndMarketable?: number;
  netDebt?: number;
  netDebtToEbitda?: number;
}

export interface CyberAuditMetrics {
  periodCount: number;
  currency: string;
  subsector: CyberSubsector;
  subsectorLabel: string;
  primaryLatestPeriod?: string;
  latestTotalRevenue?: number;
  latestSubscriptionMixPct?: number;
  latestEndArr?: number;
  latestCalculatedBillings?: number;
  latestCurrentRpo?: number;
  latestTotalRpo?: number;
  latestNrrPct?: number;
  latestGrrPct?: number;
  latestLargeCustomers100k?: number;
  latestGrossMarginPct?: number;
  latestMagicNumber?: number;
  latestRuleOf40Pct?: number;
  latestNonGaapOpMarginPct?: number;
  latestSbcPctRev?: number;
  latestFcfMarginPct?: number;
  latestFcfExSbcMarginPct?: number;
  latestNetDebt?: number;
}

export interface CyberAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: CyberAuditMetrics;
  schedule: CyberPeriodSchedule[];
  checks: CyberAuditCheck[];
  warnings: string[];
}

export interface CyberAuditInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfDoc?: PdfExtractionResult;
  sourceName?: string;
}

export interface CyberAuditOptions {
  materiality?: number;
  currency?: string;
}

type FieldKey =
  | "SUB_REV"
  | "PROD_REV"
  | "SVC_REV"
  | "TOTAL_REV"
  | "SUB_MIX_PCT"
  | "REV_GROWTH_PCT"
  | "BEG_ARR"
  | "NEW_LOGO_ARR"
  | "EXPANSION_ARR"
  | "CHURN_ARR"
  | "NET_NEW_ARR"
  | "END_ARR"
  | "ARR_GROWTH_PCT"
  | "NRR_PCT"
  | "GRR_PCT"
  | "BEG_DEF_REV"
  | "END_DEF_REV"
  | "CHG_DEF_REV"
  | "CALC_BILLINGS"
  | "CRPO"
  | "NON_CRPO"
  | "TOTAL_RPO"
  | "CRPO_SHARE_PCT"
  | "ENT_CUSTOMERS"
  | "CUST_100K"
  | "CUST_1M"
  | "AVG_ARR_CUST"
  | "MODULE_ADOPT_PCT"
  | "COGS"
  | "GROSS_PROFIT"
  | "GROSS_MARGIN_PCT"
  | "SUB_GROSS_MARGIN_PCT"
  | "RD_EXPENSE"
  | "RD_PCT_REV"
  | "SM_EXPENSE"
  | "SM_PCT_REV"
  | "MAGIC_NUM"
  | "RULE_OF_40"
  | "GAAP_OP_INC"
  | "SBC_EXPENSE"
  | "SBC_PCT_REV"
  | "NONGAAP_ADJ"
  | "NONGAAP_OP_INC"
  | "NONGAAP_OP_MARGIN_PCT"
  | "CFO"
  | "CAPEX"
  | "FCF"
  | "FCF_MARGIN_PCT"
  | "FCF_EX_SBC_MARGIN_PCT"
  | "ADJ_EBITDA"
  | "TOTAL_DEBT"
  | "CASH"
  | "NET_DEBT"
  | "NET_DEBT_EBITDA";

interface RawCellEntry {
  value: number;
  isPercentFmt: boolean;
  fromPctString: boolean;
  hasInlineMult?: boolean;
  ccy?: string;
  rowScaleOverride?: number;
  rowIndex: number;
  rawText: string;
  ref: CyberAuditRef;
  priority: number;
  additive?: boolean;
  sourceRefs?: CyberAuditRef[];
}

interface ParsedSheetTable {
  sheetName: string;
  bannerText: string;
  corpus: string;
  currency: string;
  moneyScale: number;
  subsector: CyberSubsector;
  rowPctUsesPoints: Map<number, boolean>;
  periods: Array<{
    period: string;
    ann: number;
    seq: number;
    seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM";
    seqStep: number;
    isYtdOrPartial: boolean;
    fields: Map<FieldKey, RawCellEntry>;
    formulaErrors: Array<{ label: string; raw: string; ref: CyberAuditRef }>;
  }>;
}

const COUNT_KEYS = new Set<FieldKey>(["ENT_CUSTOMERS", "CUST_100K", "CUST_1M"]);

const NON_MONEY_KEYS = new Set<FieldKey>([
  "SUB_MIX_PCT",
  "REV_GROWTH_PCT",
  "ARR_GROWTH_PCT",
  "NRR_PCT",
  "GRR_PCT",
  "CRPO_SHARE_PCT",
  "ENT_CUSTOMERS",
  "CUST_100K",
  "CUST_1M",
  "MODULE_ADOPT_PCT",
  "GROSS_MARGIN_PCT",
  "SUB_GROSS_MARGIN_PCT",
  "RD_PCT_REV",
  "SM_PCT_REV",
  "MAGIC_NUM",
  "RULE_OF_40",
  "SBC_PCT_REV",
  "NONGAAP_OP_MARGIN_PCT",
  "FCF_MARGIN_PCT",
  "FCF_EX_SBC_MARGIN_PCT",
  "NET_DEBT_EBITDA",
]);

export function formatCyberSubsectorLabel(sub: CyberSubsector): string {
  switch (sub) {
    case "NETWORK_SASE_SECURITY":
      return "Network Security & Zero-Trust SASE";
    case "ENDPOINT_CLOUD_IDENTITY":
      return "Endpoint, Cloud (CNAPP) & Identity Security";
    case "ENTERPRISE_OBSERVABILITY_APM":
      return "Enterprise Observability, APM & Telemetry";
    default:
      return "Cybersecurity & Observability Infrastructure";
  }
}

export function formatCyberMoney(v: number, currency = "USD"): string {
  const sym =
    currency === "EUR"
      ? "€"
      : currency === "GBP"
        ? "£"
        : currency === "CAD"
          ? "C$"
          : currency === "CHF"
            ? "CHF "
            : currency === "JPY"
              ? "¥"
              : "$";
  const sign = v < 0 ? "-" : "";
  const a = Math.abs(v);
  if (a >= 1e9) return `${sign}${sym}${(a / 1e9).toFixed(2)}B`;
  if (a >= 1e6) return `${sign}${sym}${(a / 1e6).toFixed(2)}M`;
  if (a >= 1e3) return `${sign}${sym}${(a / 1e3).toFixed(1)}K`;
  return `${sign}${sym}${a.toFixed(2)}`;
}

function fmtNum(v: number, dec = 2): string {
  return v.toLocaleString("en-US", { minimumFractionDigits: dec, maximumFractionDigits: dec });
}

function isErrorToken(raw: string): boolean {
  const s = raw.trim().toUpperCase();
  return (
    s === "#REF!" ||
    s === "#DIV/0!" ||
    s === "#VALUE!" ||
    s === "#NAME?" ||
    s === "#N/A" ||
    s === "#NUM!" ||
    s === "#NULL!" ||
    s === "#SPILL!" ||
    s === "#CALC!" ||
    s === "#GETTING_DATA" ||
    s === "#BLOCKED!" ||
    s === "#FIELD!" ||
    s === "#CONNECT!" ||
    s === "#UNKNOWN!" ||
    s === "#ERR!" ||
    s === "NAN" ||
    s === "INFINITY" ||
    s === "-INFINITY"
  );
}

function detectCurrencyFromText(text: string): string | undefined {
  // RT108-17: Strip peer/benchmark clauses and match the first-occurring currency token (not EUR overriding leading $)
  const clean = stripPeerBenchmarkText(text);
  const m = /\b(CAD|CHF|EUR|GBP|JPY|USD)\b|(C\$|US\$|[$€£¥])/i.exec(clean);
  if (!m) return undefined;
  const tok = (m[1] ?? m[2] ?? "").toUpperCase();
  if (tok === "C$" || tok === "CAD") return "CAD";
  if (tok === "CHF") return "CHF";
  if (tok === "€" || tok === "EUR") return "EUR";
  if (tok === "£" || tok === "GBP") return "GBP";
  if (tok === "¥" || tok === "JPY") return "JPY";
  if (tok === "$" || tok === "US$" || tok === "USD") return "USD";
  return undefined;
}

function detectMoneyScaleFromText(text: string): number | undefined {
  // RT108-10: Support ($ in mm), ($ in bn), ($ in k), ($ in '000) and multi-clause banners like ($ in mm; vs peers)!
  const low = stripPeerBenchmarkText(text).toLowerCase();
  if (/\b(?:in\s+)?billions?\b|\(\s*(?:in\s+)?(?:us\$|c\$|cad|chf|eur|gbp|usd|jpy|\$|€|£|¥)?\s*(?:in\s+)?(?:bn|b)(?:\s*[;,)\\]|$)|\bin\s+(?:us\$|c\$|cad|chf|eur|gbp|usd|jpy|\$|€|£|¥)\s*(?:bn|b)\b/i.test(low)) return 1e9;
  if (/\b(?:in\s+)?millions?\b|\(\s*(?:in\s+)?(?:us\$|c\$|cad|chf|eur|gbp|usd|jpy|\$|€|£|¥)?\s*(?:in\s+)?(?:mm|mn|m)(?:\s*[;,)\\]|$)|\bin\s+(?:us\$|c\$|cad|chf|eur|gbp|usd|jpy|\$|€|£|¥)\s*(?:mm|mn|m)\b/i.test(low)) return 1e6;
  if (/\b(?:in\s+)?thousands?\b|\(\s*(?:in\s+)?(?:us\$|c\$|cad|chf|eur|gbp|usd|jpy|\$|€|£|¥)?\s*(?:in\s+)?(?:k|'000s?|000s?)(?:\s*[;,)\\]|$)|\bin\s+(?:us\$|c\$|cad|chf|eur|gbp|usd|jpy|\$|€|£|¥)\s*(?:k|'000s?|000s?)\b/i.test(low)) return 1e3;
  return undefined;
}

function detectCountScaleFromText(text: string): number | undefined {
  const low = text.toLowerCase();
  if (/\b(?:in\s+actual|exact\s+customers?)\b/i.test(low)) return 1;
  if (/\(\s*(?:in\s+)?(?:millions?|mm|mn|m)\s*\)|\bin\s+millions?\b/i.test(low)) return 1e6;
  if (/\(\s*(?:in\s+)?(?:thousands?|k|'000s?|000s?)\s*\)|\bin\s+thousands?\b/i.test(low)) return 1e3;
  return undefined;
}

function detectRowScaleOverride(label: string, key: FieldKey, sectionScale: number, countSectionScale = 1): number | undefined {
  const low = label.toLowerCase();
  if (COUNT_KEYS.has(key)) {
    const explicitCnt = detectCountScaleFromText(label);
    if (explicitCnt !== undefined) return explicitCnt;
    // Only total enterprise customers inherit countSectionScale; $100K+/$1M+ cohort counts are almost always exact unless explicitly tagged!
    return key === "ENT_CUSTOMERS" && countSectionScale !== 1 ? countSectionScale : undefined;
  }
  if (NON_MONEY_KEYS.has(key)) return undefined;
  if (key === "AVG_ARR_CUST") {
    if (/\b(?:in\s+actual|exact\s+(?:dollars?|usd|eur|gbp)|per\s+customer\s*\(\s*\$\s*\))\b/i.test(low)) return 1;
    const explicit = detectMoneyScaleFromText(label);
    if (explicit !== undefined) return explicit;
    // Average ARR per customer is normally reported in exact dollars (e.g. $125,000) unless explicitly scaled in $K/$M!
    return 1;
  }
  if (/\b(?:in\s+actual|exact\s+(?:dollars?|usd|eur|gbp|cad))\b/i.test(low)) return 1;
  const explicit = detectMoneyScaleFromText(label);
  if (explicit !== undefined) return explicit;
  if (sectionScale !== 1) return sectionScale;
  return undefined;
}

function parseNumericToken(
  raw: string,
  isEuLocale: boolean,
): { value: number; fromPctString: boolean; hasInlineMult?: boolean; ccy?: string } | null {
  const trimmed = raw.trim();
  if (!trimmed || trimmed === "-" || trimmed === "—" || trimmed === "–" || /^n\/?a$/i.test(trimmed)) return null;
  let s = trimmed;
  let neg = false;
  if (s.startsWith("(") && s.endsWith(")")) {
    neg = true;
    s = s.slice(1, -1).trim();
  }
  const ccy = detectCurrencyFromText(s);
  const stripLeadingCcy = (x: string) => x.replace(/^(?:US\$|C\$|CAD|CHF|EUR|GBP|USD|JPY|[$€£¥])\s*/i, "").trim();
  s = stripLeadingCcy(s);
  if (s.startsWith("-")) {
    neg = !neg;
    s = stripLeadingCcy(s.slice(1).trim());
  } else if (s.startsWith("+")) {
    s = stripLeadingCcy(s.slice(1).trim());
  }
  let fromPctString = false;
  if (s.endsWith("%")) {
    fromPctString = true;
    s = s.slice(0, -1).trim();
  }
  s = s.replace(/[x×]$/i, "").trim();
  s = s.replace(/[\s\u00A0\u202F]+/g, "");
  if (s.startsWith("-")) {
    neg = !neg;
    s = stripLeadingCcy(s.slice(1).trim());
  }

  let mult = 1;
  let hasInlineMult = false;
  if (/\s*(?:bn|b)$/i.test(s)) {
    mult = 1e9;
    hasInlineMult = true;
    s = s.replace(/\s*(?:bn|b)$/i, "").trim();
  } else if (/\s*(?:mm|mn|m)$/i.test(s)) {
    mult = 1e6;
    hasInlineMult = true;
    s = s.replace(/\s*(?:mm|mn|m)$/i, "").trim();
  } else if (/\s*k$/i.test(s)) {
    mult = 1e3;
    hasInlineMult = true;
    s = s.replace(/\s*k$/i, "").trim();
  }

  if (/^\d{1,3}(?:\.\d{3})+,\d+$/.test(s)) {
    s = s.replace(/\./g, "").replace(",", ".");
  } else if (isEuLocale && /^\d{1,3}(?:\.\d{3})+(?:,\d+)?$/.test(s)) {
    s = s.replace(/\./g, "").replace(",", ".");
  } else if (isEuLocale && /^\d+,\d+$/.test(s)) {
    s = s.replace(",", ".");
  } else {
    s = s.replace(/,/g, "");
  }

  if (!/^\d+(?:\.\d+)?$/.test(s)) return null;
  const num = Number(s);
  if (!Number.isFinite(num)) return null;
  const out = (neg ? -num : num) * mult;
  return { value: out === 0 ? 0 : out, fromPctString, hasInlineMult, ccy };
}

function detectPeriodLabel(
  raw: string,
): { label: string; ann: number; seq: number; seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM"; seqStep: number; isYtdOrPartial: boolean } | null {
  const s = raw.trim();
  if (!s || s.length > 48) return null;

  let m = /^(?:FY|CY)\s*['’]?(\d{2,4})(?:[AEF])?$/i.exec(s);
  if (m) {
    const yr = m[1]!.length === 2 ? 2000 + Number(m[1]!) : Number(m[1]!);
    return { label: `FY${yr}`, ann: 1, seq: yr * 100 + 50, seriesKey: "FY", seqStep: yr, isYtdOrPartial: false };
  }
  m = /^(\d{4})(?:[AEF])?$/.exec(s);
  if (m) {
    const yr = Number(m[1]!);
    if (yr >= 1990 && yr <= 2099) {
      return { label: `FY${yr}`, ann: 1, seq: yr * 100 + 50, seriesKey: "FY", seqStep: yr, isYtdOrPartial: false };
    }
  }
  // RT108-11: Support Q1 FY25, 1Q25, 1Q FY25, H1 FY25, 1H FY25!
  m =
    /^Q([1-4])\s*(?:(?:FY|CY)\s*)?['’]?(\d{2,4})(?:[AEF])?$/i.exec(s) ||
    /^([1-4])Q\s*(?:(?:FY|CY)\s*)?['’]?(\d{2,4})(?:[AEF])?$/i.exec(s) ||
    /^(\d{4})\s*Q([1-4])$/i.exec(s);
  if (m) {
    const isYrFirst = m[1]!.length === 4;
    const q = Number(isYrFirst ? m[2]! : m[1]!);
    const yrRaw = isYrFirst ? m[1]! : m[2]!;
    const yr = yrRaw.length === 2 ? 2000 + Number(yrRaw) : Number(yrRaw);
    return { label: `Q${q} ${yr}`, ann: 4, seq: yr * 100 + q * 10, seriesKey: "Q", seqStep: yr * 4 + (q - 1), isYtdOrPartial: true };
  }
  m =
    /^([12])H\s*(?:(?:FY|CY)\s*)?['’]?(\d{2,4})$/i.exec(s) ||
    /^H([12])\s*(?:(?:FY|CY)\s*)?['’]?(\d{2,4})$/i.exec(s);
  if (m) {
    const h = Number(m[1]!);
    const yr = m[2]!.length === 2 ? 2000 + Number(m[2]!) : Number(m[2]!);
    return { label: `${h}H ${yr}`, ann: 2, seq: yr * 100 + h * 25, seriesKey: "H", seqStep: yr * 2 + (h - 1), isYtdOrPartial: true };
  }
  m = /^(\d{1,2})M\s*['’]?(\d{2,4})$/i.exec(s);
  if (m) {
    const months = Number(m[1]!);
    const yr = m[2]!.length === 2 ? 2000 + Number(m[2]!) : Number(m[2]!);
    if (months >= 1 && months <= 12) {
      return { label: `${months}M ${yr}`, ann: 12 / months, seq: yr * 100 + months * 4, seriesKey: "YTD", seqStep: yr * 12 + months, isYtdOrPartial: months < 12 };
    }
  }
  m = /^(?:LTM|TTM)(?:\s+['’]?(\d{2,4}))?$/i.exec(s);
  if (m) {
    const yr = m[1] ? (m[1].length === 2 ? 2000 + Number(m[1]) : Number(m[1])) : 2098;
    return { label: m[1] ? `LTM ${yr}` : "LTM", ann: 1, seq: yr * 100 + 80, seriesKey: "LTM", seqStep: yr, isYtdOrPartial: false };
  }
  m = /^YTD\s*['’]?(\d{2,4})$/i.exec(s);
  if (m) {
    const yr = m[1]!.length === 2 ? 2000 + Number(m[1]!) : Number(m[1]!);
    return { label: `YTD ${yr}`, ann: 0, seq: yr * 100 + 45, seriesKey: "YTD", seqStep: yr, isYtdOrPartial: true };
  }
  return null;
}

function colIndexToLetter(col: number): string {
  let n = col;
  let out = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out || "A";
}

interface RowClassResult {
  key: FieldKey;
  priority: number;
  additive?: boolean;
  isStrongSignal?: boolean;
  isCyberSpecific?: boolean;
  negateIfPositive?: boolean;
}

function classifyCyberRow(label: string): RowClassResult | null {
  const low = label.toLowerCase().trim();
  if (!low) return null;

  const hasMoneyUnitTag =
    /\(\s*(?:in\s+)?(?:us\$|c\$|cad|chf|eur|gbp|usd|jpy|\$|€|£|¥)(?:\s*(?:in\s+)?(?:thousands?|millions?|billions?|k|m|mm|mn|bn|b|'000s?))?\s*\)|\bin\s+(?:us\$|c\$|cad|chf|eur|gbp|usd|jpy|\$|€|£|¥)(?:\s*(?:thousands?|millions?|billions?|k|m|mm|mn|bn|b|'000s?))?\b|\b(?:dollars?|usd|eur|gbp|cad|chf|jpy|amount|value)\b/i.test(
      low,
    );

  // 1. Cyber/Observability RPO, Calculated Billings & Deferred Revenue (RT108-01: check NON_CRPO BEFORE CRPO! RT108-06: generic SaaS RPO/Billings are NOT standalone isCyberSpecific!)
  if (/\b(?:current\s+rpo|\bcrpo\b)\s+(?:%|share|mix|of\s+total)\b/i.test(low) && !/\b(?:non-?\s*current|change|yoy|bps)\b/i.test(low)) {
    return { key: "CRPO_SHARE_PCT", priority: 5, isStrongSignal: true };
  }
  if (/\b(?:non-?\s*current\s+(?:remaining\s+performance\s+obligations?|rpo)|long-?term\s+rpo)\b/i.test(low) && !/%|\b(?:growth|change|yoy)\b/i.test(low)) {
    return { key: "NON_CRPO", priority: 5, isStrongSignal: true };
  }
  if (/\b(?:current\s+(?:remaining\s+performance\s+obligations?|rpo)|short-?term\s+rpo|\bcrpo\b)\b/i.test(low) && !/%|\b(?:non-?\s*current|share|mix|growth|change|yoy)\b/i.test(low)) {
    return { key: "CRPO", priority: 5, isStrongSignal: true };
  }
  if (/\b(?:total\s+)?(?:remaining\s+performance\s+obligations?|\brpo\b)\b/i.test(low) && !/%|\b(?:current|non-?\s*current|short-?term|long-?term|share|mix|growth|change|yoy)\b/i.test(low)) {
    return { key: "TOTAL_RPO", priority: /\btotal\b/i.test(low) ? 5 : 4, isStrongSignal: true };
  }
  if (/\b(?:calculated\s+billings?|total\s+billings?|cyber(?:security)?\s+billings?|\bbillings\b)\b/i.test(low) && !/%|\b(?:growth|change|yoy|margin)\b/i.test(low)) {
    return { key: "CALC_BILLINGS", priority: /\b(?:calculated|total)\b/i.test(low) ? 5 : 4, isStrongSignal: true, isCyberSpecific: /\bcyber\b/i.test(low) };
  }
  if (/\b(?:change\s+in\s+|delta\s+|Δ\s*)deferred\s+revenues?\b/i.test(low) && !/%/.test(low)) {
    return { key: "CHG_DEF_REV", priority: 5, isStrongSignal: true };
  }
  if (/\b(?:beginning|opening|beg\.?)\s+deferred\s+revenues?\b/i.test(low) && !/%/.test(low)) {
    return { key: "BEG_DEF_REV", priority: 5, isStrongSignal: true };
  }
  if (/\b(?:ending|closing|end\.?|total)?\s*deferred\s+revenues?\b/i.test(low) && !/%|\b(?:beginning|opening|change|delta|short-?term\s+only)\b/i.test(low)) {
    return { key: "END_DEF_REV", priority: /\b(?:ending|closing|total)\b/i.test(low) ? 5 : 4, isStrongSignal: true };
  }

  // 2. Enterprise Cyber Customers, $100K+/$1M+ Cohorts & Multi-Module Adoption (RT108-06: generic SaaS cohorts NOT standalone isCyberSpecific)
  if (/\b(?:multi-?module|platform|5\+\s+modules?|6\+\s+modules?|module)\s+adoption(?:\s+rate|\s*%)?\b/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) {
    return { key: "MODULE_ADOPT_PCT", priority: 5, isStrongSignal: true, isCyberSpecific: /\b(?:falcon|security|module)\b/i.test(low) };
  }
  if (/\b(?:average|avg\.?)\s+arr\s+per\s+customer\b/i.test(low) && !/%|\b(?:change|growth|yoy)\b/i.test(low)) {
    return { key: "AVG_ARR_CUST", priority: 5, isStrongSignal: true };
  }
  if (/(?:\bcustomers?\s+(?:with\s+)?(?:>=?\s*)?\$?1m\+|(?:>=?\s*)?\$?1m\+\s+(?:arr\s+)?customers?\b)/i.test(low) && !hasMoneyUnitTag && !/%|\b(?:revenue|growth|change|yoy)\b/i.test(low)) {
    return { key: "CUST_1M", priority: 5, isStrongSignal: true };
  }
  if (/(?:\bcustomers?\s+(?:with\s+)?(?:>=?\s*)?\$?100k\+|(?:>=?\s*)?\$?100k\+\s+(?:arr\s+)?customers?\b)/i.test(low) && !hasMoneyUnitTag && !/%|\b(?:revenue|growth|change|yoy)\b/i.test(low)) {
    return { key: "CUST_100K", priority: 5, isStrongSignal: true };
  }
  if (
    /\b(?:total\s+|ending\s+|active\s+)?(?:enterprise\s+|subscription\s+|cyber(?:security)?\s+)?customers?\b/i.test(low) &&
    !hasMoneyUnitTag &&
    !/%|\b(?:100k|1m|arr|revenue|sales|churn|retention|beginning|opening|new|net|additions?|lost|average|avg\.?|per\s+customer|change|growth|yoy)\b/i.test(low)
  ) {
    return { key: "ENT_CUSTOMERS", priority: /\b(?:total|ending|enterprise)\b/i.test(low) ? 5 : 4, isStrongSignal: /\b(?:enterprise|cyber)\b/i.test(low) };
  }

  // 3. ARR Rollforward, NRR, GRR, Magic Number & Rule of 40
  if (/\b(?:net\s+(?:dollar\s+|revenue\s+)?retention(?:\s+rate)?|dollar-?based\s+net\s+(?:expansion|retention)(?:\s+rate)?|\bnrr\b|\bndrr\b|\bdbner\b)\b/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) {
    return { key: "NRR_PCT", priority: 5, isStrongSignal: true };
  }
  if (/\b(?:gross\s+(?:dollar\s+|revenue\s+)?retention(?:\s+rate)?|\bgrr\b)\b/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) {
    return { key: "GRR_PCT", priority: 5, isStrongSignal: true };
  }
  if (/\b(?:saas\s+)?magic\s+number\b/i.test(low) && !/\b(?:change|yoy)\b/i.test(low)) {
    return { key: "MAGIC_NUM", priority: 5, isStrongSignal: true };
  }
  if (/\brule\s+of\s+40\b/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) {
    return { key: "RULE_OF_40", priority: 5, isStrongSignal: true };
  }
  if (/\b(?:arr|annual(?:ized)?\s+recurring\s+revenue)\s+(?:yoy\s+)?growth(?:\s+rate|\s*%)?\b/i.test(low) && !/\b(?:change|bps)\b/i.test(low)) {
    return { key: "ARR_GROWTH_PCT", priority: 5, isStrongSignal: true };
  }
  if (/\b(?:total\s+)?revenues?\s+(?:yoy\s+)?growth(?:\s+rate|\s*%)?\b/i.test(low) && !/\b(?:change|bps)\b/i.test(low)) {
    return { key: "REV_GROWTH_PCT", priority: 4 };
  }
  if (/\b(?:net\s+new\s+arr|net\s+new\s+annual(?:ized)?\s+recurring\s+revenue)\b/i.test(low) && !/%|\b(?:growth|change|yoy)\b/i.test(low)) {
    return { key: "NET_NEW_ARR", priority: 5, isStrongSignal: true };
  }
  if (/\b(?:new\s+logo\s+arr|gross\s+new\s+arr)\b/i.test(low) && !/%|\b(?:growth|change|yoy)\b/i.test(low)) {
    return { key: "NEW_LOGO_ARR", priority: 5, isStrongSignal: true };
  }
  // RT108-19: Exclude "Net Expansion ARR" from gross EXPANSION_ARR!
  if (/\b(?:expansion\s+arr|upsell\s+arr|cross-?sell\s+arr)\b/i.test(low) && !/%|\b(?:net\s+expansion|growth|change|yoy)\b/i.test(low)) {
    return { key: "EXPANSION_ARR", priority: 5, isStrongSignal: true };
  }
  if (/\b(?:churn(?:ed)?(?:\s*(?:&|and)\s*contraction)?\s+arr|contraction\s+arr|arr\s+churn)\b/i.test(low) && !/%|\b(?:rate|growth|change|yoy)\b/i.test(low)) {
    return { key: "CHURN_ARR", priority: 5, isStrongSignal: true };
  }
  if (/\b(?:beginning|opening|beg\.?)\s+(?:next-?gen\s+security\s+)?(?:arr|annual(?:ized)?\s+recurring\s+revenue)\b/i.test(low) && !/%|\b(?:growth|change|yoy)\b/i.test(low)) {
    return { key: "BEG_ARR", priority: 5, isStrongSignal: true, isCyberSpecific: /\bnext-?gen\s+security\b/i.test(low) };
  }
  if (
    /\b(?:ending|closing|end\.?|total|next-?gen\s+security|ngs|cloud\s+security|secops|security)?\s*(?:arr|annual(?:ized)?\s+recurring\s+revenue)\b/i.test(low) &&
    !/%|\b(?:beginning|opening|beg\.?|net\s+new|new\s+logo|gross\s+new|expansion|upsell|churn|contraction|per\s+customer|average|avg\.?|100k|1m|growth|change|yoy)\b/i.test(low)
  ) {
    const isCyberArr = /\b(?:next-?gen\s+security|ngs|cloud\s+security|secops|security)\b/i.test(low);
    return { key: "END_ARR", priority: /\b(?:ending|closing|total)\b/i.test(low) ? 5 : 4, isStrongSignal: true, isCyberSpecific: isCyberArr };
  }

  // 4. Subscription Mix %, Cost of Revenue, Revenue Mix
  if (/\b(?:subscription|saas|cloud\s+security|recurring)\s+(?:revenue\s+)?(?:mix|share|%)\b/i.test(low) && !/\b(?:gross|margin|change|growth|yoy|bps)\b/i.test(low)) {
    return { key: "SUB_MIX_PCT", priority: 5, isStrongSignal: /\b(?:cloud\s+security|subscription)\b/i.test(low) };
  }
  if (/\bsubscription\s+gross\s+(?:profit\s+)?margin\b/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) {
    return { key: "SUB_GROSS_MARGIN_PCT", priority: 5, isStrongSignal: true };
  }
  // RT108-09: Summary/parent rows (Cost of Revenue / COGS, Subscription Revenue, Non-GAAP Adjustments, Capital Expenditures, Gross Debt) get priority 5 (non-additive) so component rows never double-count against their own parent!
  if (/\b(?:cost\s+of\s+(?:subscription|product|services?|support|revenues?|sales|goods\s+sold)|\bcogs\b)\b/i.test(low) && !/%|\b(?:margin|ratio|change|growth|yoy)\b/i.test(low)) {
    const isParentCogs = /\b(?:total\s+cost|cost\s+of\s+(?:revenues?|sales|goods\s+sold)|\bcogs\b)\b/i.test(low) && !/\b(?:subscription|product|services?|support)\b/i.test(low);
    return { key: "COGS", priority: isParentCogs ? 5 : 4, additive: !isParentCogs };
  }

  const revExcl = /%|\b(?:mix|share|margin|profit|income|ebit|ebitda|growth|change|yoy|bps|deferred|billings?|rpo|arr|capex|cost\s+of|per\s+customer)\b/i;
  if (
    (/\b(?:total\s+(?:net\s+|operating\s+)?(?:revenues?|sales)|consolidated\s+(?:net\s+)?(?:revenues?|sales)|net\s+sales)\b/i.test(low) ||
      /^\s*(?:revenues?|net\s+sales)\s*(?:\([^)]*\))?$/i.test(low)) &&
    !revExcl.test(low) &&
    !/\b(?:subscription|saas|product|appliance|firewall|support|professional\s+services?)\b/i.test(low)
  ) {
    return { key: "TOTAL_REV", priority: /\btotal\b/i.test(low) ? 5 : 4 };
  }
  const isTotalSub = /\b(?:total|subtotal)\b/i.test(low);
  const matchesSub = /\b(?:subscription(?:\s*(?:&|and)\s*support)?|saas|cloud\s+security|endpoint\s+security|identity\s+security|observability\s+platform|sase|zero-?trust)\b/i.test(low);
  const matchesProd = /\b(?:product|appliance|firewall\s+hardware|hardware|license)\b/i.test(low);
  const matchesSvc = /\b(?:professional\s+services?|incident\s+response|managed\s+services?|support(?:\s*(?:&|and)\s*services?)?|services?\s+(?:revenues?|sales))\b/i.test(low) && !/\bsubscription\b/i.test(low);
  const hitCnt = (matchesSub ? 1 : 0) + (matchesProd ? 1 : 0) + (matchesSvc ? 1 : 0);
  if (hitCnt === 1 && /\b(?:revenues?|sales)\b/i.test(low) && !revExcl.test(low)) {
    const isCyberTerm = /\b(?:cloud\s+security|endpoint\s+security|identity\s+security|observability|sase|zero-?trust|firewall|incident\s+response)\b/i.test(low);
    if (matchesSub) {
      const isParentSub = isTotalSub || /^\s*subscription(?:\s*(?:&|and)\s*support)?\s+(?:revenues?|sales)\b/i.test(low);
      return { key: "SUB_REV", priority: isParentSub ? 5 : 4, additive: !isParentSub, isStrongSignal: isCyberTerm, isCyberSpecific: isCyberTerm };
    }
    if (matchesProd) return { key: "PROD_REV", priority: isTotalSub ? 5 : 4, additive: !isTotalSub, isStrongSignal: /\b(?:firewall|appliance)\b/i.test(low), isCyberSpecific: /\bfirewall\b/i.test(low) };
    if (matchesSvc) return { key: "SVC_REV", priority: isTotalSub ? 5 : 4, additive: !isTotalSub, isStrongSignal: /\bincident\s+response\b/i.test(low), isCyberSpecific: /\bincident\s+response\b/i.test(low) };
  }

  // 5. Gross Profit, OpEx (R&D, S&M), SBC, Non-GAAP OpInc, FCF, Net Debt
  if (/\bgross\s+(?:profit\s+)?margin\b/i.test(low) && !/%/.test(low) && hasMoneyUnitTag) return { key: "GROSS_PROFIT", priority: 4 };
  if (/\bgross\s+(?:profit\s+)?margin\b/i.test(low) && !/\b(?:subscription|change|yoy|bps|variance)\b/i.test(low)) return { key: "GROSS_MARGIN_PCT", priority: 4 };
  if (/\bgross\s+profit\b/i.test(low) && !/%|\b(?:margin|change|growth|yoy)\b/i.test(low)) return { key: "GROSS_PROFIT", priority: 4 };
  if (/\b(?:r\s*&\s*d|research\s+(?:&|and)\s+development)\b/i.test(low) && /%|\(\s*%|\b(?:intensity|of\s+rev)\b/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) {
    return { key: "RD_PCT_REV", priority: 4 };
  }
  if (/\b(?:r\s*&\s*d|research\s+(?:&|and)\s+development)(?:\s+expenses?)?\b/i.test(low) && !/%|\b(?:intensity|ratio|of\s+rev|change|growth|yoy)\b/i.test(low)) {
    return { key: "RD_EXPENSE", priority: 4 };
  }
  if (/\b(?:s\s*&\s*m|sales\s+(?:&|and)\s+marketing)\b/i.test(low) && /%|\(\s*%|\b(?:intensity|of\s+rev)\b/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) {
    return { key: "SM_PCT_REV", priority: 4 };
  }
  if (/\b(?:s\s*&\s*m|sales\s+(?:&|and)\s+marketing)(?:\s+expenses?)?\b/i.test(low) && !/%|\b(?:intensity|ratio|of\s+rev|change|growth|yoy)\b/i.test(low)) {
    return { key: "SM_EXPENSE", priority: 4 };
  }
  if (/\b(?:sbc|stock-?based\s+comp(?:ensation)?|share-?based\s+comp(?:ensation)?)\b/i.test(low) && /%|\(\s*%|\b(?:intensity|of\s+rev)\b/i.test(low) && !/\b(?:fcf|free\s+cash|change|yoy|bps)\b/i.test(low)) {
    return { key: "SBC_PCT_REV", priority: 5 };
  }
  if (/\b(?:sbc|stock-?based\s+comp(?:ensation)?|share-?based\s+comp(?:ensation)?)(?:\s+expenses?)?\b/i.test(low) && !/%|\b(?:fcf|free\s+cash|intensity|of\s+rev|change|growth|yoy)\b/i.test(low)) {
    return { key: "SBC_EXPENSE", priority: 5 };
  }
  if (/\b(?:non-?gaap\s+(?:adj(?:ustments?)?|operating\s+adj(?:ustments?)?)|amortization\s+of\s+acquired\s+intangibles?|acquisition-?related\s+adj(?:ustments?)?)\b/i.test(low) && !/%/.test(low)) {
    const isParentAdj = /\b(?:total\s+)?non-?gaap\s+(?:operating\s+)?adj(?:ustments?)?\b/i.test(low);
    return { key: "NONGAAP_ADJ", priority: isParentAdj ? 5 : 4, additive: !isParentAdj };
  }
  if (/\b(?:non-?gaap|adj(?:usted)?\.?)\s+operating\s+(?:income\s+|profit\s+)?margin\b/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) {
    return { key: "NONGAAP_OP_MARGIN_PCT", priority: 5 };
  }
  if (/\b(?:non-?gaap|adj(?:usted)?\.?)\s+operating\s+(?:income|profit|earnings?)\b/i.test(low) && !/%|\b(?:margin|change|growth|yoy)\b/i.test(low)) {
    return { key: "NONGAAP_OP_INC", priority: 5 };
  }
  if (/\b(?:gaap\s+)?operating\s+(?:income|loss|profit)\b/i.test(low) && !/%|\b(?:non-?gaap|adj(?:usted)?\.?|margin|cash\s+flow|cfo|change|growth|yoy)\b/i.test(low)) {
    return { key: "GAAP_OP_INC", priority: /\bgaap\b/i.test(low) ? 5 : 4 };
  }
  if (/\b(?:fcf|free\s+cash\s+flow)\s+(?:ex(?:cluding)?\.?-?\s*sbc|less\s+sbc|after\s+sbc)\s+margin\b/i.test(low) && !/\b(?:change|yoy|bps)\b/i.test(low)) {
    return { key: "FCF_EX_SBC_MARGIN_PCT", priority: 5, isStrongSignal: true };
  }
  if (/\b(?:fcf|free\s+cash\s+flow)\s+margin\b/i.test(low) && !/\b(?:ex(?:cluding)?|less|after|change|yoy|bps)\b/i.test(low)) {
    return { key: "FCF_MARGIN_PCT", priority: 5 };
  }
  if (/\b(?:operating\s+cash\s+flow|cash\s+(?:provided\s+by|from)\s+operat(?:ing|ions)|\bcfo\b)\b/i.test(low) && !/%|\b(?:margin|ratio|change|growth|yoy)\b/i.test(low)) {
    return { key: "CFO", priority: 4 };
  }
  if (/\b(?:total\s+)?(?:capital\s+expenditures?|\bcapex\b|purchases?\s+of\s+property|capitalized\s+software)\b/i.test(low) && !/%|\b(?:intensity|ratio|change|growth|yoy)\b/i.test(low)) {
    const isParentCapex = /\b(?:total\s+)?(?:capital\s+expenditures?|\bcapex\b)\b/i.test(low);
    return { key: "CAPEX", priority: isParentCapex ? 5 : 4, additive: !isParentCapex };
  }
  if (/\b(?:free\s+cash\s+flow|\bfcf\b)\b/i.test(low) && !/%|\b(?:ex(?:cluding)?|less|after|margin|conversion|ratio|yield|change|growth|yoy)\b/i.test(low)) {
    return { key: "FCF", priority: 4 };
  }
  if (/\b(?:adj(?:usted)?\.?\s+)?ebitda\b/i.test(low) && !/%|\/|\b(?:ev|multiple|margin|ratio|debt|leverage|change|growth|yoy)\b/i.test(low)) {
    return { key: "ADJ_EBITDA", priority: /\badj/i.test(low) ? 4 : 3 };
  }
  if (/\b(?:net\s+debt\s*(?:\/|\bto\b)\s*(?:(?:ltm|annualized|pro\s+forma)\s+)?(?:adj(?:usted)?\.?\s+)?ebitda|net\s+leverage(?:\s+ratio)?)\b/i.test(low) && !/\b(?:change|yoy)\b/i.test(low)) {
    return { key: "NET_DEBT_EBITDA", priority: 4 };
  }
  if (/\bnet\s+debt\b/i.test(low) && !/\/|\b(?:ebitda|to\s+ebitda|ratio|leverage|change|growth|yoy)\b/i.test(low)) return { key: "NET_DEBT", priority: 4 };
  if (/\b(?:total\s+(?:consolidated\s+|adjusted\s+)?debt|convertible\s+notes?|gross\s+debt|total\s+borrowings?)\b/i.test(low) && !/\/|\b(?:net|ebitda|ratio|leverage|change|growth|yoy)\b/i.test(low)) {
    const isParentDebt = /\b(?:total\s+(?:consolidated\s+|adjusted\s+)?debt|gross\s+debt|total\s+borrowings?)\b/i.test(low);
    return { key: "TOTAL_DEBT", priority: isParentDebt ? 5 : 4, additive: !isParentDebt };
  }
  if (/\b(?:cash(?:,?\s*cash\s+equivalents?)?(?:\s*(?:&|and)\s*(?:short-?term\s+)?(?:marketable\s+)?investments?|marketable\s+securities)?|unrestricted\s+cash|ending\s+cash)\b/i.test(low) && !/%|\b(?:flow|conversion|change\s+in|dividends?)\b/i.test(low)) {
    return { key: "CASH", priority: 4 };
  }

  return null;
}

// RT108-11: Support bare Elastic (with observability/search), Wiz (with security/cloud), Observability & APM!
const EXPLICIT_CYBER_ISSUER_OR_TERM_RE =
  /\b(?:palo\s+alto\s+networks|fortinet\b|check\s+point\s+software|zscaler\b|cloudflare\b|crowdstrike\b|sentinelone\b|okta\b|cyberark\b|sailpoint\b|rapid7\b|tenable\b|qualys\b|rubrik\b|varonis\b|gen\s+digital|wiz\s+(?:security|cloud)|datadog\b|dynatrace\b|elastic\s+(?:n\.?v\.?|search|observability|security)|\belastic\b(?=[^|]*\b(?:observability|apm|siem|security)\b)|splunk\b|new\s+relic|sumo\s+logic|grafana\s+labs|jfrog\b|cybersecurity|zero-?trust|next-?gen\s+security|\bsase\b|\bcnapp\b|\bsiem\b|\bxdr\b|\bedr\b|endpoint\s+security|cloud\s+security|identity\s+security|privileged\s+access|observability|\bapm\b|application\s+performance\s+monitoring)\b/i;

const EXPLICIT_CYBER_ISSUER_ONLY_RE =
  /\b(?:palo\s+alto\s+networks|fortinet\b|check\s+point\s+software|zscaler\b|cloudflare\b|crowdstrike\b|sentinelone\b|okta\b|cyberark\b|sailpoint\b|rapid7\b|tenable\b|qualys\b|rubrik\b|varonis\b|gen\s+digital|datadog\b|dynatrace\b|elastic\s+n\.?v\.?|splunk\b|new\s+relic|sumo\s+logic|grafana\s+labs|jfrog\b)\b/i;

function stripPeerBenchmarkText(text: string): string {
  return text
    .replace(/\(\s*(?:peer|peers|benchmark(?:ed)?|comp(?:arable)?s?|vs\.?|versus)\b[^)]*\)/gi, " ")
    .replace(/\b(?:note\s*:\s*)?(?:benchmarked\s+against|compared\s+(?:to|with|against)|peer(?:s|\s+group|\s+comp)?s?(?:\s*:)?|vs\.?\s+peer)[^|\n;]*/gi, " ");
}

function detectCyberSubsector(bannerText: string, corpus: string): CyberSubsector {
  const scoreFor = (re: RegExp) => {
    const b = bannerText.match(new RegExp(re.source, "gi"))?.length ?? 0;
    const c = corpus.match(new RegExp(re.source, "gi"))?.length ?? 0;
    return b * 3 + c;
  };
  const scores: Array<[CyberSubsector, number]> = [
    ["NETWORK_SASE_SECURITY", scoreFor(/\b(?:palo\s+alto|fortinet|check\s+point|zscaler|cloudflare|firewall|sase|zero-?trust\s+exchange|appliance|network\s+security|next-?gen\s+security)\b/i)],
    ["ENDPOINT_CLOUD_IDENTITY", scoreFor(/\b(?:crowdstrike|sentinelone|okta|cyberark|sailpoint|rapid7|tenable|qualys|rubrik|varonis|endpoint\s+security|identity\s+security|privileged\s+access|cnapp|siem|xdr|edr|falcon\s+platform)\b/i)],
    ["ENTERPRISE_OBSERVABILITY_APM", scoreFor(/\b(?:datadog|dynatrace|elastic|splunk|new\s+relic|sumo\s+logic|grafana|jfrog|observability|apm|log\s+management|telemetry|infrastructure\s+monitoring)\b/i)],
  ];
  scores.sort((a, b) => b[1] - a[1]);
  return scores[0]![1] > 0 ? scores[0]![0] : "GENERAL_CYBER_INFRA";
}

function isNonCyberSheet(bannerText: string, corpus: string, titleText = ""): boolean {
  // RT108-06: Strip parenthetical partner/vendor clauses mentioning ANY cyber/observability vendor!
  const stripPartnerClause = (s: string) =>
    stripPeerBenchmarkText(s)
      .replace(
        /\([^)]*(?:partner(?:ship)?|powered\s+by|protected\s+by|secured\s+by|integrated\s+with|using\s+(?:crowdstrike|datadog|okta|cloudflare|zscaler|palo\s+alto|fortinet|sentinelone|cyberark|splunk|dynatrace|elastic|new\s+relic|qualys|tenable|rapid7|rubrik))[^)]*\)/gi,
        " ",
      )
      .toLowerCase();
  const cleanBanner = stripPartnerClause(bannerText);
  const cleanTitle = stripPartnerClause(titleText || bannerText);
  const cleanCorpus = stripPartnerClause(corpus);
  const combined = `${cleanBanner} ${cleanCorpus}`;
  const entityPrefix = cleanTitle.replace(/^(?:company|issuer|entity|target)\s*:\s*/i, "").split(/\s*[—–|(\[]\s*|\s+-\s+/)[0]?.trim() ?? cleanTitle;

  const NON_CYBER_HARD_PATTERNS = [
    // Horizontal Non-Security SaaS / CRM / HCM / ERP & Hyperscalers (RT108-06 expanded!)
    /\b(?:salesforce\b|workday\b|servicenow\b|hubspot\b|zendesk\b|atlassian\b|shopify\b|adobe\b|intuit\b|\bsap\b|oracle\b|snowflake\b|mongodb\b|twilio\b|docusign\b|zoom\s+video|palantir\b|microsoft\b|\bazure\b|amazon\s+web\s+services|\baws\b|google\s+cloud|\bgcp\b)\b/i,
    // Space/Satellites, Water Utilities, Building Systems, TIC, Banks, REITs, Airlines, Telcos, Pharma
    /\b(?:iridium\b|rocket\s+lab|satellites?\s+in\s+orbit|american\s+water|non-?revenue\s+water|otis\s+worldwide|carrier\s+global|sgs\s+s\.?a\.?|linde\b|verizon\b|at&t\b|delta\s+air|same-?store\s+noi|ffo\s+per\s+share|cet1\b|naic\s+rbc|clinical\s+trials?|wafer\s+starts|available\s+seat\s+miles)\b/i,
  ];
  const PRIMARY_NON_CYBER_RE =
    /\b(?:salesforce|workday|servicenow|hubspot|zendesk|atlassian|shopify|adobe|intuit|sap\b|oracle|snowflake|mongodb|twilio|docusign|zoom\s+video|palantir|microsoft|azure|amazon\s+web\s+services|aws\b|google\s+cloud|gcp\b|iridium|rocket\s+lab|american\s+water|otis|carrier|sgs|linde|verizon|at&t|delta\s+air|prologis|netflix|spotify|jpmorgan|pfizer)\b/i;

  const hasPrimaryCyberIssuer = EXPLICIT_CYBER_ISSUER_ONLY_RE.test(entityPrefix);
  const hasCyberIssuer = EXPLICIT_CYBER_ISSUER_ONLY_RE.test(cleanBanner);
  const hasCyberTerm = EXPLICIT_CYBER_ISSUER_OR_TERM_RE.test(cleanBanner);

  if (PRIMARY_NON_CYBER_RE.test(entityPrefix) && !hasPrimaryCyberIssuer) {
    return true;
  }
  if (NON_CYBER_HARD_PATTERNS.some((re) => re.test(cleanBanner)) && !hasCyberIssuer) {
    return true;
  }
  if (hasCyberIssuer || hasCyberTerm) return false;
  return NON_CYBER_HARD_PATTERNS.some((re) => re.test(combined));
}

function normalizePct(
  entry: RawCellEntry,
  rowUsesPoints: boolean,
  expectedPct?: number,
  rowHasUnambiguousScale = false,
): number {
  if (entry.isPercentFmt) return entry.value * 100;
  if (entry.fromPctString) return entry.value;
  if (!rowHasUnambiguousScale && expectedPct !== undefined && Number.isFinite(expectedPct)) {
    const asPoints = entry.value;
    const asDecimal = entry.value * 100;
    const errPts = Math.abs(asPoints - expectedPct);
    const errDec = Math.abs(asDecimal - expectedPct);
    if (errPts < errDec * 0.25 && errPts <= Math.max(0.5, Math.abs(expectedPct) * 0.25)) return asPoints;
    if (errDec < errPts * 0.25 && errDec <= Math.max(0.5, Math.abs(expectedPct) * 0.25)) return asDecimal;
  }
  if (rowUsesPoints) return entry.value;
  // RT108-14: Only infer decimal fraction (0.xx -> xx%) when 0 < |v| < 1.0 (never scale raw percentage points like -1.5 or 1.8 by 100x!)
  if (Math.abs(entry.value) > 0 && Math.abs(entry.value) < 1.0) return entry.value * 100;
  return entry.value;
}

function buildRowPctPointsMap(periods: ParsedSheetTable["periods"]): Map<number, boolean> {
  const rowEntries = new Map<number, RawCellEntry[]>();
  for (const pb of periods) {
    for (const entry of pb.fields.values()) {
      if (!rowEntries.has(entry.rowIndex)) rowEntries.set(entry.rowIndex, []);
      rowEntries.get(entry.rowIndex)!.push(entry);
    }
  }
  const out = new Map<number, boolean>();
  for (const [rIdx, list] of rowEntries.entries()) {
    const hasPointVal = list.some((e) => !e.isPercentFmt && !e.fromPctString && Math.abs(e.value) >= 1.0);
    out.set(rIdx, hasPointVal);
  }
  return out;
}

function parseXlsxSheets(wb: XlsxWorkbookModel, overrideCurrency?: string): ParsedSheetTable[] {
  const tables: ParsedSheetTable[] = [];

  for (const sheet of wb.sheets) {
    if (sheet.name.startsWith("_Crossfoot_")) continue;
    const grid = new Map<
      number,
      Map<number, { raw: string; num?: number; isPercentFmt: boolean; ccy?: string; addr: string; err: boolean }>
    >();
    let maxRow = 0;
    let maxCol = 0;
    const allTexts: string[] = [sheet.name];
    let euHits = 0;
    let usHits = 0;

    for (const [addr, cell] of sheet.cells.entries()) {
      const col = cell.col;
      const row = cell.row;
      maxRow = Math.max(maxRow, row);
      maxCol = Math.max(maxCol, col);
      const effVal = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
      const rawStr = effVal !== undefined && effVal !== null ? String(effVal).trim() : "";
      if (rawStr) {
        allTexts.push(rawStr);
        if (typeof effVal === "string") {
          if (/^\(?[+-]?(?:[€£$]?\s*)?\d{1,3}(?:\.\d{3})+,\d+%?\)?$/.test(rawStr) || /^\(?[+-]?(?:[€£$]?\s*)?\d+,\d{1,2}%?\)?$/.test(rawStr)) euHits++;
          if (/^\(?[+-]?(?:[€£$]?\s*)?\d{1,3}(?:,\d{3})+\.\d+%?\)?$/.test(rawStr) || /^\(?[+-]?(?:[€£$]?\s*)?\d+\.\d{1,2}%?\)?$/.test(rawStr)) usHits++;
        }
      }
      if (!grid.has(row)) grid.set(row, new Map());
      grid.get(row)!.set(col, {
        raw: rawStr,
        num: typeof effVal === "number" && Number.isFinite(effVal) ? effVal : undefined,
        isPercentFmt: Boolean(cell.isPercentFmt) || (typeof cell.numFmt === "string" && cell.numFmt.includes("%")),
        ccy: detectCurrencyFromText(cell.numFmt || rawStr),
        addr,
        err:
          cell.rawType === "error" ||
          cell.staleCheckStatus === "EVAL_ERROR" ||
          (typeof effVal === "number" && !Number.isFinite(effVal)) ||
          isErrorToken(rawStr),
      });
    }

    if (maxRow === 0 || maxCol === 0) continue;

    let headerRow = -1;
    let periodCols: Array<{ col: number; period: string; ann: number; seq: number; seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM"; seqStep: number; isYtdOrPartial: boolean }> = [];
    for (let r = 1; r <= Math.min(maxRow, 20); r++) {
      const rowMap = grid.get(r);
      if (!rowMap) continue;
      const found: typeof periodCols = [];
      for (let c = 2; c <= maxCol; c++) {
        const cell = rowMap.get(c);
        if (!cell?.raw) continue;
        const p = detectPeriodLabel(cell.raw);
        if (p) found.push({ col: c, period: p.label, ann: p.ann, seq: p.seq, seriesKey: p.seriesKey, seqStep: p.seqStep, isYtdOrPartial: p.isYtdOrPartial });
      }
      if (found.length > periodCols.length) {
        periodCols = found;
        headerRow = r;
      }
    }
    if (headerRow < 0 || periodCols.length === 0) continue;

    let titleText = "";
    for (let r = 1; r <= Math.min(maxRow, headerRow); r++) {
      const rowMap = grid.get(r);
      if (!rowMap) continue;
      for (let c = 1; c <= maxCol; c++) {
        const cell = rowMap.get(c);
        if (cell?.raw) titleText += (titleText ? " " : "") + cell.raw;
      }
    }
    const bannerText = `${sheet.name.replace(/[_-]+/g, " ")} ${titleText}`.trim();
    const corpus = allTexts.join(" | ");
    if (isNonCyberSheet(bannerText, corpus, titleText)) continue;

    const isEuLocale = euHits > usHits;
    const hasBannerMoneyCtx =
      Boolean(detectCurrencyFromText(bannerText)) ||
      /\b(?:revenues?|arr|billings?|rpo|income|ebitda|fcf|capex|debt|profit|cash|financial)\b/i.test(bannerText);
    const isCountOnlyBanner = /\b(?:customers?|endpoints?|hosts?)\b/i.test(bannerText) && !hasBannerMoneyCtx;
    const sheetScale = isCountOnlyBanner ? 1 : (detectMoneyScaleFromText(bannerText) ?? 1);
    const sheetCountInit = isCountOnlyBanner ? (detectCountScaleFromText(bannerText) ?? 1) : 1;
    const sheetCurrency = (overrideCurrency || detectCurrencyFromText(bannerText) || "USD").toUpperCase();

    const seenPeriodCounts = new Map<string, number>();
    for (const pc of periodCols) seenPeriodCounts.set(pc.period, (seenPeriodCounts.get(pc.period) ?? 0) + 1);

    const periodBuckets = periodCols.map((pc) => ({
      col: pc.col,
      period: (seenPeriodCounts.get(pc.period) ?? 0) > 1 ? `${pc.period} (Col ${colIndexToLetter(pc.col)})` : pc.period,
      ann: pc.ann,
      seq: pc.seq,
      seriesKey: pc.seriesKey,
      seqStep: pc.seqStep,
      isYtdOrPartial: pc.isYtdOrPartial,
      fields: new Map<FieldKey, RawCellEntry>(),
      formulaErrors: [] as Array<{ label: string; raw: string; ref: CyberAuditRef }>,
    }));

    let currentSectionScale = sheetScale;
    let currentCountScale = sheetCountInit;
    let strongSignals = 0;
    let cyberSpecificSignals = 0;
    const firstPeriodCol = Math.min(...periodCols.map((pc) => pc.col));

    for (let r = headerRow + 1; r <= maxRow; r++) {
      const rowMap = grid.get(r);
      if (!rowMap) continue;
      const c1 = rowMap.get(1);
      const c2 = firstPeriodCol > 2 ? rowMap.get(2) : undefined;
      let label = "";
      if (c1?.raw && !/^\d+$/.test(c1.raw)) label = c1.raw;
      else if (c2?.raw && !/^\d+$/.test(c2.raw)) label = c2.raw;
      else label = c1?.raw || c2?.raw || "";
      if (!label) continue;

      let hasAnyPeriodVal = false;
      for (const pb of periodBuckets) {
        const c = rowMap.get(pb.col);
        if (c && (c.num !== undefined || (c.raw && (parseNumericToken(c.raw, isEuLocale) !== null || c.err)))) {
          hasAnyPeriodVal = true;
          break;
        }
      }
      if (!hasAnyPeriodVal) {
        const isCntHeader = /\b(?:customers?|customer\s+cohorts?|endpoints?|operational)\b/i.test(label) && !detectCurrencyFromText(label);
        if (isCntHeader) {
          currentCountScale = detectCountScaleFromText(label) ?? 1;
        } else {
          const secScale = detectMoneyScaleFromText(label);
          if (secScale !== undefined) {
            currentSectionScale = secScale;
            currentCountScale = 1;
          } else if (
            label.length <= 48 &&
            !/^\s*note\b/i.test(label) &&
            /\b(?:income\s+statement|balance\s+sheet|cash\s+flow|revenue\s+mix|arr|billings|rpo|capex|debt|financial\s+summary)\b/i.test(label)
          ) {
            currentSectionScale = sheetScale;
            currentCountScale = sheetCountInit;
          }
        }
        continue;
      }

      const cls = classifyCyberRow(label);
      if (!cls) continue;
      const { key, priority, additive, isStrongSignal, isCyberSpecific, negateIfPositive } = cls;
      if (isStrongSignal) strongSignals++;
      if (isCyberSpecific) cyberSpecificSignals++;

      const rowScaleOverride =
        detectRowScaleOverride(label, key, currentSectionScale, currentCountScale) ??
        (!NON_MONEY_KEYS.has(key) && key !== "AVG_ARR_CUST" && currentSectionScale !== sheetScale ? currentSectionScale : undefined);

      for (const pb of periodBuckets) {
        const cell = rowMap.get(pb.col);
        if (!cell) continue;
        const ref: CyberAuditRef = { sheet: sheet.name, address: cell.addr, label };
        if (cell.err) {
          pb.formulaErrors.push({ label, raw: cell.raw || "#ERR!", ref });
          continue;
        }
        let val: number | undefined = cell.num;
        const isPercentFmt = Boolean(cell.isPercentFmt);
        let fromPctString = false;
        let hasInlineMult = false;
        let ccy = cell.ccy;
        if (val === undefined && cell.raw) {
          const parsed = parseNumericToken(cell.raw, isEuLocale);
          if (parsed) {
            val = parsed.value;
            fromPctString = parsed.fromPctString;
            hasInlineMult = Boolean(parsed.hasInlineMult);
            ccy = ccy || parsed.ccy;
          }
        }
        if (val === undefined || !Number.isFinite(val)) continue;
        if (negateIfPositive && val > 0) val = -val;
        ccy = ccy || detectCurrencyFromText(label);

        const existing = pb.fields.get(key);
        const nextEntry: RawCellEntry = {
          value: val,
          isPercentFmt,
          fromPctString,
          hasInlineMult,
          ccy,
          rowScaleOverride,
          rowIndex: r,
          rawText: cell.raw || String(val),
          ref,
          priority,
          additive,
          sourceRefs: [ref],
        };
        if (!existing) pb.fields.set(key, nextEntry);
        else if (priority > existing.priority) pb.fields.set(key, nextEntry);
        else if (priority === existing.priority && additive && existing.additive) {
          if (existing.ccy && nextEntry.ccy && existing.ccy.toUpperCase() !== nextEntry.ccy.toUpperCase()) {
            pb.formulaErrors.push({ label, raw: `MIXED_CCY(${existing.ccy.toUpperCase()}+${nextEntry.ccy.toUpperCase()})`, ref });
          } else {
            const curScale = existing.hasInlineMult ? 1 : (existing.rowScaleOverride ?? sheetScale);
            const addScale = nextEntry.hasInlineMult ? 1 : (nextEntry.rowScaleOverride ?? sheetScale);
            existing.value = (existing.value * curScale + nextEntry.value * addScale) / curScale;
            if (!existing.ccy && nextEntry.ccy) existing.ccy = nextEntry.ccy;
            existing.sourceRefs = [...(existing.sourceRefs ?? [existing.ref]), ref];
          }
        }
      }
    }

    const cleanBanner = stripPeerBenchmarkText(bannerText);
    const hasExplicitIssuer = EXPLICIT_CYBER_ISSUER_ONLY_RE.test(cleanBanner);
    const hasExplicitTitle = EXPLICIT_CYBER_ISSUER_OR_TERM_RE.test(cleanBanner);
    const maxMatched = Math.max(...periodBuckets.map((pb) => pb.fields.size));
    // Must have explicit Cyber/Observability issuer or domain term in banner/title OR >=1 cyber-specific row with strong signals!
    if (!hasExplicitIssuer && !hasExplicitTitle && cyberSpecificSignals < 2) continue;
    if (strongSignals < 2 && !(hasExplicitTitle && maxMatched >= 3)) continue;

    const periods = periodBuckets.map(({ col: _col, ...rest }) => rest);
    tables.push({
      sheetName: sheet.name,
      bannerText,
      corpus,
      currency: sheetCurrency,
      moneyScale: sheetScale,
      subsector: detectCyberSubsector(bannerText, corpus),
      rowPctUsesPoints: buildRowPctPointsMap(periods),
      periods,
    });
  }

  return tables;
}

function parsePdfFallback(pdfDoc: PdfExtractionResult, overrideCurrency?: string): ParsedSheetTable[] {
  const bannerParts: string[] = [];
  const allParts: string[] = [];
  for (const t of pdfDoc.tables) {
    if (t.title) { bannerParts.push(t.title); allParts.push(t.title); }
    if (t.bannerText) { bannerParts.push(t.bannerText); allParts.push(t.bannerText); }
    for (const h of t.headers) if (h) allParts.push(h);
    for (const r of t.rows) {
      allParts.push(r.label);
      for (const c of r.cells) if (c.rawText) allParts.push(c.rawText);
    }
  }
  const titleText = bannerParts.join("\n");
  const bannerText = `${(pdfDoc.fileName || "").replace(/[_-]+/g, " ")} ${titleText}`.trim();
  const fullText = allParts.join("\n");
  const cleanBanner = stripPeerBenchmarkText(bannerText);
  const cleanFull = stripPeerBenchmarkText(fullText);
  if (!fullText || isNonCyberSheet(bannerText, fullText, titleText)) return [];
  const hasBannerCyber = EXPLICIT_CYBER_ISSUER_OR_TERM_RE.test(cleanBanner);
  if (!hasBannerCyber && !EXPLICIT_CYBER_ISSUER_OR_TERM_RE.test(cleanFull)) return [];

  let moneyScale = 1;
  for (const t of pdfDoc.tables) {
    const tb = `${t.title ?? ""} ${t.bannerText ?? ""}`;
    const hasMoneyCtx = Boolean(detectCurrencyFromText(tb)) || /\b(?:revenues?|arr|billings?|rpo|income|ebitda|fcf|capex|debt|financial)\b/i.test(tb);
    const isCntOnly = /\b(?:customers?|endpoints?)\b/i.test(tb) && !hasMoneyCtx;
    if (!isCntOnly) {
      const sc = detectMoneyScaleFromText(tb);
      if (sc !== undefined) {
        moneyScale = sc;
        break;
      }
    }
  }
  const currency = (overrideCurrency || detectCurrencyFromText(bannerText) || detectCurrencyFromText(fullText) || "USD").toUpperCase();
  const periodMap = new Map<string, { period: string; ann: number; seq: number; seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM"; seqStep: number; isYtdOrPartial: boolean; fields: Map<FieldKey, RawCellEntry>; formulaErrors: Array<{ label: string; raw: string; ref: CyberAuditRef }> }>();
  let strongSignals = 0;
  let cyberSpecificSignals = 0;

  for (const tbl of pdfDoc.tables) {
    const tblBanner = `${tbl.title ?? ""} ${tbl.bannerText ?? ""}`;
    const hasTblMoneyCtx = Boolean(detectCurrencyFromText(tblBanner)) || /\b(?:revenues?|arr|billings?|rpo|income|ebitda|fcf|capex|debt|financial)\b/i.test(tblBanner);
    const isCountOnlyTbl = /\b(?:customers?|endpoints?)\b/i.test(tblBanner) && !hasTblMoneyCtx;
    const tblScale = isCountOnlyTbl ? moneyScale : (detectMoneyScaleFromText(tblBanner) ?? moneyScale);
    const tblCountInit = isCountOnlyTbl ? (detectCountScaleFromText(tblBanner) ?? 1) : 1;
    const tblCcy = detectCurrencyFromText(tblBanner);
    const detectedCols: Array<{ idx: number; period: string; ann: number; seq: number; seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM"; seqStep: number; isYtdOrPartial: boolean }> = [];
    for (let hi = 0; hi < tbl.headers.length; hi++) {
      const p = detectPeriodLabel(tbl.headers[hi]!);
      if (p) detectedCols.push({ idx: hi, period: p.label, ann: p.ann, seq: p.seq, seriesKey: p.seriesKey, seqStep: p.seqStep, isYtdOrPartial: p.isYtdOrPartial });
    }
    const headerOffset = tbl.headers.length > 0 && detectedCols.length > 0 && !detectPeriodLabel(tbl.headers[0]!) ? 1 : 0;
    let currentSectionScale = tblScale;
    let currentCountScale = tblCountInit;

    for (let ri = 0; ri < tbl.rows.length; ri++) {
      const row = tbl.rows[ri]!;
      const hasAnyNumericCell = row.cells.some(
        (c) => c.rawText && (parseNumericToken(c.rawText, pdfDoc.detectedLocale === "EU") !== null || isErrorToken(c.rawText)),
      );
      if (!hasAnyNumericCell) {
        const isCntHeader = /\b(?:customers?|endpoints?|operational)\b/i.test(row.label) && !detectCurrencyFromText(row.label);
        if (isCntHeader) currentCountScale = detectCountScaleFromText(row.label) ?? 1;
        else {
          const secScale = detectMoneyScaleFromText(row.label);
          if (secScale !== undefined) { currentSectionScale = secScale; currentCountScale = 1; }
          else if (/\b(?:income\s+statement|balance\s+sheet|cash\s+flow|revenue\s+mix|arr|billings|rpo|financial\s+summary)\b/i.test(row.label)) {
            currentSectionScale = tblScale;
            currentCountScale = tblCountInit;
          }
        }
        continue;
      }

      const cls = classifyCyberRow(row.label);
      if (!cls || row.cells.length === 0) continue;
      if (cls.isStrongSignal) strongSignals++;
      if (cls.isCyberSpecific) cyberSpecificSignals++;
      const rowScaleOverride =
        detectRowScaleOverride(row.label, cls.key, currentSectionScale, currentCountScale) ??
        (!NON_MONEY_KEYS.has(cls.key) && cls.key !== "AVG_ARR_CUST" && currentSectionScale !== moneyScale ? currentSectionScale : undefined);

      const targets =
        detectedCols.length > 0
          ? detectedCols.map((dc) => ({ dc, cellIdx: dc.idx - headerOffset })).filter((x) => x.cellIdx >= 0 && x.cellIdx < row.cells.length)
          : [{ dc: { idx: 0, period: "Reported Period", ann: 1, seq: 202550, seriesKey: "FY" as const, seqStep: 2025, isYtdOrPartial: false }, cellIdx: row.cells.length - 1 }];

      for (const { dc, cellIdx } of targets) {
        const cell = row.cells[cellIdx]!;
        const ref: CyberAuditRef = { sheet: `PDF p.${tbl.page}`, address: `T${tbl.id}:R${ri + 1}C${cellIdx + 1}`, label: row.label };
        if (!periodMap.has(dc.period)) {
          periodMap.set(dc.period, {
            period: dc.period,
            ann: dc.ann,
            seq: dc.seq,
            seriesKey: dc.seriesKey,
            seqStep: dc.seqStep,
            isYtdOrPartial: dc.isYtdOrPartial,
            fields: new Map(),
            formulaErrors: [],
          });
        }
        const pb = periodMap.get(dc.period)!;
        if (isErrorToken(cell.rawText)) {
          pb.formulaErrors.push({ label: row.label, raw: cell.rawText, ref });
          continue;
        }
        const parsed = parseNumericToken(cell.rawText, pdfDoc.detectedLocale === "EU");
        if (!parsed) continue;
        let val = parsed.value;
        if (cls.negateIfPositive && val > 0) val = -val;
        const ccy = parsed.ccy || detectCurrencyFromText(row.label) || tblCcy;
        const nextEntry: RawCellEntry = {
          value: val,
          isPercentFmt: false,
          fromPctString: parsed.fromPctString,
          hasInlineMult: parsed.hasInlineMult,
          ccy,
          rowScaleOverride,
          rowIndex: ri + 1,
          rawText: cell.rawText,
          ref,
          priority: cls.priority,
          additive: cls.additive,
          sourceRefs: [ref],
        };
        const existing = pb.fields.get(cls.key);
        if (!existing) pb.fields.set(cls.key, nextEntry);
        else if (cls.priority > existing.priority) pb.fields.set(cls.key, nextEntry);
        else if (cls.priority === existing.priority && cls.additive && existing.additive) {
          if (existing.ccy && nextEntry.ccy && existing.ccy.toUpperCase() !== nextEntry.ccy.toUpperCase()) {
            pb.formulaErrors.push({ label: row.label, raw: `MIXED_CCY(${existing.ccy.toUpperCase()}+${nextEntry.ccy.toUpperCase()})`, ref });
          } else {
            const curScale = existing.hasInlineMult ? 1 : (existing.rowScaleOverride ?? moneyScale);
            const addScale = nextEntry.hasInlineMult ? 1 : (nextEntry.rowScaleOverride ?? moneyScale);
            existing.value = (existing.value * curScale + nextEntry.value * addScale) / curScale;
            if (!existing.ccy && nextEntry.ccy) existing.ccy = nextEntry.ccy;
            existing.sourceRefs = [...(existing.sourceRefs ?? [existing.ref]), ref];
          }
        }
      }
    }
  }

  const periods = [...periodMap.values()].filter((p) => p.fields.size >= 2);
  const maxMatchedPdf = Math.max(0, ...periods.map((p) => p.fields.size));
  if (periods.length === 0 || (strongSignals < 2 && !(hasBannerCyber && maxMatchedPdf >= 2)) || (!hasBannerCyber && cyberSpecificSignals < 2)) return [];

  return [
    {
      sheetName: pdfDoc.fileName || "PDF Schedule",
      bannerText,
      corpus: fullText,
      currency,
      moneyScale,
      subsector: detectCyberSubsector(bannerText, fullText),
      rowPctUsesPoints: buildRowPctPointsMap(periods),
      periods,
    },
  ];
}

export function runCybersecurityObservabilityAudit(
  input: CyberAuditInput,
  options: CyberAuditOptions = {},
): CyberAuditReport {
  const sourceName = input.sourceName ?? input.xlsxModel?.fileName ?? input.pdfDoc?.fileName ?? "cybersecurity_schedule.xlsx";
  const evaluatedAtIso = new Date().toISOString();
  const safeMat =
    options.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0
      ? options.materiality
      : undefined;

  const tables = input.xlsxModel
    ? parseXlsxSheets(input.xlsxModel, options.currency)
    : input.pdfDoc
      ? parsePdfFallback(input.pdfDoc, options.currency)
      : [];

  if (tables.length === 0) {
    return {
      sourceName,
      evaluatedAtIso,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: {
        periodCount: 0,
        currency: (options.currency || "USD").toUpperCase(),
        subsector: "GENERAL_CYBER_INFRA",
        subsectorLabel: formatCyberSubsectorLabel("GENERAL_CYBER_INFRA"),
      },
      schedule: [],
      checks: [],
      warnings: ["No Cybersecurity, Zero-Trust Identity, Cloud Security (CNAPP/SIEM) or Enterprise Observability schedule detected."],
    };
  }

  const checks: CyberAuditCheck[] = [];
  const warnings: string[] = [];
  const schedule: CyberPeriodSchedule[] = [];
  let checkSeq = 1;

  const moneyTol = (scale: number, mag: number) =>
    safeMat === 0 ? Math.max(1e-6, Math.abs(mag) * 1e-9) : Math.max(safeMat ?? 0, scale * 0.6, Math.abs(mag) * 0.002, 1.0);
  const pctTol = () => (safeMat === 0 ? 1e-4 : 0.25);
  const ratioTol = () => (safeMat === 0 ? 1e-4 : 0.04);
  const cntTol = (mag: number) => (safeMat === 0 ? 1e-6 : Math.max(1.0, Math.abs(mag) * 0.002));

  for (const tbl of tables) {
    const ccy = tbl.currency;
    const sub = tbl.subsector;
    const sortedPeriods = [...tbl.periods].sort((a, b) => a.seq - b.seq);
    const carryList: Array<{ period: string; seriesKey: "FY" | "Q" | "H" | "YTD" | "LTM"; seqStep: number; begArr?: number; endArr?: number; begArrRef?: CyberAuditRef; endArrRef?: CyberAuditRef }> = [];

    for (const pb of sortedPeriods) {
      const f = pb.fields;
      const pushCheck = (c: Omit<CyberAuditCheck, "id" | "currency">) => {
        checks.push({ id: `CYB-${checkSeq++}`, currency: ccy, ...c });
      };
      const refsOf = (...keys: FieldKey[]): CyberAuditRef[] => {
        const out: CyberAuditRef[] = [];
        for (const k of keys) {
          const e = f.get(k);
          if (!e) continue;
          if (e.sourceRefs && e.sourceRefs.length > 0) out.push(...e.sourceRefs);
          else out.push(e.ref);
        }
        return out;
      };
      const getM = (k: FieldKey): number | undefined => {
        const e = f.get(k);
        if (!e) return undefined;
        const sc = e.hasInlineMult ? 1 : (e.rowScaleOverride ?? (k === "AVG_ARR_CUST" ? 1 : tbl.moneyScale));
        return e.value * sc;
      };
      const getC = (k: FieldKey): number | undefined => {
        const e = f.get(k);
        if (!e) return undefined;
        const sc = e.hasInlineMult ? 1 : (e.rowScaleOverride ?? 1);
        return e.value * sc;
      };
      const getRaw = (k: FieldKey): number | undefined => f.get(k)?.value;
      const getP = (k: FieldKey, exp?: number): number | undefined => {
        const e = f.get(k);
        if (!e) return undefined;
        const usesPts = tbl.rowPctUsesPoints.get(e.rowIndex) ?? false;
        return normalizePct(e, usesPts, exp, e.isPercentFmt || e.fromPctString);
      };

      for (const fe of pb.formulaErrors) {
        pushCheck({
          kind: "CYBER_EVAL_ERROR",
          status: "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Formula / Currency Error in ${fe.label}`,
          detail: `Cell ${fe.ref.address} (${fe.label}) returned error ${fe.raw}.`,
          refs: [fe.ref],
        });
      }

      if (pb.ann === 0) {
        warnings.push(`${tbl.sheetName} (${pb.period}): Unquantified YTD period has unknown elapsed months; skipping annualization-dependent Magic Number & Leverage proofs.`);
      }

      const subscriptionRevenue = getM("SUB_REV");
      const productApplianceRevenue = getM("PROD_REV");
      const supportServicesRevenue = getM("SVC_REV");
      const totalRevenue = getM("TOTAL_REV");

      const begArr = getM("BEG_ARR");
      const newLogoArr = getM("NEW_LOGO_ARR");
      const expansionArr = getM("EXPANSION_ARR");
      const churnContractionArr = getM("CHURN_ARR");
      const netNewArr = getM("NET_NEW_ARR");
      const endArr = getM("END_ARR");

      const begDeferredRev = getM("BEG_DEF_REV");
      const endDeferredRev = getM("END_DEF_REV");
      const changeDeferredRev = getM("CHG_DEF_REV");
      const calculatedBillings = getM("CALC_BILLINGS");
      const currentRpo = getM("CRPO");
      const nonCurrentRpo = getM("NON_CRPO");
      const totalRpo = getM("TOTAL_RPO");

      const enterpriseCustomers = getC("ENT_CUSTOMERS");
      const largeCustomers100k = getC("CUST_100K");
      const megaCustomers1m = getC("CUST_1M");
      const avgArrPerCustomer = getM("AVG_ARR_CUST");

      const cogs = getM("COGS");
      const grossProfit = getM("GROSS_PROFIT");
      const rdExpense = getM("RD_EXPENSE");
      const smExpense = getM("SM_EXPENSE");
      const magicNumber = getRaw("MAGIC_NUM");

      const gaapOpIncome = getM("GAAP_OP_INC");
      const sbcExpense = getM("SBC_EXPENSE");
      const nonGaapAdj = getM("NONGAAP_ADJ");
      const nonGaapOpIncome = getM("NONGAAP_OP_INC");

      const operatingCashFlow = getM("CFO");
      const totalCapex = getM("CAPEX");
      const freeCashFlow = getM("FCF");
      const adjEbitda = getM("ADJ_EBITDA");
      const totalDebt = getM("TOTAL_DEBT");
      const cashAndMarketable = getM("CASH");
      const netDebt = getM("NET_DEBT");
      const netDebtToEbitda = getRaw("NET_DEBT_EBITDA");

      // Strict non-negative domain guards
      const nonNegPairs: Array<[FieldKey, string, number | undefined, CyberAuditCheck["unit"]]> = [
        ["TOTAL_REV", "Total Revenue", totalRevenue, "MONEY"],
        ["SUB_REV", "Subscription Revenue", subscriptionRevenue, "MONEY"],
        ["PROD_REV", "Product / Appliance Revenue", productApplianceRevenue, "MONEY"],
        ["SVC_REV", "Support / Services Revenue", supportServicesRevenue, "MONEY"],
        ["BEG_ARR", "Beginning ARR", begArr, "MONEY"],
        ["NEW_LOGO_ARR", "New Logo ARR", newLogoArr, "MONEY"],
        ["EXPANSION_ARR", "Expansion ARR", expansionArr, "MONEY"],
        ["END_ARR", "Ending ARR", endArr, "MONEY"],
        ["CALC_BILLINGS", "Calculated Billings", calculatedBillings, "MONEY"],
        ["BEG_DEF_REV", "Beginning Deferred Revenue", begDeferredRev, "MONEY"],
        ["END_DEF_REV", "Ending Deferred Revenue", endDeferredRev, "MONEY"],
        ["CRPO", "Current RPO (cRPO)", currentRpo, "MONEY"],
        ["NON_CRPO", "Non-Current RPO", nonCurrentRpo, "MONEY"],
        ["TOTAL_RPO", "Total RPO", totalRpo, "MONEY"],
        ["ENT_CUSTOMERS", "Enterprise Customers", enterpriseCustomers, "COUNT"],
        ["CUST_100K", "$100K+ ARR Customers", largeCustomers100k, "COUNT"],
        ["CUST_1M", "$1M+ ARR Customers", megaCustomers1m, "COUNT"],
        ["AVG_ARR_CUST", "Avg ARR per Customer", avgArrPerCustomer, "MONEY"],
        ["TOTAL_DEBT", "Total Debt", totalDebt, "MONEY"],
        ["CASH", "Cash & Marketable Securities", cashAndMarketable, "MONEY"],
      ];
      for (const [k, nm, v, unit] of nonNegPairs) {
        if (v !== undefined && v < 0) {
          pushCheck({
            kind: "CYBER_DOMAIN_PROOF",
            status: "FAIL",
            sheetName: tbl.sheetName,
            period: pb.period,
            title: `${pb.period}: Negative ${nm}`,
            detail: `${nm} cannot be negative (reported ${fmtNum(v, 2)}).`,
            expectedValue: 0,
            actualValue: v,
            variance: v,
            unit,
            refs: refsOf(k),
          });
        }
      }
      if (currentRpo !== undefined && totalRpo !== undefined && currentRpo > totalRpo + moneyTol(tbl.moneyScale, totalRpo)) {
        pushCheck({
          kind: "CYBER_DOMAIN_PROOF",
          status: "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Impossible Current RPO Exceeding Total RPO`,
          detail: `Current RPO (${formatCyberMoney(currentRpo, ccy)}) exceeds Total RPO (${formatCyberMoney(totalRpo, ccy)}).`,
          expectedValue: totalRpo,
          actualValue: currentRpo,
          variance: currentRpo - totalRpo,
          unit: "MONEY",
          refs: refsOf("CRPO", "TOTAL_RPO"),
        });
      }
      if (megaCustomers1m !== undefined && largeCustomers100k !== undefined && megaCustomers1m > largeCustomers100k) {
        pushCheck({
          kind: "CYBER_DOMAIN_PROOF",
          status: "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Impossible $1M+ Customers Exceeding $100K+ Customers`,
          detail: `$1M+ ARR Customers (${fmtNum(megaCustomers1m, 0)}) exceeds $100K+ ARR Customers (${fmtNum(largeCustomers100k, 0)}).`,
          expectedValue: largeCustomers100k,
          actualValue: megaCustomers1m,
          variance: megaCustomers1m - largeCustomers100k,
          unit: "COUNT",
          refs: refsOf("CUST_1M", "CUST_100K"),
        });
      }
      // RT108-16: Reject $100K+ ARR Customers exceeding Total Enterprise Customers!
      if (largeCustomers100k !== undefined && enterpriseCustomers !== undefined && largeCustomers100k > enterpriseCustomers) {
        pushCheck({
          kind: "CYBER_DOMAIN_PROOF",
          status: "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Impossible $100K+ Customers Exceeding Total Enterprise Customers`,
          detail: `$100K+ ARR Customers (${fmtNum(largeCustomers100k, 0)}) exceeds Total Enterprise Customers (${fmtNum(enterpriseCustomers, 0)}).`,
          expectedValue: enterpriseCustomers,
          actualValue: largeCustomers100k,
          variance: largeCustomers100k - enterpriseCustomers,
          unit: "COUNT",
          refs: refsOf("CUST_100K", "ENT_CUSTOMERS"),
        });
      }

      // Disambiguate percentages (RT108-07: require BOTH Expansion & Churn for expNrr, and gate un-annualized expArrGrowth/expNrr/expGrr on pb.ann === 1!)
      const expSubMix = subscriptionRevenue !== undefined && totalRevenue && totalRevenue > 0 ? (subscriptionRevenue / totalRevenue) * 100 : undefined;
      const subscriptionMixPct = getP("SUB_MIX_PCT", expSubMix);
      const revenueGrowthPct = getP("REV_GROWTH_PCT");
      const expArrGrowth = pb.ann === 1 && begArr && begArr > 0 && endArr !== undefined ? ((endArr - begArr) / begArr) * 100 : undefined;
      const arrGrowthPct = getP("ARR_GROWTH_PCT", expArrGrowth);
      const expNrr =
        pb.ann === 1 && begArr && begArr > 0 && expansionArr !== undefined && churnContractionArr !== undefined
          ? ((begArr + expansionArr - Math.abs(churnContractionArr)) / begArr) * 100
          : undefined;
      const nrrPct = getP("NRR_PCT", expNrr);
      const expGrr =
        pb.ann === 1 && begArr && begArr > 0 && churnContractionArr !== undefined
          ? ((begArr - Math.abs(churnContractionArr)) / begArr) * 100
          : undefined;
      const grrPct = getP("GRR_PCT", expGrr);
      const expCrpoShare = currentRpo !== undefined && totalRpo && totalRpo > 0 ? (currentRpo / totalRpo) * 100 : undefined;
      const crpoSharePct = getP("CRPO_SHARE_PCT", expCrpoShare);
      const multiModuleAdoptionPct = getP("MODULE_ADOPT_PCT");
      const expGm = grossProfit !== undefined && totalRevenue && totalRevenue > 0 ? (grossProfit / totalRevenue) * 100 : undefined;
      const grossMarginPct = getP("GROSS_MARGIN_PCT", expGm);
      const subGrossMarginPct = getP("SUB_GROSS_MARGIN_PCT");
      const expRdPct = rdExpense !== undefined && totalRevenue && totalRevenue > 0 ? (Math.abs(rdExpense) / totalRevenue) * 100 : undefined;
      const rdPctRev = getP("RD_PCT_REV", expRdPct);
      const expSmPct = smExpense !== undefined && totalRevenue && totalRevenue > 0 ? (Math.abs(smExpense) / totalRevenue) * 100 : undefined;
      const smPctRev = getP("SM_PCT_REV", expSmPct);
      const expSbcPct = sbcExpense !== undefined && totalRevenue && totalRevenue > 0 ? (Math.abs(sbcExpense) / totalRevenue) * 100 : undefined;
      const sbcPctRev = getP("SBC_PCT_REV", expSbcPct);
      const expNonGaapOpM = nonGaapOpIncome !== undefined && totalRevenue && totalRevenue > 0 ? (nonGaapOpIncome / totalRevenue) * 100 : undefined;
      const nonGaapOpMarginPct = getP("NONGAAP_OP_MARGIN_PCT", expNonGaapOpM);
      const expFcfM = freeCashFlow !== undefined && totalRevenue && totalRevenue > 0 ? (freeCashFlow / totalRevenue) * 100 : undefined;
      const fcfMarginPct = getP("FCF_MARGIN_PCT", expFcfM);
      const expFcfExSbcM = freeCashFlow !== undefined && sbcExpense !== undefined && totalRevenue && totalRevenue > 0
        ? ((freeCashFlow - Math.abs(sbcExpense)) / totalRevenue) * 100
        : undefined;
      const fcfExSbcMarginPct = getP("FCF_EX_SBC_MARGIN_PCT", expFcfExSbcM);
      const expR40 = (revenueGrowthPct ?? arrGrowthPct) !== undefined && (fcfMarginPct ?? nonGaapOpMarginPct) !== undefined
        ? (revenueGrowthPct ?? arrGrowthPct)! + (fcfMarginPct ?? nonGaapOpMarginPct)!
        : undefined;
      const ruleOf40Pct = getP("RULE_OF_40", expR40);

      for (const [k, nm, v] of [
        ["SUB_MIX_PCT", "Subscription Revenue Mix %", subscriptionMixPct],
        ["GRR_PCT", "Gross Revenue Retention (GRR) %", grrPct],
        ["CRPO_SHARE_PCT", "Current RPO Share %", crpoSharePct],
        ["MODULE_ADOPT_PCT", "Multi-Module Adoption %", multiModuleAdoptionPct],
        ["RD_PCT_REV", "R&D % of Revenue", rdPctRev],
        ["SM_PCT_REV", "S&M % of Revenue", smPctRev],
        ["SBC_PCT_REV", "SBC % of Revenue", sbcPctRev],
      ] as Array<[FieldKey, string, number | undefined]>) {
        if (v !== undefined && (v < 0 || v > 100)) {
          const bound = v < 0 ? 0 : 100;
          pushCheck({
            kind: "CYBER_DOMAIN_PROOF",
            status: "FAIL",
            sheetName: tbl.sheetName,
            period: pb.period,
            title: `${pb.period}: Out-of-Range ${nm}`,
            detail: `${nm} must lie in [0%, 100%] (reported ${fmtNum(v, 2)}%).`,
            expectedValue: bound,
            actualValue: v,
            variance: v - bound,
            unit: "PCT",
            refs: refsOf(k),
          });
        }
      }
      if (grossMarginPct !== undefined && grossMarginPct > 100) {
        pushCheck({
          kind: "CYBER_DOMAIN_PROOF",
          status: "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Impossible Gross Margin > 100%`,
          detail: `Gross Margin cannot exceed 100% (reported ${fmtNum(grossMarginPct, 2)}%).`,
          expectedValue: 100,
          actualValue: grossMarginPct,
          variance: grossMarginPct - 100,
          unit: "PCT",
          refs: refsOf("GROSS_MARGIN_PCT"),
        });
      }
      if (subGrossMarginPct !== undefined && subGrossMarginPct > 100) {
        pushCheck({
          kind: "CYBER_DOMAIN_PROOF",
          status: "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Impossible Subscription Gross Margin > 100%`,
          detail: `Subscription Gross Margin cannot exceed 100% (reported ${fmtNum(subGrossMarginPct, 2)}%).`,
          expectedValue: 100,
          actualValue: subGrossMarginPct,
          variance: subGrossMarginPct - 100,
          unit: "PCT",
          refs: refsOf("SUB_GROSS_MARGIN_PCT"),
        });
      }
      if (grrPct !== undefined && nrrPct !== undefined && grrPct > nrrPct + pctTol()) {
        pushCheck({
          kind: "CYBER_DOMAIN_PROOF",
          status: "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Impossible GRR Exceeding NRR`,
          detail: `Gross Revenue Retention (${fmtNum(grrPct, 2)}%) cannot exceed Net Revenue Retention (${fmtNum(nrrPct, 2)}%).`,
          expectedValue: nrrPct,
          actualValue: grrPct,
          variance: grrPct - nrrPct,
          unit: "PCT",
          refs: refsOf("GRR_PCT", "NRR_PCT"),
        });
      }

      // 1. CYBER_REV_MIX_PROOF
      const revKeys: FieldKey[] = ["SUB_REV", "PROD_REV", "SVC_REV"];
      if (totalRevenue !== undefined && revKeys.filter((k) => f.has(k)).length >= 2) {
        const expRev = (subscriptionRevenue ?? 0) + (productApplianceRevenue ?? 0) + (supportServicesRevenue ?? 0);
        const diff = totalRevenue - expRev;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(totalRevenue), Math.abs(expRev)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "CYBER_REV_MIX_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Cybersecurity & Observability Revenue Mix Cross-Foot`,
          detail: ok
            ? `Subscription (${formatCyberMoney(subscriptionRevenue ?? 0, ccy)}) + Product (${formatCyberMoney(productApplianceRevenue ?? 0, ccy)}) + Support/Services (${formatCyberMoney(supportServicesRevenue ?? 0, ccy)}) = Total Revenue (${formatCyberMoney(totalRevenue, ccy)}).`
            : `Segment sum (${formatCyberMoney(expRev, ccy)}) differs from Total Revenue (${formatCyberMoney(totalRevenue, ccy)}, variance ${formatCyberMoney(diff, ccy)}).`,
          expectedValue: expRev,
          actualValue: totalRevenue,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("SUB_REV", "PROD_REV", "SVC_REV", "TOTAL_REV"),
        });
      }
      if (subscriptionMixPct !== undefined && expSubMix !== undefined) {
        const diff = subscriptionMixPct - expSubMix;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "CYBER_REV_MIX_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Subscription Revenue Mix % Proof`,
          detail: ok
            ? `Subscription Mix ${fmtNum(subscriptionMixPct, 2)}% matches Subscription ÷ Total Revenue (${fmtNum(expSubMix, 2)}%).`
            : `Reported Subscription Mix ${fmtNum(subscriptionMixPct, 2)}% differs from implied ${fmtNum(expSubMix, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expSubMix,
          actualValue: subscriptionMixPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("SUB_REV", "TOTAL_REV", "SUB_MIX_PCT"),
        });
      }

      // 2. CYBER_ARR_ROLLFORWARD_PROOF
      if (netNewArr !== undefined && (newLogoArr !== undefined || expansionArr !== undefined || churnContractionArr !== undefined)) {
        const expNetNew = (newLogoArr ?? 0) + (expansionArr ?? 0) - Math.abs(churnContractionArr ?? 0);
        const diff = netNewArr - expNetNew;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(netNewArr), Math.abs(expNetNew)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "CYBER_ARR_ROLLFORWARD_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Net New ARR Component Bridge`,
          detail: ok
            ? `New Logo (${formatCyberMoney(newLogoArr ?? 0, ccy)}) + Expansion (${formatCyberMoney(expansionArr ?? 0, ccy)}) − Churn (${formatCyberMoney(Math.abs(churnContractionArr ?? 0), ccy)}) = Net New ARR (${formatCyberMoney(netNewArr, ccy)}).`
            : `Implied Net New ARR (${formatCyberMoney(expNetNew, ccy)}) differs from reported (${formatCyberMoney(netNewArr, ccy)}, variance ${formatCyberMoney(diff, ccy)}).`,
          expectedValue: expNetNew,
          actualValue: netNewArr,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("NEW_LOGO_ARR", "EXPANSION_ARR", "CHURN_ARR", "NET_NEW_ARR"),
        });
      }
      if (begArr !== undefined && endArr !== undefined) {
        const deltaArr = netNewArr ?? (newLogoArr !== undefined || expansionArr !== undefined || churnContractionArr !== undefined ? (newLogoArr ?? 0) + (expansionArr ?? 0) - Math.abs(churnContractionArr ?? 0) : undefined);
        if (deltaArr !== undefined) {
          const expEndArr = begArr + deltaArr;
          const diff = endArr - expEndArr;
          const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(endArr), Math.abs(expEndArr)));
          const ok = Math.abs(diff) <= tol;
          pushCheck({
            kind: "CYBER_ARR_ROLLFORWARD_PROOF",
            status: ok ? "PASS" : "FAIL",
            sheetName: tbl.sheetName,
            period: pb.period,
            title: `${pb.period}: Annual Recurring Revenue (ARR) Rollforward`,
            detail: ok
              ? `Beg ARR (${formatCyberMoney(begArr, ccy)}) + Net New ARR (${formatCyberMoney(deltaArr, ccy)}) = Ending ARR (${formatCyberMoney(endArr, ccy)}).`
              : `Implied Ending ARR (${formatCyberMoney(expEndArr, ccy)}) differs from reported (${formatCyberMoney(endArr, ccy)}, variance ${formatCyberMoney(diff, ccy)}).`,
            expectedValue: expEndArr,
            actualValue: endArr,
            variance: diff,
            unit: "MONEY",
            refs: refsOf("BEG_ARR", "NET_NEW_ARR", "NEW_LOGO_ARR", "EXPANSION_ARR", "CHURN_ARR", "END_ARR"),
          });
        }
      }
      if (arrGrowthPct !== undefined && expArrGrowth !== undefined && pb.ann === 1) {
        const diff = arrGrowthPct - expArrGrowth;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "CYBER_ARR_ROLLFORWARD_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: ARR YoY Growth % Proof`,
          detail: ok
            ? `ARR Growth ${fmtNum(arrGrowthPct, 2)}% matches (Ending − Beginning) ÷ Beginning ARR (${fmtNum(expArrGrowth, 2)}%).`
            : `Reported ARR Growth ${fmtNum(arrGrowthPct, 2)}% differs from implied ${fmtNum(expArrGrowth, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expArrGrowth,
          actualValue: arrGrowthPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("BEG_ARR", "END_ARR", "ARR_GROWTH_PCT"),
        });
      }

      // 4. CYBER_BILLINGS_DEFERRED_PROOF
      const effChgDef = changeDeferredRev ?? (endDeferredRev !== undefined && begDeferredRev !== undefined ? endDeferredRev - begDeferredRev : undefined);
      if (changeDeferredRev !== undefined && begDeferredRev !== undefined && endDeferredRev !== undefined) {
        const expChg = endDeferredRev - begDeferredRev;
        const diff = changeDeferredRev - expChg;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(endDeferredRev), Math.abs(begDeferredRev)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "CYBER_BILLINGS_DEFERRED_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Change in Deferred Revenue Proof`,
          detail: ok
            ? `ΔDeferred Revenue (${formatCyberMoney(changeDeferredRev, ccy)}) matches Ending (${formatCyberMoney(endDeferredRev, ccy)}) − Beginning (${formatCyberMoney(begDeferredRev, ccy)}).`
            : `Reported ΔDeferred Revenue (${formatCyberMoney(changeDeferredRev, ccy)}) differs from End − Beg (${formatCyberMoney(expChg, ccy)}, variance ${formatCyberMoney(diff, ccy)}).`,
          expectedValue: expChg,
          actualValue: changeDeferredRev,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("BEG_DEF_REV", "END_DEF_REV", "CHG_DEF_REV"),
        });
      }
      if (calculatedBillings !== undefined && totalRevenue !== undefined && effChgDef !== undefined) {
        const expBillings = totalRevenue + effChgDef;
        const diff = calculatedBillings - expBillings;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(calculatedBillings), Math.abs(expBillings)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "CYBER_BILLINGS_DEFERRED_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Calculated Billings = Revenue + ΔDeferred Revenue`,
          detail: ok
            ? `Total Revenue (${formatCyberMoney(totalRevenue, ccy)}) + ΔDeferred Revenue (${formatCyberMoney(effChgDef, ccy)}) = Calculated Billings (${formatCyberMoney(calculatedBillings, ccy)}).`
            : `Implied Calculated Billings (${formatCyberMoney(expBillings, ccy)}) differs from reported (${formatCyberMoney(calculatedBillings, ccy)}, variance ${formatCyberMoney(diff, ccy)}).`,
          expectedValue: expBillings,
          actualValue: calculatedBillings,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("TOTAL_REV", "BEG_DEF_REV", "END_DEF_REV", "CHG_DEF_REV", "CALC_BILLINGS"),
        });
      }

      // 5. CYBER_RPO_SPLIT_PROOF
      if (currentRpo !== undefined && nonCurrentRpo !== undefined && totalRpo !== undefined) {
        const expRpo = currentRpo + nonCurrentRpo;
        const diff = totalRpo - expRpo;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(totalRpo), Math.abs(expRpo)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "CYBER_RPO_SPLIT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Current RPO + Non-Current RPO = Total RPO`,
          detail: ok
            ? `cRPO (${formatCyberMoney(currentRpo, ccy)}) + Non-Current RPO (${formatCyberMoney(nonCurrentRpo, ccy)}) = Total RPO (${formatCyberMoney(totalRpo, ccy)}).`
            : `cRPO + Non-Current RPO (${formatCyberMoney(expRpo, ccy)}) differs from Total RPO (${formatCyberMoney(totalRpo, ccy)}, variance ${formatCyberMoney(diff, ccy)}).`,
          expectedValue: expRpo,
          actualValue: totalRpo,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("CRPO", "NON_CRPO", "TOTAL_RPO"),
        });
      }
      if (crpoSharePct !== undefined && expCrpoShare !== undefined) {
        const diff = crpoSharePct - expCrpoShare;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "CYBER_RPO_SPLIT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Current RPO (cRPO) Share % Proof`,
          detail: ok
            ? `cRPO Share ${fmtNum(crpoSharePct, 2)}% matches cRPO ÷ Total RPO (${fmtNum(expCrpoShare, 2)}%).`
            : `Reported cRPO Share ${fmtNum(crpoSharePct, 2)}% differs from implied ${fmtNum(expCrpoShare, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expCrpoShare,
          actualValue: crpoSharePct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("CRPO", "TOTAL_RPO", "CRPO_SHARE_PCT"),
        });
      }

      // 6. CYBER_NRR_GRR_PROOF
      if (nrrPct !== undefined && expNrr !== undefined && pb.ann === 1) {
        const diff = nrrPct - expNrr;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "CYBER_NRR_GRR_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Net Revenue Retention (NRR) % Proof`,
          detail: ok
            ? `NRR ${fmtNum(nrrPct, 2)}% matches (Beg ARR + Expansion − Churn) ÷ Beg ARR (${fmtNum(expNrr, 2)}%).`
            : `Reported NRR ${fmtNum(nrrPct, 2)}% differs from implied ${fmtNum(expNrr, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expNrr,
          actualValue: nrrPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("BEG_ARR", "EXPANSION_ARR", "CHURN_ARR", "NRR_PCT"),
        });
      }
      if (grrPct !== undefined && expGrr !== undefined && pb.ann === 1) {
        const diff = grrPct - expGrr;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "CYBER_NRR_GRR_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Gross Revenue Retention (GRR) % Proof`,
          detail: ok
            ? `GRR ${fmtNum(grrPct, 2)}% matches (Beg ARR − Churn) ÷ Beg ARR (${fmtNum(expGrr, 2)}%).`
            : `Reported GRR ${fmtNum(grrPct, 2)}% differs from implied ${fmtNum(expGrr, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expGrr,
          actualValue: grrPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("BEG_ARR", "CHURN_ARR", "GRR_PCT"),
        });
      }

      // 7. CYBER_LARGE_CUST_ARR_PROOF (RT108-13: Honor materiality: 0 strictly!)
      if (enterpriseCustomers !== undefined && avgArrPerCustomer !== undefined && endArr !== undefined) {
        const expCustArr = enterpriseCustomers * avgArrPerCustomer;
        const diff = endArr - expCustArr;
        const baseTol = moneyTol(tbl.moneyScale, Math.max(Math.abs(endArr), Math.abs(expCustArr)));
        const tol = safeMat === 0 ? baseTol : Math.max(baseTol, Math.abs(endArr) * 0.005);
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "CYBER_LARGE_CUST_ARR_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Enterprise Customers × Avg ARR = Ending ARR`,
          detail: ok
            ? `${fmtNum(enterpriseCustomers, 0)} Customers × ${formatCyberMoney(avgArrPerCustomer, ccy)} = ${formatCyberMoney(expCustArr, ccy)}, tying Ending ARR ${formatCyberMoney(endArr, ccy)}.`
            : `Customers × Avg ARR (${formatCyberMoney(expCustArr, ccy)}) differs from Ending ARR ${formatCyberMoney(endArr, ccy)} (variance ${formatCyberMoney(diff, ccy)}).`,
          expectedValue: expCustArr,
          actualValue: endArr,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("ENT_CUSTOMERS", "AVG_ARR_CUST", "END_ARR"),
        });
      }

      // 8. CYBER_GROSS_MARGIN_PROOF
      if (totalRevenue !== undefined && cogs !== undefined && grossProfit !== undefined) {
        const expGp = totalRevenue - Math.abs(cogs);
        const diff = grossProfit - expGp;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(grossProfit), Math.abs(expGp)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "CYBER_GROSS_MARGIN_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Gross Profit (Revenue − COGS) Cross-Foot`,
          detail: ok
            ? `Total Revenue (${formatCyberMoney(totalRevenue, ccy)}) − COGS (${formatCyberMoney(Math.abs(cogs), ccy)}) = Gross Profit (${formatCyberMoney(grossProfit, ccy)}).`
            : `Implied Gross Profit (${formatCyberMoney(expGp, ccy)}) differs from reported (${formatCyberMoney(grossProfit, ccy)}, variance ${formatCyberMoney(diff, ccy)}).`,
          expectedValue: expGp,
          actualValue: grossProfit,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("TOTAL_REV", "COGS", "GROSS_PROFIT"),
        });
      }
      if (grossMarginPct !== undefined && expGm !== undefined) {
        const diff = grossMarginPct - expGm;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "CYBER_GROSS_MARGIN_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Gross Margin % Proof`,
          detail: ok
            ? `Gross Margin ${fmtNum(grossMarginPct, 2)}% matches Gross Profit ÷ Revenue (${fmtNum(expGm, 2)}%).`
            : `Reported Gross Margin ${fmtNum(grossMarginPct, 2)}% differs from implied ${fmtNum(expGm, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expGm,
          actualValue: grossMarginPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("GROSS_PROFIT", "TOTAL_REV", "GROSS_MARGIN_PCT"),
        });
      }

      // 9. CYBER_OPEX_RATIO_PROOF (R&D %, S&M %, Magic Number)
      if (rdPctRev !== undefined && expRdPct !== undefined) {
        const diff = rdPctRev - expRdPct;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "CYBER_OPEX_RATIO_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: R&D % of Revenue Proof`,
          detail: ok
            ? `R&D Intensity ${fmtNum(rdPctRev, 2)}% matches R&D ÷ Revenue (${fmtNum(expRdPct, 2)}%).`
            : `Reported R&D Intensity ${fmtNum(rdPctRev, 2)}% differs from implied ${fmtNum(expRdPct, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expRdPct,
          actualValue: rdPctRev,
          variance: diff,
          unit: "PCT",
          refs: refsOf("RD_EXPENSE", "TOTAL_REV", "RD_PCT_REV"),
        });
      }
      if (smPctRev !== undefined && expSmPct !== undefined) {
        const diff = smPctRev - expSmPct;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "CYBER_OPEX_RATIO_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: S&M % of Revenue Proof`,
          detail: ok
            ? `S&M Intensity ${fmtNum(smPctRev, 2)}% matches S&M ÷ Revenue (${fmtNum(expSmPct, 2)}%).`
            : `Reported S&M Intensity ${fmtNum(smPctRev, 2)}% differs from implied ${fmtNum(expSmPct, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expSmPct,
          actualValue: smPctRev,
          variance: diff,
          unit: "PCT",
          refs: refsOf("SM_EXPENSE", "TOTAL_REV", "SM_PCT_REV"),
        });
      }
      // RT108-12: Net New ARR is already an annual run-rate delta, so Net New ARR / S&M applies cleanly across FY, Q, H & YTD!
      const effNetNewForMagic = netNewArr ?? (begArr !== undefined && endArr !== undefined ? endArr - begArr : undefined);
      if (magicNumber !== undefined && effNetNewForMagic !== undefined && smExpense && Math.abs(smExpense) > 0) {
        const expMagic = effNetNewForMagic / Math.abs(smExpense);
        const diff = magicNumber - expMagic;
        const ok = Math.abs(diff) <= ratioTol();
        pushCheck({
          kind: "CYBER_OPEX_RATIO_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: SaaS Magic Number (Net New ARR ÷ S&M) Proof`,
          detail: ok
            ? `Magic Number ${fmtNum(magicNumber, 2)}× matches Net New ARR ÷ S&M (${fmtNum(expMagic, 2)}×).`
            : `Reported Magic Number ${fmtNum(magicNumber, 2)}× differs from implied ${fmtNum(expMagic, 2)}× (variance ${fmtNum(diff, 2)}×).`,
          expectedValue: expMagic,
          actualValue: magicNumber,
          variance: diff,
          unit: "RATIO",
          refs: refsOf("NET_NEW_ARR", "SM_EXPENSE", "MAGIC_NUM"),
        });
      }

      // 10. CYBER_RULE_OF_40_PROOF (RT108-08: Respect explicit ARR vs Revenue growth basis AND explicit Op Margin vs FCF Margin basis — no silent cross-basis fallback!)
      const r40Lbl = f.get("RULE_OF_40")?.ref.label ?? "";
      const wantsArrG = /\barr\b/i.test(r40Lbl);
      const wantsRevG = /\brev(?:enue)?\b/i.test(r40Lbl);
      const effGrowth = wantsArrG ? arrGrowthPct : wantsRevG ? revenueGrowthPct : (revenueGrowthPct ?? arrGrowthPct);
      const wantsOp = /\b(?:operating|op\.?|ebit)\b/i.test(r40Lbl);
      const wantsFcf = /\bfcf|free\s+cash\b/i.test(r40Lbl);
      if (ruleOf40Pct !== undefined && effGrowth !== undefined) {
        const r40Fcf = fcfMarginPct !== undefined ? effGrowth + fcfMarginPct : undefined;
        const r40Op = nonGaapOpMarginPct !== undefined ? effGrowth + nonGaapOpMarginPct : undefined;
        const chosenR40 = wantsFcf
          ? r40Fcf
          : wantsOp
            ? r40Op
            : r40Fcf !== undefined && r40Op !== undefined
              ? Math.abs(ruleOf40Pct - r40Fcf) <= Math.abs(ruleOf40Pct - r40Op)
                ? r40Fcf
                : r40Op
              : (r40Fcf ?? r40Op);
        if (chosenR40 !== undefined) {
          const basisName = chosenR40 === r40Fcf ? "FCF Margin" : "Non-GAAP Op Margin";
          const diff = ruleOf40Pct - chosenR40;
          const ok = Math.abs(diff) <= pctTol();
          pushCheck({
            kind: "CYBER_RULE_OF_40_PROOF",
            status: ok ? "PASS" : "FAIL",
            sheetName: tbl.sheetName,
            period: pb.period,
            title: `${pb.period}: Rule of 40 (Growth % + ${basisName} %) Proof`,
            detail: ok
              ? `Rule of 40 ${fmtNum(ruleOf40Pct, 2)}% matches Growth (${fmtNum(effGrowth, 2)}%) + ${basisName} (${fmtNum(chosenR40 - effGrowth, 2)}%) = ${fmtNum(chosenR40, 2)}%.`
              : `Reported Rule of 40 ${fmtNum(ruleOf40Pct, 2)}% differs from implied ${fmtNum(chosenR40, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
            expectedValue: chosenR40,
            actualValue: ruleOf40Pct,
            variance: diff,
            unit: "PCT",
            refs: refsOf(wantsArrG ? "ARR_GROWTH_PCT" : "REV_GROWTH_PCT", chosenR40 === r40Fcf ? "FCF_MARGIN_PCT" : "NONGAAP_OP_MARGIN_PCT", "RULE_OF_40"),
          });
        }
      }

      // 11. CYBER_NONGAAP_BRIDGE_PROOF
      if (gaapOpIncome !== undefined && sbcExpense !== undefined && nonGaapOpIncome !== undefined) {
        const expNgOp = gaapOpIncome + Math.abs(sbcExpense) + (nonGaapAdj ?? 0);
        const diff = nonGaapOpIncome - expNgOp;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(nonGaapOpIncome), Math.abs(expNgOp)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "CYBER_NONGAAP_BRIDGE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Non-GAAP Operating Income Bridge (GAAP + SBC + Adj)`,
          detail: ok
            ? `GAAP OpInc (${formatCyberMoney(gaapOpIncome, ccy)}) + SBC (${formatCyberMoney(Math.abs(sbcExpense), ccy)})${nonGaapAdj ? ` + Adj (${formatCyberMoney(nonGaapAdj, ccy)})` : ""} = Non-GAAP OpInc (${formatCyberMoney(nonGaapOpIncome, ccy)}).`
            : `Implied Non-GAAP OpInc (${formatCyberMoney(expNgOp, ccy)}) differs from reported (${formatCyberMoney(nonGaapOpIncome, ccy)}, variance ${formatCyberMoney(diff, ccy)}).`,
          expectedValue: expNgOp,
          actualValue: nonGaapOpIncome,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("GAAP_OP_INC", "SBC_EXPENSE", "NONGAAP_ADJ", "NONGAAP_OP_INC"),
        });
      }
      if (nonGaapOpMarginPct !== undefined && expNonGaapOpM !== undefined) {
        const diff = nonGaapOpMarginPct - expNonGaapOpM;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "CYBER_NONGAAP_BRIDGE_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Non-GAAP Operating Margin % Proof`,
          detail: ok
            ? `Non-GAAP Op Margin ${fmtNum(nonGaapOpMarginPct, 2)}% matches Non-GAAP OpInc ÷ Revenue (${fmtNum(expNonGaapOpM, 2)}%).`
            : `Reported Non-GAAP Op Margin ${fmtNum(nonGaapOpMarginPct, 2)}% differs from implied ${fmtNum(expNonGaapOpM, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expNonGaapOpM,
          actualValue: nonGaapOpMarginPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("NONGAAP_OP_INC", "TOTAL_REV", "NONGAAP_OP_MARGIN_PCT"),
        });
      }

      // 12. CYBER_SBC_INTENSITY_PROOF
      if (sbcPctRev !== undefined && expSbcPct !== undefined) {
        const diff = sbcPctRev - expSbcPct;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "CYBER_SBC_INTENSITY_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Stock-Based Compensation (SBC) % of Revenue Proof`,
          detail: ok
            ? `SBC % of Revenue ${fmtNum(sbcPctRev, 2)}% matches SBC ÷ Revenue (${fmtNum(expSbcPct, 2)}%).`
            : `Reported SBC % of Revenue ${fmtNum(sbcPctRev, 2)}% differs from implied ${fmtNum(expSbcPct, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expSbcPct,
          actualValue: sbcPctRev,
          variance: diff,
          unit: "PCT",
          refs: refsOf("SBC_EXPENSE", "TOTAL_REV", "SBC_PCT_REV"),
        });
      }

      // 13. CYBER_FCF_MARGIN_PROOF (FCF, FCF Margin %, FCF ex-SBC Margin %)
      if (operatingCashFlow !== undefined && totalCapex !== undefined && freeCashFlow !== undefined) {
        const expFcf = operatingCashFlow - Math.abs(totalCapex);
        const diff = freeCashFlow - expFcf;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(freeCashFlow), Math.abs(expFcf)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "CYBER_FCF_MARGIN_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Free Cash Flow (CFO − CapEx) Bridge`,
          detail: ok
            ? `CFO (${formatCyberMoney(operatingCashFlow, ccy)}) − CapEx (${formatCyberMoney(Math.abs(totalCapex), ccy)}) = FCF (${formatCyberMoney(freeCashFlow, ccy)}).`
            : `Implied FCF (${formatCyberMoney(expFcf, ccy)}) differs from reported (${formatCyberMoney(freeCashFlow, ccy)}, variance ${formatCyberMoney(diff, ccy)}).`,
          expectedValue: expFcf,
          actualValue: freeCashFlow,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("CFO", "CAPEX", "FCF"),
        });
      }
      if (fcfMarginPct !== undefined && expFcfM !== undefined) {
        const diff = fcfMarginPct - expFcfM;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "CYBER_FCF_MARGIN_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Free Cash Flow (FCF) Margin % Proof`,
          detail: ok
            ? `FCF Margin ${fmtNum(fcfMarginPct, 2)}% matches FCF ÷ Revenue (${fmtNum(expFcfM, 2)}%).`
            : `Reported FCF Margin ${fmtNum(fcfMarginPct, 2)}% differs from implied ${fmtNum(expFcfM, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expFcfM,
          actualValue: fcfMarginPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("FCF", "TOTAL_REV", "FCF_MARGIN_PCT"),
        });
      }
      if (fcfExSbcMarginPct !== undefined && expFcfExSbcM !== undefined) {
        const diff = fcfExSbcMarginPct - expFcfExSbcM;
        const ok = Math.abs(diff) <= pctTol();
        pushCheck({
          kind: "CYBER_FCF_MARGIN_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: FCF ex-SBC Margin % Proof`,
          detail: ok
            ? `FCF ex-SBC Margin ${fmtNum(fcfExSbcMarginPct, 2)}% matches (FCF − SBC) ÷ Revenue (${fmtNum(expFcfExSbcM, 2)}%).`
            : `Reported FCF ex-SBC Margin ${fmtNum(fcfExSbcMarginPct, 2)}% differs from implied ${fmtNum(expFcfExSbcM, 2)}% (variance ${fmtNum(diff, 2)} pp).`,
          expectedValue: expFcfExSbcM,
          actualValue: fcfExSbcMarginPct,
          variance: diff,
          unit: "PCT",
          refs: refsOf("FCF", "SBC_EXPENSE", "TOTAL_REV", "FCF_EX_SBC_MARGIN_PCT"),
        });
      }

      // 14. CYBER_NET_CASH_DEBT_PROOF
      const effNetDebt = netDebt ?? (totalDebt !== undefined && cashAndMarketable !== undefined ? totalDebt - cashAndMarketable : undefined);
      if (totalDebt !== undefined && cashAndMarketable !== undefined && netDebt !== undefined) {
        const expNd = totalDebt - cashAndMarketable;
        const diff = netDebt - expNd;
        const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(netDebt), Math.abs(expNd)));
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "CYBER_NET_CASH_DEBT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Net Debt (Total Debt − Cash & Marketable Securities)`,
          detail: ok
            ? `Total Debt (${formatCyberMoney(totalDebt, ccy)}) − Cash (${formatCyberMoney(cashAndMarketable, ccy)}) = Net Debt (${formatCyberMoney(netDebt, ccy)}).`
            : `Implied Net Debt (${formatCyberMoney(expNd, ccy)}) differs from reported (${formatCyberMoney(netDebt, ccy)}, variance ${formatCyberMoney(diff, ccy)}).`,
          expectedValue: expNd,
          actualValue: netDebt,
          variance: diff,
          unit: "MONEY",
          refs: refsOf("TOTAL_DEBT", "CASH", "NET_DEBT"),
        });
      }
      if (netDebtToEbitda !== undefined && effNetDebt !== undefined && adjEbitda && adjEbitda > 0 && pb.ann > 0) {
        const expLev = effNetDebt / (adjEbitda * pb.ann);
        const diff = netDebtToEbitda - expLev;
        const ok = Math.abs(diff) <= ratioTol();
        pushCheck({
          kind: "CYBER_NET_CASH_DEBT_PROOF",
          status: ok ? "PASS" : "FAIL",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Net Debt / Annualized Adj. EBITDA Proof`,
          detail: ok
            ? `Net Leverage ${fmtNum(netDebtToEbitda, 2)}× matches Net Debt ÷ Annualized Adj. EBITDA (${fmtNum(expLev, 2)}×).`
            : `Reported Net Leverage ${fmtNum(netDebtToEbitda, 2)}× differs from implied ${fmtNum(expLev, 2)}× (variance ${fmtNum(diff, 2)}×).`,
          expectedValue: expLev,
          actualValue: netDebtToEbitda,
          variance: diff,
          unit: "RATIO",
          refs: refsOf("NET_DEBT", "ADJ_EBITDA", "NET_DEBT_EBITDA"),
        });
      }

      // 5 Subsector-Tiered AMBER Watches
      const nrrFloor = sub === "NETWORK_SASE_SECURITY" ? 105.0 : 110.0;
      const effNrrVal = nrrPct ?? expNrr;
      if (effNrrVal !== undefined && effNrrVal >= 0 && effNrrVal < nrrFloor) {
        pushCheck({
          kind: "CYBER_WATCH_NRR",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Soft Net Revenue Retention (< ${nrrFloor.toFixed(0)}%)`,
          detail: `NRR (${fmtNum(effNrrVal, 2)}%) is below the ${nrrFloor.toFixed(0)}% institutional ${formatCyberSubsectorLabel(sub)} expansion floor.`,
          expectedValue: nrrFloor,
          actualValue: effNrrVal,
          variance: effNrrVal - nrrFloor,
          unit: "PCT",
          refs: refsOf("NRR_PCT", "BEG_ARR", "EXPANSION_ARR", "CHURN_ARR"),
        });
      }
      const effR40Val = ruleOf40Pct ?? expR40;
      if (effR40Val !== undefined && effR40Val < 40.0) {
        pushCheck({
          kind: "CYBER_WATCH_RULE_OF_40",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Below Rule of 40 (< 40.0%)`,
          detail: `Rule of 40 score (${fmtNum(effR40Val, 2)}%) is below the 40.0% institutional SaaS/Cybersecurity efficiency benchmark.`,
          expectedValue: 40.0,
          actualValue: effR40Val,
          variance: effR40Val - 40.0,
          unit: "PCT",
          refs: refsOf("RULE_OF_40", "REV_GROWTH_PCT", "ARR_GROWTH_PCT", "FCF_MARGIN_PCT", "NONGAAP_OP_MARGIN_PCT"),
        });
      }
      const effSbcVal = sbcPctRev ?? expSbcPct;
      if (effSbcVal !== undefined && effSbcVal <= 100 && effSbcVal > 20.0) {
        pushCheck({
          kind: "CYBER_WATCH_SBC_DILUTION",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Elevated Stock-Based Compensation Dilution (> 20.0% of Rev)`,
          detail: `SBC % of Revenue (${fmtNum(effSbcVal, 2)}%) exceeds the 20.0% institutional shareholder dilution guardrail.`,
          expectedValue: 20.0,
          actualValue: effSbcVal,
          variance: effSbcVal - 20.0,
          unit: "PCT",
          refs: refsOf("SBC_PCT_REV", "SBC_EXPENSE", "TOTAL_REV"),
        });
      }
      const effMagicVal = magicNumber ?? (effNetNewForMagic !== undefined && smExpense && Math.abs(smExpense) > 0 ? effNetNewForMagic / Math.abs(smExpense) : undefined);
      if (effMagicVal !== undefined && effMagicVal < 0.70) {
        pushCheck({
          kind: "CYBER_WATCH_MAGIC_NUMBER",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Weak Go-to-Market Magic Number (< 0.70×)`,
          detail: `SaaS Magic Number (${fmtNum(effMagicVal, 2)}×) is below the 0.70× sales efficiency threshold.`,
          expectedValue: 0.70,
          actualValue: effMagicVal,
          variance: effMagicVal - 0.70,
          unit: "RATIO",
          refs: refsOf("MAGIC_NUM", "NET_NEW_ARR", "SM_EXPENSE"),
        });
      }
      const effFcfExSbcVal = fcfExSbcMarginPct ?? expFcfExSbcM;
      if (effFcfExSbcVal !== undefined && effFcfExSbcVal < 0.0) {
        pushCheck({
          kind: "CYBER_WATCH_FCF_EX_SBC",
          status: "WARNING",
          sheetName: tbl.sheetName,
          period: pb.period,
          title: `${pb.period}: Negative Free Cash Flow ex-SBC Margin (< 0.0%)`,
          detail: `FCF ex-SBC Margin (${fmtNum(effFcfExSbcVal, 2)}%) is negative, indicating cash generation does not yet cover true stock compensation dilution.`,
          expectedValue: 0.0,
          actualValue: effFcfExSbcVal,
          variance: effFcfExSbcVal,
          unit: "PCT",
          refs: refsOf("FCF_EX_SBC_MARGIN_PCT", "FCF", "SBC_EXPENSE", "TOTAL_REV"),
        });
      }

      carryList.push({
        period: pb.period,
        seriesKey: pb.seriesKey,
        seqStep: pb.seqStep,
        begArr,
        endArr,
        begArrRef: f.get("BEG_ARR")?.ref,
        endArrRef: f.get("END_ARR")?.ref,
      });

      schedule.push({
        sheetName: tbl.sheetName,
        period: pb.period,
        currency: ccy,
        subsector: sub,
        moneyScale: tbl.moneyScale,
        annualizationFactor: pb.ann,
        seriesKey: pb.seriesKey,
        seqStep: pb.seqStep,
        seq: pb.seq,
        isYtdOrPartial: pb.isYtdOrPartial,
        subscriptionRevenue,
        productApplianceRevenue,
        supportServicesRevenue,
        totalRevenue,
        subscriptionMixPct: subscriptionMixPct ?? expSubMix,
        revenueGrowthPct,
        begArr,
        newLogoArr,
        expansionArr,
        churnContractionArr,
        netNewArr,
        endArr,
        arrGrowthPct: arrGrowthPct ?? expArrGrowth,
        nrrPct: effNrrVal,
        grrPct: grrPct ?? expGrr,
        begDeferredRev,
        endDeferredRev,
        changeDeferredRev: effChgDef,
        calculatedBillings,
        currentRpo,
        nonCurrentRpo,
        totalRpo,
        crpoSharePct: crpoSharePct ?? expCrpoShare,
        enterpriseCustomers,
        largeCustomers100k,
        megaCustomers1m,
        avgArrPerCustomer,
        multiModuleAdoptionPct,
        cogs,
        grossProfit,
        grossMarginPct: grossMarginPct ?? expGm,
        subGrossMarginPct,
        rdExpense,
        rdPctRev: rdPctRev ?? expRdPct,
        smExpense,
        smPctRev: smPctRev ?? expSmPct,
        magicNumber: effMagicVal,
        ruleOf40Pct: effR40Val,
        gaapOpIncome,
        sbcExpense,
        sbcPctRev: effSbcVal,
        nonGaapAdj,
        nonGaapOpIncome,
        nonGaapOpMarginPct: nonGaapOpMarginPct ?? expNonGaapOpM,
        operatingCashFlow,
        totalCapex,
        freeCashFlow,
        fcfMarginPct: fcfMarginPct ?? expFcfM,
        fcfExSbcMarginPct: effFcfExSbcVal,
        adjEbitda,
        totalDebt,
        cashAndMarketable,
        netDebt: effNetDebt,
        netDebtToEbitda,
      });
    }

    // 3. CYBER_ARR_CARRYFORWARD_PROOF (strict seriesKey + seqStep - 1 consecutive periods!)
    for (const sk of ["FY", "Q", "H"] as const) {
      const series = carryList.filter((x) => x.seriesKey === sk).sort((a, b) => a.seqStep - b.seqStep);
      for (let i = 1; i < series.length; i++) {
        const prev = series[i - 1]!;
        const curr = series[i]!;
        if (curr.seqStep !== prev.seqStep + 1) continue;
        if (prev.endArr !== undefined && curr.begArr !== undefined) {
          const diff = curr.begArr - prev.endArr;
          const tol = moneyTol(tbl.moneyScale, Math.max(Math.abs(prev.endArr), Math.abs(curr.begArr)));
          const ok = Math.abs(diff) <= tol;
          checks.push({
            id: `CYB-${checkSeq++}`,
            kind: "CYBER_ARR_CARRYFORWARD_PROOF",
            status: ok ? "PASS" : "FAIL",
            sheetName: tbl.sheetName,
            period: curr.period,
            currency: ccy,
            title: `${curr.period}: ARR Carryforward (${prev.period} End → ${curr.period} Beg)`,
            detail: ok
              ? `${curr.period} Beginning ARR (${formatCyberMoney(curr.begArr, ccy)}) matches ${prev.period} Ending ARR (${formatCyberMoney(prev.endArr, ccy)}).`
              : `${curr.period} Beginning ARR (${formatCyberMoney(curr.begArr, ccy)}) differs from ${prev.period} Ending ARR (${formatCyberMoney(prev.endArr, ccy)}, variance ${formatCyberMoney(diff, ccy)}).`,
            expectedValue: prev.endArr,
            actualValue: curr.begArr,
            variance: diff,
            unit: "MONEY",
            refs: [prev.endArrRef, curr.begArrRef].filter((r): r is CyberAuditRef => Boolean(r)),
          });
        }
      }
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: CyberAuditReport["overallStatus"] =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  const globalSorted = [...schedule].sort((a, b) => a.seq - b.seq);
  const latestEntry = globalSorted[globalSorted.length - 1];
  let primarySheet = latestEntry?.sheetName;
  if (tables.length > 1 && primarySheet) {
    const countPopulated = (sh: string) => {
      let n = 0;
      for (const s of schedule) {
        if (s.sheetName !== sh) continue;
        for (const [k, v] of Object.entries(s)) {
          if (v !== undefined && !["sheetName", "period", "currency", "subsector", "moneyScale", "annualizationFactor", "seriesKey", "seqStep", "seq", "isYtdOrPartial"].includes(k)) n++;
        }
      }
      return n;
    };
    const primaryPop = countPopulated(primarySheet);
    const fullest = [...tables].sort((a, b) => countPopulated(b.sheetName) - countPopulated(a.sheetName))[0]!;
    const fullestPop = countPopulated(fullest.sheetName);
    if (fullest.sheetName !== primarySheet && fullestPop > primaryPop) {
      if (primaryPop * 2 < fullestPop) {
        warnings.push(
          `Multi-sheet workbook: Latest-period sheet '${primarySheet}' (${primaryPop} metrics) is sparse vs '${fullest.sheetName}' (${fullestPop} metrics); anchoring primary subsector & KPIs on '${fullest.sheetName}'.`,
        );
        primarySheet = fullest.sheetName;
      } else {
        warnings.push(
          `Multi-sheet workbook: KPI summary anchored on latest-period sheet '${primarySheet}' (${primaryPop} metrics), sparser than '${fullest.sheetName}' (${fullestPop} metrics).`,
        );
      }
    }
  }
  const primaryLatest = [...globalSorted].reverse().find((s) => s.sheetName === primarySheet) ?? latestEntry;
  const primarySub = primaryLatest?.subsector ?? tables[0]!.subsector;
  const primaryCcy = primaryLatest?.currency ?? tables[0]!.currency;
  const latestVal = <K extends keyof CyberPeriodSchedule>(k: K): CyberPeriodSchedule[K] | undefined => {
    if (!primarySheet) return undefined;
    for (let i = globalSorted.length - 1; i >= 0; i--) {
      const s = globalSorted[i]!;
      if (s.sheetName !== primarySheet) continue;
      if (s[k] !== undefined) return s[k];
    }
    return undefined;
  };

  return {
    sourceName,
    evaluatedAtIso,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      periodCount: schedule.length,
      currency: primaryCcy,
      subsector: primarySub,
      subsectorLabel: formatCyberSubsectorLabel(primarySub),
      primaryLatestPeriod: primaryLatest?.period,
      latestTotalRevenue: latestVal("totalRevenue"),
      latestSubscriptionMixPct: latestVal("subscriptionMixPct"),
      latestEndArr: latestVal("endArr"),
      latestCalculatedBillings: latestVal("calculatedBillings"),
      latestCurrentRpo: latestVal("currentRpo"),
      latestTotalRpo: latestVal("totalRpo"),
      latestNrrPct: latestVal("nrrPct"),
      latestGrrPct: latestVal("grrPct"),
      latestLargeCustomers100k: latestVal("largeCustomers100k"),
      latestGrossMarginPct: latestVal("grossMarginPct"),
      latestMagicNumber: latestVal("magicNumber"),
      latestRuleOf40Pct: latestVal("ruleOf40Pct"),
      latestNonGaapOpMarginPct: latestVal("nonGaapOpMarginPct"),
      latestSbcPctRev: latestVal("sbcPctRev"),
      latestFcfMarginPct: latestVal("fcfMarginPct"),
      latestFcfExSbcMarginPct: latestVal("fcfExSbcMarginPct"),
      latestNetDebt: latestVal("netDebt"),
    },
    schedule,
    checks,
    warnings,
  };
}

function mdCell(text: string): string {
  return text
    .replace(/\r\n?|\n/g, " ")
    .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f\x7f-\x9f]/g, "?")
    .replace(/\|/g, "\\|");
}

export function renderCybersecurityObservabilityAuditMarkdown(
  report: CyberAuditReport,
  meta?: EngagementMetadata,
): string {
  const m = report.metrics;
  const ccy = m.currency || "USD";
  const lines: string[] = [
    `# Crossfoot Institutional Cybersecurity, Identity & Observability Infrastructure Audit Memo`,
    ``,
    `- **Source:** \`${mdCell(report.sourceName).replace(/`/g, "'")}\``,
    `- **Subsector:** ${mdCell(m.subsectorLabel)}`,
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail across ${m.periodCount} periods)`,
  ];
  if (meta?.clientName) lines.push(`- **Client / Entity:** ${mdCell(meta.clientName)}`);
  if (meta?.engagementPeriod) lines.push(`- **Period:** ${mdCell(meta.engagementPeriod)}`);
  if (meta?.preparedBy) lines.push(`- **Prepared By:** ${mdCell(meta.preparedBy)}`);
  if (meta?.reviewer) lines.push(`- **Reviewer:** ${mdCell(meta.reviewer)}`);
  lines.push(``);
  lines.push(`## Key Cybersecurity & Observability Metrics (${ccy})`);
  lines.push(
    `- **Total Revenue:** ${m.latestTotalRevenue !== undefined ? formatCyberMoney(m.latestTotalRevenue, ccy) : "—"} · **Subscription Mix:** ${m.latestSubscriptionMixPct !== undefined ? `${m.latestSubscriptionMixPct.toFixed(1)}%` : "—"} · **Ending ARR:** ${m.latestEndArr !== undefined ? formatCyberMoney(m.latestEndArr, ccy) : "—"} · **Gross Margin:** ${m.latestGrossMarginPct !== undefined ? `${m.latestGrossMarginPct.toFixed(1)}%` : "—"}`,
  );
  lines.push(
    `- **Calculated Billings:** ${m.latestCalculatedBillings !== undefined ? formatCyberMoney(m.latestCalculatedBillings, ccy) : "—"} · **cRPO / Total RPO:** ${m.latestCurrentRpo !== undefined ? formatCyberMoney(m.latestCurrentRpo, ccy) : "—"} / ${m.latestTotalRpo !== undefined ? formatCyberMoney(m.latestTotalRpo, ccy) : "—"} · **NRR / GRR:** ${m.latestNrrPct !== undefined ? `${m.latestNrrPct.toFixed(1)}%` : "—"} / ${m.latestGrrPct !== undefined ? `${m.latestGrrPct.toFixed(1)}%` : "—"} · **$100K+ Customers:** ${m.latestLargeCustomers100k !== undefined ? Math.round(m.latestLargeCustomers100k).toLocaleString("en-US") : "—"}`,
  );
  lines.push(
    `- **Rule of 40 / Magic Number:** ${m.latestRuleOf40Pct !== undefined ? `${m.latestRuleOf40Pct.toFixed(1)}%` : "—"} / ${m.latestMagicNumber !== undefined ? `${m.latestMagicNumber.toFixed(2)}×` : "—"} · **Non-GAAP Op Margin:** ${m.latestNonGaapOpMarginPct !== undefined ? `${m.latestNonGaapOpMarginPct.toFixed(1)}%` : "—"} · **SBC % Rev:** ${m.latestSbcPctRev !== undefined ? `${m.latestSbcPctRev.toFixed(1)}%` : "—"} · **FCF / FCF ex-SBC Margin:** ${m.latestFcfMarginPct !== undefined ? `${m.latestFcfMarginPct.toFixed(1)}%` : "—"} / ${m.latestFcfExSbcMarginPct !== undefined ? `${m.latestFcfExSbcMarginPct.toFixed(1)}%` : "—"}`,
  );
  lines.push(``);
  lines.push(`## Verification Checks`);
  lines.push(`| ID | Period | Status | Proof | Detail |`);
  lines.push(`| --- | --- | --- | --- | --- |`);
  for (const c of report.checks) {
    lines.push(`| ${mdCell(c.id)} | ${mdCell(c.period)} | **${c.status}** | ${mdCell(c.title)} | ${mdCell(c.detail)} |`);
  }
  if (report.warnings.length > 0) {
    lines.push(``);
    lines.push(`## Warnings`);
    for (const w of report.warnings) lines.push(`- ${mdCell(w)}`);
  }
  return lines.join("\n");
}
