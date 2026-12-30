/**
 * Crossfoot v10.7.0 — Institutional Life Insurance, Annuities, Retirement
 * & Bermudian Life Reinsurance Audit Engine (#85)
 *
 * Covers MetLife (MET), Prudential Financial (PRU), Corebridge Financial (CRBG),
 * Equitable Holdings (EQH), Lincoln National (LNC), Principal Financial (PFG),
 * Unum (UNM), Globe Life (GL), Aflac (AFL), Manulife (MFC), Sun Life (SLF),
 * AIA Group (1299.HK), Allianz Life, AXA, Apollo/Athene (APO), Global Atlantic,
 * Reinsurance Group of America (RGA), Jackson Financial (JXN), Brighthouse (BHF),
 * CNO Financial (CNO), Legal & General (LGEN), Phoenix Group (PHNX), Swiss Life (SLHN).
 *
 * Hardened across Round 97 Red-Team Audit (RT97-01 .. RT97-22).
 */

import type { PdfExtractionResult, XlsxWorkbookModel } from "./types.ts";

export interface LifeAuditRef {
  sheet: string;
  address: string;
  label?: string;
}

export type LifeAnnuitySubsector =
  | "LIFE_MULTILINE"
  | "ANNUITY_RETIREMENT"
  | "SUPPLEMENTAL_GROUP_BENEFITS"
  | "LIFE_REINSURANCE"
  | "GENERAL_LIFE_ANNUITY";

export type LifeAuditCheckKind =
  | "LIFE_REV_MIX_PROOF"
  | "LIFE_INV_YIELD_PROOF"
  | "LIFE_NET_SPREAD_PROOF"
  | "LIFE_BENEFIT_RATIO_PROOF"
  | "LIFE_EXPENSE_RATIO_PROOF"
  | "LIFE_OP_INCOME_BRIDGE_PROOF"
  | "LIFE_AUM_ROLLFORWARD_PROOF"
  | "LIFE_AUM_CARRYFORWARD_PROOF"
  | "LIFE_SURRENDER_RATE_PROOF"
  | "LIFE_DAC_ROLLFORWARD_PROOF"
  | "LIFE_DAC_CARRYFORWARD_PROOF"
  | "LIFE_CSM_ROLLFORWARD_PROOF"
  | "LIFE_CSM_CARRYFORWARD_PROOF"
  | "LIFE_ROE_PROOF"
  | "LIFE_BVPS_PROOF"
  | "LIFE_RBC_RATIO_PROOF"
  | "LIFE_SOLVENCY_II_PROOF"
  | "LIFE_FCF_CONVERSION_PROOF"
  | "LIFE_FIN_LEVERAGE_PROOF"
  | "LIFE_DOMAIN_PROOF"
  | "LIFE_EVAL_ERROR"
  | "LIFE_SPREAD_COMPRESSION_WATCH"
  | "LIFE_SURRENDER_SPIKE_WATCH"
  | "LIFE_CAPITAL_BUFFER_WATCH"
  | "LIFE_ROE_WATCH"
  | "LIFE_LEVERAGE_WATCH";

export type LifeAuditCheckUnit = "money" | "pct" | "bps" | "per_share" | "count" | "text";

export interface LifeAnnuityAuditCheck {
  id: string;
  kind: LifeAuditCheckKind;
  accountKey: string;
  unit: LifeAuditCheckUnit;
  currency: string;
  status: "PASS" | "WARNING" | "FAIL";
  severity: "INFO" | "AMBER" | "RED";
  sheet: string;
  period: string;
  title: string;
  detail: string;
  expectedValue?: number;
  actualValue?: number;
  diff?: number;
  refs: LifeAuditRef[];
}

export interface LifeAnnuityPeriodSnapshot {
  sheet: string;
  period: string;
  seq: number;
  currency: string;
  subsector: LifeAnnuitySubsector;
  annualizationFactor: number;
  netPremiums?: number;
  policyFees?: number;
  netInvestmentIncome?: number;
  otherRevenue?: number;
  totalRevenue?: number;
  policyholderBenefits?: number;
  benefitRatioPct?: number;
  operatingExpenses?: number;
  dacAmortization?: number;
  incomeTaxExpense?: number;
  expenseRatioPct?: number;
  spreadRelatedEarnings?: number;
  feeRelatedEarnings?: number;
  underwritingEarnings?: number;
  adjOperatingIncome?: number;
  begInvestedAssets?: number;
  investedAssets?: number;
  netInvestmentYieldPct?: number;
  costOfFundsPct?: number;
  netInvestmentSpreadPct?: number;
  begAum?: number;
  depositsSales?: number;
  surrendersWithdrawals?: number;
  aumBenefitsOutflows?: number;
  marketInvReturn?: number;
  endAum?: number;
  surrenderRatePct?: number;
  begDac?: number;
  dacDeferrals?: number;
  endDac?: number;
  begCsm?: number;
  newBusinessCsm?: number;
  csmInterestAccretion?: number;
  csmRelease?: number;
  csmExperienceUnlocking?: number;
  endCsm?: number;
  adjEquityExAoci?: number;
  adjOperatingRoePct?: number;
  dilutedShares?: number;
  bvpsExAoci?: number;
  totalAdjustedCapital?: number;
  companyActionLevel?: number;
  authorizedControlLevel?: number;
  naicRbcRatioPct?: number;
  eligibleOwnFunds?: number;
  solvencyCapitalReq?: number;
  solvencyIiRatioPct?: number;
  holdcoFcf?: number;
  fcfConversionPct?: number;
  totalDebt?: number;
  financialLeveragePct?: number;
}

export interface LifeAnnuityAuditMetrics {
  periodCount: number;
  subsector: LifeAnnuitySubsector;
  subsectorLabel: string;
  currency: string;
  latestPeriod?: string;
  latestTotalRevenue?: number;
  latestAdjOperatingIncome?: number;
  latestEndAum?: number;
  latestNetInvestmentYieldPct?: number;
  latestNetInvestmentSpreadPct?: number;
  latestSurrenderRatePct?: number;
  latestAdjOperatingRoePct?: number;
  latestBvpsExAoci?: number;
  latestNaicRbcRatioPct?: number;
  latestSolvencyIiRatioPct?: number;
  latestFinancialLeveragePct?: number;
  materiality: number;
}

export interface LifeAnnuityAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "NOT_DETECTED";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: LifeAnnuityAuditMetrics;
  schedule: LifeAnnuityPeriodSnapshot[];
  checks: LifeAnnuityAuditCheck[];
  warnings: string[];
  markdownSummary: string;
}

export interface LifeAnnuityAuditInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfDoc?: PdfExtractionResult;
  sourceName?: string;
}

export interface LifeAnnuityAuditOptions {
  materiality?: number;
  currency?: string;
}

export function formatLifeAnnuityCurrencySymbol(ccy: string): string {
  switch ((ccy || "USD").toUpperCase()) {
    case "USD": return "$";
    case "EUR": return "€";
    case "GBP": return "£";
    case "CHF": return "CHF ";
    case "CAD": return "C$";
    case "AUD": return "A$";
    case "HKD": return "HK$";
    case "JPY": return "¥";
    case "CNY": return "CN¥";
    case "INR": return "₹";
    case "BRL": return "R$";
    case "MXN": return "MX$";
    case "ZAR": return "R ";
    default: return `${ccy.toUpperCase()} `;
  }
}

export function formatLifeAnnuitySubsectorLabel(sub: LifeAnnuitySubsector): string {
  switch (sub) {
    case "LIFE_MULTILINE": return "Multi-Line Life Insurance & Asset Management";
    case "ANNUITY_RETIREMENT": return "Fixed/FIA Annuities, Spread Retirement & Pension Risk Transfer";
    case "SUPPLEMENTAL_GROUP_BENEFITS": return "Supplemental Health & Group Benefits Life Insurance";
    case "LIFE_REINSURANCE": return "Global & Bermudian Life / Annuity Reinsurance";
    default: return "Institutional Life Insurance, Annuities & Retirement";
  }
}

export function formatLifeAnnuityMoney(v: number, ccy: string): string {
  const sym = formatLifeAnnuityCurrencySymbol(ccy);
  const abs = Math.abs(v);
  const sign = v < 0 ? "-" : "";
  if (abs >= 1e12) return `${sign}${sym}${(abs / 1e12).toFixed(2)}T`;
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(2)}K`;
  return `${sign}${sym}${abs.toFixed(2)}`;
}

function fmtNum(v: number, dec = 2): string {
  return Number.isFinite(v) ? v.toFixed(dec) : "N/A";
}

function detectCurrencyFromText(text: string): string | undefined {
  if (!text) return undefined;
  const s = text.replace(/\u00A0/g, " ");
  if (/\b(?:HK\$|HKD)\b/i.test(s)) return "HKD";
  if (/\b(?:US\$|USD)\b/i.test(s)) return "USD";
  if (/\b(?:CA\$|C\$|CAD)\b/i.test(s)) return "CAD";
  if (/\b(?:AU\$|A\$|AUD)\b/i.test(s)) return "AUD";
  if (/\b(?:MX\$|MXN)\b/i.test(s)) return "MXN";
  if (/\b(?:R\$|BRL)\b/i.test(s)) return "BRL";
  if (/\b(?:EUR)\b|€/.test(s)) return "EUR";
  if (/\b(?:GBP)\b|£/.test(s)) return "GBP";
  if (/\b(?:CHF)\b/i.test(s)) return "CHF";
  if (/\b(?:CNY|RMB)\b|CN¥/.test(s)) return "CNY";
  if (/\b(?:JPY)\b|¥/.test(s)) return "JPY";
  if (/\b(?:INR|RS\.?)\b|₹/i.test(s)) return "INR";
  if (/\b(?:ZAR)\b|\(\s*R\s*(?:millions?|bn|m|k)\s*\)/i.test(s)) return "ZAR";
  if (/\$/.test(s)) return "USD";
  return undefined;
}

function detectMoneyScaleFromText(text: string): number | undefined {
  if (!text) return undefined;
  const s = text.replace(/\u00A0/g, " ").replace(/,?\s*except\s+[^)]+/gi, "");
  if (/\(\s*(?:in\s+)?(?:[$€£¥₹]|(?:US|C|CA|A|AU|HK|R|MX)\$|USD|EUR|GBP|CAD|AUD|CHF|HKD|BRL|MXN|ZAR|JPY|CNY|INR)?\s*(?:billions?|bn|b)\s*\)/i.test(s)) return 1e9;
  if (/\(\s*(?:[$€£¥₹]|(?:US|C|CA|A|AU|HK|R|MX)\$)\s*B\s*\)/i.test(s) || /\b(?:USD|EUR|GBP|CAD|AUD|CHF)\s*B\b/i.test(s)) return 1e9;
  if (/\b(?:in|amounts?\s+in)\s+(?:[$€£¥₹]|USD|EUR|GBP|CAD|AUD|CHF|HKD|BRL|ZAR|MXN)?\s*billions?\b/i.test(s)) return 1e9;
  if (/\(\s*(?:in\s+)?(?:[$€£¥₹]|(?:US|C|CA|A|AU|HK|R|MX)\$|USD|EUR|GBP|CAD|AUD|CHF|HKD|BRL|MXN|ZAR|JPY|CNY|INR)?\s*(?:millions?|mm|mn|m)\s*\)/i.test(s)) return 1e6;
  if (/\(\s*(?:[$€£¥₹]|(?:US|C|CA|A|AU|HK|R|MX)\$)\s*M\s*\)/i.test(s) || /\b(?:USD|EUR|GBP|CAD|AUD|CHF|HK\$|R\$)\s*M\b/i.test(s)) return 1e6;
  if (/\b(?:in|amounts?\s+in)\s+(?:[$€£¥₹]|USD|EUR|GBP|CAD|AUD|CHF|HKD|BRL|ZAR|MXN)?\s*millions?\b/i.test(s)) return 1e6;
  if (/\(\s*(?:in\s+)?(?:[$€£¥₹]|(?:US|C|CA|A|AU|HK|R|MX)\$|USD|EUR|GBP|CAD|AUD|CHF|HKD|BRL|MXN|ZAR|JPY|CNY|INR)?\s*(?:thousands?|k|'000|000s?)\s*\)/i.test(s)) return 1e3;
  if (/\b(?:in|amounts?\s+in)\s+(?:[$€£¥₹]|USD|EUR|GBP|CAD|AUD|CHF|HKD|BRL|ZAR|MXN)?\s*thousands?\b/i.test(s)) return 1e3;
  if (/\(\s*(?:actuals?|exact|whole\s+dollars?|units?)\s*\)/i.test(s)) return 1;
  return undefined;
}

type FieldKey =
  | "NET_PREMIUMS"
  | "POLICY_FEES"
  | "NET_INV_INCOME"
  | "OTHER_REVENUE"
  | "TOTAL_REVENUE"
  | "POLICYHOLDER_BENEFITS"
  | "BENEFIT_RATIO_PCT"
  | "OPERATING_EXPENSES"
  | "DAC_AMORTIZATION"
  | "INCOME_TAX_EXPENSE"
  | "EXPENSE_RATIO_PCT"
  | "SRE"
  | "FRE"
  | "UNDERWRITING_EARNINGS"
  | "ADJ_OP_INCOME"
  | "BEG_INVESTED_ASSETS"
  | "INVESTED_ASSETS"
  | "NET_INV_YIELD_PCT"
  | "COST_OF_FUNDS_PCT"
  | "NET_INV_SPREAD_PCT"
  | "BEG_AUM"
  | "DEPOSITS_SALES"
  | "SURRENDERS_WITHDRAWALS"
  | "AUM_BENEFITS_OUTFLOWS"
  | "MARKET_INV_RETURN"
  | "END_AUM"
  | "SURRENDER_RATE_PCT"
  | "BEG_DAC"
  | "DAC_DEFERRALS"
  | "END_DAC"
  | "BEG_CSM"
  | "NEW_BUSINESS_CSM"
  | "CSM_INTEREST"
  | "CSM_RELEASE"
  | "CSM_UNLOCKING"
  | "END_CSM"
  | "ADJ_EQUITY_EX_AOCI"
  | "ADJ_OP_ROE_PCT"
  | "DILUTED_SHARES"
  | "BVPS_EX_AOCI"
  | "TAC"
  | "CAL"
  | "ACL"
  | "NAIC_RBC_PCT"
  | "ELIGIBLE_OWN_FUNDS"
  | "SCR"
  | "SOLVENCY_II_PCT"
  | "HOLDCO_FCF"
  | "FCF_CONVERSION_PCT"
  | "TOTAL_DEBT"
  | "FIN_LEVERAGE_PCT";

// RT97-07: Include optional (?:in\s+)? so "Net Investment Income ($ in millions)" overrides a ($ in thousands) sheet!
function detectRowScaleOverride(label: string, key?: FieldKey): number | undefined {
  if (!label) return undefined;
  const s = label.replace(/\u00A0/g, " ");
  if (/\(\s*(?:in\s+)?(?:[$€£¥₹]|(?:US|C|CA|A|AU|HK|R|MX)\$|USD|EUR|GBP|CAD|AUD|CHF|HKD)?\s*(?:in\s+)?(?:billions?|bn|b)\s*\)/i.test(s)) return 1e9;
  if (/\(\s*(?:in\s+)?(?:[$€£¥₹]|(?:US|C|CA|A|AU|HK|R|MX)\$|USD|EUR|GBP|CAD|AUD|CHF|HKD)?\s*(?:in\s+)?(?:millions?|mm|mn|m)\s*\)/i.test(s)) return 1e6;
  if (/\(\s*(?:in\s+)?(?:[$€£¥₹]|(?:US|C|CA|A|AU|HK|R|MX)\$|USD|EUR|GBP|CAD|AUD|CHF|HKD)?\s*(?:in\s+)?(?:thousands?|k|'000|000s?)\s*\)/i.test(s)) return 1e3;
  if (key === "BVPS_EX_AOCI") return 1;
  if (/\(\s*(?:[$€£¥₹]|USD|EUR|GBP|CAD|AUD|CHF|HKD)\s*\/\s*(?:sh|share)\s*\)/i.test(s)) return 1;
  if (/\(\s*(?:actual|exact|in\s+dollars?)\s*\)/i.test(s)) return 1;
  return undefined;
}

function detectShareScaleFromText(label: string, sheetScale: number): number {
  const s = label.replace(/\u00A0/g, " ");
  if (/\(\s*(?:in\s+)?(?:millions?|mm|m)\s*\)/i.test(s)) return 1e6;
  if (/\(\s*(?:in\s+)?(?:thousands?|k|'000|000s?)\s*\)/i.test(s)) return 1e3;
  if (/\(\s*(?:actuals?|exact|shares?)\s*\)/i.test(s)) return 1;
  return sheetScale;
}

// RT97-05 & RT97-06: Handle parenthesized "(0.5%)" AND no-space "150bps"!
function parseNumericToken(raw: string, isEuLocale: boolean): { value: number; fromPctString: boolean; isBpsString: boolean; ccy?: string } | null {
  const s0 = raw.replace(/\u00A0/g, " ").trim();
  if (!s0 || /^[-–—]+$/.test(s0) || /^(?:n\/a|na|nm|n\.m\.|tbd|#(?:ref|div\/0|value|name|n\/a|num)!?)$/i.test(s0)) return null;
  const ccy = detectCurrencyFromText(s0);
  const fromPctString = /%\s*\)?$/.test(s0);
  const isBpsString = /(?:^|[\d\s])bps\b/i.test(s0);
  let neg = false;
  let body = s0;
  if (/^\(.*\)$/.test(body)) {
    neg = true;
    body = body.slice(1, -1).trim();
  }
  body = body
    .replace(/%$/, "")
    .replace(/(?:US|AU|CA|HK|MX|A|C|R)\$|CN¥|[$€£¥₹]/g, "")
    .replace(/(?:^|\s)R(?=\s*\d)/g, "")
    .replace(/\/(?:sh|share)\b/gi, "")
    .replace(/bps\b/gi, "")
    .replace(/\b(?:USD|EUR|GBP|CHF|AUD|CAD|HKD|ZAR|BRL|MXN|INR|JPY|CNY|RMB|x)\b/gi, "")
    .trim();
  if (body.startsWith("-")) {
    neg = !neg;
    body = body.slice(1).trim();
  } else if (body.startsWith("+")) {
    body = body.slice(1).trim();
  }
  if (!body || !/^\d[\d.,\s']*$/.test(body)) return null;

  const compact = body.replace(/[\s']/g, "");
  let numStr: string;
  if (/^\d{1,3}(?:,\d{3}){2,}(?:\.\d+)?$/.test(compact) || /^\d{1,3}(?:,\d{3})+\.\d+$/.test(compact)) {
    numStr = compact.replace(/,/g, "");
  } else if (/^\d{1,3}(?:\.\d{3}){2,}(?:,\d+)?$/.test(compact) || /^\d{1,3}(?:\.\d{3})+,\d+$/.test(compact)) {
    numStr = compact.replace(/\./g, "").replace(",", ".");
  } else if (fromPctString && /^\d{1,3},\d+$/.test(compact)) {
    numStr = compact.replace(",", ".");
  } else if (isEuLocale && /^\d{1,3}\.\d{3}$/.test(compact)) {
    numStr = compact.replace(/\./g, "");
  } else if (isEuLocale && /^\d+,\d+$/.test(compact)) {
    numStr = compact.replace(",", ".");
  } else if (/^\d{1,3},\d{3}$/.test(compact)) {
    numStr = compact.replace(/,/g, "");
  } else if (/^\d+,\d{1,2}$/.test(compact)) {
    numStr = compact.replace(",", ".");
  } else if (/^\d+(?:\.\d+)?$/.test(compact)) {
    numStr = compact;
  } else {
    return null;
  }
  const n = Number(numStr);
  if (!Number.isFinite(n)) return null;
  return { value: neg ? -n : n, fromPctString, isBpsString, ccy };
}

function isErrorToken(s: string): boolean {
  return /^#(?:REF!|DIV\/0!|VALUE!|NAME\?|N\/A|NUM!|NULL!|CALC!|SPILL!)$/i.test(s.trim());
}

function detectPeriodLabel(raw: string): { label: string; ann: number; seq: number; isYtdOrPartial: boolean } | null {
  const s = raw.replace(/\u00A0/g, " ").trim();
  if (!s || s.length > 48) return null;
  if (/\b(?:yoy|qoq|var|variance|diff|change|delta|bps|%|budget|plan|target|guidance|note|notes|unit|units|metric|description|line\s+item|total\s+checks)\b/i.test(s)) return null;
  let m: RegExpMatchArray | null;
  if ((m = s.match(/^(?:Q([1-4])\s*['’]?(?:FY\s*)?(\d{2,4})[AEFP]?(?:\s*PF)?|([1-4])Q\s*['’]?(\d{2,4})[AEFP]?|(\d{4})\s*Q([1-4])[AEFP]?)$/i))) {
    const q = Number(m[1] || m[3] || m[6]);
    const yRaw = m[2] || m[4] || m[5] || "2000";
    const y = yRaw.length === 2 ? 2000 + Number(yRaw) : Number(yRaw);
    return { label: s, ann: 4, seq: y * 100 + q * 10, isYtdOrPartial: false };
  }
  if ((m = s.match(/^(?:H([12])\s*['’]?(\d{2,4})[AEFP]?|([12])H\s*['’]?(\d{2,4})[AEFP]?|6M\s*['’]?(\d{2,4})[AEFP]?)$/i))) {
    const h = Number(m[1] || m[3] || 1);
    const yRaw = m[2] || m[4] || m[5] || "2000";
    const y = yRaw.length === 2 ? 2000 + Number(yRaw) : Number(yRaw);
    return { label: s, ann: 2, seq: y * 100 + (h === 1 ? 25 : 45), isYtdOrPartial: true };
  }
  if ((m = s.match(/^(?:9M|YTD)\s*['’]?(\d{2,4})[AEFP]?$/i))) {
    const yRaw = m[1] || "2000";
    const y = yRaw.length === 2 ? 2000 + Number(yRaw) : Number(yRaw);
    return { label: s, ann: 4 / 3, seq: y * 100 + 35, isYtdOrPartial: true };
  }
  if (/^(?:LTM|TTM)(?:\s+.*)?$/i.test(s)) {
    const ym = s.match(/(20\d{2})/);
    const y = ym ? Number(ym[1]) : 2099;
    return { label: s, ann: 1, seq: y * 100 + 90, isYtdOrPartial: false };
  }
  if ((m = s.match(/^(?:FY\s*['’]?(\d{2,4})[AEFP]?(?:\s*PF)?|(?:12M|Full\s+Year)\s*['’]?(\d{2,4})[AEFP]?|(19\d{2}|20\d{2})[AEFP]?(?:\s*PF)?)$/i))) {
    const yRaw = m[1] || m[2] || m[3] || "2000";
    const y = yRaw.length === 2 ? 2000 + Number(yRaw) : Number(yRaw);
    if (y >= 1990 && y <= 2050) return { label: s, ann: 1, seq: y * 100 + 50, isYtdOrPartial: false };
  }
  return null;
}

interface RowClassification {
  key: FieldKey;
  priority: number;
  additive?: boolean;
  isStrongSignal?: boolean;
}

function classifyLifeRow(rawLabel: string): RowClassification | null {
  const s = rawLabel.replace(/\u00A0/g, " ").trim();
  if (!s || s.length < 2) return null;
  const low = s.toLowerCase();

  if (/\b(?:yoy|qoq|growth|change\s+in\s+aoci|eps\b|dividend|buyback|repurchase|guidance|target|consensus|footnote|memo|note\s+\d+)\b/i.test(low)) {
    return null;
  }

  // RT97-01: Split NAIC CAL vs ACL strictly so 2x RBC ratio typos are NEVER masked!
  if (/\b(?:naic\s+)?rbc\s+ratio\b|\brisk-?based\s+capital\s+ratio\b/i.test(low)) return { key: "NAIC_RBC_PCT", priority: 4, isStrongSignal: true };
  if (/\btotal\s+adjusted\s+capital\b|\bstatutory\s+tac\b/i.test(low)) return { key: "TAC", priority: 3, isStrongSignal: true };
  if (/\b(?:company\s+action\s+level|\bcal\b)\b/i.test(low)) return { key: "CAL", priority: 3, isStrongSignal: true };
  if (/\b(?:authorized\s+control\s+level|\bacl\b)\b/i.test(low)) return { key: "ACL", priority: 3, isStrongSignal: true };
  if (/\bsolvency\s*(?:ii|2)\s*(?:coverage\s*)?ratio\b|\blicat\s+ratio\b/i.test(low)) return { key: "SOLVENCY_II_PCT", priority: 4, isStrongSignal: /\blicat\b/i.test(low) };
  if (/\beligible\s+own\s+funds\b|\bsolvency\s*(?:ii|2)\s+own\s+funds\b/i.test(low)) return { key: "ELIGIBLE_OWN_FUNDS", priority: 3 };
  if (/\bsolvency\s+capital\s+requirement\b|\bscr\b/i.test(low)) return { key: "SCR", priority: 3 };

  // Investment Yield, Cost of Funds & Net/Base Investment Spread (RT97-08: Corebridge "Base spread" & "Base portfolio yield")
  if (/\b(?:net\s+investment\s+spread|net\s+spread|investment\s+spread|base\s+spread)\b/i.test(low)) return { key: "NET_INV_SPREAD_PCT", priority: 4, isStrongSignal: true };
  if (/\b(?:net\s+investment\s+yield|(?:base\s+)?portfolio\s+yield|earned\s+rate|invested\s+asset\s+yield)\b/i.test(low)) return { key: "NET_INV_YIELD_PCT", priority: 4 };
  if (/\b(?:cost\s+of\s+funds|crediting\s+rate|credited\s+rate|cost\s+of\s+crediting|policyholder\s+crediting\s+rate)\b/i.test(low)) return { key: "COST_OF_FUNDS_PCT", priority: 4, isStrongSignal: true };

  // Surrender / Lapse Rate
  if (/\b(?:surrender|lapse|withdrawal)\s+rate\b/i.test(low)) return { key: "SURRENDER_RATE_PCT", priority: 4, isStrongSignal: true };

  // DAC Rollforward
  if (/\b(?:dac|deferred\s+acquisition\s+costs?)\b/i.test(low)) {
    if (/\b(?:beginning|opening|beg\.?)\b/i.test(low)) return { key: "BEG_DAC", priority: 3, isStrongSignal: true };
    if (/\b(?:deferrals?|capitalized|additions?)\b/i.test(low)) return { key: "DAC_DEFERRALS", priority: 3, isStrongSignal: true };
    if (/\b(?:amortization|amort\.?)\b/i.test(low) && !/%|\bratio\b/i.test(low)) return { key: "DAC_AMORTIZATION", priority: 3, isStrongSignal: true };
    if (/\b(?:ending|closing|end\.?)\b/i.test(low) || /^(?:dac|deferred\s+acquisition\s+costs?)(?:\s*\([^)]+\))?$/i.test(low)) {
      return { key: "END_DAC", priority: 3, isStrongSignal: true };
    }
  }

  // IFRS 17 CSM Rollforward (RT97-08: includes AIA "Experience Adjustments & Unlocking"!)
  if (/\b(?:csm|contractual\s+service\s+margin)\b/i.test(low)) {
    if (/\b(?:beginning|opening|beg\.?)\b/i.test(low)) return { key: "BEG_CSM", priority: 3, isStrongSignal: true };
    if (/\b(?:new\s+business|additions?|initial\s+recognition)\b/i.test(low)) return { key: "NEW_BUSINESS_CSM", priority: 3, isStrongSignal: true };
    if (/\b(?:interest|accretion)\b/i.test(low)) return { key: "CSM_INTEREST", priority: 3, isStrongSignal: true };
    if (/\b(?:release|amortization|recognized\s+in\s+p&?l)\b/i.test(low)) return { key: "CSM_RELEASE", priority: 3, isStrongSignal: true };
    if (/\b(?:experience|unlocking|assumption|changes\s+in\s+estimates?)\b/i.test(low)) return { key: "CSM_UNLOCKING", priority: 3, isStrongSignal: true };
    if (/\b(?:ending|closing|end\.?)\b/i.test(low)) return { key: "END_CSM", priority: 3, isStrongSignal: true };
  }
  if (/\b(?:experience\s+adjustments?\s*(?:&|and)\s*unlocking|assumption\s+unlocking)\b/i.test(low)) {
    return { key: "CSM_UNLOCKING", priority: 3, isStrongSignal: true };
  }

  // RT97-10: Match Invested Assets BEFORE generic END_AUM so "Ending Invested Assets" never hijacks "Ending AUM"!
  if (/\binvested\s+assets?\b/i.test(low) && !/\byield\b/i.test(low)) {
    if (/\b(?:beginning|opening|beg\.?)\b/i.test(low)) return { key: "BEG_INVESTED_ASSETS", priority: 4 };
    return { key: "INVESTED_ASSETS", priority: /\b(?:general\s+account|net|total|ending)\b/i.test(low) ? 4 : 3 };
  }

  // AUM / Account Value / General Account / Policyholder Account Balances Rollforward (RT97-08!)
  if (/\b(?:aum|assets?\s+under\s+management|account\s+value|general\s+account\s+assets?|policyholder\s+account\s+balances?)\b/i.test(low)) {
    const isPolicyholder = /\b(?:policyholder\s+account|general\s+account)\b/i.test(low);
    if (/\b(?:beginning|opening|beg\.?)\b/i.test(low)) return { key: "BEG_AUM", priority: 3, isStrongSignal: isPolicyholder };
    if (/\b(?:ending|closing|end\.?)\b/i.test(low)) return { key: "END_AUM", priority: 4, isStrongSignal: isPolicyholder };
    if (/^(?:total\s+)?(?:aum|assets?\s+under\s+management|account\s+value|policyholder\s+account\s+balances?)(?:\s*\([^)]+\))?$/i.test(low)) {
      return { key: "END_AUM", priority: 3, isStrongSignal: isPolicyholder };
    }
  }
  if (/\b(?:deposits?|annuity\s+sales|inflows?|new\s+deposits?|prt\s+inflows?|pension\s+risk\s+transfer\s+sales)\b/i.test(low) && !/\b(?:rate|%|ratio|outflows?)\b/i.test(low)) {
    return { key: "DEPOSITS_SALES", priority: 3, isStrongSignal: /\b(?:annuity|prt|pension\s+risk)\b/i.test(low) };
  }
  if (/\b(?:surrenders?(?:\s+(?:and|&)\s+withdrawals?)?|policyholder\s+withdrawals?|full\s+and\s+partial\s+surrenders?|maturities\s+(?:and|&)\s+withdrawals?)\b/i.test(low) && !/\b(?:rate|%|ratio)\b/i.test(low)) {
    return { key: "SURRENDERS_WITHDRAWALS", priority: 4, isStrongSignal: true };
  }
  if (/^(?:total\s+|policyholder\s+|gross\s+)?outflows?(?:\s*\([^)]+\))?$/i.test(low)) {
    return { key: "SURRENDERS_WITHDRAWALS", priority: 2 };
  }
  if (/\b(?:aum\s+benefits|benefit\s+outflows?|deaths?\s+(?:and|&)\s+annuitizations?)\b/i.test(low)) {
    return { key: "AUM_BENEFITS_OUTFLOWS", priority: 3, isStrongSignal: true };
  }
  if (/\b(?:market\s+(?:and|&)\s+(?:net\s+)?investment\s+return|market\s+appreciation|credited\s+interest\s+(?:and|&)\s+market|investment\s+performance|(?:aum\s+)?market\s+returns?)\b/i.test(low)) {
    return { key: "MARKET_INV_RETURN", priority: 3 };
  }

  // Spread-Related Earnings (SRE), Fee-Related Earnings (FRE) & Underwriting Earnings
  if (/\b(?:spread-?related\s+earnings?|\bsre\b|spread\s+income)\b/i.test(low)) return { key: "SRE", priority: 3, isStrongSignal: true };
  if (/\b(?:fee-?related\s+earnings?|\bfre\b)\b/i.test(low)) return { key: "FRE", priority: 3 };
  if (/\b(?:underwriting\s+(?:earnings?|income)|mortality\s+(?:and|&)\s+morbidity\s+earnings?)\b/i.test(low)) return { key: "UNDERWRITING_EARNINGS", priority: 3, isStrongSignal: true };

  // Adjusted Operating ROE, BVPS ex-AOCI, Equity ex-AOCI, Diluted Shares (RT97-12: only strong signal when ex-AOCI!)
  if (/\b(?:(?:adj(?:usted)?\.?\s+)?(?:operating\s+)?|core\s+)roe\b|\breturn\s+on\s+(?:adjusted\s+)?equity\b/i.test(low)) return { key: "ADJ_OP_ROE_PCT", priority: 4 };
  if (/\b(?:(?:adjusted\s+)?book\s+value\s+per\s+share|bvps)\b/i.test(low)) {
    return { key: "BVPS_EX_AOCI", priority: 4, isStrongSignal: /\bex(?:cl(?:uding)?\.?)?[- ]?aoci\b/i.test(low) };
  }
  if (/\b(?:diluted\s+shares?|common\s+shares?\s+outstanding|ending\s+shares?)\b/i.test(low)) return { key: "DILUTED_SHARES", priority: 3 };
  if (/\b(?:adj(?:usted)?\.?\s+)?(?:stockholders?'?|shareholders?'?|book)\s+equity(?:\s+ex(?:cl(?:uding)?\.?)?[- ]?aoci)?\b|\bequity\s+ex(?:cl(?:uding)?\.?)?[- ]?aoci\b/i.test(low) && !/\b(?:per\s+share|return|roe)\b/i.test(low)) {
    const hasExAoci = /\bex(?:cl(?:uding)?\.?)?[- ]?aoci\b/i.test(low);
    return { key: "ADJ_EQUITY_EX_AOCI", priority: hasExAoci ? 4 : 3, isStrongSignal: hasExAoci };
  }

  // Financial Leverage & Debt (RT97-11: avoid double-counting overlapping Senior/Subordinated vs Long-Term Debt!)
  if (/\b(?:financial\s+leverage(?:\s+ratio)?|debt-?to-?capital(?:ization)?(?:\s+ratio)?)\b/i.test(low)) return { key: "FIN_LEVERAGE_PCT", priority: 4 };
  if (/\b(?:total\s+(?:corporate\s+)?debt|senior\s+and\s+subordinated\s+debt)\b/i.test(low) && !/\b(?:capital|ratio|leverage)\b/i.test(low)) {
    return { key: "TOTAL_DEBT", priority: /\btotal\b/i.test(low) ? 4 : 3 };
  }
  if (/\b(?:short-?term\s+debt|long-?term\s+debt)\b/i.test(low) && !/\b(?:capital|ratio|leverage)\b/i.test(low)) {
    return { key: "TOTAL_DEBT", priority: 2, additive: true };
  }

  // HoldCo Free Cash Flow / Remittances & Conversion
  if (/\b(?:fcf|free\s+cash\s+flow|remittance)\s+conversion\b/i.test(low)) return { key: "FCF_CONVERSION_PCT", priority: 4 };
  if (/\b(?:holdco\s+(?:free\s+cash\s+flow|fcf|cash\s+flow)|subsidiary\s+remittances?|distributable\s+cash\s+flow|free\s+cash\s+flow|\bfcf\b)\b/i.test(low) && !/\b(?:conversion|%|ratio)\b/i.test(low)) {
    return { key: "HOLDCO_FCF", priority: 3 };
  }

  // Income Tax Expense (RT97-09!)
  if (/\b(?:income\s+tax(?:es)?(?:\s+expense)?|provision\s+for\s+income\s+taxes?|tax\s+expense)\b/i.test(low) && !/\b(?:rate|%|deferred|payable)\b/i.test(low)) {
    return { key: "INCOME_TAX_EXPENSE", priority: 3 };
  }

  // Benefit & Expense Ratios
  if (/\b(?:policyholder\s+)?(?:benefits?|claims?)\s+ratio\b|\bbenefit\s+(?:and|&)\s+claims?\s+ratio\b/i.test(low)) {
    return { key: "BENEFIT_RATIO_PCT", priority: 4, isStrongSignal: true };
  }
  if (/\b(?:operating|acquisition|admin(?:istrative)?)\s+(?:and\s+(?:acquisition|operating)\s+)?expense\s+ratio\b|\bexpense\s+ratio\b/i.test(low)) {
    return { key: "EXPENSE_RATIO_PCT", priority: 4 };
  }

  // Revenue Components & Total Revenue (RT97-08, RT97-11, RT97-12!)
  if (/\b(?:adjusted\s+)?premiums?,?\s+fees?\s+(?:and|&)\s+other\s+revenues?\b/i.test(low)) {
    return { key: "NET_PREMIUMS", priority: 2, isStrongSignal: true };
  }
  if (/\b(?:net\s+)?(?:life\s+|annuity\s+)?premiums?(?:\s+earned)?\b/i.test(low) && !/\b(?:ratio|%|unearned|written|ceding|commission)\b/i.test(low)) {
    return { key: "NET_PREMIUMS", priority: 3 };
  }
  if (/\b(?:policy\s+fees?|universal\s+life(?:\s+(?:and|&)\s+investment-?type)?\s+(?:policy\s+)?(?:charges?|fees?)|fee\s+income)\b/i.test(low) && !/\b(?:ratio|%|earnings?|fre)\b/i.test(low)) {
    return { key: "POLICY_FEES", priority: 3, isStrongSignal: /\b(?:policy\s+fees?|universal\s+life)\b/i.test(low) };
  }
  if (/\basset\s+management\s+fees?\b/i.test(low) && !/\b(?:ratio|%|earnings?|fre)\b/i.test(low)) {
    return { key: "POLICY_FEES", priority: 2, isStrongSignal: false };
  }
  // RT97-11: Exclude "Alternative Net Investment Income" / "Variable Investment Income" sub-lines from stealing total NII!
  if (/\b(?:net\s+investment\s+income|\bnii\b)\b/i.test(low) && !/\b(?:yield|spread|%|ratio|alternative|variable)\b/i.test(low)) {
    return { key: "NET_INV_INCOME", priority: 4 };
  }
  if (/\bother\s+(?:operating\s+)?revenues?\b/i.test(low)) return { key: "OTHER_REVENUE", priority: 2 };
  if (/\b(?:total\s+(?:adjusted\s+|operating\s+)?revenues?|total\s+life\s+revenues?)\b/i.test(low) && !/%|\bratio\b/i.test(low)) {
    return { key: "TOTAL_REVENUE", priority: 4 };
  }

  // Policyholder Benefits & Operating Expenses & Adjusted Operating Income (RT97-08: Core earnings, Adjusted earnings, OPAT!)
  if (/\b(?:policyholder\s+benefits?(?:\s+(?:and|&)\s+claims?)?|future\s+policy\s+benefits?|interest\s+credited\s+(?:and|&)\s+benefits?|benefits?\s+(?:and|&)\s+claims?)\b/i.test(low) && !/\b(?:ratio|%|reserve|liability|outflows?)\b/i.test(low)) {
    return { key: "POLICYHOLDER_BENEFITS", priority: 3, isStrongSignal: true };
  }
  if (/\b(?:(?:total\s+)?operating\s+(?:and\s+acquisition\s+)?expenses?|other\s+operating\s+expenses?|general\s+and\s+administrative\s+expenses?)\b/i.test(low) && !/\b(?:ratio|%)\b/i.test(low)) {
    return { key: "OPERATING_EXPENSES", priority: /\btotal\b/i.test(low) ? 4 : 3 };
  }
  if (/\b(?:(?:after-?tax\s+|pre-?tax\s+)?adj(?:usted)?\.?\s+operating\s+(?:income|earnings?)|core\s+(?:operating\s+)?(?:income|earnings?)|adjusted\s+earnings?|\bopat\b|operating\s+profit\s+after\s+tax)\b/i.test(low) && !/\b(?:roe|per\s+share|margin|ratio)\b/i.test(low)) {
    return { key: "ADJ_OP_INCOME", priority: 4 };
  }

  return null;
}

const EXPLICIT_LIFE_ISSUER_OR_TERM_RE =
  /\b(?:metlife|prudential\s+financial|corebridge|equitable\s+holdings|lincoln\s+national|principal\s+financial|unum|globe\s+life|aflac|manulife|sun\s+life|aia\s+group|allianz\s+life|axa\s+life|athene|global\s+atlantic|reinsurance\s+group\s+of\s+america|\brga\b|jackson\s+financial|brighthouse|cno\s+financial|legal\s*&\s*general|phoenix\s+group|swiss\s+life|life\s+insurance|life\s+(?:and|&)\s+annuit|spread-?related\s+earnings?|policyholder\s+benefits?|deferred\s+acquisition\s+costs?|surrender\s+rate|crediting\s+rate|contractual\s+service\s+margin|ifrs\s*17\s+csm|\blicat\b)\b/i;

function detectLifeSubsector(bannerText: string, corpus: string): LifeAnnuitySubsector {
  const scoreFor = (re: RegExp) => {
    const b = bannerText.match(new RegExp(re.source, "gi"))?.length ?? 0;
    const c = corpus.match(new RegExp(re.source, "gi"))?.length ?? 0;
    return b * 3 + c;
  };
  const scores: Array<[LifeAnnuitySubsector, number]> = [
    ["LIFE_REINSURANCE", scoreFor(/\b(?:rga\b|reinsurance\s+group\s+of\s+america|life\s+reinsurance|annuity\s+reinsurance|bermuda\s+re|bermudian\s+reinsur|pacific\s+life\s+re|mortality\s+reinsurance)\b/i)],
    ["ANNUITY_RETIREMENT", scoreFor(/\b(?:athene\b|apollo\s+retirement|corebridge|equitable\s+holdings|jackson\s+financial|brighthouse|lincoln\s+national|principal\s+financial|global\s+atlantic|spread-?related\s+earnings?|\bsre\b|fixed\s+indexed\s+annuit|pension\s+risk\s+transfer|\bprt\b|annuity\s+sales)\b/i)],
    ["SUPPLEMENTAL_GROUP_BENEFITS", scoreFor(/\b(?:aflac\b|unum\b|globe\s+life|cno\s+financial|supplemental\s+health|group\s+benefits?|voluntary\s+benefits?)\b/i)],
    ["LIFE_MULTILINE", scoreFor(/\b(?:metlife\b|prudential\s+financial|manulife\b|sun\s+life|aia\s+group|allianz\s+life|axa\b|legal\s*&\s*general|phoenix\s+group|swiss\s+life|life\s+insurance)\b/i)],
  ];
  scores.sort((a, b) => b[1] - a[1]);
  return scores[0]![1] > 0 ? scores[0]![0] : "GENERAL_LIFE_ANNUITY";
}

// RT97-12: Do NOT treat bare NAIC RBC / Solvency II as life-exclusive so P&C insurers with Combined Ratio + Cat Losses are rejected!
function isNonLifeAnnuitySheet(bannerText: string, corpus: string): boolean {
  const combined = `${bannerText} ${corpus}`.toLowerCase();
  if (EXPLICIT_LIFE_ISSUER_OR_TERM_RE.test(combined)) return false;

  if (
    /\b(?:combined\s+ratio|p&c\s+insurance|property\s+(?:and|&)\s+casualty|catastrophe\s+losses?|unearned\s+premium|placed\s+premium|ebitdac\b|fiduciary\s+assets?|cet1\b|tier\s+1\s+capital|non-?performing\s+loans|ffo\b|affo\b|same-?store\s+noi|aisc\b|head\s+grade|ore\s+milled|average\s+daily\s+sales|selling\s+days|cash\s+conversion\s+cycle|ifric\s*12|pax\b|teu\b|rasm\b|casm\b|rnpv\b|annual\s+recurring\s+revenue|net\s+dollar\s+retention)\b/i.test(combined)
  ) {
    return true;
  }
  return false;
}

interface RawCellEntry {
  value: number;
  isPercentFmt: boolean;
  fromPctString: boolean;
  isBpsString: boolean;
  rowIsBps: boolean;
  ccy?: string;
  rowScaleOverride?: number;
  rawText: string;
  ref: LifeAuditRef;
  priority: number;
  additive?: boolean;
  sourceRefs?: LifeAuditRef[];
}

interface ParsedSheetTable {
  sheetName: string;
  bannerText: string;
  corpus: string;
  currency: string;
  moneyScale: number;
  subsector: LifeAnnuitySubsector;
  rowPctUsesPoints: Map<FieldKey, boolean>;
  periods: Array<{
    period: string;
    ann: number;
    seq: number;
    isYtdOrPartial: boolean;
    fields: Map<FieldKey, RawCellEntry>;
    formulaErrors: Array<{ label: string; raw: string; ref: LifeAuditRef }>;
  }>;
}

// RT97-04, RT97-05, RT97-14: Support rowIsBps, sub-100bps unformatted spread (0.75 -> 0.75%), decimal RBC/Solvency II (4.20 -> 420%), and mixed-period rows!
function normalizePct(
  key: FieldKey,
  entry: RawCellEntry,
  rowUsesPoints: boolean,
  expectedRatio?: number,
): number {
  if (entry.isBpsString || entry.rowIsBps) return entry.value / 100; // 150 bps -> 1.50%
  if (entry.fromPctString) return entry.value;
  if (entry.isPercentFmt) return entry.value * 100;

  if (expectedRatio !== undefined && Number.isFinite(expectedRatio)) {
    const asPoints = entry.value;
    const asDecimal = entry.value * 100;
    const expPct = expectedRatio * 100;
    const errPts = Math.abs(asPoints - expPct);
    const errDec = Math.abs(asDecimal - expPct);
    // RT97-04: No Math.abs(asPoints) > 1.0 gate — disambiguate 0.75 (0.75% spread) vs 0.0075 (0.75% decimal)!
    if (errPts < errDec * 0.25 && errPts <= Math.max(0.5, Math.abs(expPct) * 0.25)) return asPoints;
    if (errDec < errPts * 0.25 && errDec <= Math.max(0.5, Math.abs(expPct) * 0.25)) return asDecimal;
  }

  // RT97-14: Unformatted RBC/Solvency II decimals (e.g. 4.20 -> 420%, 2.10 -> 210%)
  if ((key === "NAIC_RBC_PCT" || key === "SOLVENCY_II_PCT") && entry.value > 0 && entry.value < 15) {
    return entry.value * 100;
  }
  // RT97-14: Don't force points mode onto clearly small decimal (< 0.25) cells from another period
  if (rowUsesPoints && Math.abs(entry.value) >= 0.25) return entry.value;
  if (Math.abs(entry.value) <= 1.0) return entry.value * 100;
  return entry.value;
}

function normalizeMoney(entry: RawCellEntry, sheetScale: number): number {
  const sc = entry.rowScaleOverride ?? sheetScale;
  return entry.value * sc;
}

function colIndexToLetter(col: number): string {
  let s = "";
  let n = col;
  while (n > 0) {
    const r = (n - 1) % 26;
    s = String.fromCharCode(65 + r) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s || "A";
}

function buildRowPctPointsMap(
  periods: Array<{ fields: Map<FieldKey, RawCellEntry> }>,
): Map<FieldKey, boolean> {
  const rowPctUsesPoints = new Map<FieldKey, boolean>();
  const pctKeys: FieldKey[] = [
    "BENEFIT_RATIO_PCT",
    "EXPENSE_RATIO_PCT",
    "NET_INV_YIELD_PCT",
    "COST_OF_FUNDS_PCT",
    "NET_INV_SPREAD_PCT",
    "SURRENDER_RATE_PCT",
    "ADJ_OP_ROE_PCT",
    "NAIC_RBC_PCT",
    "SOLVENCY_II_PCT",
    "FCF_CONVERSION_PCT",
    "FIN_LEVERAGE_PCT",
  ];
  for (const pk of pctKeys) {
    let hasPoints = false;
    for (const pb of periods) {
      const e = pb.fields.get(pk);
      if (e && !e.isPercentFmt && !e.fromPctString && !e.isBpsString && !e.rowIsBps && Math.abs(e.value) > 1.0 && pk !== "NAIC_RBC_PCT" && pk !== "SOLVENCY_II_PCT" && pk !== "FCF_CONVERSION_PCT") {
        hasPoints = true;
        break;
      }
    }
    rowPctUsesPoints.set(pk, hasPoints);
  }
  return rowPctUsesPoints;
}

function parseXlsxSheets(wb: XlsxWorkbookModel, overrideCurrency?: string): ParsedSheetTable[] {
  const tables: ParsedSheetTable[] = [];

  for (const sheet of wb.sheets) {
    const grid = new Map<number, Map<number, { raw: string; num?: number; isPercentFmt?: boolean; ccy?: string; addr: string; err?: boolean }>>();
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
        if (/^\d{1,3}(?:\.\d{3})+,\d+%?$/.test(rawStr) || /^(?:[€£$]?\s*)?\d+,\d{1,2}%?$/.test(rawStr)) euHits++;
        if (/^\d{1,3}(?:,\d{3})+\.\d+%?$/.test(rawStr) || /^(?:[€£$]?\s*)?\d+\.\d{1,2}%?$/.test(rawStr)) usHits++;
      }
      if (!grid.has(row)) grid.set(row, new Map());
      grid.get(row)!.set(col, {
        raw: rawStr,
        num: typeof effVal === "number" && Number.isFinite(effVal) ? effVal : undefined,
        isPercentFmt: Boolean(cell.isPercentFmt) || (typeof cell.numFmt === "string" && cell.numFmt.includes("%")),
        ccy: detectCurrencyFromText(cell.numFmt || rawStr),
        addr,
        err: cell.rawType === "error" || cell.staleCheckStatus === "EVAL_ERROR" || isErrorToken(rawStr),
      });
    }

    if (maxRow === 0 || maxCol === 0) continue;

    let headerRow = -1;
    let periodCols: Array<{ col: number; period: string; ann: number; seq: number; isYtdOrPartial: boolean }> = [];
    for (let r = 1; r <= Math.min(maxRow, 10); r++) {
      const rowMap = grid.get(r);
      if (!rowMap) continue;
      const found: typeof periodCols = [];
      for (let c = 2; c <= maxCol; c++) {
        const cell = rowMap.get(c);
        if (!cell?.raw) continue;
        const p = detectPeriodLabel(cell.raw);
        if (p) found.push({ col: c, period: p.label, ann: p.ann, seq: p.seq, isYtdOrPartial: p.isYtdOrPartial });
      }
      if (found.length > periodCols.length) {
        periodCols = found;
        headerRow = r;
      }
    }
    if (headerRow < 0 || periodCols.length === 0) continue;

    // Build sheet-level banner ONLY from sheet name + rows up to headerRow so row-level scale overrides never pollute sheetScale!
    let bannerText = sheet.name;
    for (let r = 1; r <= Math.min(maxRow, headerRow); r++) {
      const rowMap = grid.get(r);
      if (!rowMap) continue;
      for (let c = 1; c <= maxCol; c++) {
        const cell = rowMap.get(c);
        if (cell?.raw) bannerText += " " + cell.raw;
      }
    }
    const corpus = allTexts.join(" | ");
    if (isNonLifeAnnuitySheet(bannerText, corpus)) continue;

    const isEuLocale = euHits > usHits;
    const sheetScale = detectMoneyScaleFromText(bannerText) ?? 1;
    const sheetCurrency = (overrideCurrency || detectCurrencyFromText(bannerText) || "USD").toUpperCase();

    const seenPeriodCounts = new Map<string, number>();
    for (const pc of periodCols) seenPeriodCounts.set(pc.period, (seenPeriodCounts.get(pc.period) ?? 0) + 1);

    const periodBuckets = periodCols.map((pc) => ({
      col: pc.col,
      period: (seenPeriodCounts.get(pc.period) ?? 0) > 1 ? `${pc.period} (Col ${colIndexToLetter(pc.col)})` : pc.period,
      ann: pc.ann,
      seq: pc.seq,
      isYtdOrPartial: pc.isYtdOrPartial,
      fields: new Map<FieldKey, RawCellEntry>(),
      formulaErrors: [] as Array<{ label: string; raw: string; ref: LifeAuditRef }>,
    }));

    let currentSectionScale = sheetScale;
    let strongSignals = 0;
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
        const secScale = detectMoneyScaleFromText(label);
        if (secScale !== undefined) currentSectionScale = secScale;
        continue;
      }

      const cls = classifyLifeRow(label);
      if (!cls) continue;
      const { key, priority, additive, isStrongSignal } = cls;
      if (isStrongSignal) strongSignals++;

      const rowIsBps = /\(\s*bps\s*\)|\bin\s+bps\b/i.test(label);
      const rowScaleOverride =
        key === "DILUTED_SHARES"
          ? detectShareScaleFromText(label, sheetScale)
          : detectRowScaleOverride(label, key) ?? (currentSectionScale !== sheetScale ? currentSectionScale : undefined);

      for (const pb of periodBuckets) {
        const cell = rowMap.get(pb.col);
        if (!cell) continue;
        const ref: LifeAuditRef = { sheet: sheet.name, address: cell.addr, label };
        if (cell.err) {
          pb.formulaErrors.push({ label, raw: cell.raw || "#ERR!", ref });
          continue;
        }
        let val: number | undefined = cell.num;
        const isPercentFmt = Boolean(cell.isPercentFmt);
        let fromPctString = false;
        let isBpsString = false;
        let ccy = cell.ccy;
        if (val === undefined && cell.raw) {
          const parsed = parseNumericToken(cell.raw, isEuLocale);
          if (parsed) {
            val = parsed.value;
            fromPctString = parsed.fromPctString;
            isBpsString = parsed.isBpsString;
            ccy = ccy || parsed.ccy;
          }
        }
        if (val === undefined || !Number.isFinite(val)) continue;

        const existing = pb.fields.get(key);
        const nextEntry: RawCellEntry = {
          value: val,
          isPercentFmt,
          fromPctString,
          isBpsString,
          rowIsBps,
          ccy,
          rowScaleOverride,
          rawText: cell.raw || String(val),
          ref,
          priority,
          additive,
          sourceRefs: [ref],
        };
        if (!existing) {
          pb.fields.set(key, nextEntry);
        } else if (priority > existing.priority) {
          pb.fields.set(key, nextEntry);
        } else if (priority === existing.priority && additive && existing.additive) {
          const curScale = existing.rowScaleOverride ?? sheetScale;
          const addScale = nextEntry.rowScaleOverride ?? sheetScale;
          existing.value = (existing.value * curScale + nextEntry.value * addScale) / curScale;
          existing.sourceRefs = [...(existing.sourceRefs ?? [existing.ref]), ref];
        }
      }
    }

    const hasExplicitTitle = EXPLICIT_LIFE_ISSUER_OR_TERM_RE.test(bannerText);
    const maxMatched = Math.max(...periodBuckets.map((pb) => pb.fields.size));
    if (strongSignals < 2 && !(hasExplicitTitle && maxMatched >= 3)) continue;

    const periods = periodBuckets.map(({ col: _col, ...rest }) => rest);
    tables.push({
      sheetName: sheet.name,
      bannerText,
      corpus,
      currency: sheetCurrency,
      moneyScale: sheetScale,
      subsector: detectLifeSubsector(bannerText, corpus),
      rowPctUsesPoints: buildRowPctPointsMap(periods),
      periods,
    });
  }

  return tables;
}

// RT97-17: Reuse full EXPLICIT_LIFE_ISSUER_OR_TERM_RE + additive + rowPctUsesPoints in parsePdfFallback!
function parsePdfFallback(pdfDoc: PdfExtractionResult, overrideCurrency?: string): ParsedSheetTable[] {
  const textParts: string[] = [];
  for (const t of pdfDoc.tables) {
    if (t.title) textParts.push(t.title);
    if (t.bannerText) textParts.push(t.bannerText);
    for (const r of t.rows) textParts.push(r.label);
  }
  const fullText = textParts.join("\n");
  if (!fullText || isNonLifeAnnuitySheet(fullText, fullText)) return [];
  const hasCue =
    EXPLICIT_LIFE_ISSUER_OR_TERM_RE.test(fullText) ||
    /\b(?:csm\b|contractual\s+service\s+margin|allianz\s+life|axa\b|legal\s*&\s*general|phoenix\s+group|swiss\s+life|annuity|life\s+reinsur)\b/i.test(fullText);
  if (!hasCue) return [];

  const moneyScale = detectMoneyScaleFromText(fullText) ?? 1;
  const currency = (overrideCurrency || detectCurrencyFromText(fullText) || "USD").toUpperCase();
  const periodMap = new Map<string, { period: string; ann: number; seq: number; isYtdOrPartial: boolean; fields: Map<FieldKey, RawCellEntry>; formulaErrors: Array<{ label: string; raw: string; ref: LifeAuditRef }> }>();

  for (const tbl of pdfDoc.tables) {
    const detectedCols: Array<{ idx: number; period: string; ann: number; seq: number; isYtdOrPartial: boolean }> = [];
    for (let hi = 0; hi < tbl.headers.length; hi++) {
      const p = detectPeriodLabel(tbl.headers[hi]!);
      if (p) detectedCols.push({ idx: hi, period: p.label, ann: p.ann, seq: p.seq, isYtdOrPartial: p.isYtdOrPartial });
    }
    const headerOffset = tbl.headers.length > 0 && detectedCols.length > 0 && !detectPeriodLabel(tbl.headers[0]!) ? 1 : 0;

    for (let ri = 0; ri < tbl.rows.length; ri++) {
      const row = tbl.rows[ri]!;
      const cls = classifyLifeRow(row.label);
      if (!cls || row.cells.length === 0) continue;
      const rowIsBps = /\(\s*bps\s*\)|\bin\s+bps\b/i.test(row.label);

      const targets =
        detectedCols.length > 0
          ? detectedCols
              .map((dc) => ({ dc, cellIdx: dc.idx - headerOffset }))
              .filter((x) => x.cellIdx >= 0 && x.cellIdx < row.cells.length)
          : [{ dc: { idx: 0, period: "Reported Period", ann: 1, seq: 202550, isYtdOrPartial: false }, cellIdx: row.cells.length - 1 }];

      for (const { dc, cellIdx } of targets) {
        const cell = row.cells[cellIdx]!;
        const tok = parseNumericToken(cell.rawText, pdfDoc.detectedLocale === "EU");
        if (!tok) continue;
        let bucket = periodMap.get(dc.period);
        if (!bucket) {
          bucket = { period: dc.period, ann: dc.ann, seq: dc.seq, isYtdOrPartial: dc.isYtdOrPartial, fields: new Map(), formulaErrors: [] };
          periodMap.set(dc.period, bucket);
        }
        const ref: LifeAuditRef = { sheet: `PDF_P${tbl.page}`, address: `R${ri + 1}C${cellIdx + 1}`, label: row.label };
        const rowScaleOverride =
          cls.key === "DILUTED_SHARES" ? detectShareScaleFromText(row.label, moneyScale) : detectRowScaleOverride(row.label, cls.key);
        const existing = bucket.fields.get(cls.key);
        const nextEntry: RawCellEntry = {
          value: tok.value,
          isPercentFmt: false,
          fromPctString: tok.fromPctString,
          isBpsString: tok.isBpsString,
          rowIsBps,
          ccy: tok.ccy,
          rowScaleOverride,
          rawText: cell.rawText,
          ref,
          priority: cls.priority,
          additive: cls.additive,
          sourceRefs: [ref],
        };
        if (!existing || cls.priority > existing.priority) {
          bucket.fields.set(cls.key, nextEntry);
        } else if (cls.priority === existing.priority && cls.additive && existing.additive) {
          const curScale = existing.rowScaleOverride ?? moneyScale;
          const addScale = nextEntry.rowScaleOverride ?? moneyScale;
          existing.value = (existing.value * curScale + nextEntry.value * addScale) / curScale;
          existing.sourceRefs = [...(existing.sourceRefs ?? [existing.ref]), ref];
        }
      }
    }
  }

  const periods = [...periodMap.values()].filter((p) => p.fields.size >= 2);
  if (periods.length === 0) return [];
  return [
    {
      sheetName: "PDF_LifeAnnuity",
      bannerText: fullText,
      corpus: fullText,
      currency,
      moneyScale,
      subsector: detectLifeSubsector(fullText, fullText),
      rowPctUsesPoints: buildRowPctPointsMap(periods),
      periods,
    },
  ];
}

export function runLifeAnnuityReinsuranceAudit(
  input: LifeAnnuityAuditInput,
  options: LifeAnnuityAuditOptions = {},
): LifeAnnuityAuditReport {
  const sourceName = input.sourceName || input.xlsxModel?.fileName || input.pdfDoc?.fileName || "workbook.xlsx";
  const materiality = Math.max(0, options.materiality ?? 0.5);
  const warnings: string[] = [];

  const tables: ParsedSheetTable[] = [];
  if (input.xlsxModel) tables.push(...parseXlsxSheets(input.xlsxModel, options.currency));
  if (tables.length === 0 && input.pdfDoc) tables.push(...parsePdfFallback(input.pdfDoc, options.currency));

  if (tables.length === 0) {
    return {
      sourceName,
      evaluatedAtIso: new Date().toISOString(),
      overallStatus: "NOT_DETECTED",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: {
        periodCount: 0,
        subsector: "GENERAL_LIFE_ANNUITY",
        subsectorLabel: formatLifeAnnuitySubsectorLabel("GENERAL_LIFE_ANNUITY"),
        currency: (options.currency || "USD").toUpperCase(),
        materiality,
      },
      schedule: [],
      checks: [],
      warnings,
      markdownSummary: "# Institutional Life Insurance, Annuities & Reinsurance Audit\n\nNo life insurance, annuity, retirement or life reinsurance schedule detected.",
    };
  }

  const checks: LifeAnnuityAuditCheck[] = [];
  const schedule: LifeAnnuityPeriodSnapshot[] = [];
  let seqId = 1;
  const pushCheck = (c: Omit<LifeAnnuityAuditCheck, "id">) => {
    checks.push({ id: `LIFE-${seqId++}`, ...c });
  };

  for (const tbl of tables) {
    const ccy = tbl.currency;
    const scale = tbl.moneyScale;
    const absFloor = materiality === 0 ? Math.max(1e-6, scale * 1e-6) : Math.max(materiality * scale * 0.01, 0.01);
    const moneyTol = (exp: number) =>
      materiality === 0
        ? Math.max(absFloor, Math.abs(exp) * 1e-5)
        : Math.max(absFloor, Math.abs(exp) * 0.005);
    const pctTol = materiality === 0 ? 0.05 : 0.25;

    const sortedPeriods = [...tbl.periods].sort((a, b) => a.seq - b.seq);
    const sheetSnaps: Array<{
      snap: LifeAnnuityPeriodSnapshot;
      endAumRef?: LifeAuditRef;
      begAumRef?: LifeAuditRef;
      endDacRef?: LifeAuditRef;
      begDacRef?: LifeAuditRef;
      endCsmRef?: LifeAuditRef;
      begCsmRef?: LifeAuditRef;
      seq: number;
      ann: number;
      isYtdOrPartial: boolean;
    }> = [];

    for (const p of sortedPeriods) {
      const f = p.fields;
      const getMoney = (k: FieldKey): number | undefined => {
        const e = f.get(k);
        return e ? normalizeMoney(e, scale) : undefined;
      };
      const getPct = (k: FieldKey, expectedRatio?: number): number | undefined => {
        const e = f.get(k);
        if (!e) return undefined;
        return normalizePct(k, e, Boolean(tbl.rowPctUsesPoints.get(k)), expectedRatio);
      };
      const refOf = (...keys: FieldKey[]): LifeAuditRef[] => {
        const out: LifeAuditRef[] = [];
        for (const k of keys) {
          const e = f.get(k);
          if (e) {
            if (e.sourceRefs && e.sourceRefs.length > 0) out.push(...e.sourceRefs);
            else out.push(e.ref);
          }
        }
        return out;
      };

      // 0. Formula Evaluation Errors & Currency Mismatches
      for (const err of p.formulaErrors) {
        pushCheck({
          kind: "LIFE_EVAL_ERROR",
          accountKey: "LIFE_EVAL_ERROR",
          unit: "text",
          currency: ccy,
          status: "FAIL",
          severity: "RED",
          sheet: tbl.sheetName,
          period: p.period,
          title: `Formula Error on ${err.label} (${p.period})`,
          detail: `Cell ${err.ref.sheet}!${err.ref.address} evaluated to ${err.raw}.`,
          refs: [err.ref],
        });
      }
      if (!options.currency) {
        for (const [k, entry] of f.entries()) {
          if (entry.ccy && entry.ccy !== ccy) {
            pushCheck({
              kind: "LIFE_DOMAIN_PROOF",
              accountKey: `LIFE_CURRENCY_MISMATCH_${k}`,
              unit: "text",
              currency: ccy,
              status: "FAIL",
              severity: "RED",
              sheet: tbl.sheetName,
              period: p.period,
              title: `Currency Mismatch on ${entry.ref.label || k} (${p.period})`,
              detail: `Cell ${entry.ref.sheet}!${entry.ref.address} is denominated in ${entry.ccy} while sheet currency is ${ccy}.`,
              refs: [entry.ref],
            });
          }
        }
      }

      const netPremiums = getMoney("NET_PREMIUMS");
      const policyFees = getMoney("POLICY_FEES");
      const netInvIncome = getMoney("NET_INV_INCOME");
      const otherRevenue = getMoney("OTHER_REVENUE");
      const totalRevenue = getMoney("TOTAL_REVENUE");
      const benefitsRaw = getMoney("POLICYHOLDER_BENEFITS");
      const benefits = benefitsRaw !== undefined ? Math.abs(benefitsRaw) : undefined;
      const opexRaw = getMoney("OPERATING_EXPENSES");
      const opex = opexRaw !== undefined ? Math.abs(opexRaw) : undefined;
      const dacAmortRaw = getMoney("DAC_AMORTIZATION");
      const dacAmort = dacAmortRaw !== undefined ? Math.abs(dacAmortRaw) : undefined;
      const taxExpRaw = getMoney("INCOME_TAX_EXPENSE");
      const taxExp = taxExpRaw !== undefined ? Math.abs(taxExpRaw) : undefined;
      const sre = getMoney("SRE");
      const fre = getMoney("FRE");
      const uwEarnings = getMoney("UNDERWRITING_EARNINGS");
      const adjOpIncome = getMoney("ADJ_OP_INCOME");
      const begInvestedAssets = getMoney("BEG_INVESTED_ASSETS");
      const investedAssets = getMoney("INVESTED_ASSETS");
      const begAum = getMoney("BEG_AUM");
      const depositsSales = getMoney("DEPOSITS_SALES");
      const surrendersRaw = getMoney("SURRENDERS_WITHDRAWALS");
      const surrenders = surrendersRaw !== undefined ? Math.abs(surrendersRaw) : undefined;
      const aumBenefitsOutRaw = getMoney("AUM_BENEFITS_OUTFLOWS");
      const aumBenefitsOut = aumBenefitsOutRaw !== undefined ? Math.abs(aumBenefitsOutRaw) : undefined;
      const marketInvReturn = getMoney("MARKET_INV_RETURN");
      const endAum = getMoney("END_AUM");
      const begDac = getMoney("BEG_DAC");
      const dacDeferrals = getMoney("DAC_DEFERRALS");
      const endDac = getMoney("END_DAC");
      const begCsm = getMoney("BEG_CSM");
      const newBizCsm = getMoney("NEW_BUSINESS_CSM");
      const csmInterest = getMoney("CSM_INTEREST");
      const csmReleaseRaw = getMoney("CSM_RELEASE");
      const csmRelease = csmReleaseRaw !== undefined ? Math.abs(csmReleaseRaw) : undefined;
      const csmUnlocking = getMoney("CSM_UNLOCKING");
      const endCsm = getMoney("END_CSM");
      const adjEquity = getMoney("ADJ_EQUITY_EX_AOCI");
      const dilutedShares = getMoney("DILUTED_SHARES");
      const bvps = getMoney("BVPS_EX_AOCI");
      const tac = getMoney("TAC");
      const cal = getMoney("CAL");
      const acl = getMoney("ACL");
      const ownFunds = getMoney("ELIGIBLE_OWN_FUNDS");
      const scr = getMoney("SCR");
      const holdcoFcf = getMoney("HOLDCO_FCF");
      const totalDebt = getMoney("TOTAL_DEBT");

      // RT97-10: Compute independent endAssets & avgAssets candidates for Net Investment Yield
      const endAssetsCand = investedAssets ?? endAum;
      const avgAssetsCand =
        begInvestedAssets !== undefined && investedAssets !== undefined
          ? (begInvestedAssets + investedAssets) / 2
          : begAum !== undefined && endAum !== undefined
            ? (begAum + endAum) / 2
            : endAssetsCand;
      const yieldRefBase = avgAssetsCand ?? endAssetsCand;

      const netInvYieldPct = getPct("NET_INV_YIELD_PCT", netInvIncome !== undefined && yieldRefBase && yieldRefBase > 0 ? (netInvIncome * p.ann) / yieldRefBase : undefined);
      const costOfFundsPct = getPct("COST_OF_FUNDS_PCT");
      const netInvSpreadPct = getPct("NET_INV_SPREAD_PCT", netInvYieldPct !== undefined && costOfFundsPct !== undefined ? (netInvYieldPct - costOfFundsPct) / 100 : undefined);
      const benefitRatioPct = getPct("BENEFIT_RATIO_PCT", benefits !== undefined && netPremiums && netPremiums > 0 ? benefits / netPremiums : undefined);
      const totOpExp = (opex ?? 0) + (dacAmort ?? 0);
      const expenseRatioPct = getPct("EXPENSE_RATIO_PCT", (opex !== undefined || dacAmort !== undefined) && totalRevenue && totalRevenue > 0 ? totOpExp / totalRevenue : undefined);
      const surrenderBase = begAum ?? endAum;
      const surrenderRatePct = getPct("SURRENDER_RATE_PCT", surrenders !== undefined && surrenderBase && surrenderBase > 0 ? (surrenders * p.ann) / surrenderBase : undefined);
      const adjOpRoePct = getPct("ADJ_OP_ROE_PCT", adjOpIncome !== undefined && adjEquity && adjEquity > 0 ? (adjOpIncome * p.ann) / adjEquity : undefined);
      const rbcExpRatio =
        tac !== undefined && cal && cal > 0
          ? tac / cal
          : tac !== undefined && acl && acl > 0
            ? (tac / acl) * 2
            : undefined;
      const naicRbcPct = getPct("NAIC_RBC_PCT", rbcExpRatio);
      const solvencyIiPct = getPct("SOLVENCY_II_PCT", ownFunds !== undefined && scr && scr > 0 ? ownFunds / scr : undefined);
      const fcfConvPct = getPct("FCF_CONVERSION_PCT", holdcoFcf !== undefined && adjOpIncome && adjOpIncome > 0 ? holdcoFcf / adjOpIncome : undefined);
      const finLevPct = getPct("FIN_LEVERAGE_PCT", totalDebt !== undefined && adjEquity !== undefined && totalDebt + adjEquity > 0 ? totalDebt / (totalDebt + adjEquity) : undefined);

      const snap: LifeAnnuityPeriodSnapshot = {
        sheet: tbl.sheetName,
        period: p.period,
        seq: p.seq,
        currency: ccy,
        subsector: tbl.subsector,
        annualizationFactor: p.ann,
        netPremiums,
        policyFees,
        netInvestmentIncome: netInvIncome,
        otherRevenue,
        totalRevenue,
        policyholderBenefits: benefits,
        benefitRatioPct,
        operatingExpenses: opex,
        dacAmortization: dacAmort,
        incomeTaxExpense: taxExp,
        expenseRatioPct,
        spreadRelatedEarnings: sre,
        feeRelatedEarnings: fre,
        underwritingEarnings: uwEarnings,
        adjOperatingIncome: adjOpIncome,
        begInvestedAssets,
        investedAssets,
        netInvestmentYieldPct: netInvYieldPct,
        costOfFundsPct,
        netInvestmentSpreadPct: netInvSpreadPct,
        begAum,
        depositsSales,
        surrendersWithdrawals: surrenders,
        aumBenefitsOutflows: aumBenefitsOut,
        marketInvReturn,
        endAum,
        surrenderRatePct,
        begDac,
        dacDeferrals,
        endDac,
        begCsm,
        newBusinessCsm: newBizCsm,
        csmInterestAccretion: csmInterest,
        csmRelease,
        csmExperienceUnlocking: csmUnlocking,
        endCsm,
        adjEquityExAoci: adjEquity,
        adjOperatingRoePct: adjOpRoePct,
        dilutedShares,
        bvpsExAoci: bvps,
        totalAdjustedCapital: tac,
        companyActionLevel: cal,
        authorizedControlLevel: acl,
        naicRbcRatioPct: naicRbcPct,
        eligibleOwnFunds: ownFunds,
        solvencyCapitalReq: scr,
        solvencyIiRatioPct: solvencyIiPct,
        holdcoFcf,
        fcfConversionPct: fcfConvPct,
        totalDebt,
        financialLeveragePct: finLevPct,
      };
      schedule.push(snap);
      sheetSnaps.push({
        snap,
        endAumRef: f.get("END_AUM")?.ref,
        begAumRef: f.get("BEG_AUM")?.ref,
        endDacRef: f.get("END_DAC")?.ref,
        begDacRef: f.get("BEG_DAC")?.ref,
        endCsmRef: f.get("END_CSM")?.ref,
        begCsmRef: f.get("BEG_CSM")?.ref,
        seq: p.seq,
        ann: p.ann,
        isYtdOrPartial: p.isYtdOrPartial,
      });

      // Domain guards (RT97-15: comprehensive non-negative balance & positive denominator checks!)
      const checkNonNeg = (val: number | undefined, key: FieldKey, acctKey: string, label: string, unit: LifeAuditCheckUnit = "money") => {
        if (val !== undefined && val < 0) {
          pushCheck({
            kind: "LIFE_DOMAIN_PROOF",
            accountKey: acctKey,
            unit,
            currency: ccy,
            status: "FAIL",
            severity: "RED",
            sheet: tbl.sheetName,
            period: p.period,
            title: `Negative ${label} (${p.period})`,
            detail: `${label} (${unit === "money" ? formatLifeAnnuityMoney(val, ccy) : fmtNum(val)}) cannot be negative.`,
            actualValue: val,
            refs: refOf(key),
          });
        }
      };
      const checkPos = (val: number | undefined, key: FieldKey, acctKey: string, label: string, unit: LifeAuditCheckUnit = "money") => {
        if (val !== undefined && val <= 0) {
          pushCheck({
            kind: "LIFE_DOMAIN_PROOF",
            accountKey: acctKey,
            unit,
            currency: ccy,
            status: "FAIL",
            severity: "RED",
            sheet: tbl.sheetName,
            period: p.period,
            title: `Invalid Non-Positive ${label} (${p.period})`,
            detail: `${label} (${unit === "money" ? formatLifeAnnuityMoney(val, ccy) : fmtNum(val)}) must be strictly positive.`,
            actualValue: val,
            refs: refOf(key),
          });
        }
      };

      checkNonNeg(investedAssets, "INVESTED_ASSETS", "LIFE_INVESTED_ASSETS_DOMAIN", "Invested Assets");
      checkNonNeg(begAum, "BEG_AUM", "LIFE_AUM_DOMAIN", "Beginning AUM");
      checkNonNeg(endAum, "END_AUM", "LIFE_AUM_DOMAIN", "Ending AUM");
      checkNonNeg(begDac, "BEG_DAC", "LIFE_DAC_DOMAIN", "Beginning DAC");
      checkNonNeg(endDac, "END_DAC", "LIFE_DAC_DOMAIN", "Ending DAC");
      checkNonNeg(begCsm, "BEG_CSM", "LIFE_CSM_DOMAIN", "Beginning CSM");
      checkNonNeg(endCsm, "END_CSM", "LIFE_CSM_DOMAIN", "Ending CSM");
      checkNonNeg(totalDebt, "TOTAL_DEBT", "LIFE_DEBT_DOMAIN", "Total Debt");
      checkPos(dilutedShares, "DILUTED_SHARES", "LIFE_SHARES_DOMAIN", "Diluted Shares", "count");
      checkPos(tac, "TAC", "LIFE_TAC_DOMAIN", "Total Adjusted Capital (TAC)");
      checkPos(cal, "CAL", "LIFE_CAL_DOMAIN", "Company Action Level (CAL)");
      checkPos(acl, "ACL", "LIFE_ACL_DOMAIN", "Authorized Control Level (ACL)");
      checkPos(ownFunds, "ELIGIBLE_OWN_FUNDS", "LIFE_OWN_FUNDS_DOMAIN", "Eligible Own Funds");
      checkPos(scr, "SCR", "LIFE_SCR_DOMAIN", "Solvency Capital Requirement (SCR)");

      if (surrenderRatePct !== undefined && (surrenderRatePct < 0 || surrenderRatePct > 100)) {
        pushCheck({
          kind: "LIFE_DOMAIN_PROOF",
          accountKey: "LIFE_SURRENDER_DOMAIN",
          unit: "pct",
          currency: ccy,
          status: "FAIL",
          severity: "RED",
          sheet: tbl.sheetName,
          period: p.period,
          title: `Surrender / Lapse Rate Out of Bounds (${p.period})`,
          detail: `Surrender Rate (${fmtNum(surrenderRatePct)}%) must be in [0%, 100%].`,
          actualValue: surrenderRatePct,
          refs: refOf("SURRENDER_RATE_PCT"),
        });
      }
      if (naicRbcPct !== undefined && naicRbcPct <= 0) {
        pushCheck({
          kind: "LIFE_DOMAIN_PROOF",
          accountKey: "LIFE_RBC_DOMAIN",
          unit: "pct",
          currency: ccy,
          status: "FAIL",
          severity: "RED",
          sheet: tbl.sheetName,
          period: p.period,
          title: `Invalid Non-Positive NAIC RBC Ratio (${p.period})`,
          detail: `Reported NAIC RBC Ratio (${fmtNum(naicRbcPct)}%) must be positive.`,
          actualValue: naicRbcPct,
          refs: refOf("NAIC_RBC_PCT"),
        });
      }
      if (solvencyIiPct !== undefined && solvencyIiPct <= 0) {
        pushCheck({
          kind: "LIFE_DOMAIN_PROOF",
          accountKey: "LIFE_SOLVENCY_DOMAIN",
          unit: "pct",
          currency: ccy,
          status: "FAIL",
          severity: "RED",
          sheet: tbl.sheetName,
          period: p.period,
          title: `Invalid Non-Positive Solvency II Ratio (${p.period})`,
          detail: `Reported Solvency II Ratio (${fmtNum(solvencyIiPct)}%) must be positive.`,
          actualValue: solvencyIiPct,
          refs: refOf("SOLVENCY_II_PCT"),
        });
      }

      // 1. Revenue Mix Bridge
      const revParts = [netPremiums, policyFees, netInvIncome, otherRevenue].filter((v) => v !== undefined);
      if (totalRevenue !== undefined && revParts.length >= 2) {
        const expRev = (netPremiums ?? 0) + (policyFees ?? 0) + (netInvIncome ?? 0) + (otherRevenue ?? 0);
        const diff = totalRevenue - expRev;
        const ok = Math.abs(diff) <= moneyTol(expRev);
        pushCheck({
          kind: "LIFE_REV_MIX_PROOF",
          accountKey: "LIFE_REV_MIX_PROOF",
          unit: "money",
          currency: ccy,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "INFO" : "RED",
          sheet: tbl.sheetName,
          period: p.period,
          title: ok ? `Life & Annuity Revenue Mix Ties (${p.period})` : `Life & Annuity Revenue Mix Break (${p.period})`,
          detail: `Premiums (${formatLifeAnnuityMoney(netPremiums ?? 0, ccy)}) + Policy Fees (${formatLifeAnnuityMoney(policyFees ?? 0, ccy)}) + Net Inv Income (${formatLifeAnnuityMoney(netInvIncome ?? 0, ccy)})${otherRevenue ? ` + Other (${formatLifeAnnuityMoney(otherRevenue, ccy)})` : ""} = ${formatLifeAnnuityMoney(expRev, ccy)} vs Total Revenue ${formatLifeAnnuityMoney(totalRevenue, ccy)}.`,
          expectedValue: expRev,
          actualValue: totalRevenue,
          diff,
          refs: refOf("NET_PREMIUMS", "POLICY_FEES", "NET_INV_INCOME", "OTHER_REVENUE", "TOTAL_REVENUE"),
        });
      }

      // 2. Net Investment Yield Proof (RT97-10: evaluates both ending & average invested assets/AUM independently!)
      if (netInvIncome !== undefined && netInvYieldPct !== undefined && ((endAssetsCand !== undefined && endAssetsCand > 0) || (avgAssetsCand !== undefined && avgAssetsCand > 0))) {
        const cands: number[] = [];
        if (endAssetsCand && endAssetsCand > 0) cands.push(((netInvIncome * p.ann) / endAssetsCand) * 100);
        if (avgAssetsCand && avgAssetsCand > 0) cands.push(((netInvIncome * p.ann) / avgAssetsCand) * 100);
        const bestExp = cands.reduce((a, b) => (Math.abs(netInvYieldPct - b) < Math.abs(netInvYieldPct - a) ? b : a));
        const diff = netInvYieldPct - bestExp;
        const ok = Math.abs(diff) <= pctTol;
        pushCheck({
          kind: "LIFE_INV_YIELD_PROOF",
          accountKey: "LIFE_INV_YIELD_PROOF",
          unit: "pct",
          currency: ccy,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "INFO" : "RED",
          sheet: tbl.sheetName,
          period: p.period,
          title: ok ? `Net Investment Yield Ties (${p.period})` : `Net Investment Yield Break (${p.period})`,
          detail: `Annualized NII (${formatLifeAnnuityMoney(netInvIncome * p.ann, ccy)}) ÷ Invested Assets = ${fmtNum(bestExp)}% vs reported ${fmtNum(netInvYieldPct)}%.`,
          expectedValue: bestExp,
          actualValue: netInvYieldPct,
          diff,
          refs: refOf("NET_INV_INCOME", "BEG_INVESTED_ASSETS", "INVESTED_ASSETS", "BEG_AUM", "END_AUM", "NET_INV_YIELD_PCT"),
        });
      }

      // 3. Net Investment Spread Proof
      if (netInvYieldPct !== undefined && costOfFundsPct !== undefined && netInvSpreadPct !== undefined) {
        const expSpread = netInvYieldPct - costOfFundsPct;
        const diff = netInvSpreadPct - expSpread;
        const ok = Math.abs(diff) <= (materiality === 0 ? 0.03 : 0.15);
        pushCheck({
          kind: "LIFE_NET_SPREAD_PROOF",
          accountKey: "LIFE_NET_SPREAD_PROOF",
          unit: "pct",
          currency: ccy,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "INFO" : "RED",
          sheet: tbl.sheetName,
          period: p.period,
          title: ok ? `Net Investment Spread Ties (${p.period})` : `Net Investment Spread Break (${p.period})`,
          detail: `Net Yield (${fmtNum(netInvYieldPct)}%) − Cost of Funds (${fmtNum(costOfFundsPct)}%) = ${fmtNum(expSpread)}% (${Math.round(expSpread * 100)} bps) vs reported ${fmtNum(netInvSpreadPct)}%.`,
          expectedValue: expSpread,
          actualValue: netInvSpreadPct,
          diff,
          refs: refOf("NET_INV_YIELD_PCT", "COST_OF_FUNDS_PCT", "NET_INV_SPREAD_PCT"),
        });
      }

      // 4. Policyholder Benefits Ratio Proof
      if (benefits !== undefined && benefitRatioPct !== undefined && ((netPremiums !== undefined && netPremiums > 0) || (totalRevenue !== undefined && totalRevenue > 0))) {
        const cands: number[] = [];
        if (netPremiums && netPremiums > 0) cands.push((benefits / netPremiums) * 100);
        if (totalRevenue && totalRevenue > 0) cands.push((benefits / totalRevenue) * 100);
        const bestExp = cands.reduce((a, b) => (Math.abs(benefitRatioPct - b) < Math.abs(benefitRatioPct - a) ? b : a));
        const diff = benefitRatioPct - bestExp;
        const ok = Math.abs(diff) <= pctTol;
        pushCheck({
          kind: "LIFE_BENEFIT_RATIO_PROOF",
          accountKey: "LIFE_BENEFIT_RATIO_PROOF",
          unit: "pct",
          currency: ccy,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "INFO" : "RED",
          sheet: tbl.sheetName,
          period: p.period,
          title: ok ? `Policyholder Benefits Ratio Ties (${p.period})` : `Policyholder Benefits Ratio Break (${p.period})`,
          detail: `Policyholder Benefits (${formatLifeAnnuityMoney(benefits, ccy)}) ratio = ${fmtNum(bestExp)}% vs reported ${fmtNum(benefitRatioPct)}%.`,
          expectedValue: bestExp,
          actualValue: benefitRatioPct,
          diff,
          refs: refOf("POLICYHOLDER_BENEFITS", "NET_PREMIUMS", "TOTAL_REVENUE", "BENEFIT_RATIO_PCT"),
        });
      }

      // 5. Operating & Acquisition Expense Ratio Proof
      if ((opex !== undefined || dacAmort !== undefined) && totalRevenue !== undefined && totalRevenue > 0 && expenseRatioPct !== undefined) {
        const expAll = (totOpExp / totalRevenue) * 100;
        const expOpOnly = opex !== undefined ? (opex / totalRevenue) * 100 : expAll;
        const bestExp = Math.abs(expenseRatioPct - expAll) <= Math.abs(expenseRatioPct - expOpOnly) ? expAll : expOpOnly;
        const diff = expenseRatioPct - bestExp;
        const ok = Math.abs(diff) <= pctTol;
        pushCheck({
          kind: "LIFE_EXPENSE_RATIO_PROOF",
          accountKey: "LIFE_EXPENSE_RATIO_PROOF",
          unit: "pct",
          currency: ccy,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "INFO" : "RED",
          sheet: tbl.sheetName,
          period: p.period,
          title: ok ? `Expense Ratio Ties (${p.period})` : `Expense Ratio Break (${p.period})`,
          detail: `Operating & Acquisition Expenses ÷ Total Revenue = ${fmtNum(bestExp)}% vs reported ${fmtNum(expenseRatioPct)}%.`,
          expectedValue: bestExp,
          actualValue: expenseRatioPct,
          diff,
          refs: refOf("OPERATING_EXPENSES", "DAC_AMORTIZATION", "TOTAL_REVENUE", "EXPENSE_RATIO_PCT"),
        });
      }

      // 6. Adjusted Operating Income Bridge (RT97-09: includes Income Tax Expense deduction when reported!)
      if (adjOpIncome !== undefined) {
        const hasEarningsPillars = [sre, fre, uwEarnings].filter((v) => v !== undefined).length >= 2;
        if (hasEarningsPillars) {
          const expPreTax = (sre ?? 0) + (fre ?? 0) + (uwEarnings ?? 0);
          const expAfterTax = taxExp !== undefined ? expPreTax - taxExp : expPreTax;
          const bestExp = Math.abs(adjOpIncome - expAfterTax) <= Math.abs(adjOpIncome - expPreTax) ? expAfterTax : expPreTax;
          const diff = adjOpIncome - bestExp;
          const ok = Math.abs(diff) <= moneyTol(bestExp);
          pushCheck({
            kind: "LIFE_OP_INCOME_BRIDGE_PROOF",
            accountKey: "LIFE_OP_INCOME_BRIDGE_PROOF",
            unit: "money",
            currency: ccy,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "INFO" : "RED",
            sheet: tbl.sheetName,
            period: p.period,
            title: ok ? `Operating Earnings Pillar Bridge Ties (${p.period})` : `Operating Earnings Pillar Bridge Break (${p.period})`,
            detail: `SRE (${formatLifeAnnuityMoney(sre ?? 0, ccy)}) + FRE (${formatLifeAnnuityMoney(fre ?? 0, ccy)}) + Underwriting (${formatLifeAnnuityMoney(uwEarnings ?? 0, ccy)})${taxExp && bestExp === expAfterTax ? ` − Tax (${formatLifeAnnuityMoney(taxExp, ccy)})` : ""} = ${formatLifeAnnuityMoney(bestExp, ccy)} vs Adjusted Operating Income ${formatLifeAnnuityMoney(adjOpIncome, ccy)}.`,
            expectedValue: bestExp,
            actualValue: adjOpIncome,
            diff,
            refs: refOf("SRE", "FRE", "UNDERWRITING_EARNINGS", "INCOME_TAX_EXPENSE", "ADJ_OP_INCOME"),
          });
        } else if (totalRevenue !== undefined && benefits !== undefined && (opex !== undefined || dacAmort !== undefined)) {
          const expWithDac = totalRevenue - benefits - (opex ?? 0) - (dacAmort ?? 0);
          const expExDac = totalRevenue - benefits - (opex ?? 0);
          const cands = [expWithDac, expExDac];
          if (taxExp !== undefined) cands.push(expWithDac - taxExp, expExDac - taxExp);
          const bestExp = cands.reduce((a, b) => (Math.abs(adjOpIncome - b) < Math.abs(adjOpIncome - a) ? b : a));
          const diff = adjOpIncome - bestExp;
          const ok = Math.abs(diff) <= moneyTol(bestExp);
          pushCheck({
            kind: "LIFE_OP_INCOME_BRIDGE_PROOF",
            accountKey: "LIFE_OP_INCOME_BRIDGE_PROOF",
            unit: "money",
            currency: ccy,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "INFO" : "RED",
            sheet: tbl.sheetName,
            period: p.period,
            title: ok ? `Operating Income Bridge Ties (${p.period})` : `Operating Income Bridge Break (${p.period})`,
            detail: `Total Revenue (${formatLifeAnnuityMoney(totalRevenue, ccy)}) − Benefits (${formatLifeAnnuityMoney(benefits, ccy)}) − Expenses${taxExp ? ` − Tax (${formatLifeAnnuityMoney(taxExp, ccy)})` : ""} = ${formatLifeAnnuityMoney(bestExp, ccy)} vs reported ${formatLifeAnnuityMoney(adjOpIncome, ccy)}.`,
            expectedValue: bestExp,
            actualValue: adjOpIncome,
            diff,
            refs: refOf("TOTAL_REVENUE", "POLICYHOLDER_BENEFITS", "OPERATING_EXPENSES", "DAC_AMORTIZATION", "INCOME_TAX_EXPENSE", "ADJ_OP_INCOME"),
          });
        }
      }

      // 7. AUM / General Account Rollforward Proof (RT97-16: include aumBenefitsOut!)
      if (
        begAum !== undefined &&
        endAum !== undefined &&
        (depositsSales !== undefined || surrenders !== undefined || aumBenefitsOut !== undefined || marketInvReturn !== undefined)
      ) {
        const expEnd = begAum + (depositsSales ?? 0) - (surrenders ?? 0) - (aumBenefitsOut ?? 0) + (marketInvReturn ?? 0);
        const diff = endAum - expEnd;
        const ok = Math.abs(diff) <= moneyTol(expEnd);
        pushCheck({
          kind: "LIFE_AUM_ROLLFORWARD_PROOF",
          accountKey: "LIFE_AUM_ROLLFORWARD_PROOF",
          unit: "money",
          currency: ccy,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "INFO" : "RED",
          sheet: tbl.sheetName,
          period: p.period,
          title: ok ? `AUM / Account Value Rollforward Ties (${p.period})` : `AUM / Account Value Rollforward Break (${p.period})`,
          detail: `Beg (${formatLifeAnnuityMoney(begAum, ccy)}) + Deposits (${formatLifeAnnuityMoney(depositsSales ?? 0, ccy)}) − Surrenders (${formatLifeAnnuityMoney(surrenders ?? 0, ccy)})${aumBenefitsOut ? ` − Outflows (${formatLifeAnnuityMoney(aumBenefitsOut, ccy)})` : ""} + Market/Inv (${formatLifeAnnuityMoney(marketInvReturn ?? 0, ccy)}) = ${formatLifeAnnuityMoney(expEnd, ccy)} vs Ending ${formatLifeAnnuityMoney(endAum, ccy)}.`,
          expectedValue: expEnd,
          actualValue: endAum,
          diff,
          refs: refOf("BEG_AUM", "DEPOSITS_SALES", "SURRENDERS_WITHDRAWALS", "AUM_BENEFITS_OUTFLOWS", "MARKET_INV_RETURN", "END_AUM"),
        });
      }

      // 8. Annualized Surrender / Lapse Rate Proof
      if (surrenders !== undefined && surrenderBase !== undefined && surrenderBase > 0 && surrenderRatePct !== undefined) {
        const avgAum = begAum !== undefined && endAum !== undefined ? (begAum + endAum) / 2 : surrenderBase;
        const expBeg = ((surrenders * p.ann) / surrenderBase) * 100;
        const expAvg = ((surrenders * p.ann) / avgAum) * 100;
        const bestExp = Math.abs(surrenderRatePct - expBeg) <= Math.abs(surrenderRatePct - expAvg) ? expBeg : expAvg;
        const diff = surrenderRatePct - bestExp;
        const ok = Math.abs(diff) <= pctTol;
        pushCheck({
          kind: "LIFE_SURRENDER_RATE_PROOF",
          accountKey: "LIFE_SURRENDER_RATE_PROOF",
          unit: "pct",
          currency: ccy,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "INFO" : "RED",
          sheet: tbl.sheetName,
          period: p.period,
          title: ok ? `Surrender / Lapse Rate Ties (${p.period})` : `Surrender / Lapse Rate Break (${p.period})`,
          detail: `Annualized Surrenders (${formatLifeAnnuityMoney(surrenders * p.ann, ccy)}) ÷ Account Value = ${fmtNum(bestExp)}% vs reported ${fmtNum(surrenderRatePct)}%.`,
          expectedValue: bestExp,
          actualValue: surrenderRatePct,
          diff,
          refs: refOf("SURRENDERS_WITHDRAWALS", "BEG_AUM", "END_AUM", "SURRENDER_RATE_PCT"),
        });
      }

      // 9. DAC Rollforward Proof
      if (begDac !== undefined && endDac !== undefined && (dacDeferrals !== undefined || dacAmort !== undefined)) {
        const expDac = begDac + (dacDeferrals ?? 0) - (dacAmort ?? 0);
        const diff = endDac - expDac;
        const ok = Math.abs(diff) <= moneyTol(expDac);
        pushCheck({
          kind: "LIFE_DAC_ROLLFORWARD_PROOF",
          accountKey: "LIFE_DAC_ROLLFORWARD_PROOF",
          unit: "money",
          currency: ccy,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "INFO" : "RED",
          sheet: tbl.sheetName,
          period: p.period,
          title: ok ? `DAC Rollforward Ties (${p.period})` : `DAC Rollforward Break (${p.period})`,
          detail: `Beg DAC (${formatLifeAnnuityMoney(begDac, ccy)}) + Deferrals (${formatLifeAnnuityMoney(dacDeferrals ?? 0, ccy)}) − Amortization (${formatLifeAnnuityMoney(dacAmort ?? 0, ccy)}) = ${formatLifeAnnuityMoney(expDac, ccy)} vs Ending DAC ${formatLifeAnnuityMoney(endDac, ccy)}.`,
          expectedValue: expDac,
          actualValue: endDac,
          diff,
          refs: refOf("BEG_DAC", "DAC_DEFERRALS", "DAC_AMORTIZATION", "END_DAC"),
        });
      }

      // 10. IFRS 17 CSM Rollforward Proof (RT97-16: include csmInterest & csmUnlocking!)
      if (
        begCsm !== undefined &&
        endCsm !== undefined &&
        (newBizCsm !== undefined || csmInterest !== undefined || csmRelease !== undefined || csmUnlocking !== undefined)
      ) {
        const expCsm = begCsm + (newBizCsm ?? 0) + (csmInterest ?? 0) - (csmRelease ?? 0) + (csmUnlocking ?? 0);
        const diff = endCsm - expCsm;
        const ok = Math.abs(diff) <= moneyTol(expCsm);
        pushCheck({
          kind: "LIFE_CSM_ROLLFORWARD_PROOF",
          accountKey: "LIFE_CSM_ROLLFORWARD_PROOF",
          unit: "money",
          currency: ccy,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "INFO" : "RED",
          sheet: tbl.sheetName,
          period: p.period,
          title: ok ? `IFRS 17 CSM Rollforward Ties (${p.period})` : `IFRS 17 CSM Rollforward Break (${p.period})`,
          detail: `Beg CSM (${formatLifeAnnuityMoney(begCsm, ccy)}) + New Business (${formatLifeAnnuityMoney(newBizCsm ?? 0, ccy)}) + Interest (${formatLifeAnnuityMoney(csmInterest ?? 0, ccy)}) − Release (${formatLifeAnnuityMoney(csmRelease ?? 0, ccy)})${csmUnlocking ? ` + Unlocking (${formatLifeAnnuityMoney(csmUnlocking, ccy)})` : ""} = ${formatLifeAnnuityMoney(expCsm, ccy)} vs Ending CSM ${formatLifeAnnuityMoney(endCsm, ccy)}.`,
          expectedValue: expCsm,
          actualValue: endCsm,
          diff,
          refs: refOf("BEG_CSM", "NEW_BUSINESS_CSM", "CSM_INTEREST", "CSM_RELEASE", "CSM_UNLOCKING", "END_CSM"),
        });
      }

      // 11. Adjusted Operating ROE Proof
      if (adjOpIncome !== undefined && adjEquity !== undefined && adjEquity > 0 && adjOpRoePct !== undefined) {
        const expRoe = ((adjOpIncome * p.ann) / adjEquity) * 100;
        const diff = adjOpRoePct - expRoe;
        const ok = Math.abs(diff) <= pctTol;
        pushCheck({
          kind: "LIFE_ROE_PROOF",
          accountKey: "LIFE_ROE_PROOF",
          unit: "pct",
          currency: ccy,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "INFO" : "RED",
          sheet: tbl.sheetName,
          period: p.period,
          title: ok ? `Adjusted Operating ROE Ties (${p.period})` : `Adjusted Operating ROE Break (${p.period})`,
          detail: `Annualized Operating Earnings (${formatLifeAnnuityMoney(adjOpIncome * p.ann, ccy)}) ÷ Equity ex-AOCI (${formatLifeAnnuityMoney(adjEquity, ccy)}) = ${fmtNum(expRoe)}% vs reported ${fmtNum(adjOpRoePct)}%.`,
          expectedValue: expRoe,
          actualValue: adjOpRoePct,
          diff,
          refs: refOf("ADJ_OP_INCOME", "ADJ_EQUITY_EX_AOCI", "ADJ_OP_ROE_PCT"),
        });
      }

      // 12. Book Value per Share ex-AOCI Proof
      if (adjEquity !== undefined && dilutedShares !== undefined && dilutedShares > 0 && bvps !== undefined) {
        const expBvps = adjEquity / dilutedShares;
        const diff = bvps - expBvps;
        const tol = materiality === 0 ? Math.max(1e-4, Math.abs(expBvps) * 1e-4) : Math.max(0.05, Math.abs(expBvps) * 0.005);
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "LIFE_BVPS_PROOF",
          accountKey: "LIFE_BVPS_PROOF",
          unit: "per_share",
          currency: ccy,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "INFO" : "RED",
          sheet: tbl.sheetName,
          period: p.period,
          title: ok ? `Book Value per Share ex-AOCI Ties (${p.period})` : `Book Value per Share ex-AOCI Break (${p.period})`,
          detail: `Equity ex-AOCI (${formatLifeAnnuityMoney(adjEquity, ccy)}) ÷ Diluted Shares (${(dilutedShares / 1e6).toFixed(2)}M) = ${formatLifeAnnuityCurrencySymbol(ccy)}${fmtNum(expBvps)}/sh vs reported ${formatLifeAnnuityCurrencySymbol(ccy)}${fmtNum(bvps)}/sh.`,
          expectedValue: expBvps,
          actualValue: bvps,
          diff,
          refs: refOf("ADJ_EQUITY_EX_AOCI", "DILUTED_SHARES", "BVPS_EX_AOCI"),
        });
      }

      // 13. NAIC RBC Ratio Proof (RT97-01: STRICT CAL=100% vs ACL=200% — NEVER mask a 2x RBC ratio typo!)
      if (tac !== undefined && naicRbcPct !== undefined && ((cal !== undefined && cal > 0) || (acl !== undefined && acl > 0))) {
        const useCal = cal !== undefined && cal > 0;
        const denom = useCal ? cal! : acl!;
        const mult = useCal ? 100 : 200;
        const expRbc = (tac / denom) * mult;
        const diff = naicRbcPct - expRbc;
        const ok = Math.abs(diff) <= Math.max(1.0, Math.abs(expRbc) * 0.005);
        pushCheck({
          kind: "LIFE_RBC_RATIO_PROOF",
          accountKey: "LIFE_RBC_RATIO_PROOF",
          unit: "pct",
          currency: ccy,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "INFO" : "RED",
          sheet: tbl.sheetName,
          period: p.period,
          title: ok ? `NAIC RBC Ratio Ties (${p.period})` : `NAIC RBC Ratio Break (${p.period})`,
          detail: `Total Adjusted Capital (${formatLifeAnnuityMoney(tac, ccy)}) ÷ ${useCal ? "CAL" : "ACL"} (${formatLifeAnnuityMoney(denom, ccy)}) × ${mult}% = ${fmtNum(expRbc, 1)}% vs reported RBC ${fmtNum(naicRbcPct, 1)}%.`,
          expectedValue: expRbc,
          actualValue: naicRbcPct,
          diff,
          refs: refOf("TAC", useCal ? "CAL" : "ACL", "NAIC_RBC_PCT"),
        });
      }

      // 14. Solvency II Coverage Ratio Proof
      if (ownFunds !== undefined && scr !== undefined && scr > 0 && solvencyIiPct !== undefined) {
        const expS2 = (ownFunds / scr) * 100;
        const diff = solvencyIiPct - expS2;
        const ok = Math.abs(diff) <= Math.max(0.5, Math.abs(expS2) * 0.005);
        pushCheck({
          kind: "LIFE_SOLVENCY_II_PROOF",
          accountKey: "LIFE_SOLVENCY_II_PROOF",
          unit: "pct",
          currency: ccy,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "INFO" : "RED",
          sheet: tbl.sheetName,
          period: p.period,
          title: ok ? `Solvency II Coverage Ratio Ties (${p.period})` : `Solvency II Coverage Ratio Break (${p.period})`,
          detail: `Eligible Own Funds (${formatLifeAnnuityMoney(ownFunds, ccy)}) ÷ SCR (${formatLifeAnnuityMoney(scr, ccy)}) = ${fmtNum(expS2, 1)}% vs reported ${fmtNum(solvencyIiPct, 1)}%.`,
          expectedValue: expS2,
          actualValue: solvencyIiPct,
          diff,
          refs: refOf("ELIGIBLE_OWN_FUNDS", "SCR", "SOLVENCY_II_PCT"),
        });
      }

      // 15. HoldCo FCF Conversion Proof
      if (holdcoFcf !== undefined && adjOpIncome !== undefined && adjOpIncome > 0 && fcfConvPct !== undefined) {
        const expConv = (holdcoFcf / adjOpIncome) * 100;
        const diff = fcfConvPct - expConv;
        const ok = Math.abs(diff) <= pctTol;
        pushCheck({
          kind: "LIFE_FCF_CONVERSION_PROOF",
          accountKey: "LIFE_FCF_CONVERSION_PROOF",
          unit: "pct",
          currency: ccy,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "INFO" : "RED",
          sheet: tbl.sheetName,
          period: p.period,
          title: ok ? `HoldCo FCF Conversion Ties (${p.period})` : `HoldCo FCF Conversion Break (${p.period})`,
          detail: `HoldCo FCF (${formatLifeAnnuityMoney(holdcoFcf, ccy)}) ÷ Adjusted Operating Earnings (${formatLifeAnnuityMoney(adjOpIncome, ccy)}) = ${fmtNum(expConv)}% vs reported ${fmtNum(fcfConvPct)}%.`,
          expectedValue: expConv,
          actualValue: fcfConvPct,
          diff,
          refs: refOf("HOLDCO_FCF", "ADJ_OP_INCOME", "FCF_CONVERSION_PCT"),
        });
      }

      // 16. Financial Leverage Ratio Proof
      if (totalDebt !== undefined && adjEquity !== undefined && totalDebt + adjEquity > 0 && finLevPct !== undefined) {
        const expLev = (totalDebt / (totalDebt + adjEquity)) * 100;
        const diff = finLevPct - expLev;
        const ok = Math.abs(diff) <= pctTol;
        pushCheck({
          kind: "LIFE_FIN_LEVERAGE_PROOF",
          accountKey: "LIFE_FIN_LEVERAGE_PROOF",
          unit: "pct",
          currency: ccy,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "INFO" : "RED",
          sheet: tbl.sheetName,
          period: p.period,
          title: ok ? `Financial Leverage Ratio Ties (${p.period})` : `Financial Leverage Ratio Break (${p.period})`,
          detail: `Total Debt (${formatLifeAnnuityMoney(totalDebt, ccy)}) ÷ Total Capitalization (${formatLifeAnnuityMoney(totalDebt + adjEquity, ccy)}) = ${fmtNum(expLev)}% vs reported ${fmtNum(finLevPct)}%.`,
          expectedValue: expLev,
          actualValue: finLevPct,
          diff,
          refs: refOf("TOTAL_DEBT", "ADJ_EQUITY_EX_AOCI", "FIN_LEVERAGE_PCT"),
        });
      }

      // ── 5 Peer-Tiered AMBER Risk Watches ──
      const spreadFloor = tbl.subsector === "ANNUITY_RETIREMENT" ? 1.0 : 0.75;
      const effSpread = netInvSpreadPct ?? (netInvYieldPct !== undefined && costOfFundsPct !== undefined ? netInvYieldPct - costOfFundsPct : undefined);
      if (effSpread !== undefined && effSpread < spreadFloor) {
        pushCheck({
          kind: "LIFE_SPREAD_COMPRESSION_WATCH",
          accountKey: "LIFE_SPREAD_COMPRESSION_WATCH",
          unit: "pct",
          currency: ccy,
          status: "WARNING",
          severity: "AMBER",
          sheet: tbl.sheetName,
          period: p.period,
          title: `Net Investment Spread Compression (${p.period})`,
          detail: `Net Investment Spread (${fmtNum(effSpread)}% / ${Math.round(effSpread * 100)} bps) is below the ${Math.round(spreadFloor * 100)} bps floor for ${formatLifeAnnuitySubsectorLabel(tbl.subsector)}.`,
          expectedValue: spreadFloor,
          actualValue: effSpread,
          refs: refOf("NET_INV_SPREAD_PCT", "NET_INV_YIELD_PCT", "COST_OF_FUNDS_PCT"),
        });
      }

      const effSurrender = surrenderRatePct ?? (surrenders !== undefined && surrenderBase && surrenderBase > 0 ? ((surrenders * p.ann) / surrenderBase) * 100 : undefined);
      if (effSurrender !== undefined && effSurrender > 12.0 && effSurrender <= 100) {
        pushCheck({
          kind: "LIFE_SURRENDER_SPIKE_WATCH",
          accountKey: "LIFE_SURRENDER_SPIKE_WATCH",
          unit: "pct",
          currency: ccy,
          status: "WARNING",
          severity: "AMBER",
          sheet: tbl.sheetName,
          period: p.period,
          title: `Elevated Surrender / Lapse Rate > 12% (${p.period})`,
          detail: `Annualized Surrender Rate (${fmtNum(effSurrender)}%) exceeds the 12.0% institutional disintermediation threshold.`,
          expectedValue: 12.0,
          actualValue: effSurrender,
          refs: refOf("SURRENDER_RATE_PCT", "SURRENDERS_WITHDRAWALS", "BEG_AUM"),
        });
      }

      // RT97-01 & RT97-18: Use exact CAL (100%) vs ACL (200%) basis AND emit BOTH RBC and Solvency II watches independently!
      const effRbc =
        naicRbcPct ??
        (tac !== undefined && cal && cal > 0
          ? (tac / cal) * 100
          : tac !== undefined && acl && acl > 0
            ? (tac / acl) * 200
            : undefined);
      const effS2 = solvencyIiPct ?? (ownFunds !== undefined && scr && scr > 0 ? (ownFunds / scr) * 100 : undefined);
      if (effRbc !== undefined && effRbc > 0 && effRbc < 350) {
        pushCheck({
          kind: "LIFE_CAPITAL_BUFFER_WATCH",
          accountKey: "LIFE_CAPITAL_BUFFER_RBC_WATCH",
          unit: "pct",
          currency: ccy,
          status: "WARNING",
          severity: "AMBER",
          sheet: tbl.sheetName,
          period: p.period,
          title: `Low NAIC RBC Capital Buffer < 350% (${p.period})`,
          detail: `NAIC RBC Ratio (${fmtNum(effRbc, 1)}%) is below the 350% institutional rating-agency capital target.`,
          expectedValue: 350,
          actualValue: effRbc,
          refs: refOf("NAIC_RBC_PCT", "TAC", "CAL", "ACL"),
        });
      }
      const isLicat = /\blicat\b/i.test(f.get("SOLVENCY_II_PCT")?.ref.label || "");
      const s2Floor = isLicat ? 120 : 175;
      if (effS2 !== undefined && effS2 > 0 && effS2 < s2Floor) {
        pushCheck({
          kind: "LIFE_CAPITAL_BUFFER_WATCH",
          accountKey: "LIFE_CAPITAL_BUFFER_S2_WATCH",
          unit: "pct",
          currency: ccy,
          status: "WARNING",
          severity: "AMBER",
          sheet: tbl.sheetName,
          period: p.period,
          title: isLicat ? `Low OSFI LICAT Capital Buffer < 120% (${p.period})` : `Low Solvency II Capital Buffer < 175% (${p.period})`,
          detail: `${isLicat ? "LICAT" : "Solvency II"} Coverage Ratio (${fmtNum(effS2, 1)}%) is below the ${s2Floor}% institutional capital buffer.`,
          expectedValue: s2Floor,
          actualValue: effS2,
          refs: refOf("SOLVENCY_II_PCT", "ELIGIBLE_OWN_FUNDS", "SCR"),
        });
      }

      const effRoe = adjOpRoePct ?? (adjOpIncome !== undefined && adjEquity && adjEquity > 0 ? ((adjOpIncome * p.ann) / adjEquity) * 100 : undefined);
      if (effRoe !== undefined && effRoe < 10.0) {
        pushCheck({
          kind: "LIFE_ROE_WATCH",
          accountKey: "LIFE_ROE_WATCH",
          unit: "pct",
          currency: ccy,
          status: "WARNING",
          severity: "AMBER",
          sheet: tbl.sheetName,
          period: p.period,
          title: `Adjusted Operating ROE Below 10% (${p.period})`,
          detail: `Adjusted Operating ROE (${fmtNum(effRoe)}%) is below the 10.0% life/annuity cost-of-equity benchmark.`,
          expectedValue: 10.0,
          actualValue: effRoe,
          refs: refOf("ADJ_OP_ROE_PCT", "ADJ_OP_INCOME", "ADJ_EQUITY_EX_AOCI"),
        });
      }

      const effLev = finLevPct ?? (totalDebt !== undefined && adjEquity !== undefined && totalDebt + adjEquity > 0 ? (totalDebt / (totalDebt + adjEquity)) * 100 : undefined);
      if (effLev !== undefined && effLev > 30.0) {
        pushCheck({
          kind: "LIFE_LEVERAGE_WATCH",
          accountKey: "LIFE_LEVERAGE_WATCH",
          unit: "pct",
          currency: ccy,
          status: "WARNING",
          severity: "AMBER",
          sheet: tbl.sheetName,
          period: p.period,
          title: `Elevated Financial Leverage > 30% (${p.period})`,
          detail: `Debt-to-Capitalization ex-AOCI (${fmtNum(effLev)}%) exceeds the 30.0% rating-agency ceiling.`,
          expectedValue: 30.0,
          actualValue: effLev,
          refs: refOf("FIN_LEVERAGE_PCT", "TOTAL_DEBT", "ADJ_EQUITY_EX_AOCI"),
        });
      }
    }

    // Multi-Period AUM, DAC & IFRS 17 CSM Carryforward Proofs (RT97-02!)
    const byAnn = new Map<number, typeof sheetSnaps>();
    for (const item of sheetSnaps) {
      if (item.isYtdOrPartial) continue;
      if (!byAnn.has(item.ann)) byAnn.set(item.ann, []);
      byAnn.get(item.ann)!.push(item);
    }
    for (const series of byAnn.values()) {
      for (let i = 1; i < series.length; i++) {
        const prev = series[i - 1]!;
        const curr = series[i]!;
        const prevYr = Math.floor(prev.seq / 100);
        const currYr = Math.floor(curr.seq / 100);
        const prevQ = Math.floor((prev.seq % 100) / 10);
        const currQ = Math.floor((curr.seq % 100) / 10);
        const isConsecutive =
          prev.ann === 1
            ? currYr === prevYr + 1
            : prev.ann === 4
              ? (currYr === prevYr && currQ === prevQ + 1) || (currYr === prevYr + 1 && prevQ === 4 && currQ === 1)
              : false;
        if (!isConsecutive) continue;

        if (prev.snap.endAum !== undefined && curr.snap.begAum !== undefined) {
          const diff = curr.snap.begAum - prev.snap.endAum;
          const ok = Math.abs(diff) <= moneyTol(prev.snap.endAum);
          const refs: LifeAuditRef[] = [];
          if (prev.endAumRef) refs.push(prev.endAumRef);
          if (curr.begAumRef) refs.push(curr.begAumRef);
          pushCheck({
            kind: "LIFE_AUM_CARRYFORWARD_PROOF",
            accountKey: "LIFE_AUM_CARRYFORWARD_PROOF",
            unit: "money",
            currency: ccy,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "INFO" : "RED",
            sheet: tbl.sheetName,
            period: curr.snap.period,
            title: ok
              ? `AUM Carryforward Ties (${prev.snap.period} → ${curr.snap.period})`
              : `AUM Carryforward Break (${prev.snap.period} → ${curr.snap.period})`,
            detail: `Prior Ending AUM (${formatLifeAnnuityMoney(prev.snap.endAum, ccy)}) vs Current Beginning AUM (${formatLifeAnnuityMoney(curr.snap.begAum, ccy)}).`,
            expectedValue: prev.snap.endAum,
            actualValue: curr.snap.begAum,
            diff,
            refs,
          });
        }
        if (prev.snap.endDac !== undefined && curr.snap.begDac !== undefined) {
          const diff = curr.snap.begDac - prev.snap.endDac;
          const ok = Math.abs(diff) <= moneyTol(prev.snap.endDac);
          const refs: LifeAuditRef[] = [];
          if (prev.endDacRef) refs.push(prev.endDacRef);
          if (curr.begDacRef) refs.push(curr.begDacRef);
          pushCheck({
            kind: "LIFE_DAC_CARRYFORWARD_PROOF",
            accountKey: "LIFE_DAC_CARRYFORWARD_PROOF",
            unit: "money",
            currency: ccy,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "INFO" : "RED",
            sheet: tbl.sheetName,
            period: curr.snap.period,
            title: ok
              ? `DAC Carryforward Ties (${prev.snap.period} → ${curr.snap.period})`
              : `DAC Carryforward Break (${prev.snap.period} → ${curr.snap.period})`,
            detail: `Prior Ending DAC (${formatLifeAnnuityMoney(prev.snap.endDac, ccy)}) vs Current Beginning DAC (${formatLifeAnnuityMoney(curr.snap.begDac, ccy)}).`,
            expectedValue: prev.snap.endDac,
            actualValue: curr.snap.begDac,
            diff,
            refs,
          });
        }
        // RT97-02: Multi-period IFRS 17 CSM Carryforward Proof!
        if (prev.snap.endCsm !== undefined && curr.snap.begCsm !== undefined) {
          const diff = curr.snap.begCsm - prev.snap.endCsm;
          const ok = Math.abs(diff) <= moneyTol(prev.snap.endCsm);
          const refs: LifeAuditRef[] = [];
          if (prev.endCsmRef) refs.push(prev.endCsmRef);
          if (curr.begCsmRef) refs.push(curr.begCsmRef);
          pushCheck({
            kind: "LIFE_CSM_CARRYFORWARD_PROOF",
            accountKey: "LIFE_CSM_CARRYFORWARD_PROOF",
            unit: "money",
            currency: ccy,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "INFO" : "RED",
            sheet: tbl.sheetName,
            period: curr.snap.period,
            title: ok
              ? `IFRS 17 CSM Carryforward Ties (${prev.snap.period} → ${curr.snap.period})`
              : `IFRS 17 CSM Carryforward Break (${prev.snap.period} → ${curr.snap.period})`,
            detail: `Prior Ending CSM (${formatLifeAnnuityMoney(prev.snap.endCsm, ccy)}) vs Current Beginning CSM (${formatLifeAnnuityMoney(curr.snap.begCsm, ccy)}).`,
            expectedValue: prev.snap.endCsm,
            actualValue: curr.snap.begCsm,
            diff,
            refs,
          });
        }
      }
    }
  }

  if (checks.length === 0) {
    return {
      sourceName,
      evaluatedAtIso: new Date().toISOString(),
      overallStatus: "NOT_DETECTED",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: {
        periodCount: 0,
        subsector: tables[0]!.subsector,
        subsectorLabel: formatLifeAnnuitySubsectorLabel(tables[0]!.subsector),
        currency: tables[0]!.currency,
        materiality,
      },
      schedule: [],
      checks: [],
      warnings,
      markdownSummary: "# Institutional Life Insurance, Annuities & Reinsurance Audit\n\nNo verifiable life/annuity proofs detected.",
    };
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: LifeAnnuityAuditReport["overallStatus"] =
    failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  let latest = schedule[0]!;
  for (const s of schedule) {
    if (s.seq >= latest.seq) latest = s;
  }

  const metrics: LifeAnnuityAuditMetrics = {
    periodCount: schedule.length,
    subsector: latest.subsector,
    subsectorLabel: formatLifeAnnuitySubsectorLabel(latest.subsector),
    currency: latest.currency,
    latestPeriod: latest.period,
    latestTotalRevenue: latest.totalRevenue,
    latestAdjOperatingIncome: latest.adjOperatingIncome,
    latestEndAum: latest.endAum ?? latest.investedAssets,
    latestNetInvestmentYieldPct: latest.netInvestmentYieldPct,
    latestNetInvestmentSpreadPct: latest.netInvestmentSpreadPct ?? (latest.netInvestmentYieldPct !== undefined && latest.costOfFundsPct !== undefined ? latest.netInvestmentYieldPct - latest.costOfFundsPct : undefined),
    latestSurrenderRatePct: latest.surrenderRatePct,
    latestAdjOperatingRoePct: latest.adjOperatingRoePct,
    latestBvpsExAoci: latest.bvpsExAoci,
    latestNaicRbcRatioPct: latest.naicRbcRatioPct,
    latestSolvencyIiRatioPct: latest.solvencyIiRatioPct,
    latestFinancialLeveragePct: latest.financialLeveragePct,
    materiality,
  };

  const mdLines = [
    `# Crossfoot Institutional Life Insurance, Annuities & Reinsurance Audit`,
    ``,
    `- **Source:** \`${sourceName}\``,
    `- **Sub-Sector:** ${metrics.subsectorLabel}`,
    `- **Overall Status:** **${overallStatus}** (${passCount} Pass · ${warningCount} Warn · ${failCount} Fail across ${schedule.length} period(s))`,
    `- **Latest KPIs (${latest.period}):** ${metrics.latestTotalRevenue !== undefined ? `Rev ${formatLifeAnnuityMoney(metrics.latestTotalRevenue, latest.currency)}` : ""}${metrics.latestEndAum !== undefined ? ` · AUM ${formatLifeAnnuityMoney(metrics.latestEndAum, latest.currency)}` : ""}${metrics.latestNetInvestmentSpreadPct !== undefined ? ` · Spread ${Math.round(metrics.latestNetInvestmentSpreadPct * 100)} bps` : ""}${metrics.latestAdjOperatingRoePct !== undefined ? ` · Op ROE ${fmtNum(metrics.latestAdjOperatingRoePct, 1)}%` : ""}${metrics.latestNaicRbcRatioPct !== undefined ? ` · RBC ${fmtNum(metrics.latestNaicRbcRatioPct, 0)}%` : ""}${metrics.latestSolvencyIiRatioPct !== undefined ? ` · Solv II ${fmtNum(metrics.latestSolvencyIiRatioPct, 0)}%` : ""}`,
    ``,
    `## Verification Checks`,
    `| ID | Period | Check | Status | Detail |`,
    `| --- | --- | --- | --- | --- |`,
    ...checks.map((c) => `| ${c.id} | ${c.period} | ${c.title} | **${c.status}** | ${c.detail.replace(/\|/g, "/")} |`),
    ``,
    `_Generated locally by Crossfoot v10.7.0 (zero-upload institutional life insurance & annuity audit)._`,
  ];

  return {
    sourceName,
    evaluatedAtIso: new Date().toISOString(),
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics,
    schedule,
    checks,
    warnings,
    markdownSummary: mdLines.join("\n"),
  };
}
