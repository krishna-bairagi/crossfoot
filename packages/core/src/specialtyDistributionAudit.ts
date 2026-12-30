/**
 * Crossfoot v10.6.0 — Institutional Industrial, Building Products, HVAC,
 * Electronics & Foodservice Specialty Wholesale Distribution Audit Engine (#84)
 *
 * Covers Fastenal (FAST), W.W. Grainger (GWW), MSC Industrial (MSM),
 * Applied Industrial (AIT), Wesco (WCC), Rexel (RXL), Bunzl (BNZL),
 * Diploma (DPLM), RS Group (RS1), Brenntag (BNR), IMCD (IMCD),
 * Ferguson (FERG), Watsco (WSO), Pool Corp (POOL), Core & Main (CNM),
 * SiteOne (SITE), Beacon (BECN), Builders FirstSource (BLDR),
 * Arrow Electronics (ARW), Avnet (AVT), TD SYNNEX (SNX),
 * Sysco (SYY), US Foods (USFD), Performance Food Group (PFGC), Chefs' Warehouse (CHEF).
 *
 * Hardened across Round 96 Red-Team Audit (RT96-01 .. RT96-15).
 */

import type { PdfExtractionResult, XlsxWorkbookModel } from "./types.ts";

export interface FinancialAuditRef {
  sheet: string;
  address: string;
  label?: string;
}

export type DistributionSubsector =
  | "INDUSTRIAL_MRO"
  | "BUILDING_HVAC_WATERWORKS"
  | "ELECTRONICS_IT_DIST"
  | "FOODSERVICE_DIST"
  | "GENERAL_DISTRIBUTION";

export type DistributionCheckKind =
  | "DIST_DAILY_SALES_PROOF"
  | "DIST_PRIVATE_LABEL_MIX_PROOF"
  | "DIST_ECOMMERCE_MIX_PROOF"
  | "DIST_GROSS_PROFIT_PROOF"
  | "DIST_GROSS_MARGIN_PROOF"
  | "DIST_OPEX_RATIO_PROOF"
  | "DIST_EBIT_BRIDGE_PROOF"
  | "DIST_EBITDA_BRIDGE_PROOF"
  | "DIST_EBITDA_MARGIN_PROOF"
  | "DIST_BRANCH_ROLLFORWARD_PROOF"
  | "DIST_SALES_PER_BRANCH_PROOF"
  | "DIST_BRANCH_CARRYFORWARD_PROOF"
  | "DIST_NWC_BRIDGE_PROOF"
  | "DIST_NWC_PCT_SALES_PROOF"
  | "DIST_CCC_PROOF"
  | "DIST_DSO_PROOF"
  | "DIST_DIO_PROOF"
  | "DIST_DPO_PROOF"
  | "DIST_INVENTORY_TURNOVER_PROOF"
  | "DIST_ROIC_PROOF"
  | "DIST_FCF_BRIDGE_PROOF"
  | "DIST_FCF_CONVERSION_PROOF"
  | "DIST_NET_DEBT_PROOF"
  | "DIST_NET_LEVERAGE_PROOF"
  | "DIST_DOMAIN_PROOF"
  | "DIST_EVAL_ERROR"
  | "DIST_GM_COMPRESSION_WATCH"
  | "DIST_EBITDA_MARGIN_WATCH"
  | "DIST_CCC_BLOAT_WATCH"
  | "DIST_FCF_CONVERSION_WATCH"
  | "DIST_LEVERAGE_WATCH";

export type DistributionCheckUnit = "money" | "pct" | "days" | "x" | "count" | "text";

export interface DistributionAuditCheck {
  id: string;
  kind: DistributionCheckKind;
  accountKey: string;
  unit: DistributionCheckUnit;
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
  refs: FinancialAuditRef[];
}

export interface DistributionPeriodSnapshot {
  sheet: string;
  period: string;
  seq: number;
  currency: string;
  subsector: DistributionSubsector;
  annualizationFactor: number;
  netSales?: number;
  sellingDays?: number;
  averageDailySales?: number;
  privateLabelSales?: number;
  privateLabelMixPct?: number;
  ecommerceSales?: number;
  ecommerceMixPct?: number;
  cogs?: number;
  grossProfit?: number;
  grossMarginPct?: number;
  opex?: number;
  opexPctSales?: number;
  ebit?: number;
  da?: number;
  ebitdaAdjustments?: number;
  adjEbitda?: number;
  adjEbitdaMarginPct?: number;
  begBranches?: number;
  openedBranches?: number;
  closedBranches?: number;
  endBranches?: number;
  salesPerBranch?: number;
  accountsReceivable?: number;
  inventory?: number;
  accountsPayable?: number;
  netWorkingCapital?: number;
  nwcPctSales?: number;
  dsoDays?: number;
  dioDays?: number;
  dpoDays?: number;
  cccDays?: number;
  inventoryTurnoverX?: number;
  nopat?: number;
  investedCapital?: number;
  roicPct?: number;
  ocf?: number;
  capex?: number;
  fcf?: number;
  fcfConversionPct?: number;
  totalDebt?: number;
  cash?: number;
  netDebt?: number;
  netLeverageX?: number;
}

export interface DistributionAuditMetrics {
  periodCount: number;
  subsector: DistributionSubsector;
  subsectorLabel: string;
  currency: string;
  latestPeriod?: string;
  latestNetSales?: number;
  latestAverageDailySales?: number;
  latestGrossMarginPct?: number;
  latestAdjEbitda?: number;
  latestAdjEbitdaMarginPct?: number;
  latestEndBranches?: number;
  latestCccDays?: number;
  latestNwcPctSales?: number;
  latestInventoryTurnoverX?: number;
  latestRoicPct?: number;
  latestFcf?: number;
  latestFcfConversionPct?: number;
  latestNetLeverageX?: number;
  materiality: number;
}

export interface DistributionAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "NOT_DETECTED";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: DistributionAuditMetrics;
  schedule: DistributionPeriodSnapshot[];
  checks: DistributionAuditCheck[];
  warnings: string[];
  markdownSummary: string;
}

export interface DistributionAuditInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfDoc?: PdfExtractionResult;
  sourceName?: string;
}

export interface DistributionAuditOptions {
  materiality?: number;
  currency?: string;
}

export function formatDistributionCurrencySymbol(ccy: string): string {
  switch ((ccy || "USD").toUpperCase()) {
    case "USD": return "$";
    case "EUR": return "€";
    case "GBP": return "£";
    case "CHF": return "CHF ";
    case "CAD": return "C$";
    case "AUD": return "A$";
    case "JPY": return "¥";
    case "CNY": return "CN¥";
    case "INR": return "₹";
    case "BRL": return "R$";
    case "MXN": return "MX$";
    case "ZAR": return "R ";
    default: return `${ccy.toUpperCase()} `;
  }
}

export function formatDistributionSubsectorLabel(sub: DistributionSubsector): string {
  switch (sub) {
    case "INDUSTRIAL_MRO": return "Industrial, MRO, Electrical & Safety Distribution";
    case "BUILDING_HVAC_WATERWORKS": return "HVAC, Plumbing, Waterworks & Building Products Distribution";
    case "ELECTRONICS_IT_DIST": return "Electronics & IT Components Distribution";
    case "FOODSERVICE_DIST": return "Broadline Foodservice Distribution";
    default: return "Institutional Specialty Wholesale Distribution";
  }
}

export function formatDistributionMoney(v: number, ccy: string): string {
  const sym = formatDistributionCurrencySymbol(ccy);
  const abs = Math.abs(v);
  const sign = v < 0 ? "-" : "";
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
  // Preserve leading scale in "($ in millions, except per share/branch/day data)" by stripping only ", except ..."
  const s = text.replace(/\u00A0/g, " ").replace(/,?\s*except\s+[^)]+/gi, "");
  if (/\(\s*(?:in\s+)?(?:[$€£¥₹]|(?:US|C|CA|A|AU|R|MX)\$|USD|EUR|GBP|CAD|AUD|CHF|BRL|MXN|ZAR|JPY|CNY|INR)?\s*(?:billions?|bn|b)\s*\)/i.test(s)) return 1e9;
  if (/\(\s*(?:[$€£¥₹]|(?:US|C|CA|A|AU|R|MX)\$)\s*B\s*\)/i.test(s) || /\b(?:USD|EUR|GBP|CAD|AUD)\s*B\b/i.test(s)) return 1e9;
  if (/\b(?:in|amounts?\s+in)\s+(?:[$€£¥₹]|USD|EUR|GBP|CAD|AUD|CHF|BRL|ZAR|MXN)?\s*billions?\b/i.test(s)) return 1e9;
  if (/\(\s*(?:in\s+)?(?:[$€£¥₹]|(?:US|C|CA|A|AU|R|MX)\$|USD|EUR|GBP|CAD|AUD|CHF|BRL|MXN|ZAR|JPY|CNY|INR)?\s*(?:millions?|mm|mn|m)\s*\)/i.test(s)) return 1e6;
  if (/\(\s*(?:[$€£¥₹]|(?:US|C|CA|A|AU|R|MX)\$)\s*M\s*\)/i.test(s) || /\b(?:USD|EUR|GBP|CAD|AUD|CHF|R\$)\s*M\b/i.test(s)) return 1e6;
  if (/\b(?:in|amounts?\s+in)\s+(?:[$€£¥₹]|USD|EUR|GBP|CAD|AUD|CHF|BRL|ZAR|MXN)?\s*millions?\b/i.test(s)) return 1e6;
  if (/\(\s*(?:in\s+)?(?:[$€£¥₹]|(?:US|C|CA|A|AU|R|MX)\$|USD|EUR|GBP|CAD|AUD|CHF|BRL|MXN|ZAR|JPY|CNY|INR)?\s*(?:thousands?|k|'000|000s?)\s*\)/i.test(s)) return 1e3;
  if (/\b(?:in|amounts?\s+in)\s+(?:[$€£¥₹]|USD|EUR|GBP|CAD|AUD|CHF|BRL|ZAR|MXN)?\s*thousands?\b/i.test(s)) return 1e3;
  if (/\b(?:₹|INR)\s*crores?\b|\(\s*(?:₹|INR)?\s*crores?\s*\)/i.test(s)) return 1e7;
  if (/\b(?:₹|INR)\s*lakhs?\b|\(\s*(?:₹|INR)?\s*lakhs?\s*\)/i.test(s)) return 1e5;
  if (/\(\s*(?:actuals?|exact|whole\s+dollars?|units?)\s*\)/i.test(s)) return 1;
  return undefined;
}

// RT96-04: Recognize bare ($)/(USD)/(EUR)/(GBP)/(£)/(€)/(in dollars) on per-day & per-branch rows as scale 1!
function detectRowMoneyScaleOverride(label: string, key?: FieldKey): number | undefined {
  if (!label) return undefined;
  const s = label.replace(/\u00A0/g, " ");
  if (/\(\s*(?:[$€£¥₹]|(?:US|C|CA|A|AU|R|MX)\$|USD|EUR|GBP|CAD|AUD|CHF)?\s*(?:billions?|bn|b)\s*\)/i.test(s)) return 1e9;
  if (/\(\s*(?:[$€£¥₹]|(?:US|C|CA|A|AU|R|MX)\$|USD|EUR|GBP|CAD|AUD|CHF)?\s*(?:millions?|mm|mn|m)\s*\)/i.test(s)) return 1e6;
  if (/\(\s*(?:[$€£¥₹]|(?:US|C|CA|A|AU|R|MX)\$|USD|EUR|GBP|CAD|AUD|CHF)?\s*(?:thousands?|k|'000|000s?)\s*\)/i.test(s)) return 1e3;
  if (/\(\s*(?:[$€£¥₹]|USD|EUR|GBP|CAD|AUD|CHF)\s*\/\s*(?:day|branch|location|dc|store|site|case)\s*\)/i.test(s)) return 1;
  if (/\(\s*(?:actual|exact|in\s+dollars?|whole\s+dollars?)\s*(?:[$€£¥₹]|USD|EUR|GBP)?\s*\)/i.test(s)) return 1;
  if ((key === "AVG_DAILY_SALES" || key === "SALES_PER_BRANCH") && /\(\s*(?:[$€£¥₹]|(?:US|C|CA|A|AU|R|MX)\$|USD|EUR|GBP|CAD|AUD|CHF)\s*\)/i.test(s)) {
    return 1;
  }
  return undefined;
}

function detectCountScaleFromText(label: string): number | undefined {
  if (!label) return undefined;
  const s = label.replace(/\u00A0/g, " ");
  if (/\(\s*(?:thousands?|k|'000|000s?)\s*\)/i.test(s)) return 1e3;
  if (/\(\s*(?:millions?|mm|m)\s*\)/i.test(s)) return 1e6;
  return undefined;
}

function parseNumericToken(raw: string, isEuLocale: boolean): { value: number; fromPctString: boolean; ccy?: string } | null {
  const s0 = raw.replace(/\u00A0/g, " ").trim();
  if (!s0 || /^[-–—]+$/.test(s0) || /^(?:n\/a|na|nm|n\.m\.|tbd|#(?:ref|div\/0|value|name|n\/a|num)!?)$/i.test(s0)) return null;
  const ccy = detectCurrencyFromText(s0);
  const fromPctString = /%$/.test(s0);
  let neg = false;
  let body = s0;
  if (/^\(.*\)$/.test(body)) {
    neg = true;
    body = body.slice(1, -1).trim();
  }
  body = body
    .replace(/%$/, "")
    .replace(/(?:US|AU|CA|MX|A|C|R)\$|CN¥|[$€£¥₹]/g, "")
    .replace(/(?:^|\s)R(?=\s*\d)/g, "")
    .replace(/\/(?:day|branch|location|dc|site|case|yr|year)\b/gi, "")
    .replace(/\b(?:USD|EUR|GBP|CHF|AUD|CAD|ZAR|BRL|MXN|INR|JPY|CNY|RMB|days?|x|branches?|locations?|dcs?|sites?)\b/gi, "")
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
    // RT96-05: In percentage strings like "25,125%", comma is ALWAYS EU decimal separator, never thousands!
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
  return { value: neg ? -n : n, fromPctString, ccy };
}

function isErrorToken(s: string): boolean {
  return /^#(?:REF!|DIV\/0!|VALUE!|NAME\?|N\/A|NUM!|NULL!|CALC!|SPILL!)$/i.test(s.trim());
}

// RT96-12: Support Q[1-4] YYYY[AEFP], FY25 PF, distinct seq for H1/9M/H2 vs Q2/Q3/Q4!
function detectPeriodLabel(raw: string): { label: string; ann: number; seq: number; isYtdOrPartial: boolean } | null {
  const s = raw.replace(/\u00A0/g, " ").trim();
  if (!s || s.length > 48) return null;
  if (/\b(?:yoy|qoq|var|variance|diff|change|delta|bps|%|budget|plan|target|guidance|note|notes|unit|units|metric|description|line\s+item|total\s+checks)\b/i.test(s)) return null;
  let m: RegExpMatchArray | null;
  // Quarterly: Q1 2025, Q1 2025E, 1Q25, Q4 FY24, 2025 Q1
  if ((m = s.match(/^(?:Q([1-4])\s*['’]?(?:FY\s*)?(\d{2,4})[AEFP]?(?:\s*PF)?|([1-4])Q\s*['’]?(\d{2,4})[AEFP]?|(\d{4})\s*Q([1-4])[AEFP]?)$/i))) {
    const q = Number(m[1] || m[3] || m[6]);
    const yRaw = m[2] || m[4] || m[5] || "2000";
    const y = yRaw.length === 2 ? 2000 + Number(yRaw) : Number(yRaw);
    return { label: s, ann: 4, seq: y * 100 + q * 10, isYtdOrPartial: false };
  }
  // 3M / 3 Months Ended
  if ((m = s.match(/^(?:3M|Three\s+Months(?:\s+Ended)?)\s+.*?(\d{4})$/i))) {
    return { label: s, ann: 4, seq: Number(m[1]) * 100 + 10, isYtdOrPartial: false };
  }
  // Half-year: H1 2025, 1H25, 6M 2025 (distinct seq 25 / 45 so never collides with Q2=20 / Q4=40!)
  if ((m = s.match(/^(?:H([12])\s*['’]?(\d{2,4})[AEFP]?|([12])H\s*['’]?(\d{2,4})[AEFP]?|6M\s*['’]?(\d{2,4})[AEFP]?)$/i))) {
    const h = Number(m[1] || m[3] || 1);
    const yRaw = m[2] || m[4] || m[5] || "2000";
    const y = yRaw.length === 2 ? 2000 + Number(yRaw) : Number(yRaw);
    return { label: s, ann: 2, seq: y * 100 + (h === 1 ? 25 : 45), isYtdOrPartial: true };
  }
  // 9M / YTD (distinct seq 35 so never collides with Q3=30!)
  if ((m = s.match(/^(?:9M|Nine\s+Months(?:\s+Ended)?|YTD)\s*['’]?(\d{2,4})[AEFP]?$/i))) {
    const yRaw = m[1] || "2000";
    const y = yRaw.length === 2 ? 2000 + Number(yRaw) : Number(yRaw);
    return { label: s, ann: 4 / 3, seq: y * 100 + 35, isYtdOrPartial: true };
  }
  // LTM / TTM
  if (/^(?:LTM|TTM)(?:\s+.*)?$/i.test(s)) {
    const ym = s.match(/(20\d{2})/);
    const y = ym ? Number(ym[1]) : 2099;
    return { label: s, ann: 1, seq: y * 100 + 90, isYtdOrPartial: false };
  }
  // Fiscal / Full Year: FY 2025, FY25, FY25 PF, FY2025A, 2025, 2025E, 12M 2025
  if ((m = s.match(/^(?:FY\s*['’]?(\d{2,4})[AEFP]?(?:\s*PF)?|(?:12M|Full\s+Year)\s*['’]?(\d{2,4})[AEFP]?|(19\d{2}|20\d{2})[AEFP]?(?:\s*PF)?)$/i))) {
    const yRaw = m[1] || m[2] || m[3] || "2000";
    const y = yRaw.length === 2 ? 2000 + Number(yRaw) : Number(yRaw);
    if (y >= 1990 && y <= 2050) return { label: s, ann: 1, seq: y * 100 + 50, isYtdOrPartial: false };
  }
  return null;
}

type FieldKey =
  | "NET_SALES"
  | "SELLING_DAYS"
  | "AVG_DAILY_SALES"
  | "PRIVATE_LABEL_SALES"
  | "PRIVATE_LABEL_MIX_PCT"
  | "ECOMMERCE_SALES"
  | "ECOMMERCE_MIX_PCT"
  | "COGS"
  | "GROSS_PROFIT"
  | "GROSS_MARGIN_PCT"
  | "OPEX"
  | "OPEX_PCT_SALES"
  | "EBIT"
  | "DA"
  | "EBITDA_ADJ"
  | "ADJ_EBITDA"
  | "ADJ_EBITDA_MARGIN_PCT"
  | "BEG_BRANCHES"
  | "OPENED_BRANCHES"
  | "CLOSED_BRANCHES"
  | "END_BRANCHES"
  | "SALES_PER_BRANCH"
  | "ACCOUNTS_RECEIVABLE"
  | "INVENTORY"
  | "ACCOUNTS_PAYABLE"
  | "NET_WORKING_CAPITAL"
  | "NWC_PCT_SALES"
  | "DSO_DAYS"
  | "DIO_DAYS"
  | "DPO_DAYS"
  | "CCC_DAYS"
  | "INVENTORY_TURNOVER_X"
  | "NOPAT"
  | "INVESTED_CAPITAL"
  | "ROIC_PCT"
  | "OCF"
  | "CAPEX"
  | "FCF"
  | "FCF_CONVERSION_PCT"
  | "TOTAL_DEBT"
  | "CASH"
  | "NET_DEBT"
  | "NET_LEVERAGE_X";

interface RowClassification {
  key: FieldKey;
  priority: number; // higher wins (e.g., Total Operating Expenses=3 > Warehouse/SG&A=2)
  additive?: boolean; // when no higher-priority total row exists, sum distinct component rows
}

function classifyDistributionRow(rawLabel: string): RowClassification | null {
  const s = rawLabel.replace(/\u00A0/g, " ").trim();
  if (!s || s.length < 2) return null;
  const low = s.toLowerCase();

  // Memo / Footnote / YoY / Growth / Per-Share / Guidance rejection guards
  if (/\b(?:yoy|qoq|growth|change\s+in\s+(?:working\s+capital|ar|ap|inventory|receivables|payables|cash)|bps|basis\s+points?|per\s+share|eps|diluted\s+shares?|dividend|buyback|repurchase|guidance|target|consensus|footnote|memo|note\s+\d+)\b/i.test(low)) {
    return null;
  }

  // Average Daily Sales (ADS) — RT96-06: includes Fastenal "Daily sales" & Ferguson "Sales per trading day"!
  if (
    /\b(?:average\s+daily\s+sales|daily\s+sales(?:\s+rate)?|net\s+sales\s+per\s+(?:selling|business|trading|shipping|billing)\s+day|sales\s+per\s+(?:selling|business|trading|shipping|billing)\s+day|\bads\b)\b/i.test(low) &&
    !/%|\bconstant\s+currency\b/i.test(low)
  ) {
    return { key: "AVG_DAILY_SALES", priority: 3 };
  }

  // Selling / Business / Trading Days
  if (/\b(?:selling\s+days|business\s+days|shipping\s+days|billing\s+days|trading\s+days)\b/i.test(low)) {
    return { key: "SELLING_DAYS", priority: 3 };
  }

  // Sales per Branch / Location / DC
  if (/\b(?:sales|revenue)\s+per\s+(?:branch|location|dc|distribution\s+center|site|counter|warehouse)\b/i.test(low)) {
    return { key: "SALES_PER_BRANCH", priority: 3 };
  }

  // Private Label / Exclusive / Own Brand Mix % vs Sales
  if (/\b(?:private[\s-]label|exclusive[\s-]brand|own[\s-]brand|sysco\s+brand|proprietary\s+brand)s?\b/i.test(low)) {
    if (/%|\bmix\b|\bshare\b|\bpenetration\b|\bpercent(?:age)?\b|\bof\s+(?:net\s+)?sales\b/i.test(low)) {
      return { key: "PRIVATE_LABEL_MIX_PCT", priority: 3 };
    }
    if (/\b(?:sales|revenue)\b/i.test(low)) return { key: "PRIVATE_LABEL_SALES", priority: 3 };
  }

  // Digital / eCommerce / EDI / FMI Mix % vs Sales
  if (/\b(?:e-?commerce|digital|edi|online|web|fmi|vending)\b/i.test(low) && /\b(?:sales|revenue|mix|share|penetration|%)\b/i.test(low)) {
    if (/%|\bmix\b|\bshare\b|\bpenetration\b|\bpercent(?:age)?\b|\bof\s+(?:net\s+)?sales\b/i.test(low)) {
      return { key: "ECOMMERCE_MIX_PCT", priority: 3 };
    }
    if (/\b(?:sales|revenue)\b/i.test(low)) return { key: "ECOMMERCE_SALES", priority: 3 };
  }

  // Gross Margin % (before Gross Profit!)
  if (/\bgross\s+(?:profit\s+)?margin\b/i.test(low) || (/\bgross\s+profit\b/i.test(low) && /%|\bof\s+(?:net\s+)?sales\b/i.test(low))) {
    return { key: "GROSS_MARGIN_PCT", priority: 3 };
  }
  if (/\bgross\s+profit\b/i.test(low)) return { key: "GROSS_PROFIT", priority: 3 };

  // COGS / Cost of Sales — RT96-06: Exclude "Depreciation in cost of sales" / "Amortization in cost of sales"!
  if (
    /\b(?:cost\s+of\s+(?:goods\s+sold|sales|revenue|merchandise|products\s+sold)|\bcogs\b)\b/i.test(low) &&
    !/%|\bmargin\b|\bdepreciation\s+(?:in|included\s+in)\b|\bamortization\s+(?:in|included\s+in)\b|\bstock-?based\b/i.test(low)
  ) {
    return { key: "COGS", priority: 3 };
  }

  // Adjusted EBITDA Margin % vs Adjusted EBITDA
  if (/\b(?:adj(?:usted)?\.?\s+)?ebitda\s+margin\b/i.test(low) || (/\bebitda\b/i.test(low) && /%|\bof\s+(?:net\s+)?sales\b/i.test(low))) {
    return { key: "ADJ_EBITDA_MARGIN_PCT", priority: 3 };
  }
  if (/\b(?:adj(?:usted)?\.?\s+)?ebitda\b/i.test(low) && !/\b(?:net\s+debt|debt|leverage|fcf|conversion|\/)\b/i.test(low)) {
    return { key: "ADJ_EBITDA", priority: /\badj/i.test(low) ? 4 : 3 };
  }

  // Net Debt / EBITDA Leverage
  if (/\b(?:net\s+debt\s*\/\s*(?:adj\.?\s+)?ebitda|net\s+leverage(?:\s+ratio)?|leverage\s+ratio|debt\s*\/\s*ebitda)\b/i.test(low)) {
    return { key: "NET_LEVERAGE_X", priority: 3 };
  }

  // FCF Conversion % vs FCF
  if (/\b(?:fcf|free\s+cash\s+flow)\s+(?:conversion|\/\s*(?:adj\.?\s+)?ebitda|%\s+of\s+ebitda)\b/i.test(low)) {
    return { key: "FCF_CONVERSION_PCT", priority: 3 };
  }
  if (/\b(?:free\s+cash\s+flow|\bfcf\b)\b/i.test(low) && !/\b(?:margin|yield|per\s+share)\b/i.test(low)) {
    return { key: "FCF", priority: 3 };
  }

  // OCF & CapEx
  if (/\b(?:operating\s+cash\s+flow|cash\s+(?:flow\s+)?(?:from|provided\s+by)\s+operating\s+activities|\bocf\b)\b/i.test(low)) {
    return { key: "OCF", priority: 3 };
  }
  if (/\b(?:capital\s+expenditures?|purchases?\s+of\s+property|additions?\s+to\s+pp&?e|\bcapex\b)\b/i.test(low) && !/\b(?:%|intensity|of\s+sales)\b/i.test(low)) {
    return { key: "CAPEX", priority: 3 };
  }

  // Working Capital & Cash Conversion Cycle KPIs
  if (/\b(?:cash\s+conversion\s+cycle|\bccc\b)\b/i.test(low)) return { key: "CCC_DAYS", priority: 3 };
  if (/\b(?:days\s+sales\s+outstanding|receivable\s+days|\bdso\b)\b/i.test(low)) return { key: "DSO_DAYS", priority: 3 };
  if (/\b(?:days\s+inventory\s+outstanding|days\s+in\s+inventory|inventory\s+days|\bdio\b|\bdih\b)\b/i.test(low)) return { key: "DIO_DAYS", priority: 3 };
  if (/\b(?:days\s+payable[s]?\s+outstanding|payable\s+days|\bdpo\b)\b/i.test(low)) return { key: "DPO_DAYS", priority: 3 };
  if (/\binventory\s+turn(?:over|s)?\b/i.test(low)) return { key: "INVENTORY_TURNOVER_X", priority: 3 };

  if (/\b(?:net\s+working\s+capital|operating\s+working\s+capital|trade\s+working\s+capital|\bnwc\b)\b/i.test(low)) {
    if (/%|\bof\s+(?:net\s+)?sales\b|\bintensity\b|\bratio\b/i.test(low)) return { key: "NWC_PCT_SALES", priority: 3 };
    return { key: "NET_WORKING_CAPITAL", priority: 3 };
  }

  // RT96-06: Accept GAAP "Accounts receivable, net of allowance..." & "Inventories, net of LIFO reserve" while rejecting standalone reserve/allowance lines!
  if (
    /\b(?:trade\s+)?accounts?\s+receivable\b|\btrade\s+receivables?\b/i.test(low) &&
    !/\b(?:days|dso|turnover)\b/i.test(low) &&
    !/^(?:allowance|provision|reserve)\s+(?:for|on)\b/i.test(low)
  ) {
    return { key: "ACCOUNTS_RECEIVABLE", priority: 3 };
  }
  if (
    /\b(?:merchandise\s+)?inventor(?:y|ies)\b/i.test(low) &&
    !/\b(?:days|dio|turnover|turns|write-?down|shrink)\b/i.test(low) &&
    !/^(?:lifo\s+reserve|inventory\s+reserve|reserve\s+for)\b/i.test(low) &&
    !(/\b(?:lifo\s+reserve|inventory\s+reserve)\b/i.test(low) && !/\bnet\s+of\b/i.test(low))
  ) {
    return { key: "INVENTORY", priority: 3 };
  }
  if (/\b(?:trade\s+)?accounts?\s+payable\b|\btrade\s+payables?\b/i.test(low) && !/\b(?:days|dpo|turnover)\b/i.test(low)) {
    return { key: "ACCOUNTS_PAYABLE", priority: 3 };
  }

  // ROIC / RONA / NOPAT / Invested Capital
  if (/\b(?:roic|return\s+on\s+invested\s+capital|rona|return\s+on\s+net\s+assets|roce|return\s+on\s+capital\s+employed)\b/i.test(low)) {
    return { key: "ROIC_PCT", priority: 3 };
  }
  if (/\b(?:nopat|net\s+operating\s+profit\s+after\s+tax)\b/i.test(low)) return { key: "NOPAT", priority: 3 };
  if (/\b(?:invested\s+capital|average\s+invested\s+capital|net\s+operating\s+assets|capital\s+employed)\b/i.test(low)) {
    return { key: "INVESTED_CAPITAL", priority: 3 };
  }

  // Branch / Distribution Center / Location Rollforward (RT96-07: NO generic "stores?" so Retail Apparel / Grocery cannot hijack!)
  const branchNoun = /\b(?:branch(?:es)?|distribution\s+centers?|dcs?|locations?|counters?|warehouses?|sites?|in-?market\s+locations?|onsite\s+locations?)\b/i;
  if (branchNoun.test(low) && !/\b(?:sales|revenue|rent|lease|expense|cost|capex|sq\s*ft|square)\b/i.test(low)) {
    if (/\b(?:beginning|opening|start(?:ing)?|beg\.?)\b/i.test(low)) return { key: "BEG_BRANCHES", priority: 3 };
    if (/\b(?:opened|openings?|new|added|additions?|acquired|acquisitions?)\b/i.test(low)) return { key: "OPENED_BRANCHES", priority: 3 };
    if (/\b(?:closed|closures?|consolidated|consolidations?|divested|disposed|exited)\b/i.test(low)) return { key: "CLOSED_BRANCHES", priority: 3 };
    if (/\b(?:ending|closing|end(?:ing)?|total|active|period-?end|year-?end)\b/i.test(low) || /^(?:branches|distribution\s+centers|locations|in-?market\s+locations|onsite\s+locations)(?:\s*\([^)]+\))?$/i.test(low)) {
      return { key: "END_BRANCHES", priority: 3 };
    }
  }

  // Operating Expenses / SG&A Ratio vs Dollar Amount (RT96-06: Total Operating Expenses priority=4 beats Warehouse+SG&A additive=2!)
  if (/\b(?:total\s+operating\s+expenses?|operating\s+expenses?|sg&?a|selling,?\s+general\s+(?:and|&)\s+admin(?:istrative)?|warehouse\s+(?:and|&)\s+delivery|distribution\s+expenses?|\bopex\b)\b/i.test(low)) {
    if (/%|\bof\s+(?:net\s+)?sales\b|\bratio\b/i.test(low)) return { key: "OPEX_PCT_SALES", priority: 3 };
    const isTotalOpex = /\b(?:total\s+operating\s+expenses?|operating\s+expenses?|\bopex\b)\b/i.test(low) && !/\bwarehouse\b/i.test(low);
    return { key: "OPEX", priority: isTotalOpex ? 4 : 2, additive: !isTotalOpex };
  }

  // Operating Income / EBIT (RT96-06: supports Ferguson "Adjusted operating profit")
  if (/\b(?:(?:adjusted\s+)?operating\s+(?:income|profit|earnings)|income\s+from\s+operations|\bebit\b)\b/i.test(low) && !/%|\bmargin\b/i.test(low)) {
    return { key: "EBIT", priority: /\badjusted\b/i.test(low) ? 4 : 3 };
  }

  // D&A & EBITDA Adjustments
  if (/\b(?:depreciation\s*(?:&|and)\s*amortization|d\s*&\s*a|depreciation\s+and\s+intangibles?\s+amortization)\b/i.test(low)) {
    return { key: "DA", priority: 3 };
  }
  if (/\b(?:ebitda\s+adjustments?|stock-?based\s+comp(?:ensation)?|acquisition\s*(?:&|and)\s*integration|restructuring\s*(?:&|and)\s*adjustments?|non-?gaap\s+adjustments?)\b/i.test(low)) {
    return { key: "EBITDA_ADJ", priority: 2, additive: true };
  }

  // Debt & Cash (RT96-06: Total Debt priority=4 beats Short-Term + Long-Term additive=2!)
  if (/\bnet\s+(?:financial\s+)?debt\b/i.test(low) && !/\b(?:ebitda|leverage|\/)\b/i.test(low)) return { key: "NET_DEBT", priority: 3 };
  if (/\b(?:total\s+(?:gross\s+)?debt|long-?term\s+and\s+short-?term\s+debt|total\s+borrowings)\b/i.test(low)) {
    return { key: "TOTAL_DEBT", priority: 4 };
  }
  if (/\b(?:short-?term\s+debt|long-?term\s+debt|current\s+portion\s+of\s+(?:long-?term\s+)?debt)\b/i.test(low) && !/\b(?:issuance|repayment|payment)\b/i.test(low)) {
    return { key: "TOTAL_DEBT", priority: 2, additive: true };
  }
  if (/\b(?:cash\s*(?:&|and)\s*(?:cash\s+)?equivalents?|unrestricted\s+cash|cash\s+balance)\b/i.test(low) && !/\b(?:flow|conversion|net\s+cash|used|provided|paid)\b/i.test(low)) {
    return { key: "CASH", priority: 3 };
  }

  // Net Sales / Total Revenue
  if (/\b(?:net\s+sales|total\s+(?:net\s+)?(?:sales|revenue|revenues)|wholesale\s+(?:net\s+)?sales|distribution\s+(?:net\s+)?sales)\b/i.test(low) && !/%|\bmargin\b|\bper\b|\bdaily\b/i.test(low)) {
    return { key: "NET_SALES", priority: 3 };
  }

  return null;
}

// RT96-06: Score subsector keyword hits (weighting banner 3x) so a single mention like "Sysco brand" inside a Fastenal sheet cannot hijack subsector!
function detectDistributionSubsector(bannerText: string, corpus: string): DistributionSubsector {
  const scoreFor = (re: RegExp) => {
    const bMatches = bannerText.match(new RegExp(re.source, "gi"))?.length ?? 0;
    const cMatches = corpus.match(new RegExp(re.source, "gi"))?.length ?? 0;
    return bMatches * 3 + cMatches;
  };
  const scores: Array<[DistributionSubsector, number]> = [
    ["FOODSERVICE_DIST", scoreFor(/\b(?:sysco|us\s+foods|performance\s+food|pfgc|chefs'?\s+warehouse|foodservice|broadline\s+food|case\s+volume|independent\s+restaurant)\b/i)],
    ["ELECTRONICS_IT_DIST", scoreFor(/\b(?:arrow\s+electronics|avnet|td\s+synnex|ingram\s+micro|electronic\s+components|it\s+distribution|semiconductor\s+distribution)\b/i)],
    ["BUILDING_HVAC_WATERWORKS", scoreFor(/\b(?:ferguson|watsco|pool\s+corp|core\s*&\s*main|siteone|beacon\s+roofing|beacon\s+building|builders\s+firstsource|hvac|plumbing|waterworks|building\s+products|roofing\s+supply|landscape\s+supply)\b/i)],
    ["INDUSTRIAL_MRO", scoreFor(/\b(?:fastenal|grainger|msc\s+industrial|applied\s+industrial|motion\s+industries|wesco|rexel|bunzl|diploma|rs\s+group|brenntag|imcd|univar|industrial\s+distribution|mro\s+distribution|fasteners?|vending|onsite\s+locations?|fmi\s+technology|electrical\s+distribution)\b/i)],
  ];
  scores.sort((a, b) => b[1] - a[1]);
  return scores[0]![1] > 0 ? scores[0]![0] : "GENERAL_DISTRIBUTION";
}

function isNonDistributionSheet(bannerText: string, corpus: string): boolean {
  const combined = `${bannerText} ${corpus}`.toLowerCase();
  // RT96-07: Full issuer universe including MSC, Applied Industrial, Beacon, Builders FirstSource, Chefs' Warehouse, Diploma, RS Group, Brenntag, IMCD!
  const hasExplicitDistCue =
    /\b(?:wholesale\s+distribution|specialty\s+distribution|industrial\s+distribution|mro\s+distribution|foodservice\s+distribution|building\s+products\s+distribution|average\s+daily\s+sales|selling\s+days|sales\s+per\s+trading\s+day|fastenal|grainger|ferguson|watsco|pool\s+corp|core\s*&\s*main|siteone|beacon\s+(?:roofing|building)|builders\s+firstsource|chefs'?\s+warehouse|sysco|us\s+foods|performance\s+food|wesco|rexel|bunzl|arrow\s+electronics|avnet|td\s+synnex|ingram\s+micro|msc\s+industrial|applied\s+industrial|motion\s+industries|diploma\s+plc|rs\s+group|brenntag|imcd|univar)\b/i.test(combined);
  if (hasExplicitDistCue) return false;

  // Strong non-distribution sector signatures (RT96-07: narrowed ADR to hospitality & ARR to SaaS!)
  if (
    /\b(?:net\s+interest\s+margin|cet1|tier\s+1\s+capital|non-?performing\s+loans|ffo|affo|same-?store\s+noi|revpar|hotel\s+occupancy|rasm|casm|available\s+seat\s+miles|aisc\b|all-?in\s+sustaining|head\s+grade|metallurgical\s+recovery|ore\s+milled|strip\s+ratio|p&p\s+reserves|ifric\s*12|toll\s+road|passenger\s+volume|pax\b|teu\b|combined\s+ratio|loss\s+ratio|unearned\s+premium|csm\b|net\s+written\s+premium|rnpv|patent\s+cliff|gross-?to-?net|annual\s+recurring\s+revenue|net\s+dollar\s+retention|arpu\b|churn\s+rate|rate\s+base|mw\s+installed|boe\/d|mboe|same-?store\s+sales|comp(?:arable)?\s+store\s+sales|retail\s+apparel|vehicle\s+deliveries|wafer\s+starts|ebitdac|fiduciary\s+assets)\b/i.test(combined)
  ) {
    return true;
  }
  if (/\badr\b/i.test(combined) && /\b(?:hotel|room|occupancy|lodging|hospitality)\b/i.test(combined)) return true;
  if (/\barr\b/i.test(combined) && /\b(?:saas|subscription|nrr|ndr|churn|software|cloud)\b/i.test(combined)) return true;
  return false;
}

interface RawCellEntry {
  value: number;
  isPercentFmt: boolean;
  fromPctString: boolean;
  ccy?: string;
  rowScaleOverride?: number;
  countScaleOverride?: number;
  rawText: string;
  ref: FinancialAuditRef;
  priority: number;
  additive?: boolean;
  sourceRefs?: FinancialAuditRef[];
}

interface ParsedSheetTable {
  sheetName: string;
  bannerText: string;
  corpus: string;
  currency: string;
  moneyScale: number;
  subsector: DistributionSubsector;
  rowPctUsesPoints: Map<FieldKey, boolean>;
  periods: Array<{
    period: string;
    ann: number;
    seq: number;
    isYtdOrPartial: boolean;
    fields: Map<FieldKey, RawCellEntry>;
    formulaErrors: Array<{ label: string; raw: string; ref: FinancialAuditRef }>;
  }>;
}

// RT96-01 & RT96-02: Separate Excel % numFmt (0.45 -> 45%) vs string "45%" (45 -> 45%) vs unformatted row-level convention!
function normalizePct(
  entry: RawCellEntry,
  rowUsesPoints: boolean,
  expectedRatio?: number,
): number {
  if (entry.fromPctString) return entry.value;
  if (entry.isPercentFmt) return entry.value * 100;
  // Unformatted numeric cell:
  if (expectedRatio !== undefined && Number.isFinite(expectedRatio)) {
    const asPoints = entry.value;
    const asDecimal = entry.value * 100;
    const expPct = expectedRatio * 100;
    // If expectedRatio gives a clear >10x disambiguation (e.g. FCF Conversion 2.80 vs 280%, or thin margin 1.8 vs 180%), pick closer!
    const errPts = Math.abs(asPoints - expPct);
    const errDec = Math.abs(asDecimal - expPct);
    if (Math.abs(asPoints) > 1.0 && errPts < errDec * 0.25 && errPts <= Math.max(25, Math.abs(expPct) * 0.25)) {
      return asPoints;
    }
    if (errDec < errPts * 0.25 && errDec <= Math.max(25, Math.abs(expPct) * 0.25)) {
      return asDecimal;
    }
  }
  if (rowUsesPoints) return entry.value;
  if (Math.abs(entry.value) <= 1.0) return entry.value * 100;
  return entry.value;
}

function normalizeMoney(entry: RawCellEntry, sheetScale: number): number {
  const sc = entry.rowScaleOverride ?? sheetScale;
  return entry.value * sc;
}

function normalizeCount(entry: RawCellEntry): number {
  const sc = entry.countScaleOverride ?? 1;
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
        // RT96-05: Detect both full EU thousands+comma ("1.900,50") AND standalone EU comma-decimals ("19200,0", "25,125%")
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

    // Detect sheet-level banner currency & money scale from title/header rows
    let bannerText = sheet.name;
    for (let r = 1; r <= Math.min(maxRow, 6); r++) {
      const rowMap = grid.get(r);
      if (!rowMap) continue;
      for (let c = 1; c <= maxCol; c++) {
        const cell = rowMap.get(c);
        if (cell?.raw) bannerText += " " + cell.raw;
      }
    }
    const corpus = allTexts.join(" | ");
    if (isNonDistributionSheet(bannerText, corpus)) continue;

    const isEuLocale = euHits > usHits;
    const sheetScale = detectMoneyScaleFromText(bannerText) ?? 1;
    const sheetCurrency = (overrideCurrency || detectCurrencyFromText(bannerText) || "USD").toUpperCase();

    // Find period header row (best row in 1..10 with >= 1 valid period header)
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

    // RT96-12: Disambiguate duplicate period headers (e.g. two "FY 2025" columns)
    const seenPeriodCounts = new Map<string, number>();
    for (const pc of periodCols) {
      seenPeriodCounts.set(pc.period, (seenPeriodCounts.get(pc.period) ?? 0) + 1);
    }
    const periodBuckets = periodCols.map((pc) => ({
      col: pc.col,
      period: (seenPeriodCounts.get(pc.period) ?? 0) > 1 ? `${pc.period} (Col ${colIndexToLetter(pc.col)})` : pc.period,
      ann: pc.ann,
      seq: pc.seq,
      isYtdOrPartial: pc.isYtdOrPartial,
      fields: new Map<FieldKey, RawCellEntry>(),
      formulaErrors: [] as Array<{ label: string; raw: string; ref: FinancialAuditRef }>,
    }));

    // Track wholesale-distribution-specific signals (RT96-07: require true wholesale distribution cues, not generic Retail/WC!)
    let currentSectionScale = sheetScale;
    let strongDistSignals = 0;
    let secondaryDistSignals = 0;
    const strongKeys = new Set<FieldKey>([
      "SELLING_DAYS",
      "AVG_DAILY_SALES",
      "PRIVATE_LABEL_SALES",
      "PRIVATE_LABEL_MIX_PCT",
      "BEG_BRANCHES",
      "OPENED_BRANCHES",
      "CLOSED_BRANCHES",
      "END_BRANCHES",
      "SALES_PER_BRANCH",
    ]);
    const secondaryKeys = new Set<FieldKey>([
      "CCC_DAYS",
      "DSO_DAYS",
      "DIO_DAYS",
      "DPO_DAYS",
      "INVENTORY_TURNOVER_X",
      "NET_WORKING_CAPITAL",
      "NWC_PCT_SALES",
    ]);

    const firstPeriodCol = Math.min(...periodCols.map((pc) => pc.col));

    for (let r = headerRow + 1; r <= maxRow; r++) {
      const rowMap = grid.get(r);
      if (!rowMap) continue;
      // RT96-12: Skip pure-integer row index in col 1 (e.g. "1", "2") when col 2 holds the actual text label!
      const c1 = rowMap.get(1);
      const c2 = firstPeriodCol > 2 ? rowMap.get(2) : undefined;
      let label = "";
      if (c1?.raw && !/^\d+$/.test(c1.raw)) {
        label = c1.raw;
      } else if (c2?.raw && !/^\d+$/.test(c2.raw)) {
        label = c2.raw;
      } else {
        label = c1?.raw || c2?.raw || "";
      }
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

      const cls = classifyDistributionRow(label);
      if (!cls) continue;
      const { key, priority, additive } = cls;
      if (strongKeys.has(key)) strongDistSignals++;
      else if (secondaryKeys.has(key)) secondaryDistSignals++;

      const rowMoneyScale = detectRowMoneyScaleOverride(label, key) ?? (currentSectionScale !== sheetScale ? currentSectionScale : undefined);
      const rowCountScale = detectCountScaleFromText(label);

      for (const pb of periodBuckets) {
        const cell = rowMap.get(pb.col);
        if (!cell) continue;
        const ref: FinancialAuditRef = { sheet: sheet.name, address: cell.addr, label };
        if (cell.err) {
          pb.formulaErrors.push({ label, raw: cell.raw || "#ERR!", ref });
          continue;
        }
        let val: number | undefined = cell.num;
        const isPercentFmt = Boolean(cell.isPercentFmt);
        let fromPctString = false;
        let ccy = cell.ccy;
        if (val === undefined && cell.raw) {
          const parsed = parseNumericToken(cell.raw, isEuLocale);
          if (parsed) {
            val = parsed.value;
            fromPctString = parsed.fromPctString;
            ccy = ccy || parsed.ccy;
          }
        }
        if (val === undefined || !Number.isFinite(val)) continue;

        const existing = pb.fields.get(key);
        const nextEntry: RawCellEntry = {
          value: val,
          isPercentFmt,
          fromPctString,
          ccy,
          rowScaleOverride: rowMoneyScale,
          countScaleOverride: rowCountScale,
          rawText: cell.raw || String(val),
          ref,
          priority,
          additive,
          sourceRefs: [ref],
        };
        if (!existing) {
          pb.fields.set(key, nextEntry);
        } else if (priority > existing.priority) {
          // RT96-06: Higher-priority Total row (e.g. "Total operating expenses", "Total debt") replaces lower-priority sub-lines!
          pb.fields.set(key, nextEntry);
        } else if (priority === existing.priority && additive && existing.additive) {
          // RT96-06: Sum distinct additive component rows (e.g. "Warehouse and delivery" + "SG&A", or "Short-term debt" + "Long-term debt")!
          const curScale = existing.rowScaleOverride ?? sheetScale;
          const addScale = nextEntry.rowScaleOverride ?? sheetScale;
          const combinedVal = (existing.value * curScale + nextEntry.value * addScale) / curScale;
          existing.value = combinedVal;
          existing.sourceRefs = [...(existing.sourceRefs ?? [existing.ref]), ref];
        }
      }
    }

    // RT96-07: Require genuine wholesale distribution evidence:
    //  - explicit distribution issuer/title banner + >= 3 matched fields, OR
    //  - >= 2 strong wholesale-distribution signals (Selling Days, ADS, Branch/DC/Warehouse Rollforward, Private Label Mix)
    const hasExplicitTitle = /\b(?:distribution|distributor|wholesale|fastenal|grainger|ferguson|watsco|pool\s+corp|core\s*&\s*main|siteone|beacon\s+(?:roofing|building)|builders\s+firstsource|chefs'?\s+warehouse|wesco|rexel|bunzl|sysco|us\s+foods|performance\s+food|arrow\s+electronics|avnet|td\s+synnex|ingram\s+micro|msc\s+industrial|applied\s+industrial|motion\s+industries|diploma|rs\s+group|brenntag|imcd|univar|mro|foodservice)\b/i.test(bannerText);
    const maxMatched = Math.max(...periodBuckets.map((pb) => pb.fields.size));
    if (strongDistSignals < 2 && !(hasExplicitTitle && (maxMatched >= 3 || strongDistSignals + secondaryDistSignals >= 2))) {
      continue;
    }

    // RT96-02: Infer row-level percentage-point vs decimal convention across periods for unformatted numeric pct rows
    const rowPctUsesPoints = new Map<FieldKey, boolean>();
    const pctKeys: FieldKey[] = [
      "PRIVATE_LABEL_MIX_PCT",
      "ECOMMERCE_MIX_PCT",
      "GROSS_MARGIN_PCT",
      "OPEX_PCT_SALES",
      "ADJ_EBITDA_MARGIN_PCT",
      "NWC_PCT_SALES",
      "ROIC_PCT",
      "FCF_CONVERSION_PCT",
    ];
    for (const pk of pctKeys) {
      let hasGt15 = false;
      for (const pb of periodBuckets) {
        const e = pb.fields.get(pk);
        if (e && !e.isPercentFmt && !e.fromPctString && Math.abs(e.value) > 1.0 && pk !== "FCF_CONVERSION_PCT") {
          hasGt15 = true;
          break;
        }
      }
      rowPctUsesPoints.set(pk, hasGt15);
    }

    tables.push({
      sheetName: sheet.name,
      bannerText,
      corpus,
      currency: sheetCurrency,
      moneyScale: sheetScale,
      subsector: detectDistributionSubsector(bannerText, corpus),
      rowPctUsesPoints,
      periods: periodBuckets.map(({ col: _col, ...rest }) => rest),
    });
  }

  return tables;
}

// RT96-15: Multi-period PDF table extraction preserving historical periods and true ann/seq!
function parsePdfFallback(pdfDoc: PdfExtractionResult, overrideCurrency?: string): ParsedSheetTable[] {
  const textParts: string[] = [];
  for (const t of pdfDoc.tables) {
    if (t.title) textParts.push(t.title);
    if (t.bannerText) textParts.push(t.bannerText);
    for (const r of t.rows) textParts.push(r.label);
  }
  const fullText = textParts.join("\n");
  if (!fullText || isNonDistributionSheet(fullText, fullText)) return [];
  const hasCue = /\b(?:wholesale\s+distribution|specialty\s+distribution|average\s+daily\s+sales|selling\s+days|sales\s+per\s+trading\s+day|fastenal|grainger|ferguson|watsco|sysco|us\s+foods|wesco|bunzl|beacon\s+roofing|core\s*&\s*main|siteone|msc\s+industrial|applied\s+industrial)\b/i.test(fullText);
  if (!hasCue) return [];

  const moneyScale = detectMoneyScaleFromText(fullText) ?? 1;
  const currency = (overrideCurrency || detectCurrencyFromText(fullText) || "USD").toUpperCase();
  const periodMap = new Map<string, { period: string; ann: number; seq: number; isYtdOrPartial: boolean; fields: Map<FieldKey, RawCellEntry>; formulaErrors: Array<{ label: string; raw: string; ref: FinancialAuditRef }> }>();

  for (const tbl of pdfDoc.tables) {
    const detectedCols: Array<{ idx: number; period: string; ann: number; seq: number; isYtdOrPartial: boolean }> = [];
    for (let hi = 0; hi < tbl.headers.length; hi++) {
      const p = detectPeriodLabel(tbl.headers[hi]!);
      if (p) detectedCols.push({ idx: hi, period: p.label, ann: p.ann, seq: p.seq, isYtdOrPartial: p.isYtdOrPartial });
    }
    const headerOffset = tbl.headers.length > 0 && detectedCols.length > 0 && !detectPeriodLabel(tbl.headers[0]!) ? 1 : 0;

    for (let ri = 0; ri < tbl.rows.length; ri++) {
      const row = tbl.rows[ri]!;
      const cls = classifyDistributionRow(row.label);
      if (!cls || row.cells.length === 0) continue;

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
        const ref: FinancialAuditRef = { sheet: `PDF_P${tbl.page}`, address: `R${ri + 1}C${cellIdx + 1}`, label: row.label };
        const existing = bucket.fields.get(cls.key);
        if (!existing || cls.priority > existing.priority) {
          bucket.fields.set(cls.key, {
            value: tok.value,
            isPercentFmt: false,
            fromPctString: tok.fromPctString,
            ccy: tok.ccy,
            rowScaleOverride: detectRowMoneyScaleOverride(row.label, cls.key),
            countScaleOverride: detectCountScaleFromText(row.label),
            rawText: cell.rawText,
            ref,
            priority: cls.priority,
            additive: cls.additive,
            sourceRefs: [ref],
          });
        }
      }
    }
  }

  const periods = [...periodMap.values()].filter((p) => p.fields.size >= 2);
  if (periods.length === 0) return [];
  return [
    {
      sheetName: "PDF_Distribution",
      bannerText: fullText,
      corpus: fullText,
      currency,
      moneyScale,
      subsector: detectDistributionSubsector(fullText, fullText),
      rowPctUsesPoints: new Map(),
      periods,
    },
  ];
}

export function runSpecialtyDistributionAudit(
  input: DistributionAuditInput,
  options: DistributionAuditOptions = {},
): DistributionAuditReport {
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
        subsector: "GENERAL_DISTRIBUTION",
        subsectorLabel: formatDistributionSubsectorLabel("GENERAL_DISTRIBUTION"),
        currency: (options.currency || "USD").toUpperCase(),
        materiality,
      },
      schedule: [],
      checks: [],
      warnings,
      markdownSummary: "# Institutional Specialty Distribution Audit\n\nNo wholesale or specialty distribution schedule detected.",
    };
  }

  const checks: DistributionAuditCheck[] = [];
  const schedule: DistributionPeriodSnapshot[] = [];
  let seqId = 1;
  const pushCheck = (c: Omit<DistributionAuditCheck, "id">) => {
    checks.push({ id: `DIST-${seqId++}`, ...c });
  };

  for (const tbl of tables) {
    const ccy = tbl.currency;
    const scale = tbl.moneyScale;
    // RT96-09: Scale tolerance floor to materiality (at materiality=0, tight 0.01/1e-6 floor — never hardcoded 1.0!)
    const absFloor = materiality === 0 ? Math.max(1e-6, scale * 1e-6) : Math.max(materiality * scale * 0.01, 0.01);
    const moneyTol = (exp: number) =>
      materiality === 0
        ? Math.max(absFloor, Math.abs(exp) * 1e-5)
        : Math.max(absFloor, Math.abs(exp) * 0.005);
    const pctTol = materiality === 0 ? 0.05 : 0.25;
    const dayTol = materiality === 0 ? 0.2 : 1.0;
    const ratioTol = materiality === 0 ? 0.02 : 0.08;

    const sortedPeriods = [...tbl.periods].sort((a, b) => a.seq - b.seq);
    const sheetSnaps: Array<{ snap: DistributionPeriodSnapshot; endBranchRef?: FinancialAuditRef; begBranchRef?: FinancialAuditRef; seq: number; ann: number; isYtdOrPartial: boolean }> = [];

    for (const p of sortedPeriods) {
      const f = p.fields;
      const getMoney = (k: FieldKey): number | undefined => {
        const e = f.get(k);
        return e ? normalizeMoney(e, scale) : undefined;
      };
      const getPct = (k: FieldKey, expectedRatio?: number): number | undefined => {
        const e = f.get(k);
        if (!e) return undefined;
        return normalizePct(e, Boolean(tbl.rowPctUsesPoints.get(k)), expectedRatio);
      };
      const getCount = (k: FieldKey): number | undefined => {
        const e = f.get(k);
        return e ? normalizeCount(e) : undefined;
      };
      const refOf = (...keys: FieldKey[]): FinancialAuditRef[] => {
        const out: FinancialAuditRef[] = [];
        for (const k of keys) {
          const e = f.get(k);
          if (e) {
            if (e.sourceRefs && e.sourceRefs.length > 0) out.push(...e.sourceRefs);
            else out.push(e.ref);
          }
        }
        return out;
      };

      // 0. Formula Evaluation Errors
      for (const err of p.formulaErrors) {
        pushCheck({
          kind: "DIST_EVAL_ERROR",
          accountKey: "DIST_EVAL_ERROR",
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

      // RT96-09: Detect cross-row currency mismatches against sheet currency (unless user passed explicit currency override)
      if (!options.currency) {
        const mismatchedEntries: Array<{ key: FieldKey; entry: RawCellEntry }> = [];
        for (const [k, entry] of f.entries()) {
          if (entry.ccy && entry.ccy !== ccy) {
            mismatchedEntries.push({ key: k, entry });
          }
        }
        for (const { key, entry } of mismatchedEntries) {
          pushCheck({
            kind: "DIST_DOMAIN_PROOF",
            accountKey: `DIST_CURRENCY_MISMATCH_${key}`,
            unit: "text",
            currency: ccy,
            status: "FAIL",
            severity: "RED",
            sheet: tbl.sheetName,
            period: p.period,
            title: `Currency Mismatch on ${entry.ref.label || key} (${p.period})`,
            detail: `Cell ${entry.ref.sheet}!${entry.ref.address} is denominated in ${entry.ccy} while sheet currency is ${ccy}.`,
            refs: [entry.ref],
          });
        }
      }

      const netSales = getMoney("NET_SALES");
      const sellingDays = getCount("SELLING_DAYS");
      const avgDailySales = getMoney("AVG_DAILY_SALES");
      const privateLabelSales = getMoney("PRIVATE_LABEL_SALES");
      const privateLabelMixPct = getPct("PRIVATE_LABEL_MIX_PCT", privateLabelSales !== undefined && netSales ? privateLabelSales / netSales : undefined);
      const ecommerceSales = getMoney("ECOMMERCE_SALES");
      const ecommerceMixPct = getPct("ECOMMERCE_MIX_PCT", ecommerceSales !== undefined && netSales ? ecommerceSales / netSales : undefined);
      const cogsRaw = getMoney("COGS");
      const cogs = cogsRaw !== undefined ? Math.abs(cogsRaw) : undefined;
      const grossProfit = getMoney("GROSS_PROFIT");
      const effectiveGp = grossProfit ?? (netSales !== undefined && cogs !== undefined ? netSales - cogs : undefined);
      const grossMarginPct = getPct("GROSS_MARGIN_PCT", effectiveGp !== undefined && netSales ? effectiveGp / netSales : undefined);
      const opexRaw = getMoney("OPEX");
      const opex = opexRaw !== undefined ? Math.abs(opexRaw) : undefined;
      const opexPctSales = getPct("OPEX_PCT_SALES", opex !== undefined && netSales ? opex / netSales : undefined);
      const ebit = getMoney("EBIT");
      const daRaw = getMoney("DA");
      const da = daRaw !== undefined ? Math.abs(daRaw) : undefined;
      const ebitdaAdj = getMoney("EBITDA_ADJ");
      const adjEbitda = getMoney("ADJ_EBITDA");
      const adjEbitdaMarginPct = getPct("ADJ_EBITDA_MARGIN_PCT", adjEbitda !== undefined && netSales ? adjEbitda / netSales : undefined);
      const begBranches = getCount("BEG_BRANCHES");
      const openedBranches = getCount("OPENED_BRANCHES");
      const closedBranchesRaw = getCount("CLOSED_BRANCHES");
      const closedBranches = closedBranchesRaw !== undefined ? Math.abs(closedBranchesRaw) : undefined;
      const endBranches = getCount("END_BRANCHES");
      const salesPerBranch = getMoney("SALES_PER_BRANCH");
      const ar = getMoney("ACCOUNTS_RECEIVABLE");
      const inv = getMoney("INVENTORY");
      const apRaw = getMoney("ACCOUNTS_PAYABLE");
      const ap = apRaw !== undefined ? Math.abs(apRaw) : undefined;
      const nwc = getMoney("NET_WORKING_CAPITAL");
      const effectiveNwc = nwc ?? (ar !== undefined && inv !== undefined && ap !== undefined ? ar + inv - ap : undefined);
      const nwcPctSales = getPct("NWC_PCT_SALES", effectiveNwc !== undefined && netSales ? effectiveNwc / (netSales * p.ann) : undefined);
      const dsoDays = getCount("DSO_DAYS");
      const dioDays = getCount("DIO_DAYS");
      const dpoDays = getCount("DPO_DAYS");
      const cccDays = getCount("CCC_DAYS");
      const invTurnoverX = getCount("INVENTORY_TURNOVER_X");
      const nopat = getMoney("NOPAT");
      const investedCapital = getMoney("INVESTED_CAPITAL");
      const roicNum = nopat ?? ebit;
      const roicPct = getPct("ROIC_PCT", roicNum !== undefined && investedCapital && investedCapital > 0 ? (roicNum * p.ann) / investedCapital : undefined);
      const ocf = getMoney("OCF");
      const capexRaw = getMoney("CAPEX");
      const capex = capexRaw !== undefined ? Math.abs(capexRaw) : undefined;
      const fcf = getMoney("FCF");
      const effectiveFcf = fcf ?? (ocf !== undefined && capex !== undefined ? ocf - capex : undefined);
      const fcfConversionPct = getPct("FCF_CONVERSION_PCT", effectiveFcf !== undefined && adjEbitda && adjEbitda > 0 ? effectiveFcf / adjEbitda : undefined);
      const totalDebt = getMoney("TOTAL_DEBT");
      const cash = getMoney("CASH");
      const netDebt = getMoney("NET_DEBT");
      const effectiveNd = netDebt ?? (totalDebt !== undefined && cash !== undefined ? totalDebt - cash : undefined);
      const netLeverageX = getCount("NET_LEVERAGE_X");

      const snap: DistributionPeriodSnapshot = {
        sheet: tbl.sheetName,
        period: p.period,
        seq: p.seq,
        currency: ccy,
        subsector: tbl.subsector,
        annualizationFactor: p.ann,
        netSales,
        sellingDays,
        averageDailySales: avgDailySales,
        privateLabelSales,
        privateLabelMixPct,
        ecommerceSales,
        ecommerceMixPct,
        cogs,
        grossProfit,
        grossMarginPct,
        opex,
        opexPctSales,
        ebit,
        da,
        ebitdaAdjustments: ebitdaAdj,
        adjEbitda,
        adjEbitdaMarginPct,
        begBranches,
        openedBranches,
        closedBranches,
        endBranches,
        salesPerBranch,
        accountsReceivable: ar,
        inventory: inv,
        accountsPayable: ap,
        netWorkingCapital: nwc,
        nwcPctSales,
        dsoDays,
        dioDays,
        dpoDays,
        cccDays,
        inventoryTurnoverX: invTurnoverX,
        nopat,
        investedCapital,
        roicPct,
        ocf,
        capex,
        fcf,
        fcfConversionPct,
        totalDebt,
        cash,
        netDebt,
        netLeverageX,
      };
      schedule.push(snap);
      sheetSnaps.push({
        snap,
        endBranchRef: f.get("END_BRANCHES")?.ref,
        begBranchRef: f.get("BEG_BRANCHES")?.ref,
        seq: p.seq,
        ann: p.ann,
        isYtdOrPartial: p.isYtdOrPartial,
      });

      // Domain guards (RT96-10: explicit unit per check!)
      if (sellingDays !== undefined && (sellingDays <= 0 || sellingDays > 366)) {
        pushCheck({
          kind: "DIST_DOMAIN_PROOF",
          accountKey: "DIST_SELLING_DAYS_DOMAIN",
          unit: "days",
          currency: ccy,
          status: "FAIL",
          severity: "RED",
          sheet: tbl.sheetName,
          period: p.period,
          title: `Invalid Selling Days (${p.period})`,
          detail: `Selling Days (${sellingDays}) must be between 1 and 366.`,
          actualValue: sellingDays,
          refs: refOf("SELLING_DAYS"),
        });
      }
      if (grossMarginPct !== undefined && (grossMarginPct < -100 || grossMarginPct > 100)) {
        pushCheck({
          kind: "DIST_DOMAIN_PROOF",
          accountKey: "DIST_GM_DOMAIN",
          unit: "pct",
          currency: ccy,
          status: "FAIL",
          severity: "RED",
          sheet: tbl.sheetName,
          period: p.period,
          title: `Gross Margin Out of Bounds (${p.period})`,
          detail: `Reported Gross Margin (${fmtNum(grossMarginPct)}%) exceeds valid [-100%, 100%] bounds.`,
          actualValue: grossMarginPct,
          refs: refOf("GROSS_MARGIN_PCT"),
        });
      }
      if (privateLabelMixPct !== undefined && (privateLabelMixPct < 0 || privateLabelMixPct > 100)) {
        pushCheck({
          kind: "DIST_DOMAIN_PROOF",
          accountKey: "DIST_PL_MIX_DOMAIN",
          unit: "pct",
          currency: ccy,
          status: "FAIL",
          severity: "RED",
          sheet: tbl.sheetName,
          period: p.period,
          title: `Private Label Mix Out of Bounds (${p.period})`,
          detail: `Reported Private Label Mix (${fmtNum(privateLabelMixPct)}%) must be in [0%, 100%].`,
          actualValue: privateLabelMixPct,
          refs: refOf("PRIVATE_LABEL_MIX_PCT"),
        });
      }
      if (ecommerceMixPct !== undefined && (ecommerceMixPct < 0 || ecommerceMixPct > 100)) {
        pushCheck({
          kind: "DIST_DOMAIN_PROOF",
          accountKey: "DIST_ECOM_MIX_DOMAIN",
          unit: "pct",
          currency: ccy,
          status: "FAIL",
          severity: "RED",
          sheet: tbl.sheetName,
          period: p.period,
          title: `Digital / eCommerce Mix Out of Bounds (${p.period})`,
          detail: `Reported Digital Mix (${fmtNum(ecommerceMixPct)}%) must be in [0%, 100%].`,
          actualValue: ecommerceMixPct,
          refs: refOf("ECOMMERCE_MIX_PCT"),
        });
      }
      if (endBranches !== undefined && endBranches < 0) {
        pushCheck({
          kind: "DIST_DOMAIN_PROOF",
          accountKey: "DIST_BRANCH_DOMAIN",
          unit: "count",
          currency: ccy,
          status: "FAIL",
          severity: "RED",
          sheet: tbl.sheetName,
          period: p.period,
          title: `Negative Branch Count (${p.period})`,
          detail: `Ending Branches (${endBranches}) cannot be negative.`,
          actualValue: endBranches,
          refs: refOf("END_BRANCHES"),
        });
      }
      if (invTurnoverX !== undefined && invTurnoverX < 0) {
        pushCheck({
          kind: "DIST_DOMAIN_PROOF",
          accountKey: "DIST_INV_TURN_DOMAIN",
          unit: "x",
          currency: ccy,
          status: "FAIL",
          severity: "RED",
          sheet: tbl.sheetName,
          period: p.period,
          title: `Negative Inventory Turnover (${p.period})`,
          detail: `Inventory Turnover (${fmtNum(invTurnoverX)}x) cannot be negative.`,
          actualValue: invTurnoverX,
          refs: refOf("INVENTORY_TURNOVER_X"),
        });
      }

      // 1. Average Daily Sales Proof: ADS = Net Sales / Selling Days
      if (netSales !== undefined && sellingDays !== undefined && sellingDays > 0 && avgDailySales !== undefined) {
        const expAds = netSales / sellingDays;
        const diff = avgDailySales - expAds;
        const adsScale = f.get("AVG_DAILY_SALES")?.rowScaleOverride ?? scale;
        const tol =
          materiality === 0
            ? Math.max(1e-6, adsScale * 1e-6, Math.abs(expAds) * 1e-5)
            : Math.max(Math.abs(expAds) * 0.005, materiality * adsScale * 0.01, 0.01);
        const ok = Math.abs(diff) <= tol;
        pushCheck({
          kind: "DIST_DAILY_SALES_PROOF",
          accountKey: "DIST_DAILY_SALES_PROOF",
          unit: "money",
          currency: ccy,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "INFO" : "RED",
          sheet: tbl.sheetName,
          period: p.period,
          title: ok ? `Average Daily Sales Ties (${p.period})` : `Average Daily Sales Break (${p.period})`,
          detail: `Net Sales (${formatDistributionMoney(netSales, ccy)}) ÷ ${sellingDays} Selling Days = ${formatDistributionMoney(expAds, ccy)}/day vs reported ${formatDistributionMoney(avgDailySales, ccy)}/day.`,
          expectedValue: expAds,
          actualValue: avgDailySales,
          diff,
          refs: refOf("NET_SALES", "SELLING_DAYS", "AVG_DAILY_SALES"),
        });
      }

      // 2. Private Label Mix Proof
      if (netSales !== undefined && netSales > 0 && privateLabelSales !== undefined && privateLabelMixPct !== undefined) {
        const expPct = (privateLabelSales / netSales) * 100;
        const diff = privateLabelMixPct - expPct;
        const ok = Math.abs(diff) <= pctTol;
        pushCheck({
          kind: "DIST_PRIVATE_LABEL_MIX_PROOF",
          accountKey: "DIST_PRIVATE_LABEL_MIX_PROOF",
          unit: "pct",
          currency: ccy,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "INFO" : "RED",
          sheet: tbl.sheetName,
          period: p.period,
          title: ok ? `Private Label Mix Ties (${p.period})` : `Private Label Mix Break (${p.period})`,
          detail: `Private Label Sales (${formatDistributionMoney(privateLabelSales, ccy)}) ÷ Net Sales (${formatDistributionMoney(netSales, ccy)}) = ${fmtNum(expPct)}% vs reported ${fmtNum(privateLabelMixPct)}%.`,
          expectedValue: expPct,
          actualValue: privateLabelMixPct,
          diff,
          refs: refOf("PRIVATE_LABEL_SALES", "NET_SALES", "PRIVATE_LABEL_MIX_PCT"),
        });
      }

      // 3. Digital / eCommerce Mix Proof
      if (netSales !== undefined && netSales > 0 && ecommerceSales !== undefined && ecommerceMixPct !== undefined) {
        const expPct = (ecommerceSales / netSales) * 100;
        const diff = ecommerceMixPct - expPct;
        const ok = Math.abs(diff) <= pctTol;
        pushCheck({
          kind: "DIST_ECOMMERCE_MIX_PROOF",
          accountKey: "DIST_ECOMMERCE_MIX_PROOF",
          unit: "pct",
          currency: ccy,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "INFO" : "RED",
          sheet: tbl.sheetName,
          period: p.period,
          title: ok ? `Digital / eCommerce Mix Ties (${p.period})` : `Digital / eCommerce Mix Break (${p.period})`,
          detail: `Digital Sales (${formatDistributionMoney(ecommerceSales, ccy)}) ÷ Net Sales (${formatDistributionMoney(netSales, ccy)}) = ${fmtNum(expPct)}% vs reported ${fmtNum(ecommerceMixPct)}%.`,
          expectedValue: expPct,
          actualValue: ecommerceMixPct,
          diff,
          refs: refOf("ECOMMERCE_SALES", "NET_SALES", "ECOMMERCE_MIX_PCT"),
        });
      }

      // 4. Gross Profit Bridge
      if (netSales !== undefined && cogs !== undefined && grossProfit !== undefined) {
        const expGp = netSales - cogs;
        const diff = grossProfit - expGp;
        const ok = Math.abs(diff) <= moneyTol(expGp);
        pushCheck({
          kind: "DIST_GROSS_PROFIT_PROOF",
          accountKey: "DIST_GROSS_PROFIT_PROOF",
          unit: "money",
          currency: ccy,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "INFO" : "RED",
          sheet: tbl.sheetName,
          period: p.period,
          title: ok ? `Gross Profit Bridge Ties (${p.period})` : `Gross Profit Bridge Break (${p.period})`,
          detail: `Net Sales (${formatDistributionMoney(netSales, ccy)}) − COGS (${formatDistributionMoney(cogs, ccy)}) = ${formatDistributionMoney(expGp, ccy)} vs reported ${formatDistributionMoney(grossProfit, ccy)}.`,
          expectedValue: expGp,
          actualValue: grossProfit,
          diff,
          refs: refOf("NET_SALES", "COGS", "GROSS_PROFIT"),
        });
      }

      // 5. Gross Margin % Proof
      if (netSales !== undefined && netSales > 0 && effectiveGp !== undefined && grossMarginPct !== undefined) {
        const expGm = (effectiveGp / netSales) * 100;
        const diff = grossMarginPct - expGm;
        const ok = Math.abs(diff) <= pctTol;
        pushCheck({
          kind: "DIST_GROSS_MARGIN_PROOF",
          accountKey: "DIST_GROSS_MARGIN_PROOF",
          unit: "pct",
          currency: ccy,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "INFO" : "RED",
          sheet: tbl.sheetName,
          period: p.period,
          title: ok ? `Gross Margin % Ties (${p.period})` : `Gross Margin % Break (${p.period})`,
          detail: `Gross Profit (${formatDistributionMoney(effectiveGp, ccy)}) ÷ Net Sales (${formatDistributionMoney(netSales, ccy)}) = ${fmtNum(expGm)}% vs reported ${fmtNum(grossMarginPct)}%.`,
          expectedValue: expGm,
          actualValue: grossMarginPct,
          diff,
          refs: refOf("GROSS_PROFIT", "NET_SALES", "GROSS_MARGIN_PCT"),
        });
      }

      // 6. Operating Expenses / SG&A Ratio Proof
      if (netSales !== undefined && netSales > 0 && opex !== undefined && opexPctSales !== undefined) {
        const expRatio = (opex / netSales) * 100;
        const diff = opexPctSales - expRatio;
        const ok = Math.abs(diff) <= pctTol;
        pushCheck({
          kind: "DIST_OPEX_RATIO_PROOF",
          accountKey: "DIST_OPEX_RATIO_PROOF",
          unit: "pct",
          currency: ccy,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "INFO" : "RED",
          sheet: tbl.sheetName,
          period: p.period,
          title: ok ? `OpEx / SG&A Ratio Ties (${p.period})` : `OpEx / SG&A Ratio Break (${p.period})`,
          detail: `OpEx (${formatDistributionMoney(opex, ccy)}) ÷ Net Sales (${formatDistributionMoney(netSales, ccy)}) = ${fmtNum(expRatio)}% vs reported ${fmtNum(opexPctSales)}%.`,
          expectedValue: expRatio,
          actualValue: opexPctSales,
          diff,
          refs: refOf("OPEX", "NET_SALES", "OPEX_PCT_SALES"),
        });
      }

      // 7. Operating Income (EBIT) Bridge
      if (effectiveGp !== undefined && opex !== undefined && ebit !== undefined) {
        const expEbit = effectiveGp - opex;
        const diff = ebit - expEbit;
        const ok = Math.abs(diff) <= moneyTol(expEbit);
        pushCheck({
          kind: "DIST_EBIT_BRIDGE_PROOF",
          accountKey: "DIST_EBIT_BRIDGE_PROOF",
          unit: "money",
          currency: ccy,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "INFO" : "RED",
          sheet: tbl.sheetName,
          period: p.period,
          title: ok ? `Operating Income (EBIT) Bridge Ties (${p.period})` : `Operating Income (EBIT) Bridge Break (${p.period})`,
          detail: `Gross Profit (${formatDistributionMoney(effectiveGp, ccy)}) − OpEx (${formatDistributionMoney(opex, ccy)}) = ${formatDistributionMoney(expEbit, ccy)} vs reported EBIT ${formatDistributionMoney(ebit, ccy)}.`,
          expectedValue: expEbit,
          actualValue: ebit,
          diff,
          refs: refOf("GROSS_PROFIT", "OPEX", "EBIT"),
        });
      }

      // 8. Adjusted EBITDA Bridge
      if (ebit !== undefined && da !== undefined && adjEbitda !== undefined) {
        const expEbitda = ebit + da + (ebitdaAdj ?? 0);
        const diff = adjEbitda - expEbitda;
        const ok = Math.abs(diff) <= moneyTol(expEbitda);
        pushCheck({
          kind: "DIST_EBITDA_BRIDGE_PROOF",
          accountKey: "DIST_EBITDA_BRIDGE_PROOF",
          unit: "money",
          currency: ccy,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "INFO" : "RED",
          sheet: tbl.sheetName,
          period: p.period,
          title: ok ? `Adjusted EBITDA Bridge Ties (${p.period})` : `Adjusted EBITDA Bridge Break (${p.period})`,
          detail: `EBIT (${formatDistributionMoney(ebit, ccy)}) + D&A (${formatDistributionMoney(da, ccy)})${ebitdaAdj ? ` + Adj (${formatDistributionMoney(ebitdaAdj, ccy)})` : ""} = ${formatDistributionMoney(expEbitda, ccy)} vs reported ${formatDistributionMoney(adjEbitda, ccy)}.`,
          expectedValue: expEbitda,
          actualValue: adjEbitda,
          diff,
          refs: refOf("EBIT", "DA", "EBITDA_ADJ", "ADJ_EBITDA"),
        });
      }

      // 9. Adjusted EBITDA Margin % Proof
      if (netSales !== undefined && netSales > 0 && adjEbitda !== undefined && adjEbitdaMarginPct !== undefined) {
        const expMargin = (adjEbitda / netSales) * 100;
        const diff = adjEbitdaMarginPct - expMargin;
        const ok = Math.abs(diff) <= pctTol;
        pushCheck({
          kind: "DIST_EBITDA_MARGIN_PROOF",
          accountKey: "DIST_EBITDA_MARGIN_PROOF",
          unit: "pct",
          currency: ccy,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "INFO" : "RED",
          sheet: tbl.sheetName,
          period: p.period,
          title: ok ? `Adjusted EBITDA Margin Ties (${p.period})` : `Adjusted EBITDA Margin Break (${p.period})`,
          detail: `Adj. EBITDA (${formatDistributionMoney(adjEbitda, ccy)}) ÷ Net Sales (${formatDistributionMoney(netSales, ccy)}) = ${fmtNum(expMargin)}% vs reported ${fmtNum(adjEbitdaMarginPct)}%.`,
          expectedValue: expMargin,
          actualValue: adjEbitdaMarginPct,
          diff,
          refs: refOf("ADJ_EBITDA", "NET_SALES", "ADJ_EBITDA_MARGIN_PCT"),
        });
      }

      // 10. Branch / Distribution Center Rollforward Proof
      if (begBranches !== undefined && endBranches !== undefined && (openedBranches !== undefined || closedBranches !== undefined)) {
        const expEnd = begBranches + (openedBranches ?? 0) - (closedBranches ?? 0);
        const diff = endBranches - expEnd;
        const ok = Math.abs(diff) <= 0.5;
        pushCheck({
          kind: "DIST_BRANCH_ROLLFORWARD_PROOF",
          accountKey: "DIST_BRANCH_ROLLFORWARD_PROOF",
          unit: "count",
          currency: ccy,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "INFO" : "RED",
          sheet: tbl.sheetName,
          period: p.period,
          title: ok ? `Branch / DC Rollforward Ties (${p.period})` : `Branch / DC Rollforward Break (${p.period})`,
          detail: `Beg (${begBranches}) + Opened/Acq (${openedBranches ?? 0}) − Closed (${closedBranches ?? 0}) = ${expEnd} vs reported Ending (${endBranches}).`,
          expectedValue: expEnd,
          actualValue: endBranches,
          diff,
          refs: refOf("BEG_BRANCHES", "OPENED_BRANCHES", "CLOSED_BRANCHES", "END_BRANCHES"),
        });
      }

      // 11. Annualized Sales per Branch Proof
      if (netSales !== undefined && salesPerBranch !== undefined && (endBranches !== undefined || begBranches !== undefined)) {
        const annSales = netSales * p.ann;
        const avgBr = begBranches !== undefined && endBranches !== undefined ? (begBranches + endBranches) / 2 : (endBranches ?? begBranches)!;
        const endBr = endBranches ?? begBranches!;
        if (avgBr > 0 && endBr > 0) {
          const expAvg = annSales / avgBr;
          const expEnd = annSales / endBr;
          const bestExp = Math.abs(salesPerBranch - expAvg) <= Math.abs(salesPerBranch - expEnd) ? expAvg : expEnd;
          const diff = salesPerBranch - bestExp;
          const spbScale = f.get("SALES_PER_BRANCH")?.rowScaleOverride ?? scale;
          const tol =
            materiality === 0
              ? Math.max(1e-6, spbScale * 1e-6, Math.abs(bestExp) * 1e-4)
              : Math.max(Math.abs(bestExp) * 0.01, materiality * spbScale * 0.01, 0.01);
          const ok = Math.abs(diff) <= tol;
          pushCheck({
            kind: "DIST_SALES_PER_BRANCH_PROOF",
            accountKey: "DIST_SALES_PER_BRANCH_PROOF",
            unit: "money",
            currency: ccy,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "INFO" : "RED",
            sheet: tbl.sheetName,
            period: p.period,
            title: ok ? `Sales per Branch Ties (${p.period})` : `Sales per Branch Break (${p.period})`,
            detail: `Annualized Net Sales (${formatDistributionMoney(annSales, ccy)}) ÷ Branches = ${formatDistributionMoney(bestExp, ccy)}/branch vs reported ${formatDistributionMoney(salesPerBranch, ccy)}/branch.`,
            expectedValue: bestExp,
            actualValue: salesPerBranch,
            diff,
            refs: refOf("NET_SALES", "BEG_BRANCHES", "END_BRANCHES", "SALES_PER_BRANCH"),
          });
        }
      }

      // 12. Net Working Capital Bridge
      if (ar !== undefined && inv !== undefined && ap !== undefined && nwc !== undefined) {
        const expNwc = ar + inv - ap;
        const diff = nwc - expNwc;
        const ok = Math.abs(diff) <= moneyTol(expNwc);
        pushCheck({
          kind: "DIST_NWC_BRIDGE_PROOF",
          accountKey: "DIST_NWC_BRIDGE_PROOF",
          unit: "money",
          currency: ccy,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "INFO" : "RED",
          sheet: tbl.sheetName,
          period: p.period,
          title: ok ? `Net Working Capital Bridge Ties (${p.period})` : `Net Working Capital Bridge Break (${p.period})`,
          detail: `AR (${formatDistributionMoney(ar, ccy)}) + Inventory (${formatDistributionMoney(inv, ccy)}) − AP (${formatDistributionMoney(ap, ccy)}) = ${formatDistributionMoney(expNwc, ccy)} vs reported NWC ${formatDistributionMoney(nwc, ccy)}.`,
          expectedValue: expNwc,
          actualValue: nwc,
          diff,
          refs: refOf("ACCOUNTS_RECEIVABLE", "INVENTORY", "ACCOUNTS_PAYABLE", "NET_WORKING_CAPITAL"),
        });
      }

      // 13. NWC % of Annualized Sales Proof
      if (effectiveNwc !== undefined && netSales !== undefined && netSales > 0 && nwcPctSales !== undefined) {
        const annSales = netSales * p.ann;
        const expNwcPct = (effectiveNwc / annSales) * 100;
        const diff = nwcPctSales - expNwcPct;
        const ok = Math.abs(diff) <= pctTol;
        pushCheck({
          kind: "DIST_NWC_PCT_SALES_PROOF",
          accountKey: "DIST_NWC_PCT_SALES_PROOF",
          unit: "pct",
          currency: ccy,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "INFO" : "RED",
          sheet: tbl.sheetName,
          period: p.period,
          title: ok ? `NWC % of Sales Ties (${p.period})` : `NWC % of Sales Break (${p.period})`,
          detail: `NWC (${formatDistributionMoney(effectiveNwc, ccy)}) ÷ Annualized Sales (${formatDistributionMoney(annSales, ccy)}) = ${fmtNum(expNwcPct)}% vs reported ${fmtNum(nwcPctSales)}%.`,
          expectedValue: expNwcPct,
          actualValue: nwcPctSales,
          diff,
          refs: refOf("NET_WORKING_CAPITAL", "NET_SALES", "NWC_PCT_SALES"),
        });
      }

      // 14. Cash Conversion Cycle (CCC = DSO + DIO - DPO) + Balance-Derived DSO/DIO/DPO
      if (dsoDays !== undefined && dioDays !== undefined && dpoDays !== undefined && cccDays !== undefined) {
        const expCcc = dsoDays + dioDays - dpoDays;
        const diff = cccDays - expCcc;
        const ok = Math.abs(diff) <= dayTol;
        pushCheck({
          kind: "DIST_CCC_PROOF",
          accountKey: "DIST_CCC_PROOF",
          unit: "days",
          currency: ccy,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "INFO" : "RED",
          sheet: tbl.sheetName,
          period: p.period,
          title: ok ? `Cash Conversion Cycle Ties (${p.period})` : `Cash Conversion Cycle Break (${p.period})`,
          detail: `DSO (${fmtNum(dsoDays, 1)}d) + DIO (${fmtNum(dioDays, 1)}d) − DPO (${fmtNum(dpoDays, 1)}d) = ${fmtNum(expCcc, 1)} days vs reported CCC ${fmtNum(cccDays, 1)} days.`,
          expectedValue: expCcc,
          actualValue: cccDays,
          diff,
          refs: refOf("DSO_DAYS", "DIO_DAYS", "DPO_DAYS", "CCC_DAYS"),
        });
      }
      if (ar !== undefined && netSales !== undefined && netSales > 0 && dsoDays !== undefined) {
        const annSales = netSales * p.ann;
        const exp365 = (ar / annSales) * 365;
        const exp360 = (ar / annSales) * 360;
        const bestExp = Math.abs(dsoDays - exp365) <= Math.abs(dsoDays - exp360) ? exp365 : exp360;
        const diff = dsoDays - bestExp;
        const ok = Math.abs(diff) <= Math.max(1.5, bestExp * 0.02);
        pushCheck({
          kind: "DIST_DSO_PROOF",
          accountKey: "DIST_DSO_PROOF",
          unit: "days",
          currency: ccy,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "INFO" : "RED",
          sheet: tbl.sheetName,
          period: p.period,
          title: ok ? `DSO Ties to Accounts Receivable (${p.period})` : `DSO vs Accounts Receivable Break (${p.period})`,
          detail: `AR (${formatDistributionMoney(ar, ccy)}) ÷ Annualized Sales (${formatDistributionMoney(annSales, ccy)}) × 365 = ${fmtNum(bestExp, 1)}d vs reported DSO ${fmtNum(dsoDays, 1)}d.`,
          expectedValue: bestExp,
          actualValue: dsoDays,
          diff,
          refs: refOf("ACCOUNTS_RECEIVABLE", "NET_SALES", "DSO_DAYS"),
        });
      }
      if (inv !== undefined && cogs !== undefined && cogs > 0 && dioDays !== undefined) {
        const annCogs = cogs * p.ann;
        const exp365 = (inv / annCogs) * 365;
        const exp360 = (inv / annCogs) * 360;
        const bestExp = Math.abs(dioDays - exp365) <= Math.abs(dioDays - exp360) ? exp365 : exp360;
        const diff = dioDays - bestExp;
        const ok = Math.abs(diff) <= Math.max(1.5, bestExp * 0.02);
        pushCheck({
          kind: "DIST_DIO_PROOF",
          accountKey: "DIST_DIO_PROOF",
          unit: "days",
          currency: ccy,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "INFO" : "RED",
          sheet: tbl.sheetName,
          period: p.period,
          title: ok ? `DIO Ties to Inventory (${p.period})` : `DIO vs Inventory Break (${p.period})`,
          detail: `Inventory (${formatDistributionMoney(inv, ccy)}) ÷ Annualized COGS (${formatDistributionMoney(annCogs, ccy)}) × 365 = ${fmtNum(bestExp, 1)}d vs reported DIO ${fmtNum(dioDays, 1)}d.`,
          expectedValue: bestExp,
          actualValue: dioDays,
          diff,
          refs: refOf("INVENTORY", "COGS", "DIO_DAYS"),
        });
      }
      if (ap !== undefined && cogs !== undefined && cogs > 0 && dpoDays !== undefined) {
        const annCogs = cogs * p.ann;
        const exp365 = (ap / annCogs) * 365;
        const exp360 = (ap / annCogs) * 360;
        const bestExp = Math.abs(dpoDays - exp365) <= Math.abs(dpoDays - exp360) ? exp365 : exp360;
        const diff = dpoDays - bestExp;
        const ok = Math.abs(diff) <= Math.max(1.5, bestExp * 0.02);
        pushCheck({
          kind: "DIST_DPO_PROOF",
          accountKey: "DIST_DPO_PROOF",
          unit: "days",
          currency: ccy,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "INFO" : "RED",
          sheet: tbl.sheetName,
          period: p.period,
          title: ok ? `DPO Ties to Accounts Payable (${p.period})` : `DPO vs Accounts Payable Break (${p.period})`,
          detail: `AP (${formatDistributionMoney(ap, ccy)}) ÷ Annualized COGS (${formatDistributionMoney(annCogs, ccy)}) × 365 = ${fmtNum(bestExp, 1)}d vs reported DPO ${fmtNum(dpoDays, 1)}d.`,
          expectedValue: bestExp,
          actualValue: dpoDays,
          diff,
          refs: refOf("ACCOUNTS_PAYABLE", "COGS", "DPO_DAYS"),
        });
      }

      // 15. Inventory Turnover Proof
      if (inv !== undefined && inv > 0 && cogs !== undefined && cogs > 0 && invTurnoverX !== undefined) {
        const annCogs = cogs * p.ann;
        const expTurn = annCogs / inv;
        const diff = invTurnoverX - expTurn;
        const ok = Math.abs(diff) <= Math.max(ratioTol, expTurn * 0.02);
        pushCheck({
          kind: "DIST_INVENTORY_TURNOVER_PROOF",
          accountKey: "DIST_INVENTORY_TURNOVER_PROOF",
          unit: "x",
          currency: ccy,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "INFO" : "RED",
          sheet: tbl.sheetName,
          period: p.period,
          title: ok ? `Inventory Turnover Ties (${p.period})` : `Inventory Turnover Break (${p.period})`,
          detail: `Annualized COGS (${formatDistributionMoney(annCogs, ccy)}) ÷ Inventory (${formatDistributionMoney(inv, ccy)}) = ${fmtNum(expTurn)}x vs reported ${fmtNum(invTurnoverX)}x.`,
          expectedValue: expTurn,
          actualValue: invTurnoverX,
          diff,
          refs: refOf("COGS", "INVENTORY", "INVENTORY_TURNOVER_X"),
        });
      }

      // 16. ROIC / RONA Proof
      if (roicNum !== undefined && investedCapital !== undefined && investedCapital > 0 && roicPct !== undefined) {
        const expRoic = ((roicNum * p.ann) / investedCapital) * 100;
        const diff = roicPct - expRoic;
        const ok = Math.abs(diff) <= pctTol;
        pushCheck({
          kind: "DIST_ROIC_PROOF",
          accountKey: "DIST_ROIC_PROOF",
          unit: "pct",
          currency: ccy,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "INFO" : "RED",
          sheet: tbl.sheetName,
          period: p.period,
          title: ok ? `ROIC / RONA Ties (${p.period})` : `ROIC / RONA Break (${p.period})`,
          detail: `${nopat !== undefined ? "NOPAT" : "EBIT"} (${formatDistributionMoney(roicNum * p.ann, ccy)}) ÷ Invested Capital (${formatDistributionMoney(investedCapital, ccy)}) = ${fmtNum(expRoic)}% vs reported ${fmtNum(roicPct)}%.`,
          expectedValue: expRoic,
          actualValue: roicPct,
          diff,
          refs: refOf(nopat !== undefined ? "NOPAT" : "EBIT", "INVESTED_CAPITAL", "ROIC_PCT"),
        });
      }

      // 17. Free Cash Flow Bridge & FCF Conversion %
      if (ocf !== undefined && capex !== undefined && fcf !== undefined) {
        const expFcf = ocf - capex;
        const diff = fcf - expFcf;
        const ok = Math.abs(diff) <= moneyTol(expFcf);
        pushCheck({
          kind: "DIST_FCF_BRIDGE_PROOF",
          accountKey: "DIST_FCF_BRIDGE_PROOF",
          unit: "money",
          currency: ccy,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "INFO" : "RED",
          sheet: tbl.sheetName,
          period: p.period,
          title: ok ? `Free Cash Flow Bridge Ties (${p.period})` : `Free Cash Flow Bridge Break (${p.period})`,
          detail: `OCF (${formatDistributionMoney(ocf, ccy)}) − CapEx (${formatDistributionMoney(capex, ccy)}) = ${formatDistributionMoney(expFcf, ccy)} vs reported FCF ${formatDistributionMoney(fcf, ccy)}.`,
          expectedValue: expFcf,
          actualValue: fcf,
          diff,
          refs: refOf("OCF", "CAPEX", "FCF"),
        });
      }
      if (effectiveFcf !== undefined && adjEbitda !== undefined && adjEbitda > 0 && fcfConversionPct !== undefined) {
        const expConv = (effectiveFcf / adjEbitda) * 100;
        const diff = fcfConversionPct - expConv;
        const ok = Math.abs(diff) <= pctTol;
        pushCheck({
          kind: "DIST_FCF_CONVERSION_PROOF",
          accountKey: "DIST_FCF_CONVERSION_PROOF",
          unit: "pct",
          currency: ccy,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "INFO" : "RED",
          sheet: tbl.sheetName,
          period: p.period,
          title: ok ? `FCF / EBITDA Conversion Ties (${p.period})` : `FCF / EBITDA Conversion Break (${p.period})`,
          detail: `FCF (${formatDistributionMoney(effectiveFcf, ccy)}) ÷ Adj. EBITDA (${formatDistributionMoney(adjEbitda, ccy)}) = ${fmtNum(expConv)}% vs reported ${fmtNum(fcfConversionPct)}%.`,
          expectedValue: expConv,
          actualValue: fcfConversionPct,
          diff,
          refs: refOf("FCF", "ADJ_EBITDA", "FCF_CONVERSION_PCT"),
        });
      }

      // 18. Net Debt Bridge & Annualized Net Leverage (x)
      if (totalDebt !== undefined && cash !== undefined && netDebt !== undefined) {
        const expNd = totalDebt - cash;
        const diff = netDebt - expNd;
        const ok = Math.abs(diff) <= moneyTol(expNd);
        pushCheck({
          kind: "DIST_NET_DEBT_PROOF",
          accountKey: "DIST_NET_DEBT_PROOF",
          unit: "money",
          currency: ccy,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "INFO" : "RED",
          sheet: tbl.sheetName,
          period: p.period,
          title: ok ? `Net Debt Bridge Ties (${p.period})` : `Net Debt Bridge Break (${p.period})`,
          detail: `Total Debt (${formatDistributionMoney(totalDebt, ccy)}) − Cash (${formatDistributionMoney(cash, ccy)}) = ${formatDistributionMoney(expNd, ccy)} vs reported Net Debt ${formatDistributionMoney(netDebt, ccy)}.`,
          expectedValue: expNd,
          actualValue: netDebt,
          diff,
          refs: refOf("TOTAL_DEBT", "CASH", "NET_DEBT"),
        });
      }
      if (effectiveNd !== undefined && adjEbitda !== undefined && adjEbitda > 0 && netLeverageX !== undefined) {
        const annEbitda = adjEbitda * p.ann;
        const expLev = effectiveNd / annEbitda;
        const diff = netLeverageX - expLev;
        const ok = Math.abs(diff) <= Math.max(ratioTol, Math.abs(expLev) * 0.02);
        pushCheck({
          kind: "DIST_NET_LEVERAGE_PROOF",
          accountKey: "DIST_NET_LEVERAGE_PROOF",
          unit: "x",
          currency: ccy,
          status: ok ? "PASS" : "FAIL",
          severity: ok ? "INFO" : "RED",
          sheet: tbl.sheetName,
          period: p.period,
          title: ok ? `Net Debt / EBITDA Leverage Ties (${p.period})` : `Net Debt / EBITDA Leverage Break (${p.period})`,
          detail: `Net Debt (${formatDistributionMoney(effectiveNd, ccy)}) ÷ Annualized Adj. EBITDA (${formatDistributionMoney(annEbitda, ccy)}) = ${fmtNum(expLev)}x vs reported ${fmtNum(netLeverageX)}x.`,
          expectedValue: expLev,
          actualValue: netLeverageX,
          diff,
          refs: refOf("NET_DEBT", "ADJ_EBITDA", "NET_LEVERAGE_X"),
        });
      }

      // ── 5 Peer-Tiered AMBER Risk Watches ──
      const gmFloor =
        tbl.subsector === "INDUSTRIAL_MRO" ? 30
        : tbl.subsector === "BUILDING_HVAC_WATERWORKS" ? 24
        : tbl.subsector === "FOODSERVICE_DIST" ? 16
        : tbl.subsector === "ELECTRONICS_IT_DIST" ? 10
        : 20;
      const effGmPct = grossMarginPct ?? (effectiveGp !== undefined && netSales !== undefined && netSales > 0 ? (effectiveGp / netSales) * 100 : undefined);
      // RT96-13: Remove effGmPct >= 0 guard so negative Gross Margin also fires Gross Margin watch (only skip out-of-bounds <-100%)!
      if (effGmPct !== undefined && effGmPct >= -100 && effGmPct < gmFloor) {
        pushCheck({
          kind: "DIST_GM_COMPRESSION_WATCH",
          accountKey: "DIST_GM_COMPRESSION_WATCH",
          unit: "pct",
          currency: ccy,
          status: "WARNING",
          severity: "AMBER",
          sheet: tbl.sheetName,
          period: p.period,
          title: `Gross Margin Below Peer Floor (${p.period})`,
          detail: `Gross Margin (${fmtNum(effGmPct)}%) is below the ${gmFloor}% institutional floor for ${formatDistributionSubsectorLabel(tbl.subsector)}.`,
          expectedValue: gmFloor,
          actualValue: effGmPct,
          refs: refOf("GROSS_MARGIN_PCT", "GROSS_PROFIT", "NET_SALES"),
        });
      }

      const ebitdaFloor =
        tbl.subsector === "INDUSTRIAL_MRO" ? 12
        : tbl.subsector === "BUILDING_HVAC_WATERWORKS" ? 9
        : tbl.subsector === "FOODSERVICE_DIST" ? 4.5
        : tbl.subsector === "ELECTRONICS_IT_DIST" ? 3.5
        : 8;
      const effEbitdaPct = adjEbitdaMarginPct ?? (adjEbitda !== undefined && netSales !== undefined && netSales > 0 ? (adjEbitda / netSales) * 100 : undefined);
      if (effEbitdaPct !== undefined && effEbitdaPct < ebitdaFloor) {
        pushCheck({
          kind: "DIST_EBITDA_MARGIN_WATCH",
          accountKey: "DIST_EBITDA_MARGIN_WATCH",
          unit: "pct",
          currency: ccy,
          status: "WARNING",
          severity: "AMBER",
          sheet: tbl.sheetName,
          period: p.period,
          title: `Adj. EBITDA Margin Below Peer Floor (${p.period})`,
          detail: `Adj. EBITDA Margin (${fmtNum(effEbitdaPct)}%) is below the ${ebitdaFloor}% peer threshold for ${formatDistributionSubsectorLabel(tbl.subsector)}.`,
          expectedValue: ebitdaFloor,
          actualValue: effEbitdaPct,
          refs: refOf("ADJ_EBITDA_MARGIN_PCT", "ADJ_EBITDA", "NET_SALES"),
        });
      }

      const cccCap = tbl.subsector === "FOODSERVICE_DIST" ? 35 : tbl.subsector === "ELECTRONICS_IT_DIST" ? 75 : 95;
      const nwcCap = tbl.subsector === "FOODSERVICE_DIST" ? 10 : tbl.subsector === "ELECTRONICS_IT_DIST" ? 18 : 25;
      const effCcc = cccDays ?? (dsoDays !== undefined && dioDays !== undefined && dpoDays !== undefined ? dsoDays + dioDays - dpoDays : undefined);
      const effNwcPct = nwcPctSales ?? (effectiveNwc !== undefined && netSales !== undefined && netSales > 0 ? (effectiveNwc / (netSales * p.ann)) * 100 : undefined);
      const cccBreached = effCcc !== undefined && effCcc > cccCap;
      const nwcBreached = effNwcPct !== undefined && effNwcPct > nwcCap;
      if (cccBreached || nwcBreached) {
        const reason = cccBreached
          ? `Cash Conversion Cycle (${fmtNum(effCcc!, 1)} days > ${cccCap} days peer cap)`
          : `NWC % of Sales (${fmtNum(effNwcPct!, 1)}% > ${nwcCap}% peer cap)`;
        pushCheck({
          kind: "DIST_CCC_BLOAT_WATCH",
          accountKey: "DIST_CCC_BLOAT_WATCH",
          unit: cccBreached ? "days" : "pct", // RT96-10: Never render NWC % as "days"!
          currency: ccy,
          status: "WARNING",
          severity: "AMBER",
          sheet: tbl.sheetName,
          period: p.period,
          title: `Working Capital / CCC Bloat Watch (${p.period})`,
          detail: `${reason} — signals excess inventory buildup or receivable collection drag.`,
          expectedValue: cccBreached ? cccCap : nwcCap,
          actualValue: cccBreached ? effCcc : effNwcPct,
          refs: refOf("CCC_DAYS", "NWC_PCT_SALES", "INVENTORY", "ACCOUNTS_RECEIVABLE"),
        });
      }

      // RT96-13: Suppress FCF Conversion watch when Adj. EBITDA <= 0 (ratio meaningless on negative denominator!)
      const effFcfConv =
        adjEbitda !== undefined && adjEbitda <= 0
          ? undefined
          : fcfConversionPct ?? (effectiveFcf !== undefined && adjEbitda !== undefined && adjEbitda > 0 ? (effectiveFcf / adjEbitda) * 100 : undefined);
      if (effFcfConv !== undefined && effFcfConv < 50) {
        pushCheck({
          kind: "DIST_FCF_CONVERSION_WATCH",
          accountKey: "DIST_FCF_CONVERSION_WATCH",
          unit: "pct",
          currency: ccy,
          status: "WARNING",
          severity: "AMBER",
          sheet: tbl.sheetName,
          period: p.period,
          title: `Weak FCF / EBITDA Conversion (${p.period})`,
          detail: `FCF Conversion (${fmtNum(effFcfConv)}%) is below the 50% institutional distributor cash-generation threshold.`,
          expectedValue: 50,
          actualValue: effFcfConv,
          refs: refOf("FCF_CONVERSION_PCT", "FCF", "ADJ_EBITDA"),
        });
      }

      const effLev = netLeverageX ?? (effectiveNd !== undefined && adjEbitda !== undefined && adjEbitda > 0 ? effectiveNd / (adjEbitda * p.ann) : undefined);
      if (effLev !== undefined && effLev > 3.5) {
        pushCheck({
          kind: "DIST_LEVERAGE_WATCH",
          accountKey: "DIST_LEVERAGE_WATCH",
          unit: "x",
          currency: ccy,
          status: "WARNING",
          severity: "AMBER",
          sheet: tbl.sheetName,
          period: p.period,
          title: `Elevated Net Leverage > 3.5x (${p.period})`,
          // RT96-13: Format Net Debt cleanly with formatDistributionMoney instead of raw 10-digit unscaled number!
          detail: `Net Debt / Annualized EBITDA (${fmtNum(effLev)}x) exceeds 3.5x distributor credit ceiling (${effectiveNd !== undefined ? `${formatDistributionMoney(effectiveNd, ccy)} Net Debt` : "elevated leverage"}).`,
          expectedValue: 3.5,
          actualValue: effLev,
          refs: refOf("NET_LEVERAGE_X", "NET_DEBT", "ADJ_EBITDA"),
        });
      }
    }

    // Multi-Period Branch Rollforward Carryforward (group by same granularity ann & non-YTD)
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

        if (prev.snap.endBranches !== undefined && curr.snap.begBranches !== undefined) {
          const diff = curr.snap.begBranches - prev.snap.endBranches;
          const ok = Math.abs(diff) <= 0.5;
          const refs: FinancialAuditRef[] = [];
          if (prev.endBranchRef) refs.push(prev.endBranchRef);
          if (curr.begBranchRef) refs.push(curr.begBranchRef);
          pushCheck({
            kind: "DIST_BRANCH_CARRYFORWARD_PROOF",
            accountKey: "DIST_BRANCH_CARRYFORWARD_PROOF",
            unit: "count",
            currency: ccy,
            status: ok ? "PASS" : "FAIL",
            severity: ok ? "INFO" : "RED",
            sheet: tbl.sheetName,
            period: curr.snap.period,
            title: ok
              ? `Branch Rollforward Carryforward Ties (${prev.snap.period} → ${curr.snap.period})`
              : `Branch Rollforward Carryforward Break (${prev.snap.period} → ${curr.snap.period})`,
            detail: `Prior Ending Branches (${prev.snap.endBranches}) vs Current Beginning Branches (${curr.snap.begBranches}).`,
            expectedValue: prev.snap.endBranches,
            actualValue: curr.snap.begBranches,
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
        subsectorLabel: formatDistributionSubsectorLabel(tables[0]!.subsector),
        currency: tables[0]!.currency,
        materiality,
      },
      schedule: [],
      checks: [],
      warnings,
      markdownSummary: "# Institutional Specialty Distribution Audit\n\nNo verifiable wholesale distribution proofs detected.",
    };
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: DistributionAuditReport["overallStatus"] =
    failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  // RT96-12: Select latest snapshot strictly by highest seq and NEVER compute cross-period Frankenstein ratios!
  let latest = schedule[0]!;
  for (const s of schedule) {
    if (s.seq >= latest.seq) latest = s;
  }
  const latestNetSales = latest.netSales;
  const latestAverageDailySales = latest.averageDailySales ?? (latest.netSales !== undefined && latest.sellingDays && latest.sellingDays > 0 ? latest.netSales / latest.sellingDays : undefined);
  const latestGrossMarginPct = latest.grossMarginPct ?? (latest.grossProfit !== undefined && latest.netSales && latest.netSales > 0 ? (latest.grossProfit / latest.netSales) * 100 : undefined);
  const latestAdjEbitda = latest.adjEbitda;
  const latestAdjEbitdaMarginPct = latest.adjEbitdaMarginPct ?? (latest.adjEbitda !== undefined && latest.netSales && latest.netSales > 0 ? (latest.adjEbitda / latest.netSales) * 100 : undefined);
  const latestEndBranches = latest.endBranches;
  const latestCccDays = latest.cccDays ?? (latest.dsoDays !== undefined && latest.dioDays !== undefined && latest.dpoDays !== undefined ? latest.dsoDays + latest.dioDays - latest.dpoDays : undefined);
  const latestNwcPctSales = latest.nwcPctSales ?? (latest.netWorkingCapital !== undefined && latest.netSales && latest.netSales > 0 ? (latest.netWorkingCapital / (latest.netSales * latest.annualizationFactor)) * 100 : undefined);
  const latestInventoryTurnoverX = latest.inventoryTurnoverX ?? (latest.cogs !== undefined && latest.inventory && latest.inventory > 0 ? (latest.cogs * latest.annualizationFactor) / latest.inventory : undefined);
  const latestRoicPct = latest.roicPct;
  const latestFcf = latest.fcf ?? (latest.ocf !== undefined && latest.capex !== undefined ? latest.ocf - latest.capex : undefined);
  const latestFcfConversionPct = latest.fcfConversionPct ?? (latestFcf !== undefined && latest.adjEbitda && latest.adjEbitda > 0 ? (latestFcf / latest.adjEbitda) * 100 : undefined);
  const latestNetLeverageX = latest.netLeverageX ?? (latest.netDebt !== undefined && latest.adjEbitda && latest.adjEbitda > 0 ? latest.netDebt / (latest.adjEbitda * latest.annualizationFactor) : undefined);

  const metrics: DistributionAuditMetrics = {
    periodCount: schedule.length,
    subsector: latest.subsector,
    subsectorLabel: formatDistributionSubsectorLabel(latest.subsector),
    currency: latest.currency,
    latestPeriod: latest.period,
    latestNetSales,
    latestAverageDailySales,
    latestGrossMarginPct,
    latestAdjEbitda,
    latestAdjEbitdaMarginPct,
    latestEndBranches,
    latestCccDays,
    latestNwcPctSales,
    latestInventoryTurnoverX,
    latestRoicPct,
    latestFcf,
    latestFcfConversionPct,
    latestNetLeverageX,
    materiality,
  };

  const mdLines = [
    `# Crossfoot Institutional Specialty & Wholesale Distribution Audit`,
    ``,
    `- **Source:** \`${sourceName}\``,
    `- **Sub-Sector:** ${metrics.subsectorLabel}`,
    `- **Overall Status:** **${overallStatus}** (${passCount} Pass · ${warningCount} Warn · ${failCount} Fail across ${schedule.length} period(s))`,
    `- **Latest KPIs (${latest.period}):** ${latestNetSales !== undefined ? `Net Sales ${formatDistributionMoney(latestNetSales, latest.currency)}` : ""}${latestAverageDailySales !== undefined ? ` · ADS ${formatDistributionMoney(latestAverageDailySales, latest.currency)}/day` : ""}${latestGrossMarginPct !== undefined ? ` · GM ${fmtNum(latestGrossMarginPct, 1)}%` : ""}${latestAdjEbitdaMarginPct !== undefined ? ` · Adj. EBITDA ${fmtNum(latestAdjEbitdaMarginPct, 1)}%` : ""}${latestCccDays !== undefined ? ` · CCC ${fmtNum(latestCccDays, 1)}d` : ""}${latestNetLeverageX !== undefined ? ` · Net Lev ${fmtNum(latestNetLeverageX, 2)}x` : ""}`,
    ``,
    `## Verification Checks`,
    `| ID | Period | Check | Status | Detail |`,
    `| --- | --- | --- | --- | --- |`,
    ...checks.map((c) => `| ${c.id} | ${c.period} | ${c.title} | **${c.status}** | ${c.detail.replace(/\|/g, "/")} |`),
    ``,
    `_Generated locally by Crossfoot v10.6.0 (zero-upload institutional wholesale distribution audit)._`,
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
