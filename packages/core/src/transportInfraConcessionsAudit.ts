/**
 * Crossfoot Institutional Regulated Transport Infrastructure, Toll Roads, Airports & Container Ports Audit Engine
 * (Commercial Engine #82 — Crossfoot v10.4.0, 100% MIT/Apache-2.0, zero network).
 *
 * Covers global listed & private infrastructure concession operators:
 *   Airports: Aena (AENA), Fraport (FRA), Groupe ADP (ADP), Flughafen Zürich (FHZN),
 *     Auckland International Airport (AIA), GAP (PAC), ASUR (ASR), OMA (OMAB),
 *     Heathrow (LHR), Gatwick (LGW), Sydney Airport, Vinci Airports (DG).
 *   Toll Roads & Motorways: Transurban (TCL), Atlas Arteria (ALX), Vinci Autoroutes (DG),
 *     Ferrovial (FER), Brisa, CCR (CCRO3), Ecorodovias, Aleatica, Mundys (Abertis / Autostrade).
 *   Container Ports & Marine Terminals: DP World, ICTSI, PSA International, HPHT,
 *     HHLA, Adani Ports (ADSEZ), Port of Tauranga.
 */

import {
  CROSSFOOT_VERSION,
  type PdfExtractionResult,
  type XlsxCellModel,
  type XlsxSheetModel,
  type XlsxWorkbookModel,
} from "./types.ts";

export type InfraCheckStatus = "PASS" | "WARNING" | "FAIL";

export type InfraCheckUnit = "CURRENCY" | "PERCENT" | "VOLUME" | "MULTIPLE" | "YEARS" | "RATE";

export interface InfraCellRef {
  sheet: string;
  address: string;
  label: string;
}

export interface InfraAuditCheck {
  id: string;
  sheet: string;
  period: string;
  accountKey: string;
  label: string;
  expected: number | string;
  actual: number | string;
  variance?: number;
  unit: InfraCheckUnit;
  currency: string;
  status: InfraCheckStatus;
  detail: string;
  refs: InfraCellRef[];
}

export interface InfraPeriodSchedule {
  sheet: string;
  period: string;
  currency: string;
  monthsInPeriod: number;
  moneyTol: number;
  subSector: "AIRPORT" | "TOLL_ROAD" | "PORT" | "MIXED_INFRA";
  // Airport Traffic & Yields
  passengersPax?: number;
  aeroRevPerPax?: number;
  aeroRevenue?: number;
  commercialRevPerPax?: number;
  commercialRevenue?: number;
  nonAeroSharePct?: number;
  // Toll Road Traffic & Rates
  tollTraffic?: number;
  avgTollRate?: number;
  tollRevenue?: number;
  // Container Port Throughput & Yields
  portTeus?: number;
  portRevPerTeu?: number;
  portRevenue?: number;
  // Other / IFRIC 12 Construction & Total Concession Revenue
  otherConcessionRev?: number;
  ifric12ConstructionRev?: number;
  ifric12ConstructionCost?: number;
  ifric12ConstructionMargin?: number;
  totalRevenue?: number;
  // OpEx, Concession Fees, EBITDA & EBIT
  opexExclDa?: number;
  opexRatioPct?: number;
  concessionFees?: number;
  concessionFeeRatePct?: number;
  ebitda?: number;
  ebitdaMarginPct?: number;
  daAmortization?: number;
  ebit?: number;
  // CapEx, FCF/FCAD, Distributions & Project DSCR
  maintenanceCapex?: number;
  expansionCapex?: number;
  totalCapex?: number;
  ocf?: number;
  fcfFcad?: number;
  distributionsPaid?: number;
  distCoverageX?: number;
  cfads?: number;
  cashTaxes?: number;
  debtService?: number;
  dscrX?: number;
  // Leverage & Remaining Concession Life
  totalDebt?: number;
  unrestrictedCash?: number;
  netDebt?: number;
  netLeverageX?: number;
  concessionLifeYrs?: number;
}

export interface InfraAuditMetrics {
  periodsAnalyzed: number;
  sheetsDetected: number;
  latestPeriod?: string;
  latestCurrency: string;
  latestSubSector?: "AIRPORT" | "TOLL_ROAD" | "PORT" | "MIXED_INFRA";
  latestPassengersPax?: number;
  latestTollTraffic?: number;
  latestPortTeus?: number;
  latestTotalRevenue?: number;
  latestEbitda?: number;
  latestEbitdaMarginPct?: number;
  latestDscrX?: number;
  latestDistCoverageX?: number;
  latestNetDebt?: number;
  latestNetLeverageX?: number;
  latestConcessionLifeYrs?: number;
}

export interface InfraAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "NOT_DETECTED";
  detectedSheets: string[];
  schedule: InfraPeriodSchedule[];
  checks: InfraAuditCheck[];
  metrics: InfraAuditMetrics;
  passCount: number;
  warningCount: number;
  failCount: number;
  warnings: string[];
}

export interface InfraAuditOptions {
  xlsxModel?: XlsxWorkbookModel;
  pdfModel?: PdfExtractionResult;
  sourceName?: string;
  materiality?: number;
  currency?: string;
}

type InfraAccountKey =
  | "PASSENGERS_PAX"
  | "AERO_REV_PER_PAX"
  | "AERO_REVENUE"
  | "COMMERCIAL_REV_PER_PAX"
  | "COMMERCIAL_REVENUE"
  | "NON_AERO_SHARE_PCT"
  | "TOLL_TRAFFIC"
  | "AVG_TOLL_RATE"
  | "TOLL_REVENUE"
  | "PORT_TEUS"
  | "PORT_REV_PER_TEU"
  | "PORT_REVENUE"
  | "OTHER_CONCESSION_REV"
  | "IFRIC12_CONST_REV"
  | "IFRIC12_CONST_COST"
  | "IFRIC12_CONST_MARGIN"
  | "TOTAL_REVENUE"
  | "OPEX_EXCL_DA"
  | "OPEX_RATIO_PCT"
  | "CONCESSION_FEES"
  | "CONCESSION_FEE_RATE_PCT"
  | "EBITDA"
  | "EBITDA_MARGIN_PCT"
  | "DA_AMORTIZATION"
  | "EBIT"
  | "MAINTENANCE_CAPEX"
  | "EXPANSION_CAPEX"
  | "TOTAL_CAPEX"
  | "OCF"
  | "FCF_FCAD"
  | "DISTRIBUTIONS_PAID"
  | "DIST_COVERAGE_X"
  | "CFADS"
  | "CASH_TAXES"
  | "DEBT_SERVICE"
  | "DSCR_X"
  | "TOTAL_DEBT"
  | "UNRESTRICTED_CASH"
  | "NET_DEBT"
  | "NET_LEVERAGE_X"
  | "CONCESSION_LIFE_YRS";

interface InfraLineClassification {
  key: InfraAccountKey;
  priority: number;
  additive?: boolean;
}

interface PeriodColumn {
  col: number;
  label: string;
  monthsInPeriod: number;
  colCurrency?: string;
  colMoneyScale?: number;
}

interface CellNumericEntry {
  value: number;
  rawValue: number;
  unitScale: number;
  ccy: string;
  ref: InfraCellRef;
  priority: number;
  isPercentFmt: boolean;
  isRawPercentText: boolean;
  isDailyTraffic?: boolean;
  extraRefs?: InfraCellRef[];
  sourceValues?: number[];
}

function colToLetter(col: number): string {
  let c = col;
  let out = "";
  while (c > 0) {
    const r = (c - 1) % 26;
    out = String.fromCharCode(65 + r) + out;
    c = Math.floor((c - 1) / 26);
  }
  return out;
}

function ccySymbol(ccy: string): string {
  switch (ccy.toUpperCase()) {
    case "EUR": return "€";
    case "GBP": return "£";
    case "JPY": return "¥";
    case "CHF": return "CHF ";
    case "AUD": return "A$";
    case "NZD": return "NZ$";
    case "CAD": return "C$";
    case "MXN": return "MX$";
    case "BRL": return "R$";
    case "INR": return "₹";
    case "SGD": return "S$";
    case "HKD": return "HK$";
    case "CNY": return "CN¥";
    case "MIXED": return "MIXED ";
    default: return "$";
  }
}

export function formatInfraMoney(val: number, ccy = "USD"): string {
  const sym = ccySymbol(ccy);
  const abs = Math.abs(val);
  const sign = val < 0 ? "-" : "";
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(1)}K`;
  return `${sign}${sym}${abs.toFixed(2)}`;
}

function detectCurrencyFromText(text: string): string | undefined {
  if (!text) return undefined;
  const s = text.trim();
  if (/\bEUR\b|€|\beuros?\b/i.test(s)) return "EUR";
  if (/\bGBP\b|£|\bpounds?\b/i.test(s)) return "GBP";
  if (/\bCHF\b/i.test(s)) return "CHF";
  if (/\bAUD\b|\bAU?\$/i.test(s)) return "AUD";
  if (/\bNZD\b|\bNZ\$/i.test(s)) return "NZD";
  if (/\bCAD\b|\bCA?\$/i.test(s)) return "CAD";
  if (/\bMXN\b|\bMX\$/i.test(s)) return "MXN";
  if (/\bBRL\b|\bR\$/i.test(s)) return "BRL";
  if (/\bSGD\b|\bS\$/i.test(s)) return "SGD";
  if (/\bHKD\b|\bHK\$/i.test(s)) return "HKD";
  if (/\bINR\b|₹/i.test(s)) return "INR";
  if (/\bKRW\b|₩/i.test(s)) return "KRW";
  if (/\bJPY\b|\bCNY\b|\bRMB\b|CN¥|¥/i.test(s)) return /\bCNY\b|\bRMB\b|CN¥/i.test(s) ? "CNY" : "JPY";
  if (/\bUSD\b|\bUS\$|\$|dollars?/i.test(s)) return "USD";
  return undefined;
}

function detectCurrencyFromNumFmt(fmt: string | undefined): string | undefined {
  if (!fmt) return undefined;
  if (/€|\[\$€|EUR/i.test(fmt)) return "EUR";
  if (/£|\[\$£|GBP/i.test(fmt)) return "GBP";
  if (/\[\$AU?\$|AUD/i.test(fmt)) return "AUD";
  if (/\[\$NZ\$|NZD/i.test(fmt)) return "NZD";
  if (/\[\$CA?\$|CAD/i.test(fmt)) return "CAD";
  if (/\[\$MX\$|MXN/i.test(fmt)) return "MXN";
  if (/\[\$R\$|BRL/i.test(fmt)) return "BRL";
  if (/\[\$S\$|SGD/i.test(fmt)) return "SGD";
  if (/\[\$HK\$|HKD/i.test(fmt)) return "HKD";
  if (/₩|KRW/i.test(fmt)) return "KRW";
  if (/CHF/i.test(fmt)) return "CHF";
  if (/₹|INR/i.test(fmt)) return "INR";
  if (/¥|JPY|CNY/i.test(fmt)) return /CNY/i.test(fmt) ? "CNY" : "JPY";
  if (/\$|USD/i.test(fmt)) return "USD";
  return undefined;
}

function detectMoneyScaleFromText(text: string): number | undefined {
  if (!text) return undefined;
  const s = text.replace(/\u00A0/g, " ");
  // Exclude per-unit/rate/volume parentheticals from triggering money scale!
  const cleaned = s.replace(/\(\s*(?:[^)]*(?:per\s+(?:pax|passenger|trip|vehicle|km|teu)|\/\s*(?:pax|passenger|trip|vehicle|km|teu)|pax|passengers?|teus?|vkt|vehicles?|trips?|transactions?|years?|yrs?)\b[^)]*)\)/gi, " ");
  if (/\b(?:in\s+)?trillions?\b|\(\s*(?:[$€£¥₹₩]|USD|EUR|GBP|AUD|NZD|CAD|CHF|MXN|BRL|SGD|HKD|INR|KRW|AU?\$|NZ\$|CA?\$)?\s*(?:T|Tn)\s*\)/i.test(cleaned)) return 1e12;
  if (/\b(?:in\s+)?billions?\b|\(\s*(?:[$€£¥₹₩]|USD|EUR|GBP|AUD|NZD|CAD|CHF|MXN|BRL|SGD|HKD|INR|KRW|AU?\$|NZ\$|CA?\$)?\s*(?:B|Bn)\s*\)/i.test(cleaned)) return 1e9;
  // RT94-08: Indian crore (1e7) and lakh (1e5) for Adani Ports & Indian infra concessions
  if (/\b(?:in\s+)?crores?\b|\(\s*(?:₹|INR|Rs\.?)?\s*(?:crores?|cr\.?)\s*\)/i.test(cleaned)) return 1e7;
  if (/\b(?:in\s+)?millions?\b|\(\s*(?:[$€£¥₹₩]|USD|EUR|GBP|AUD|NZD|CAD|CHF|MXN|BRL|SGD|HKD|INR|KRW|AU?\$|NZ\$|CA?\$)?\s*(?:M|MM|Mn)\s*\)/i.test(cleaned)) return 1e6;
  if (/\b(?:in\s+)?lakhs?\b|\(\s*(?:₹|INR|Rs\.?)?\s*lakhs?\s*\)/i.test(cleaned)) return 1e5;
  if (/\b(?:in\s+)?thousands?\b|\(\s*(?:[$€£¥₹₩]|USD|EUR|GBP|AUD|NZD|CAD|CHF|MXN|BRL|SGD|HKD|INR|KRW|AU?\$|NZ\$|CA?\$)?\s*(?:K|'000s?|000s?)\s*\)/i.test(cleaned)) return 1e3;
  if (/\b(?:actuals?|exact|unscaled)\b/i.test(cleaned)) return 1;
  return undefined;
}

function detectVolumeScaleFromText(text: string): number | undefined {
  if (!text) return undefined;
  const s = text.replace(/\u00A0/g, " ");
  if (/\(\s*(?:in\s+)?(?:M|MM|Mn|millions?)\s*(?:pax|passengers?|teus?|vkt|vehicles?|trips?|transactions?)?\s*\)|\b(?:millions?\s+of\s+(?:pax|passengers?|teus?|vkt|vehicles?|trips?|transactions?)|in\s+millions?\s+(?:pax|passengers?|teus?|vkt|vehicles?|trips?|transactions?))\b/i.test(s)) return 1e6;
  if (/\(\s*(?:in\s+)?(?:K|'000s?|000s?|thousands?)\s*(?:pax|passengers?|teus?|vkt|vehicles?|trips?|transactions?)?\s*\)|\b(?:thousands?\s+of\s+(?:pax|passengers?|teus?|vkt|vehicles?|trips?|transactions?)|in\s+thousands?\s+(?:pax|passengers?|teus?|vkt|vehicles?|trips?|transactions?))\b/i.test(s)) return 1e3;
  if (/\(\s*(?:actuals?|exact|units?)\s*\)/i.test(s)) return 1;
  return undefined;
}

function parseNumericToken(raw: string, isEuLocale: boolean): { value: number; isPct: boolean; ccy?: string } | null {
  const s0 = raw.replace(/\u00A0/g, " ").trim();
  if (!s0 || /^[-–—]+$/.test(s0) || /^(?:n\/a|na|nm|n\.m\.|tbd|#(?:ref|div\/0|value|name|n\/a|num)!?)$/i.test(s0)) return null;
  const ccy = detectCurrencyFromText(s0);
  const isPct = /%$/.test(s0);
  let neg = false;
  let body = s0;
  if (/^\(.*\)$/.test(body)) {
    neg = true;
    body = body.slice(1, -1).trim();
  }
  body = body
    .replace(/%$/, "")
    .replace(/(?:US|HK|NZ|MX|AU|CA|A|C|R|S)\$|CN¥|[$€£¥₹₩]/g, "")
    .replace(/\b(?:USD|EUR|GBP|CHF|AUD|NZD|CAD|MXN|BRL|SGD|HKD|INR|KRW|JPY|CNY|RMB|x|yrs?|years?)\b/gi, "")
    .trim();
  if (body.startsWith("-")) {
    neg = !neg;
    body = body.slice(1).trim();
  } else if (body.startsWith("+")) {
    body = body.slice(1).trim();
  }
  if (!body || !/^\d[\d.,\s']*$/.test(body)) return null;

  let compact = body.replace(/[\s']/g, "");
  let numStr: string;
  if (/^\d{1,3}(?:,\d{3}){2,}(?:\.\d+)?$/.test(compact) || /^\d{1,3}(?:,\d{3})+\.\d+$/.test(compact)) {
    // Unambiguous US thousands grouping (multi-comma or comma+dot)
    numStr = compact.replace(/,/g, "");
  } else if (/^\d{1,3}(?:\.\d{3})+(?:,\d+)?$/.test(compact)) {
    // Unambiguous EU dot-thousands + optional comma-decimal
    numStr = compact.replace(/\./g, "").replace(",", ".");
  } else if (isEuLocale && /^\d+,\d+$/.test(compact)) {
    // EU locale single-comma decimal (including 3-decimal e.g. 21,450 -> 21.45)
    numStr = compact.replace(",", ".");
  } else if (/^\d{1,3},\d{3}$/.test(compact)) {
    // US single-comma thousands
    numStr = compact.replace(/,/g, "");
  } else if (/^\d+,\d{1,2}$/.test(compact)) {
    // Unambiguous EU 1-2 decimal comma
    numStr = compact.replace(",", ".");
  } else if (/^\d+(?:\.\d+)?$/.test(compact)) {
    numStr = compact;
  } else {
    return null;
  }

  const parsed = Number(numStr);
  if (!Number.isFinite(parsed)) return null;
  return { value: neg ? -parsed : parsed, isPct, ccy };
}

function parsePeriodHeader(raw: string): { label: string; months: number; ccy?: string; scale?: number } | null {
  const s = raw.replace(/\u00A0/g, " ").replace(/\s+/g, " ").trim();
  if (!s || s.length > 64) return null;
  if (/^(?:metric|line\s*item|description|item|account|category|segment|notes?|ref|unit|units|driver|kpi|subtotal|total|variance|change|diff|yoy|qoq|bps|%?\s*chg)$/i.test(s)) {
    return null;
  }
  const ccy = detectCurrencyFromText(s);
  const scale = detectMoneyScaleFromText(s);
  // Quarter
  if (/\b(?:Q[1-4]|[1-4]Q)\s*[-'’/]?\s*(?:19|20)?\d{2}\b|\b(?:19|20)\d{2}\s*[-/]?\s*(?:Q[1-4]|[1-4]Q)\b|\b3M\s*(?:ended|FY|19|20)?\s*\d{2,4}\b/i.test(s)) {
    return { label: s, months: 3, ccy, scale };
  }
  // Half-year
  if (/\b(?:H[12]|[12]H)\s*[-'’/]?\s*(?:19|20)?\d{2}\b|\b(?:19|20)\d{2}\s*[-/]?\s*(?:H[12]|[12]H)\b|\b6M\s*(?:ended|FY|19|20)?\s*\d{2,4}\b/i.test(s)) {
    return { label: s, months: 6, ccy, scale };
  }
  // 9M
  if (/\b9M\s*(?:ended|FY|19|20)?\s*\d{2,4}\b/i.test(s)) {
    return { label: s, months: 9, ccy, scale };
  }
  // Full year / FY / CY / LTM / TTM / Actual / Est / Forecast
  if (/\b(?:FY|CY|LTM|TTM)\s*[-'’/]?\s*(?:19|20)?\d{2}[AEFP]?\b|\b(?:19|20)\d{2}[AEFP]?\b|\b(?:12M|Full\s*Year)\s*(?:19|20)?\d{2}\b/i.test(s)) {
    return { label: s, months: 12, ccy, scale };
  }
  // ISO date or Month YYYY (e.g. Dec 31, 2025 / 2025-12-31)
  if (/^(?:20\d{2}-\d{2}-\d{2}|(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\.?\s+\d{1,2},?\s+20\d{2})$/i.test(s)) {
    return { label: s, months: 12, ccy, scale };
  }
  return null;
}

function getCellDisplayText(cell: XlsxCellModel | undefined): string {
  if (!cell) return "";
  const v = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  if (typeof v === "string") return v.trim();
  if (typeof v === "number") return String(v);
  return "";
}

function getCellRawNumeric(
  cell: XlsxCellModel | undefined,
  isEuMoneyLocale: boolean,
  isEuPctLocale: boolean,
): { value: number; isPctFmt: boolean; isRawPctText: boolean; ccy?: string } | null {
  if (!cell) return null;
  if (cell.staleCheckStatus === "EVAL_ERROR") return null;
  const v = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
  const fmtCcy = detectCurrencyFromNumFmt(cell.numFmt);
  if (typeof v === "number" && Number.isFinite(v)) {
    return { value: v, isPctFmt: Boolean(cell.isPercentFmt), isRawPctText: false, ccy: fmtCcy };
  }
  if (typeof v === "string") {
    const isPctText = /%\s*$/.test(v.trim());
    const parsed = parseNumericToken(v, isPctText ? isEuPctLocale : isEuMoneyLocale);
    if (!parsed) return null;
    return {
      value: parsed.isPct ? parsed.value / 100 : parsed.value,
      isPctFmt: Boolean(cell.isPercentFmt),
      isRawPctText: parsed.isPct,
      ccy: parsed.ccy ?? fmtCcy,
    };
  }
  return null;
}

const CCY_TOK = "(?:US\\$|A\\$|NZ\\$|C\\$|MX\\$|R\\$|S\\$|HK\\$|CN¥|[$€£¥₹₩]|USD|EUR|GBP|CHF|AUD|NZD|CAD|MXN|BRL|SGD|HKD|INR|JPY|CNY|RMB)";

function classifyInfraLine(rawLabel: string): InfraLineClassification | null {
  const l = rawLabel.replace(/\u00A0/g, " ").replace(/\s+/g, " ").trim();
  if (!l || l.length < 2) return null;

  const isTotal = /\b(?:total|consolidated|combined|group|proportional)\b/i.test(l);
  const isNonGaap = /\b(?:pro\s+forma|constant\s+currency|underlying|normalized)\b/i.test(l);
  const prio = isNonGaap ? 1 : isTotal ? 3 : 2;
  const hasPctMarker = /%|\b(?:margin|ratio|rate|share|mix|pct|percent|percentage)\b/i.test(l);
  const hasMoneyScaleMarker = new RegExp(
    `\\(\\s*(?:in\\s+)?(?:${CCY_TOK},?\\s*(?:in\\s+)?(?:trillions?|billions?|millions?|thousands?|tn|bn|mm|mn|[TBMK])|trillions?|billions?|millions?|thousands?|tn|bn|mm|mn|[TBMK])\\s*\\)|\\b(?:in\\s+${CCY_TOK}\\s*(?:trillions?|billions?|millions?|thousands?))\\b`,
    "i",
  ).test(l);
  const hasPerUnitMarker = /\/\s*(?:pax|passenger|trip|vehicle|vkt|km|teu)\b|\bper\s+(?:pax|passenger|trip|vehicle|vkt|km|teu)\b/i.test(l);

  const lClean = l
    .replace(
      /\(\s*(?:(?:(?<![A-Za-z])(?:US|HK|NZ|MX|C|A|R|S)\$|CN¥|[$€£¥₹₩]|USD|EUR|GBP|CHF|AUD|NZD|CAD|MXN|BRL|SGD|HKD|INR|JPY|CNY|RMB),?\s*(?:in\s+(?:trillions?|billions?|millions?|thousands?|actuals?)|'?000s?|tn|bn|mm|mn|[TBMK])?|(?:in\s+)?(?:trillions?|billions?|millions?|thousands?|tn|bn|mm|mn|'?000s?|actuals?|exact|unscaled|gaap|non[- ]gaap|ifrs|ifric\s*12|%|x|yrs?|years?|pax|passengers?|teus?|vkt|vehicles?|trips?|transactions?|M|MM|Mn|B|T|K)(?:\s+(?:pax|passengers?|teus?|vkt|vehicles?|trips?|transactions?))?)\s*\)/gi,
      " ",
    )
    .replace(/\s+/g, " ")
    .trim();

  const isMemoOrSubItem = /\b(?:of\s+which|including|incl\.?|memo|footnote|note\s+\d+)\b/i.test(lClean);
  if (isMemoOrSubItem && /\b(?:memo|footnote|note\s+\d+)\b/i.test(lClean)) return null;
  if (/\b(?:yoy|qoq|change\s*\(\s*bps\s*\)|chg\s*\(\s*bps\s*\)|growth\s*%|%\s*change|variance)\b/i.test(l)) return null;

  // 1. Unit Rates & Per-PAX / Per-Trip / Per-TEU Yields (BEFORE revenue & volume!)
  if (hasPerUnitMarker || /\b(?:aeronautical\s+(?:yield|revenue\s+per\s+(?:pax|passenger))|aero\s+(?:yield|rev(?:enue)?\s*\/\s*pax))\b/i.test(lClean)) {
    if (/\b(?:aero(?:nautical)?|aviation|landing|passenger\s+fee)\b/i.test(lClean)) {
      return { key: "AERO_REV_PER_PAX", priority: prio };
    }
    if (/\b(?:commercial|non[- ]?aero(?:nautical)?|retail|duty[- ]?free|concession\s+spend|spend)\b/i.test(lClean)) {
      return { key: "COMMERCIAL_REV_PER_PAX", priority: prio };
    }
    if (/\b(?:toll|tariff|motorway|highway|road|trip|vkt|km|vehicle)\b/i.test(lClean)) {
      return { key: "AVG_TOLL_RATE", priority: prio };
    }
    if (/\b(?:port|terminal|container|teu|throughput|handling)\b/i.test(lClean)) {
      return { key: "PORT_REV_PER_TEU", priority: prio };
    }
  }
  // RT94-01: Do NOT guard AVG_TOLL_RATE with hasPctMarker (which contains \brate\b)!
  const hasStrictPctMarker = /%|\b(?:pct|percent|percentage)\b/i.test(l);
  if (/\b(?:average|avg\.?|blended|effective)\s+(?:toll(?:\s+rate|\s+tariff)?|tariff\s+per\s+(?:trip|vehicle|km))\b/i.test(lClean) && !hasStrictPctMarker && !/\b(?:growth|change|margin|ratio)\b/i.test(lClean)) {
    return { key: "AVG_TOLL_RATE", priority: prio };
  }

  // 2. Ratios, Margins, Coverage & Multiples (BEFORE monetary rows!)
  if (/\b(?:non[- ]?aero(?:nautical)?|commercial)\s+(?:revenue\s+)?(?:share|mix|%)\b/i.test(lClean) && !hasMoneyScaleMarker) {
    return { key: "NON_AERO_SHARE_PCT", priority: prio };
  }
  if (/\b(?:concession|royalty|canon|grantor)\s+fee\s+(?:rate|ratio|%|as\s+%\s+of\s+rev)\b/i.test(lClean) && !hasMoneyScaleMarker) {
    return { key: "CONCESSION_FEE_RATE_PCT", priority: prio };
  }
  if (/\b(?:operating\s+expense|opex)\s+(?:ratio|%|margin|as\s+%\s+of\s+rev)\b/i.test(lClean) && !hasMoneyScaleMarker) {
    return { key: "OPEX_RATIO_PCT", priority: prio };
  }
  if (/\b(?:(?:concession|proportional|adjusted|adj\.?|operating)?\s*ebitda\s+margin)\b/i.test(lClean) && !hasMoneyScaleMarker) {
    return { key: "EBITDA_MARGIN_PCT", priority: prio };
  }
  if (/\b(?:distribution|dividend)\s+coverage(?:\s+ratio)?\b/i.test(lClean) && !hasMoneyScaleMarker && !hasStrictPctMarker) {
    return { key: "DIST_COVERAGE_X", priority: prio };
  }
  if (/\b(?:(?:project\s+|concession\s+|consolidated\s+)?dscr|debt\s+service\s+coverage(?:\s+ratio)?)\b/i.test(lClean) && !hasMoneyScaleMarker && !hasStrictPctMarker) {
    return { key: "DSCR_X", priority: prio };
  }
  if (/\b(?:net\s+(?:debt\s*(?:\/|to)\s*(?:adj\.?\s*|proportional\s*|concession\s*)?ebitda|leverage(?:\s+ratio)?))\b/i.test(lClean) && !hasMoneyScaleMarker && !hasStrictPctMarker) {
    return { key: "NET_LEVERAGE_X", priority: prio };
  }

  // 3. Remaining Weighted-Average Concession Life (Years)
  if (/\b(?:(?:remaining|weighted[- ]average|wtd\.?\s*avg\.?|average)\s+concession\s+(?:life|term|duration|maturity)|concession\s+life\s+remaining)\b/i.test(lClean) && !hasMoneyScaleMarker && !hasPctMarker) {
    return { key: "CONCESSION_LIFE_YRS", priority: prio };
  }

  // 4. Physical Traffic / Volume Metrics (PAX, Toll Traffic / VKT, Container Port TEUs)
  if (!hasPctMarker && !hasPerUnitMarker && !/\b(?:revenues?|sales|income|fees?|charges?|cost|expense|capex)\b/i.test(lClean)) {
    if (/\b(?:(?:total\s+|terminal\s+|commercial\s+|airport\s+)?passengers?(?:\s+traffic|\s+volume|\s+handled)?|\bpax\b|passenger\s+movements?)\b/i.test(lClean)) {
      return { key: "PASSENGERS_PAX", priority: prio };
    }
    if (/\b(?:toll\s+(?:traffic|transactions?|volume|trips?)|average\s+daily\s+traffic|\badt\b|annual\s+(?:toll\s+)?(?:transactions?|trips?)|vehicle[- ]?kilomet(?:er|re)s?(?:\s+traveled)?|\bvkt\b|toll\s+road\s+vehicles?)\b/i.test(lClean)) {
      return { key: "TOLL_TRAFFIC", priority: prio };
    }
    if (/\b(?:(?:container\s+|port\s+|terminal\s+)?(?:throughput|volume)\s*(?:\(\s*teus?\s*\))?|\bteus?\b(?:\s+handled)?|twenty[- ]foot\s+equivalent)\b/i.test(lClean)) {
      return { key: "PORT_TEUS", priority: prio };
    }
  }

  // 5. IFRIC 12 Construction Revenue / Costs / Margin (BEFORE standard revenues & opex!)
  if (!isMemoOrSubItem && !hasPctMarker && /\b(?:ifric\s*12|service\s+concession)\b/i.test(lClean)) {
    if (/\b(?:construction\s+margin|net\s+construction)\b/i.test(lClean)) return { key: "IFRIC12_CONST_MARGIN", priority: prio };
    if (/\b(?:construction\s+(?:costs?|expenses?))\b/i.test(lClean)) return { key: "IFRIC12_CONST_COST", priority: prio };
    if (/\b(?:construction\s+revenues?)\b/i.test(lClean)) return { key: "IFRIC12_CONST_REV", priority: prio };
  }
  if (!isMemoOrSubItem && !hasPctMarker && /\bconstruction\s+revenues?\s*\(\s*ifric\s*12\s*\)/i.test(l)) {
    return { key: "IFRIC12_CONST_REV", priority: prio };
  }
  if (!isMemoOrSubItem && !hasPctMarker && /\bconstruction\s+(?:costs?|expenses?)\s*\(\s*ifric\s*12\s*\)/i.test(l)) {
    return { key: "IFRIC12_CONST_COST", priority: prio };
  }

  // 6. Revenue Components & Total Concession / Operating Revenue
  const isNonRevGuard = /\b(?:cost|expense|margin|ratio|ebitda|ebit|capex|cash\s+flow|debt|tax|interest|amortization|depreciation|payable|receivable|dividend|distribution|per\s+(?:pax|passenger|trip|teu|km))\b/i.test(lClean);
  if (!isMemoOrSubItem && !hasPctMarker && !isNonRevGuard) {
    if (
      /^(?:total\s+)?(?:operating|concession|proportional|consolidated|net)?\s*revenues?(?:\s+excl\.?\s*ifric\s*12|\s+excluding\s+construction)?$/i.test(lClean) ||
      /\b(?:total\s+(?:operating|concession|proportional|consolidated|airport|toll\s+road|port)\s+revenues?|total\s+revenues?\s+excluding\s+(?:ifric\s*12|construction))\b/i.test(lClean)
    ) {
      const exclConst = /\b(?:excl|excluding)\b/i.test(l);
      return { key: "TOTAL_REVENUE", priority: exclConst ? 4 : isTotal ? 3 : 2 };
    }
    // RT94-03: Verbatim IFRS labels — Aena "Airport charges", Groupe ADP "Retail and services", "Non-aviation revenue"
    if (/\b(?:(?:aeronautical|aviation|landing\s+(?:and|&)\s+passenger)\s+(?:revenues?|fees?|charges?|income)|airport\s+charges?)\b/i.test(lClean)) {
      return { key: "AERO_REVENUE", priority: prio, additive: !isTotal };
    }
    if (/\b(?:(?:commercial|non[- ]?aeronautical|non[- ]?aviation|retail(?:\s+(?:and|&)\s+(?:duty[- ]?free|services?))?|duty[- ]?free|parking\s+(?:and|&)\s+commercial)\s+(?:revenues?|income|fees?)|^retail\s+(?:and|&)\s+services?$)\b/i.test(lClean)) {
      return { key: "COMMERCIAL_REVENUE", priority: prio, additive: !isTotal };
    }
    if (/\b(?:(?:proportional\s+|motorway\s+|highway\s+)?toll\s+(?:revenues?|receipts?|income))\b/i.test(lClean)) {
      return { key: "TOLL_REVENUE", priority: prio, additive: !isTotal };
    }
    if (/\b(?:(?:container\s+)?(?:port|terminal|stevedoring|marine\s+terminal|cargo\s+handling)\s+(?:revenues?|income|fees?))\b/i.test(lClean)) {
      return { key: "PORT_REVENUE", priority: prio, additive: !isTotal };
    }
    if (/\b(?:(?:real\s+estate|international|ancillary|other\s+(?:concession|operating|infrastructure|airport|toll|port)?)\s+(?:revenues?|income))\b/i.test(lClean)) {
      return { key: "OTHER_CONCESSION_REV", priority: prio, additive: !isTotal };
    }
  }

  // 7. Concession Fees, Operating Expenses, EBITDA, D&A & EBIT
  if (!isMemoOrSubItem && !hasPctMarker && /\b(?:concession\s+(?:fees?|royalties|payments?|canon)|government\s+(?:concession\s+)?(?:fees?|royalties)|grantor\s+fees?)\b/i.test(lClean) && !/\b(?:asset|intangible|liabilit|payable|amortization|life|term)\b/i.test(l)) {
    return { key: "CONCESSION_FEES", priority: prio, additive: !isTotal };
  }
  if (!isMemoOrSubItem && !hasPctMarker && /\b(?:operating\s+(?:expenses?|costs?)(?:\s+excl\.?\s*d&a)?|opex|staff\s+(?:and|&)\s+operating\s+costs?|road\s+operating\s+costs?|terminal\s+operating\s+costs?|maintenance\s+(?:and|&)\s+operating\s+expenses?)\b/i.test(lClean) && !/\b(?:ratio|%|margin|income|profit|cash\s+flow|capex|construction)\b/i.test(l)) {
    const isTotalOpex = isTotal || /^(?:operating\s+(?:expenses?|costs?)|opex)$/i.test(lClean);
    return { key: "OPEX_EXCL_DA", priority: isTotalOpex ? 3 : 2, additive: !isTotalOpex };
  }
  if (!isMemoOrSubItem && !hasPctMarker && /\b(?:depreciation(?:\s+(?:and|&)\s+amortization)?|concession\s+amortization|amortization\s+of\s+(?:concession|intangible)\s+(?:assets?|rights?)|\bd&a\b)\b/i.test(lClean) && !/\b(?:accumulated|ebitda)\b/i.test(l)) {
    const isCombinedDa = /\b(?:depreciation\s+(?:and|&)\s+amortization|\bd&a\b)\b/i.test(lClean);
    return { key: "DA_AMORTIZATION", priority: isCombinedDa || isTotal ? 3 : 2, additive: !isCombinedDa && !isTotal };
  }
  if (!isMemoOrSubItem && !hasPctMarker && /\b(?:(?:concession|proportional|adjusted|adj\.?|consolidated|operating)?\s*ebitda)\b/i.test(lClean) && !/\b(?:margin|leverage|debt|multiple|ratio|coverage)\b/i.test(l)) {
    const isPropOrAdj = /\b(?:proportional|concession|adjusted|adj\.?)\b/i.test(lClean);
    return { key: "EBITDA", priority: isNonGaap ? 1 : isPropOrAdj ? 4 : prio };
  }
  if (!isMemoOrSubItem && !hasPctMarker && /\b(?:(?:consolidated\s+|operating\s+)?(?:operating\s+(?:income|profit)|income\s+from\s+operations)|\bebit\b)\b/i.test(lClean) && !/\b(?:margin|ebitda|cash\s+flow|activities|non[- ]operating)\b/i.test(l)) {
    return { key: "EBIT", priority: isNonGaap ? 1 : prio };
  }

  // 8. CapEx Split (Maintenance / Lifecycle vs Expansion / Growth vs Total), OCF, FCF/FCAD, Distributions, CFADS & Debt Service
  if (!isMemoOrSubItem && !hasPctMarker) {
    if (/\b(?:(?:maintenance|lifecycle|sustaining|replacement|major\s+maintenance)\s+(?:capex|capital\s+expenditures?))\b/i.test(lClean)) {
      return { key: "MAINTENANCE_CAPEX", priority: prio, additive: !isTotal };
    }
    if (/\b(?:(?:expansion|growth|development|capacity)\s+(?:capex|capital\s+expenditures?))\b/i.test(lClean)) {
      return { key: "EXPANSION_CAPEX", priority: prio, additive: !isTotal };
    }
    if (/\b(?:(?:total\s+)?(?:capex|capital\s+expenditures?))\b/i.test(lClean) && !/\b(?:maintenance|lifecycle|expansion|growth|intensity|%)\b/i.test(lClean)) {
      return { key: "TOTAL_CAPEX", priority: isTotal ? 3 : 2 };
    }
    if (/\b(?:cfads|cash\s+flow\s+available\s+for\s+debt\s+service)\b/i.test(lClean)) {
      return { key: "CFADS", priority: prio };
    }
    if (/\b(?:cash\s+(?:income\s+)?taxes?(?:\s+paid)?|income\s+taxes?\s+paid)\b/i.test(lClean)) {
      return { key: "CASH_TAXES", priority: prio };
    }
    if (/\b(?:(?:total\s+|scheduled\s+|project\s+)?debt\s+service(?:\s*\(interest\s*\+\s*principal\))?)\b/i.test(lClean) && !/\b(?:coverage|dscr|ratio|available)\b/i.test(l)) {
      return { key: "DEBT_SERVICE", priority: prio };
    }
    if (/\b(?:operating\s+cash\s+flow|(?:net\s+)?cash\s+(?:provided\s+by|generated\s+(?:by|from)|from)\s+(?:operating\s+activities|operations)|\bocf\b)\b/i.test(lClean) && !/\b(?:change\s+in|working\s+capital|before\s+changes)\b/i.test(l)) {
      return { key: "OCF", priority: prio };
    }
    if (/\b(?:free\s+cash(?:\s+flow|\s+available\s+for\s+distribution)?|\bfcf\b|\bfcad\b|distributable\s+cash\s+flow)\b/i.test(lClean) && !/\b(?:margin|conversion|yield|coverage)\b/i.test(l)) {
      return { key: "FCF_FCAD", priority: prio };
    }
    if (/\b(?:distributions?\s+paid|dividends?\s+(?:and\s+distributions?\s+)?paid|cash\s+(?:distributions?|dividends?)\s+paid|total\s+distributions?)\b/i.test(lClean) && !/\b(?:coverage|per\s+share|yield|ratio)\b/i.test(l)) {
      return { key: "DISTRIBUTIONS_PAID", priority: prio };
    }
  }

  // 9. Project / Proportional Debt, Unrestricted Cash & Net Debt (RT94-03: includes IFRS "Net financial debt"!)
  if (!isMemoOrSubItem && !hasPctMarker) {
    if (/\b(?:(?:proportional\s+|project\s+|consolidated\s+)?net\s+(?:financial\s+)?debt)\b/i.test(lClean) && !/\b(?:ebitda|leverage|ratio)\b/i.test(l)) {
      return { key: "NET_DEBT", priority: prio };
    }
    if (
      /\b(?:(?:total|gross|proportional|project|consolidated)\s+(?:debt|borrowings)|short[- ]term\s+(?:debt|borrowings)|current\s+portion\s+of\s+long[- ]term\s+debt|long[- ]term\s+(?:debt|borrowings)|project\s+finance\s+debt|concession\s+debt)\b/i.test(lClean) &&
      !/\b(?:ebitda|leverage|service|issuance|repayment|net\s+debt)\b/i.test(l)
    ) {
      const isTotalDebt = /\b(?:total|gross|proportional|project|consolidated)\s+(?:debt|borrowings)\b/i.test(lClean);
      return { key: "TOTAL_DEBT", priority: isTotalDebt ? 3 : 2, additive: !isTotalDebt };
    }
    if (/\b(?:(?:unrestricted\s+|corporate\s+|total\s+)?cash(?:\s+(?:and|&)\s+cash\s+equivalents?)?|cash\s+(?:and|&)\s+short[- ]term\s+investments?)\b/i.test(lClean) && !/\b(?:flow|restricted|dsra|reserve\s+account|paid|taxes|interest|provided|used|from\s+operating)\b/i.test(l)) {
      return { key: "UNRESTRICTED_CASH", priority: prio };
    }
  }

  return null;
}

const MONEY_KEYS = new Set<InfraAccountKey>([
  "AERO_REVENUE",
  "COMMERCIAL_REVENUE",
  "TOLL_REVENUE",
  "PORT_REVENUE",
  "OTHER_CONCESSION_REV",
  "IFRIC12_CONST_REV",
  "IFRIC12_CONST_COST",
  "IFRIC12_CONST_MARGIN",
  "TOTAL_REVENUE",
  "OPEX_EXCL_DA",
  "CONCESSION_FEES",
  "EBITDA",
  "DA_AMORTIZATION",
  "EBIT",
  "MAINTENANCE_CAPEX",
  "EXPANSION_CAPEX",
  "TOTAL_CAPEX",
  "OCF",
  "FCF_FCAD",
  "DISTRIBUTIONS_PAID",
  "CFADS",
  "CASH_TAXES",
  "DEBT_SERVICE",
  "TOTAL_DEBT",
  "UNRESTRICTED_CASH",
  "NET_DEBT",
]);

const VOLUME_KEYS = new Set<InfraAccountKey>(["PASSENGERS_PAX", "TOLL_TRAFFIC", "PORT_TEUS"]);

const RATE_KEYS = new Set<InfraAccountKey>([
  "AERO_REV_PER_PAX",
  "COMMERCIAL_REV_PER_PAX",
  "AVG_TOLL_RATE",
  "PORT_REV_PER_TEU",
]);

const PCT_KEYS = new Set<InfraAccountKey>([
  "NON_AERO_SHARE_PCT",
  "OPEX_RATIO_PCT",
  "CONCESSION_FEE_RATE_PCT",
  "EBITDA_MARGIN_PCT",
]);

const SIGNATURE_INFRA_KEYS = new Set<InfraAccountKey>([
  "PASSENGERS_PAX",
  "AERO_REV_PER_PAX",
  "AERO_REVENUE",
  "COMMERCIAL_REV_PER_PAX",
  "COMMERCIAL_REVENUE",
  "NON_AERO_SHARE_PCT",
  "TOLL_TRAFFIC",
  "AVG_TOLL_RATE",
  "TOLL_REVENUE",
  "PORT_TEUS",
  "PORT_REV_PER_TEU",
  "PORT_REVENUE",
  "CONCESSION_FEES",
  "CONCESSION_FEE_RATE_PCT",
  "CONCESSION_LIFE_YRS",
  "IFRIC12_CONST_REV",
  "CFADS",
  "DSCR_X",
]);

interface ClassifiedRow {
  row: number;
  label: string;
  classified: InfraLineClassification;
  rowCurrency?: string;
  rowMoneyScale?: number;
  rowVolumeScale?: number;
  isDailyTraffic?: boolean;
}

function isNonInfraSheet(sheet: XlsxSheetModel, bannerText: string, rows: ClassifiedRow[], allDataText: string): boolean {
  const combined = `${sheet.name} ${bannerText}`.toLowerCase();
  const hasExplicitBanner =
    /\b(?:aena\b|fraport\b|groupe\s+adp|\badp\b|flughafen\s+z[uü]rich|auckland\s+(?:international\s+)?airport|grupo\s+aeroportuario|\bgap\b|\basur\b|\boma\b|heathrow|gatwick|sydney\s+airport|vinci\s+(?:airports?|autoroutes?)|transurban\b|atlas\s+arteria|ferrovial\b|abertis\b|autostrade|mundys\b|brisa\b|ccr\s+s\.?a\.?|ecorodovias|aleatica|dp\s+world|ictsi\b|psa\s+international|hhla\b|adani\s+ports?|port\s+of\s+tauranga|highway\s+407|407\s+etr|toll\s+roads?|motorway\s+concession|airport\s+concession|container\s+ports?|marine\s+terminals?|transport\s+infrastructure|ifric\s*12)\b/i.test(
      combined,
    );
  const sigKeys = new Set(rows.map((r) => r.classified.key).filter((k) => SIGNATURE_INFRA_KEYS.has(k)));
  const hasExclusiveTransportKey =
    sigKeys.has("AERO_REVENUE") ||
    sigKeys.has("AERO_REV_PER_PAX") ||
    sigKeys.has("COMMERCIAL_REV_PER_PAX") ||
    sigKeys.has("TOLL_TRAFFIC") ||
    sigKeys.has("TOLL_REVENUE") ||
    sigKeys.has("AVG_TOLL_RATE") ||
    sigKeys.has("PORT_TEUS") ||
    sigKeys.has("PORT_REVENUE") ||
    sigKeys.has("PORT_REV_PER_TEU") ||
    sigKeys.has("CONCESSION_LIFE_YRS") ||
    sigKeys.has("IFRIC12_CONST_REV");

  // RT94-06: Always reject pure non-infra sector KPIs (Airlines PRASM/CASM/ASMs, Freight Rail Carloads, Liner Bunker Fuel, Banks CET1/NIM, Insurers, SaaS),
  // while allowing Heathrow/Auckland/Sydney RAB, Aena/Fraport airline-customer notes, ICTSI Maersk volume-share, and Ferrovial consolidated Book-to-Bill when explicit infra banner + exclusive transport keys are present!
  const isHardOtherSector =
    /\b(?:prasm\b|casm\b|rasm\b|available\s+seat\s+miles|\basms?\b|revenue\s+passenger\s+miles|\brpms?\b|jet\s+fuel|carloads?\b|intermodal\s+units?|union\s+pacific|csx\s+corp|norfolk\s+southern|canadian\s+national|bunker\s+fuel|vessel\s+charter|aggregates?\s+shipments?|crushed\s+stone|costs?\s+in\s+excess\s+of\s+billings?|ebitdac\b|fiduciary\s+assets?|placed\s+premiums?|contingent\s+commissions?|megawatt[- ]hours?|\bmwh\b|\bgwh\b|pue\b|critical\s+it\s+load|tenancy\s+ratio|\bffo\b|\baffo\b|same[- ]store\s+noi|cet1\b|basel\s*iii|net\s+interest\s+margin|\bnim\b|combined\s+ratio|policyholder\s+benefits?|installed\s+base|procedures?\s+performed|rate\s+per\s+contract|average\s+daily\s+volume|magic\s+number|net\s+dollar\s+retention|\bndr\b|annual\s+recurring\s+revenue|\barr\b)\b/i.test(
      allDataText,
    );
  const isSoftOtherSector =
    /\b(?:delta\s+air|united\s+airlines|american\s+airlines|ryanair|lufthansa|southwest\s+airlines|maersk\b|hapag[- ]lloyd|zim\s+integrated|matson\b|book[- ]to[- ]bill|rate\s+base|\brab\b|regulated\s+asset\s+base|regulatory\s+asset\s+base)\b/i.test(
      allDataText,
    );
  if (isHardOtherSector) return true;
  if (isSoftOtherSector && !(hasExplicitBanner && hasExclusiveTransportKey)) return true;
  if (!hasExplicitBanner && !hasExclusiveTransportKey) return true;
  if (!hasExclusiveTransportKey && sigKeys.size < 2) return true;
  return false;
}

function buildRowsGrid(sheet: XlsxSheetModel): { maxRow: number; maxCol: number; byRow: Map<number, Map<number, XlsxCellModel>> } {
  const byRow = new Map<number, Map<number, XlsxCellModel>>();
  let maxRow = 0;
  let maxCol = 0;
  for (const cell of sheet.cells.values()) {
    if (cell.row > maxRow) maxRow = cell.row;
    if (cell.col > maxCol) maxCol = cell.col;
    let rm = byRow.get(cell.row);
    if (!rm) {
      rm = new Map();
      byRow.set(cell.row, rm);
    }
    rm.set(cell.col, cell);
  }
  return { maxRow, maxCol, byRow };
}

function detectSheetLocales(byRow: Map<number, Map<number, XlsxCellModel>>, headerRow: number): { isEuMoney: boolean; isEuPct: boolean } {
  let euMoney = 0;
  let usMoney = 0;
  let euPct = 0;
  let usPct = 0;
  for (const [r, rm] of byRow.entries()) {
    if (r <= headerRow) continue;
    for (const [c, cell] of rm.entries()) {
      if (c <= 1) continue;
      const v = cell.evaluatedValue !== undefined ? cell.evaluatedValue : cell.cachedValue;
      if (typeof v !== "string") continue;
      const s = v.replace(/\u00A0/g, " ").trim();
      if (/%$/.test(s)) {
        if (/,\d+%$/.test(s)) euPct++;
        else if (/\.\d+%$/.test(s)) usPct++;
      } else {
        if (/^\(?[+-]?(?:[$€£¥₹]|USD|EUR|GBP)?\s*\d{1,3}(?:\.\d{3})+(?:,\d+)?\)?$/.test(s) || /^\(?[+-]?(?:[$€£¥₹]|USD|EUR|GBP)?\s*\d+,\d{1,2}\)?$/.test(s)) {
          euMoney++;
        } else if (/^\(?[+-]?(?:[$€£¥₹]|USD|EUR|GBP)?\s*\d{1,3}(?:,\d{3})+(?:\.\d+)?\)?$/.test(s) || /^\(?[+-]?(?:[$€£¥₹]|USD|EUR|GBP)?\s*\d+\.\d{1,2}\)?$/.test(s)) {
          usMoney++;
        }
      }
    }
  }
  return { isEuMoney: euMoney > usMoney, isEuPct: euPct > usPct };
}

export function runTransportInfraConcessionsAudit(opts: InfraAuditOptions): InfraAuditReport {
  const sourceName = opts.sourceName ?? opts.xlsxModel?.fileName ?? opts.pdfModel?.fileName ?? "unknown";
  const evaluatedAtIso = new Date().toISOString();
  const emptyMetrics: InfraAuditMetrics = { periodsAnalyzed: 0, sheetsDetected: 0, latestCurrency: "USD" };
  if (!opts.xlsxModel || opts.xlsxModel.sheets.length === 0) {
    return {
      sourceName,
      evaluatedAtIso,
      overallStatus: "NOT_DETECTED",
      detectedSheets: [],
      schedule: [],
      checks: [],
      metrics: emptyMetrics,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      warnings: [],
    };
  }

  const detectedSheets: string[] = [];
  const allSchedule: InfraPeriodSchedule[] = [];
  const allChecks: InfraAuditCheck[] = [];
  const warnings: string[] = [];
  let checkSeq = 0;

  for (const sheet of opts.xlsxModel.sheets) {
    if (/^_Crossfoot_/i.test(sheet.name)) continue;
    const { maxRow, maxCol, byRow } = buildRowsGrid(sheet);
    if (maxRow < 4 || maxCol < 2) continue;

    // 1. Header-First Detection (RT93-01: find period headerRow BEFORE extracting bannerText!)
    let headerRow = -1;
    let periodCols: PeriodColumn[] = [];
    for (let r = 1; r <= Math.min(maxRow, 15); r++) {
      const rm = byRow.get(r);
      if (!rm) continue;
      const found: PeriodColumn[] = [];
      for (let c = 2; c <= maxCol; c++) {
        const txt = getCellDisplayText(rm.get(c));
        const p = parsePeriodHeader(txt);
        if (p) found.push({ col: c, label: p.label, monthsInPeriod: p.months, colCurrency: p.ccy, colMoneyScale: p.scale });
      }
      if (found.length > periodCols.length) {
        headerRow = r;
        periodCols = found;
      }
    }
    if (headerRow < 1 || periodCols.length === 0) continue;

    // 2. Banner text strictly rows < headerRow (RT93-01!)
    const bannerParts: string[] = [];
    for (let r = 1; r < headerRow; r++) {
      const rm = byRow.get(r);
      if (!rm) continue;
      for (let c = 1; c <= Math.min(maxCol, 8); c++) {
        const t = getCellDisplayText(rm.get(c));
        if (t) bannerParts.push(t);
      }
    }
    const bannerText = bannerParts.join(" | ");
    const sheetCurrency = opts.currency ?? detectCurrencyFromText(bannerText) ?? detectCurrencyFromText(sheet.name) ?? "USD";
    const sheetMoneyScale = detectMoneyScaleFromText(bannerText) ?? detectMoneyScaleFromText(sheet.name) ?? 1;
    const sheetVolumeScale = detectVolumeScaleFromText(bannerText) ?? 1;

    // 3. Classify data rows (> headerRow)
    const classifiedRows: ClassifiedRow[] = [];
    const allTextParts: string[] = [sheet.name, bannerText];
    for (let r = headerRow + 1; r <= maxRow; r++) {
      const rm = byRow.get(r);
      if (!rm) continue;
      const lbl = getCellDisplayText(rm.get(1));
      if (!lbl) continue;
      allTextParts.push(lbl);
      const cl = classifyInfraLine(lbl);
      if (!cl) continue;
      classifiedRows.push({
        row: r,
        label: lbl,
        classified: cl,
        rowCurrency: detectCurrencyFromText(lbl),
        rowMoneyScale: detectMoneyScaleFromText(lbl),
        rowVolumeScale: detectVolumeScaleFromText(lbl),
        isDailyTraffic: cl.key === "TOLL_TRAFFIC" && /\b(?:average\s+daily\s+traffic|\badt\b|daily\s+(?:traffic|trips?|vehicles?))\b/i.test(lbl),
      });
    }
    if (classifiedRows.length < 3) continue;
    const allDataText = allTextParts.join(" | ");
    if (isNonInfraSheet(sheet, bannerText, classifiedRows, allDataText)) continue;

    detectedSheets.push(sheet.name);
    const { isEuMoney, isEuPct } = detectSheetLocales(byRow, headerRow);

    // Determine keyUsesWholePct per PCT key across columns (RT93-04: strict wVotes > dVotes & av >= 2)
    const keyUsesWholePct = new Map<InfraAccountKey, boolean>();
    for (const key of PCT_KEYS) {
      let wVotes = 0;
      let dVotes = 0;
      for (const cr of classifiedRows) {
        if (cr.classified.key !== key) continue;
        const rm = byRow.get(cr.row);
        if (!rm) continue;
        for (const pc of periodCols) {
          const parsed = getCellRawNumeric(rm.get(pc.col), isEuMoney, isEuPct);
          if (!parsed || parsed.isPctFmt || parsed.isRawPctText) continue;
          const av = Math.abs(parsed.value);
          if (av >= 2) wVotes++;
          else if (av > 0 && av <= 1.05) dVotes++;
        }
      }
      keyUsesWholePct.set(key, wVotes > dVotes);
    }

    // Infer sub-sector for peer-tiered AMBER watches
    const keysPresent = new Set(classifiedRows.map((r) => r.classified.key));
    const hasAirport = keysPresent.has("PASSENGERS_PAX") || keysPresent.has("AERO_REVENUE") || keysPresent.has("COMMERCIAL_REVENUE");
    const hasToll = keysPresent.has("TOLL_TRAFFIC") || keysPresent.has("TOLL_REVENUE") || keysPresent.has("AVG_TOLL_RATE");
    const hasPort = keysPresent.has("PORT_TEUS") || keysPresent.has("PORT_REVENUE") || keysPresent.has("PORT_REV_PER_TEU");
    const sectorCount = (hasAirport ? 1 : 0) + (hasToll ? 1 : 0) + (hasPort ? 1 : 0);
    const subSector: InfraPeriodSchedule["subSector"] =
      sectorCount > 1 ? "MIXED_INFRA" : hasToll ? "TOLL_ROAD" : hasPort ? "PORT" : hasAirport ? "AIRPORT" : "MIXED_INFRA";

    const sheetSchedules: Array<InfraPeriodSchedule & { _concessionLifeRef?: InfraCellRef }> = [];

    for (const pc of periodCols) {
      const vals = new Map<InfraAccountKey, CellNumericEntry>();
      const additiveSignConflicts = new Map<InfraAccountKey, InfraCellRef[]>();
      const additiveMismatchKeys = new Set<InfraAccountKey>();
      const periodCurrencies = new Set<string>();

      for (const cr of classifiedRows) {
        const cell = byRow.get(cr.row)?.get(pc.col);
        const parsed = getCellRawNumeric(cell, isEuMoney, isEuPct);
        if (!parsed) continue;
        const key = cr.classified.key;
        const ref: InfraCellRef = { sheet: sheet.name, address: `${colToLetter(pc.col)}${cr.row}`, label: cr.label };
        let ccy = parsed.ccy ?? cr.rowCurrency ?? pc.colCurrency ?? sheetCurrency;

        let unitScale = 1;
        let scaledVal = parsed.value;
        if (MONEY_KEYS.has(key)) {
          unitScale = cr.rowMoneyScale ?? pc.colMoneyScale ?? sheetMoneyScale;
          scaledVal = parsed.value * unitScale;
          periodCurrencies.add(ccy);
        } else if (VOLUME_KEYS.has(key)) {
          unitScale = cr.rowVolumeScale ?? (sheetVolumeScale > 1 ? sheetVolumeScale : 1);
          scaledVal = parsed.value * unitScale;
        } else if (PCT_KEYS.has(key)) {
          if (!parsed.isPctFmt && !parsed.isRawPctText && keyUsesWholePct.get(key)) {
            scaledVal = parsed.value / 100;
          }
        } else if (RATE_KEYS.has(key)) {
          periodCurrencies.add(ccy);
        }

        const existing = vals.get(key);
        if (!existing) {
          vals.set(key, {
            value: scaledVal,
            rawValue: parsed.value,
            unitScale,
            ccy,
            ref,
            priority: cr.classified.priority,
            isPercentFmt: parsed.isPctFmt,
            isRawPercentText: parsed.isRawPctText,
            isDailyTraffic: cr.isDailyTraffic,
            sourceValues: [scaledVal],
          });
        } else if (cr.classified.additive && existing.priority === cr.classified.priority) {
          if (existing.ccy !== ccy) {
            additiveMismatchKeys.add(key);
          } else {
            const prevVals = existing.sourceValues ?? [existing.value];
            const hasPos = prevVals.some((v) => v > 0) || scaledVal > 0;
            const hasNeg = prevVals.some((v) => v < 0) || scaledVal < 0;
            if (hasPos && hasNeg && (key === "OPEX_EXCL_DA" || key === "DA_AMORTIZATION" || key === "MAINTENANCE_CAPEX" || key === "EXPANSION_CAPEX" || key === "TOTAL_DEBT")) {
              additiveSignConflicts.set(key, [existing.ref, ...(existing.extraRefs ?? []), ref]);
            }
            existing.value += scaledVal;
            existing.extraRefs = [...(existing.extraRefs ?? []), ref];
            existing.sourceValues = [...prevVals, scaledVal];
          }
        } else if (cr.classified.priority > existing.priority) {
          vals.set(key, {
            value: scaledVal,
            rawValue: parsed.value,
            unitScale,
            ccy,
            ref,
            priority: cr.classified.priority,
            isPercentFmt: parsed.isPctFmt,
            isRawPercentText: parsed.isRawPctText,
            isDailyTraffic: cr.isDailyTraffic,
            sourceValues: [scaledVal],
          });
        }
      }

      const periodCcy = periodCurrencies.size > 1 ? "MIXED" : (Array.from(periodCurrencies)[0] ?? sheetCurrency);
      const customMat = opts.materiality !== undefined && Number.isFinite(opts.materiality) && opts.materiality >= 0 ? opts.materiality : 0;
      const moneyTol = Math.max(customMat, 0.5 * sheetMoneyScale, 50_000);
      const localMoneyTol = (...entries: CellNumericEntry[]) => {
        const maxScale = Math.max(1, ...entries.map((e) => e.unitScale));
        const maxAbs = Math.max(0, ...entries.map((e) => Math.abs(e.value)));
        return Math.max(customMat, 0.5 * maxScale, 0.005 * maxAbs, 100);
      };
      const entryRefs = (e: CellNumericEntry): InfraCellRef[] => [e.ref, ...(e.extraRefs ?? [])];
      const periodFailedKeys = new Set<string>();

      const pushCheck = (
        accountKey: string,
        label: string,
        expected: number | string,
        actual: number | string,
        unit: InfraCheckUnit,
        status: InfraCheckStatus,
        detail: string,
        refs: InfraCellRef[],
        variance?: number,
        ccy = periodCcy,
      ) => {
        checkSeq++;
        if (status === "FAIL") periodFailedKeys.add(accountKey);
        allChecks.push({
          id: `INF-${checkSeq}`,
          sheet: sheet.name,
          period: pc.label,
          accountKey,
          label,
          expected,
          actual,
          variance,
          unit,
          currency: ccy,
          status,
          detail,
          refs,
        });
      };

      const hasCurrencyMismatch = (proofLabel: string, unit: InfraCheckUnit, entries: CellNumericEntry[]): boolean => {
        const ccys = new Set(entries.map((e) => e.ccy));
        if (ccys.size > 1) {
          pushCheck(
            "INFRA_CURRENCY_MISMATCH",
            `Mixed Currencies in ${proofLabel} (${pc.label})`,
            "Single consistent currency",
            Array.from(ccys).join(" / "),
            unit,
            "FAIL",
            `Mixed currencies (${Array.from(ccys).join(", ")}) detected across ${proofLabel}.`,
            entries.flatMap((e) => entryRefs(e)),
            undefined,
            "MIXED",
          );
          return true;
        }
        return false;
      };

      // Extract entries
      const paxE = vals.get("PASSENGERS_PAX");
      const aeroRateE = vals.get("AERO_REV_PER_PAX");
      const aeroRevE = vals.get("AERO_REVENUE");
      const commRateE = vals.get("COMMERCIAL_REV_PER_PAX");
      const commRevE = vals.get("COMMERCIAL_REVENUE");
      const nonAeroShareE = vals.get("NON_AERO_SHARE_PCT");
      const tollTrafficE = vals.get("TOLL_TRAFFIC");
      const avgTollE = vals.get("AVG_TOLL_RATE");
      const tollRevE = vals.get("TOLL_REVENUE");
      const portTeusE = vals.get("PORT_TEUS");
      const portRateE = vals.get("PORT_REV_PER_TEU");
      const portRevE = vals.get("PORT_REVENUE");
      const otherRevE = vals.get("OTHER_CONCESSION_REV");
      const ifricRevE = vals.get("IFRIC12_CONST_REV");
      const ifricCostE = vals.get("IFRIC12_CONST_COST");
      const ifricMgnE = vals.get("IFRIC12_CONST_MARGIN");
      const totRevE = vals.get("TOTAL_REVENUE");
      const opexE = vals.get("OPEX_EXCL_DA");
      const opexRatioE = vals.get("OPEX_RATIO_PCT");
      const concFeeE = vals.get("CONCESSION_FEES");
      const concFeeRateE = vals.get("CONCESSION_FEE_RATE_PCT");
      const ebitdaE = vals.get("EBITDA");
      const ebitdaMgnE = vals.get("EBITDA_MARGIN_PCT");
      const daE = vals.get("DA_AMORTIZATION");
      const ebitE = vals.get("EBIT");
      const maintCapexE = vals.get("MAINTENANCE_CAPEX");
      const expCapexE = vals.get("EXPANSION_CAPEX");
      const totCapexE = vals.get("TOTAL_CAPEX");
      const ocfE = vals.get("OCF");
      const fcfE = vals.get("FCF_FCAD");
      const distPaidE = vals.get("DISTRIBUTIONS_PAID");
      const distCovE = vals.get("DIST_COVERAGE_X");
      const cfadsE = vals.get("CFADS");
      const cashTaxE = vals.get("CASH_TAXES");
      const debtSvcE = vals.get("DEBT_SERVICE");
      const dscrE = vals.get("DSCR_X");
      const debtE = vals.get("TOTAL_DEBT");
      const cashE = vals.get("UNRESTRICTED_CASH");
      const netDebtE = vals.get("NET_DEBT");
      const netLevE = vals.get("NET_LEVERAGE_X");
      const concLifeE = vals.get("CONCESSION_LIFE_YRS");

      // Additive sign conflict guards
      for (const [k, refs] of additiveSignConflicts.entries()) {
        const keyErr =
          k === "OPEX_EXCL_DA" ? "INFRA_OPEX_SIGN_ERR"
          : k === "DA_AMORTIZATION" ? "INFRA_DA_SIGN_ERR"
          : k === "TOTAL_DEBT" ? "INFRA_DEBT_SIGN_ERR"
          : "INFRA_CAPEX_SIGN_ERR";
        pushCheck(keyErr, `Mixed Sign Convention Across ${k} Rows (${pc.label})`, "Consistent signs", vals.get(k)!.value, "CURRENCY", "FAIL", `Additive ${k} rows mix positive and negative signs.`, refs, undefined, vals.get(k)!.ccy);
      }

      const hasOpexErr = additiveMismatchKeys.has("OPEX_EXCL_DA") || additiveSignConflicts.has("OPEX_EXCL_DA");
      const hasDaErr = additiveMismatchKeys.has("DA_AMORTIZATION") || additiveSignConflicts.has("DA_AMORTIZATION");
      const hasDebtErr = additiveMismatchKeys.has("TOTAL_DEBT") || additiveSignConflicts.has("TOTAL_DEBT");
      const hasCapexErr = additiveSignConflicts.has("MAINTENANCE_CAPEX") || additiveSignConflicts.has("EXPANSION_CAPEX");

      // Domain guards
      let paxInv = false;
      if (paxE && paxE.value <= 0) {
        paxInv = true;
        pushCheck("INFRA_PAX_DOMAIN_ERR", `Non-Positive Passenger Traffic (${pc.label})`, "> 0", paxE.value, "VOLUME", "FAIL", `Passenger traffic (${paxE.value}) must be strictly positive.`, [paxE.ref]);
      }
      let tollInv = false;
      if (tollTrafficE && tollTrafficE.value <= 0) {
        tollInv = true;
        pushCheck("INFRA_TOLL_TRAFFIC_DOMAIN_ERR", `Non-Positive Toll Traffic (${pc.label})`, "> 0", tollTrafficE.value, "VOLUME", "FAIL", `Toll traffic (${tollTrafficE.value}) must be strictly positive.`, [tollTrafficE.ref]);
      }
      let teuInv = false;
      if (portTeusE && portTeusE.value <= 0) {
        teuInv = true;
        pushCheck("INFRA_TEU_DOMAIN_ERR", `Non-Positive Port TEUs (${pc.label})`, "> 0", portTeusE.value, "VOLUME", "FAIL", `Port throughput (${portTeusE.value} TEUs) must be strictly positive.`, [portTeusE.ref]);
      }
      let totRevInv = false;
      if (totRevE && totRevE.value <= 0) {
        totRevInv = true;
        pushCheck("INFRA_REV_DOMAIN_ERR", `Non-Positive Total Concession Revenue (${pc.label})`, "> 0", totRevE.value, "CURRENCY", "FAIL", `Total Concession Revenue (${formatInfraMoney(totRevE.value, totRevE.ccy)}) must be strictly positive.`, [totRevE.ref], undefined, totRevE.ccy);
      }
      if (debtE && debtE.value < 0) {
        pushCheck("INFRA_DEBT_DOMAIN_ERR", `Negative Total Debt (${pc.label})`, ">= 0", debtE.value, "CURRENCY", "FAIL", `Total Debt (${formatInfraMoney(debtE.value, debtE.ccy)}) cannot be negative.`, entryRefs(debtE), undefined, debtE.ccy);
      }
      if (cashE && cashE.value < 0) {
        pushCheck("INFRA_CASH_DOMAIN_ERR", `Negative Unrestricted Cash (${pc.label})`, ">= 0", cashE.value, "CURRENCY", "FAIL", `Unrestricted Cash (${formatInfraMoney(cashE.value, cashE.ccy)}) cannot be negative.`, [cashE.ref], undefined, cashE.ccy);
      }
      if (concLifeE && (concLifeE.value <= 0 || concLifeE.value > 99)) {
        pushCheck("INFRA_CONCESSION_LIFE_DOMAIN_ERR", `Concession Life Out of Domain (${pc.label})`, "(0, 99] yrs", concLifeE.value, "YEARS", "FAIL", `Remaining Concession Life (${concLifeE.value.toFixed(1)} yrs) is outside (0, 99] years.`, [concLifeE.ref]);
      }
      if (nonAeroShareE && (nonAeroShareE.value < 0 || nonAeroShareE.value > 1.0)) {
        pushCheck("INFRA_NON_AERO_DOMAIN_ERR", `Non-Aero Share Out of Domain (${pc.label})`, "[0%, 100%]", nonAeroShareE.value, "PERCENT", "FAIL", `Non-Aeronautical Share (${(nonAeroShareE.value * 100).toFixed(2)}%) is outside [0%, 100%].`, [nonAeroShareE.ref]);
      }

      const marginPctTol = 0.005; // 50 bps
      const tightPctTol = 0.003; // 30 bps
      const annFactor = pc.monthsInPeriod > 0 && pc.monthsInPeriod < 12 ? 12 / pc.monthsInPeriod : 1;
      // RT94-09: Detect mixed positive/negative sign convention between OpEx and Concession Fees and always treat expense magnitudes safely!
      const hasExpenseSignConflict = Boolean(opexE && concFeeE && opexE.value !== 0 && concFeeE.value !== 0 && Math.sign(opexE.value) !== Math.sign(concFeeE.value));
      if (hasExpenseSignConflict) {
        pushCheck(
          "INFRA_EXPENSE_SIGN_CONFLICT",
          `Mixed Expense Sign Convention (OpEx vs Concession Fees) (${pc.label})`,
          "Consistent expense signs",
          `${formatInfraMoney(opexE!.value, opexE!.ccy)} vs ${formatInfraMoney(concFeeE!.value, concFeeE!.ccy)}`,
          "CURRENCY",
          "FAIL",
          `OpEx (${formatInfraMoney(opexE!.value, opexE!.ccy)}) and Concession Fees (${formatInfraMoney(concFeeE!.value, concFeeE!.ccy)}) mix positive and negative signs.`,
          [...entryRefs(opexE!), ...entryRefs(concFeeE!)],
          undefined,
          opexE!.ccy,
        );
      }
      const expenseOut = (e: CellNumericEntry | undefined) => (e ? Math.abs(e.value) : 0);

      // Proof 1: Airport Aeronautical Revenue = PAX × Aero Rev/PAX
      if (paxE && !paxInv && aeroRateE && aeroRevE) {
        if (!hasCurrencyMismatch("Aeronautical Revenue Proof", "CURRENCY", [aeroRateE, aeroRevE])) {
          const expAero = paxE.value * aeroRateE.value;
          const diff = aeroRevE.value - expAero;
          const tol = Math.max(localMoneyTol(aeroRevE), 0.01 * Math.abs(expAero));
          pushCheck(
            "INFRA_AERO_REV_PROOF",
            `Aeronautical Revenue Proof (PAX × Aero Yield/PAX) (${pc.label})`,
            expAero,
            aeroRevE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `PAX (${(paxE.value / 1e6).toFixed(2)}M) × ${ccySymbol(aeroRateE.ccy)}${aeroRateE.value.toFixed(2)}/PAX = ${formatInfraMoney(expAero, aeroRevE.ccy)} vs reported ${formatInfraMoney(aeroRevE.value, aeroRevE.ccy)}.`,
            [paxE.ref, aeroRateE.ref, ...entryRefs(aeroRevE)],
            diff,
            aeroRevE.ccy,
          );
        }
      }

      // Proof 2: Airport Commercial / Non-Aero Revenue = PAX × Commercial Spend/PAX
      if (paxE && !paxInv && commRateE && commRevE) {
        if (!hasCurrencyMismatch("Commercial / Non-Aero Revenue Proof", "CURRENCY", [commRateE, commRevE])) {
          const expComm = paxE.value * commRateE.value;
          const diff = commRevE.value - expComm;
          const tol = Math.max(localMoneyTol(commRevE), 0.01 * Math.abs(expComm));
          pushCheck(
            "INFRA_COMMERCIAL_REV_PROOF",
            `Commercial / Retail Revenue Proof (PAX × Spend/PAX) (${pc.label})`,
            expComm,
            commRevE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `PAX (${(paxE.value / 1e6).toFixed(2)}M) × ${ccySymbol(commRateE.ccy)}${commRateE.value.toFixed(2)}/PAX = ${formatInfraMoney(expComm, commRevE.ccy)} vs reported ${formatInfraMoney(commRevE.value, commRevE.ccy)}.`,
            [paxE.ref, commRateE.ref, ...entryRefs(commRevE)],
            diff,
            commRevE.ccy,
          );
        }
      }

      // Proof 3: Toll Road Revenue = Toll Traffic (Trips/VKT or ADT × period days!) × Avg Toll Rate (RT94-02!)
      if (tollTrafficE && !tollInv && avgTollE && tollRevE) {
        if (!hasCurrencyMismatch("Toll Revenue Proof", "CURRENCY", [avgTollE, tollRevE])) {
          const dayCands = tollTrafficE.isDailyTraffic
            ? pc.monthsInPeriod === 12
              ? [365, 366]
              : [Math.round((365 / 12) * pc.monthsInPeriod), Math.round((366 / 12) * pc.monthsInPeriod)]
            : [1];
          let expToll = tollTrafficE.value * dayCands[0]! * avgTollE.value;
          for (const d of dayCands) {
            const c = tollTrafficE.value * d * avgTollE.value;
            if (Math.abs(tollRevE.value - c) < Math.abs(tollRevE.value - expToll)) expToll = c;
          }
          const diff = tollRevE.value - expToll;
          const tol = Math.max(localMoneyTol(tollRevE), 0.01 * Math.abs(expToll));
          pushCheck(
            "INFRA_TOLL_REV_PROOF",
            `Toll Revenue Proof (${tollTrafficE.isDailyTraffic ? "ADT × Days" : "Traffic"} × Avg Toll Rate) (${pc.label})`,
            expToll,
            tollRevE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Toll Traffic (${tollTrafficE.isDailyTraffic ? `${Math.round(tollTrafficE.value).toLocaleString("en-US")}/day × ${dayCands[0]}d` : `${(tollTrafficE.value / 1e6).toFixed(2)}M`}) × ${ccySymbol(avgTollE.ccy)}${avgTollE.value.toFixed(2)} = ${formatInfraMoney(expToll, tollRevE.ccy)} vs reported ${formatInfraMoney(tollRevE.value, tollRevE.ccy)}.`,
            [tollTrafficE.ref, avgTollE.ref, ...entryRefs(tollRevE)],
            diff,
            tollRevE.ccy,
          );
        }
      }

      // Proof 4: Container Port Revenue = Port TEUs × Revenue/TEU
      if (portTeusE && !teuInv && portRateE && portRevE) {
        if (!hasCurrencyMismatch("Container Port Revenue Proof", "CURRENCY", [portRateE, portRevE])) {
          const expPort = portTeusE.value * portRateE.value;
          const diff = portRevE.value - expPort;
          const tol = Math.max(localMoneyTol(portRevE), 0.01 * Math.abs(expPort));
          pushCheck(
            "INFRA_PORT_REV_PROOF",
            `Container Port Revenue Proof (TEUs × Rev/TEU) (${pc.label})`,
            expPort,
            portRevE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Throughput (${(portTeusE.value / 1e6).toFixed(2)}M TEUs) × ${ccySymbol(portRateE.ccy)}${portRateE.value.toFixed(2)}/TEU = ${formatInfraMoney(expPort, portRevE.ccy)} vs reported ${formatInfraMoney(portRevE.value, portRevE.ccy)}.`,
            [portTeusE.ref, portRateE.ref, ...entryRefs(portRevE)],
            diff,
            portRevE.ccy,
          );
        }
      }

      // Proof 5: Concession Revenue Mix Bridge
      const revParts = [aeroRevE, commRevE, tollRevE, portRevE, otherRevE].filter((x): x is CellNumericEntry => Boolean(x));
      if (totRevE && !totRevInv && revParts.length >= 2) {
        const mixEntries = [...revParts, ...(ifricRevE ? [ifricRevE] : []), totRevE];
        if (!hasCurrencyMismatch("Concession Revenue Mix", "CURRENCY", mixEntries)) {
          const coreSum = revParts.reduce((s, e) => s + e.value, 0);
          const withIfric = ifricRevE ? coreSum + ifricRevE.value : coreSum;
          const bestExp = ifricRevE && Math.abs(totRevE.value - withIfric) < Math.abs(totRevE.value - coreSum) ? withIfric : coreSum;
          const diff = totRevE.value - bestExp;
          const tol = localMoneyTol(...mixEntries);
          pushCheck(
            "INFRA_REV_MIX_PROOF",
            `Concession Revenue Mix Proof (${pc.label})`,
            bestExp,
            totRevE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Sum of concession revenue streams = ${formatInfraMoney(bestExp, totRevE.ccy)} vs Total Revenue ${formatInfraMoney(totRevE.value, totRevE.ccy)}.`,
            mixEntries.flatMap((e) => entryRefs(e)),
            diff,
            totRevE.ccy,
          );
        }
      }

      // Proof 6: Non-Aeronautical / Commercial Share %
      if (commRevE && nonAeroShareE && (totRevE || aeroRevE)) {
        const bases: Array<{ val: number; ref: InfraCellRef; ccy: string }> = [];
        if (totRevE && !totRevInv) bases.push({ val: totRevE.value, ref: totRevE.ref, ccy: totRevE.ccy });
        if (aeroRevE && aeroRevE.value + commRevE.value > 0) bases.push({ val: aeroRevE.value + commRevE.value, ref: aeroRevE.ref, ccy: aeroRevE.ccy });
        if (bases.length > 0 && !hasCurrencyMismatch("Non-Aero Share %", "PERCENT", [commRevE, ...(totRevE ? [totRevE] : []), ...(aeroRevE ? [aeroRevE] : [])])) {
          let bestExp = commRevE.value / bases[0]!.val;
          for (const b of bases) {
            const c = commRevE.value / b.val;
            if (Math.abs(nonAeroShareE.value - c) < Math.abs(nonAeroShareE.value - bestExp)) bestExp = c;
          }
          const diff = nonAeroShareE.value - bestExp;
          pushCheck(
            "INFRA_NON_AERO_SHARE_PROOF",
            `Non-Aeronautical Revenue Share Proof (${pc.label})`,
            bestExp,
            nonAeroShareE.value,
            "PERCENT",
            Math.abs(diff) <= marginPctTol ? "PASS" : "FAIL",
            `Commercial / Airport Revenue = ${(bestExp * 100).toFixed(2)}% vs reported ${(nonAeroShareE.value * 100).toFixed(2)}%.`,
            [...entryRefs(commRevE), nonAeroShareE.ref, ...(totRevE ? [totRevE.ref] : [])],
            diff,
            commRevE.ccy,
          );
        }
      }

      // Proof 7: IFRIC 12 Construction Revenue − Construction Costs = Construction Margin (or 0 pass-through)
      if (ifricRevE && ifricCostE) {
        if (!hasCurrencyMismatch("IFRIC 12 Construction Pass-Through", "CURRENCY", [ifricRevE, ifricCostE, ...(ifricMgnE ? [ifricMgnE] : [])])) {
          const costOut = Math.abs(ifricCostE.value);
          const impliedMgn = ifricRevE.value - costOut;
          const targetMgn = ifricMgnE ? ifricMgnE.value : 0;
          const diff = targetMgn - impliedMgn;
          const tol = localMoneyTol(ifricRevE, ifricCostE, ...(ifricMgnE ? [ifricMgnE] : []));
          pushCheck(
            "INFRA_IFRIC12_CONSTRUCTION_PROOF",
            `IFRIC 12 Construction Pass-Through Proof (${pc.label})`,
            impliedMgn,
            targetMgn,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `IFRIC 12 Construction Rev (${formatInfraMoney(ifricRevE.value, ifricRevE.ccy)}) − Cost (${formatInfraMoney(costOut, ifricCostE.ccy)}) = ${formatInfraMoney(impliedMgn, ifricRevE.ccy)} vs ${ifricMgnE ? `reported margin ${formatInfraMoney(targetMgn, ifricMgnE.ccy)}` : "zero-margin pass-through"}.`,
            [ifricRevE.ref, ifricCostE.ref, ...(ifricMgnE ? [ifricMgnE.ref] : [])],
            diff,
            ifricRevE.ccy,
          );
        }
      }

      // Proof 8: Operating Expense Ratio %
      if (opexE && !hasOpexErr && totRevE && !totRevInv && opexRatioE) {
        if (!hasCurrencyMismatch("Operating Expense Ratio", "PERCENT", [opexE, totRevE])) {
          const expRatio = expenseOut(opexE) / totRevE.value;
          const diff = opexRatioE.value - expRatio;
          pushCheck(
            "INFRA_OPEX_RATIO_PROOF",
            `Operating Expense Ratio Proof (OpEx ÷ Revenue) (${pc.label})`,
            expRatio,
            opexRatioE.value,
            "PERCENT",
            Math.abs(diff) <= marginPctTol ? "PASS" : "FAIL",
            `OpEx / Total Revenue = ${(expRatio * 100).toFixed(2)}% vs reported ${(opexRatioE.value * 100).toFixed(2)}%.`,
            [...entryRefs(opexE), totRevE.ref, opexRatioE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }

      // Proof 9: Concession Fee Rate %
      if (concFeeE && totRevE && !totRevInv && concFeeRateE) {
        if (!hasCurrencyMismatch("Concession Fee Rate", "PERCENT", [concFeeE, totRevE])) {
          const expRate = expenseOut(concFeeE) / totRevE.value;
          const diff = concFeeRateE.value - expRate;
          pushCheck(
            "INFRA_CONCESSION_FEE_PROOF",
            `Concession Fee Rate Proof (Concession Fees ÷ Revenue) (${pc.label})`,
            expRate,
            concFeeRateE.value,
            "PERCENT",
            Math.abs(diff) <= marginPctTol ? "PASS" : "FAIL",
            `Concession Fees / Total Revenue = ${(expRate * 100).toFixed(2)}% vs reported ${(concFeeRateE.value * 100).toFixed(2)}%.`,
            [...entryRefs(concFeeE), totRevE.ref, concFeeRateE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }

      // Proof 10: Concession EBITDA Bridge Proof (RT94-05: handles Vinci/Ferrovial/Aena zero-margin IFRIC 12 pass-through costs outside OpEx!)
      if (totRevE && !totRevInv && opexE && !hasOpexErr && !hasExpenseSignConflict && ebitdaE) {
        const ebEntries = [totRevE, opexE, ...(concFeeE ? [concFeeE] : []), ...(ifricCostE ? [ifricCostE] : []), ebitdaE];
        if (!hasCurrencyMismatch("Concession EBITDA Bridge", "CURRENCY", ebEntries)) {
          const opOut = expenseOut(opexE);
          const cfOut = concFeeE ? expenseOut(concFeeE) : 0;
          const ifricCostOut = ifricCostE ? Math.abs(ifricCostE.value) : 0;
          const ifricNet = ifricRevE && ifricCostE ? ifricRevE.value - ifricCostOut : 0;
          const cands = [totRevE.value - opOut - cfOut, totRevE.value - opOut];
          if (ifricRevE && ifricCostE) {
            // When Total Revenue includes IFRIC 12 Construction Revenue and IFRIC 12 Construction Cost sits outside OpEx:
            cands.push(totRevE.value - opOut - cfOut - ifricCostOut, totRevE.value - opOut - ifricCostOut);
            if (Math.abs(ifricNet) > 0) cands.push(totRevE.value - opOut - cfOut + ifricNet);
          }
          let bestExp = cands[0]!;
          for (const c of cands) if (Math.abs(ebitdaE.value - c) < Math.abs(ebitdaE.value - bestExp)) bestExp = c;
          const diff = ebitdaE.value - bestExp;
          const tol = localMoneyTol(...ebEntries);
          pushCheck(
            "INFRA_EBITDA_BRIDGE_PROOF",
            `Concession EBITDA Bridge Proof (${pc.label})`,
            bestExp,
            ebitdaE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Expected Concession EBITDA (${formatInfraMoney(bestExp, ebitdaE.ccy)}) vs reported ${formatInfraMoney(ebitdaE.value, ebitdaE.ccy)}.`,
            ebEntries.flatMap((e) => entryRefs(e)),
            diff,
            ebitdaE.ccy,
          );
        }
      }

      // Proof 11: Concession EBITDA Margin % (RT94-05: supports both consolidated revenue & revenue excl. zero-margin IFRIC 12 pass-through!)
      if (ebitdaE && totRevE && !totRevInv && ebitdaMgnE) {
        if (!hasCurrencyMismatch("Concession EBITDA Margin", "PERCENT", [ebitdaE, totRevE])) {
          const revCands = [totRevE.value];
          if (ifricRevE && ifricRevE.value > 0 && totRevE.value > ifricRevE.value) {
            revCands.push(totRevE.value - ifricRevE.value);
          }
          let expMgn = ebitdaE.value / revCands[0]!;
          for (const rb of revCands) {
            const c = ebitdaE.value / rb;
            if (Math.abs(ebitdaMgnE.value - c) < Math.abs(ebitdaMgnE.value - expMgn)) expMgn = c;
          }
          const diff = ebitdaMgnE.value - expMgn;
          pushCheck(
            "INFRA_EBITDA_MARGIN_PROOF",
            `Concession EBITDA Margin Proof (${pc.label})`,
            expMgn,
            ebitdaMgnE.value,
            "PERCENT",
            Math.abs(diff) <= tightPctTol ? "PASS" : "FAIL",
            `EBITDA / Concession Revenue = ${(expMgn * 100).toFixed(2)}% vs reported ${(ebitdaMgnE.value * 100).toFixed(2)}%.`,
            [ebitdaE.ref, totRevE.ref, ebitdaMgnE.ref],
            diff,
            totRevE.ccy,
          );
        }
      }

      // Proof 12: Operating Income (EBIT) Bridge = EBITDA − Concession D&A
      if (ebitdaE && daE && !hasDaErr && ebitE) {
        if (!hasCurrencyMismatch("Operating Income (EBIT) Bridge", "CURRENCY", [ebitdaE, daE, ebitE])) {
          const daOut = Math.abs(daE.value);
          const expEbit = ebitdaE.value - daOut;
          const diff = ebitE.value - expEbit;
          const tol = localMoneyTol(ebitdaE, daE, ebitE);
          pushCheck(
            "INFRA_EBIT_BRIDGE_PROOF",
            `Operating Income (EBIT) Bridge Proof (EBITDA − Concession D&A) (${pc.label})`,
            expEbit,
            ebitE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `EBITDA (${formatInfraMoney(ebitdaE.value, ebitdaE.ccy)}) − D&A (${formatInfraMoney(daOut, daE.ccy)}) = ${formatInfraMoney(expEbit, ebitE.ccy)} vs reported EBIT ${formatInfraMoney(ebitE.value, ebitE.ccy)}.`,
            [ebitdaE.ref, ...entryRefs(daE), ebitE.ref],
            diff,
            ebitE.ccy,
          );
        }
      }

      // Proof 13: CapEx Split (Maintenance / Lifecycle + Expansion = Total CapEx)
      if (maintCapexE && expCapexE && totCapexE && !hasCapexErr) {
        if (!hasCurrencyMismatch("CapEx Split Bridge", "CURRENCY", [maintCapexE, expCapexE, totCapexE])) {
          const expTot = Math.abs(maintCapexE.value) + Math.abs(expCapexE.value);
          const actTot = Math.abs(totCapexE.value);
          const diff = actTot - expTot;
          const tol = localMoneyTol(maintCapexE, expCapexE, totCapexE);
          pushCheck(
            "INFRA_CAPEX_MIX_PROOF",
            `CapEx Mix Proof (Maintenance + Expansion CapEx) (${pc.label})`,
            expTot,
            actTot,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Maintenance (${formatInfraMoney(Math.abs(maintCapexE.value), maintCapexE.ccy)}) + Expansion (${formatInfraMoney(Math.abs(expCapexE.value), expCapexE.ccy)}) = ${formatInfraMoney(expTot, totCapexE.ccy)} vs Total CapEx ${formatInfraMoney(actTot, totCapexE.ccy)}.`,
            [...entryRefs(maintCapexE), ...entryRefs(expCapexE), totCapexE.ref],
            diff,
            totCapexE.ccy,
          );
        }
      }

      // Proof 14: Free Cash Flow / FCAD Bridge (OCF − Maintenance CapEx OR OCF − Total CapEx)
      if (ocfE && fcfE && (maintCapexE || totCapexE) && !hasCapexErr) {
        const capEntries = [ocfE, fcfE, ...(maintCapexE ? [maintCapexE] : []), ...(totCapexE ? [totCapexE] : [])];
        if (!hasCurrencyMismatch("FCF / FCAD Bridge", "CURRENCY", capEntries)) {
          const cands: number[] = [];
          if (maintCapexE) cands.push(ocfE.value - Math.abs(maintCapexE.value));
          if (totCapexE) cands.push(ocfE.value - Math.abs(totCapexE.value));
          let bestExp = cands[0]!;
          for (const c of cands) if (Math.abs(fcfE.value - c) < Math.abs(fcfE.value - bestExp)) bestExp = c;
          const diff = fcfE.value - bestExp;
          const tol = localMoneyTol(...capEntries);
          pushCheck(
            "INFRA_FCF_BRIDGE_PROOF",
            `FCF / FCAD Bridge Proof (OCF − CapEx) (${pc.label})`,
            bestExp,
            fcfE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Expected FCF/FCAD (${formatInfraMoney(bestExp, fcfE.ccy)}) vs reported ${formatInfraMoney(fcfE.value, fcfE.ccy)}.`,
            capEntries.flatMap((e) => entryRefs(e)),
            diff,
            fcfE.ccy,
          );
        }
      }

      // Proof 15: Distribution Coverage Ratio (FCF/FCAD ÷ Distributions Paid)
      if (fcfE && distPaidE && distCovE && Math.abs(distPaidE.value) > 0) {
        if (!hasCurrencyMismatch("Distribution Coverage Ratio", "MULTIPLE", [fcfE, distPaidE])) {
          const expCov = fcfE.value / Math.abs(distPaidE.value);
          const diff = distCovE.value - expCov;
          pushCheck(
            "INFRA_DIST_COVERAGE_PROOF",
            `Distribution Coverage Ratio Proof (FCAD ÷ Distributions) (${pc.label})`,
            expCov,
            distCovE.value,
            "MULTIPLE",
            Math.abs(diff) <= Math.max(0.03, 0.015 * Math.abs(expCov)) ? "PASS" : "FAIL",
            `FCAD (${formatInfraMoney(fcfE.value, fcfE.ccy)}) / Distributions (${formatInfraMoney(Math.abs(distPaidE.value), distPaidE.ccy)}) = ${expCov.toFixed(2)}x vs reported ${distCovE.value.toFixed(2)}x.`,
            [fcfE.ref, distPaidE.ref, distCovE.ref],
            diff,
            fcfE.ccy,
          );
        }
      }

      // Proof 16a (RT94-07): Explicit CFADS Bridge Proof when CFADS, EBITDA & Cash Taxes are all reported — prevents silent masking of corrupt CFADS without false-failing models omitting Cash Taxes!
      if (cfadsE && ebitdaE && cashTaxE && !hasCapexErr) {
        const cfadsEntries = [cfadsE, ebitdaE, ...(cashTaxE ? [cashTaxE] : []), ...(maintCapexE ? [maintCapexE] : [])];
        if (!hasCurrencyMismatch("CFADS Bridge Proof", "CURRENCY", cfadsEntries)) {
          const taxOut = cashTaxE ? Math.abs(cashTaxE.value) : 0;
          const mCapOut = maintCapexE ? Math.abs(maintCapexE.value) : 0;
          const cands = [ebitdaE.value - taxOut - mCapOut];
          if (cashTaxE && maintCapexE) cands.push(ebitdaE.value - taxOut);
          if (ocfE) cands.push(ocfE.value - mCapOut, ocfE.value);
          let bestExp = cands[0]!;
          for (const c of cands) if (Math.abs(cfadsE.value - c) < Math.abs(cfadsE.value - bestExp)) bestExp = c;
          const diff = cfadsE.value - bestExp;
          const tol = localMoneyTol(...cfadsEntries);
          pushCheck(
            "INFRA_CFADS_BRIDGE_PROOF",
            `CFADS Bridge Proof (EBITDA − Cash Taxes − Maintenance CapEx) (${pc.label})`,
            bestExp,
            cfadsE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Expected CFADS (${formatInfraMoney(bestExp, cfadsE.ccy)}) vs reported ${formatInfraMoney(cfadsE.value, cfadsE.ccy)}.`,
            cfadsEntries.flatMap((e) => entryRefs(e)),
            diff,
            cfadsE.ccy,
          );
        }
      }

      // Proof 16b (RT94-07): Project DSCR Proof — strictly test reported CFADS ÷ Debt Service when CFADS is present; fall back to EBITDA-derived CFADS ONLY when CFADS is absent!
      if (debtSvcE && Math.abs(debtSvcE.value) > 0 && dscrE && (cfadsE || ebitdaE)) {
        const dscrEntries = cfadsE
          ? [debtSvcE, cfadsE]
          : [debtSvcE, ...(ebitdaE ? [ebitdaE] : []), ...(cashTaxE ? [cashTaxE] : []), ...(maintCapexE ? [maintCapexE] : [])];
        if (!hasCurrencyMismatch("Project DSCR Proof", "MULTIPLE", dscrEntries)) {
          const ds = Math.abs(debtSvcE.value);
          let bestExp: number;
          if (cfadsE) {
            bestExp = cfadsE.value / ds;
          } else {
            const taxOut = cashTaxE ? Math.abs(cashTaxE.value) : 0;
            const mCapOut = maintCapexE ? Math.abs(maintCapexE.value) : 0;
            const numCands = [ebitdaE!.value - taxOut - mCapOut];
            if (mCapOut > 0 && taxOut > 0) numCands.push(ebitdaE!.value - taxOut);
            bestExp = numCands[0]! / ds;
            for (const n of numCands) {
              const c = n / ds;
              if (Math.abs(dscrE.value - c) < Math.abs(dscrE.value - bestExp)) bestExp = c;
            }
          }
          const diff = dscrE.value - bestExp;
          pushCheck(
            "INFRA_DSCR_PROOF",
            `Project DSCR Proof (CFADS ÷ Debt Service) (${pc.label})`,
            bestExp,
            dscrE.value,
            "MULTIPLE",
            Math.abs(diff) <= Math.max(0.04, 0.015 * Math.abs(bestExp)) ? "PASS" : "FAIL",
            `Implied DSCR = ${bestExp.toFixed(2)}x vs reported ${dscrE.value.toFixed(2)}x.`,
            [...dscrEntries.flatMap((e) => entryRefs(e)), dscrE.ref],
            diff,
            debtSvcE.ccy,
          );
        }
      }

      // Proof 17: Net Debt Proof (Total Debt − Unrestricted Cash)
      if (debtE && !hasDebtErr && debtE.value >= 0 && cashE && cashE.value >= 0 && netDebtE) {
        if (!hasCurrencyMismatch("Net Debt Proof", "CURRENCY", [debtE, cashE, netDebtE])) {
          const expNd = debtE.value - cashE.value;
          const diff = netDebtE.value - expNd;
          const tol = localMoneyTol(debtE, cashE, netDebtE);
          pushCheck(
            "INFRA_NET_DEBT_PROOF",
            `Net Debt Proof (Total Project Debt − Unrestricted Cash) (${pc.label})`,
            expNd,
            netDebtE.value,
            "CURRENCY",
            Math.abs(diff) <= tol ? "PASS" : "FAIL",
            `Total Debt (${formatInfraMoney(debtE.value, debtE.ccy)}) − Cash (${formatInfraMoney(cashE.value, cashE.ccy)}) = ${formatInfraMoney(expNd, netDebtE.ccy)} vs reported ${formatInfraMoney(netDebtE.value, netDebtE.ccy)}.`,
            [...entryRefs(debtE), cashE.ref, netDebtE.ref],
            diff,
            netDebtE.ccy,
          );
        }
      }

      // Proof 18: Net Leverage Proof (Net Debt ÷ Annualized Concession EBITDA)
      if (netDebtE && ebitdaE && ebitdaE.value > 0 && netLevE) {
        if (!hasCurrencyMismatch("Net Debt / EBITDA Leverage", "MULTIPLE", [netDebtE, ebitdaE])) {
          const expLev = netDebtE.value / (ebitdaE.value * annFactor);
          const diff = netLevE.value - expLev;
          pushCheck(
            "INFRA_NET_LEVERAGE_PROOF",
            `Net Leverage Proof (Net Debt ÷ Annualized EBITDA) (${pc.label})`,
            expLev,
            netLevE.value,
            "MULTIPLE",
            Math.abs(diff) <= Math.max(0.08, 0.02 * Math.abs(expLev)) ? "PASS" : "FAIL",
            `Net Debt (${formatInfraMoney(netDebtE.value, netDebtE.ccy)}) / Annualized EBITDA (${formatInfraMoney(ebitdaE.value * annFactor, ebitdaE.ccy)}) = ${expLev.toFixed(2)}x vs reported ${netLevE.value.toFixed(2)}x.`,
            [netDebtE.ref, ebitdaE.ref, netLevE.ref],
            diff,
            netDebtE.ccy,
          );
        }
      }

      // 5 Peer-Tiered AMBER Watches
      const effEbitdaMgn = ebitdaMgnE?.value ?? (ebitdaE && totRevE && totRevE.value > 0 ? ebitdaE.value / totRevE.value : undefined);
      const ebitdaFloor = subSector === "TOLL_ROAD" ? 0.55 : subSector === "PORT" ? 0.40 : 0.45;
      if (effEbitdaMgn !== undefined && effEbitdaMgn < ebitdaFloor && !periodFailedKeys.has("INFRA_EBITDA_MARGIN_PROOF")) {
        pushCheck(
          "INFRA_EBITDA_MARGIN_WATCH",
          `Concession EBITDA Margin Watch (${subSector}, ${pc.label})`,
          `>= ${(ebitdaFloor * 100).toFixed(0)}%`,
          effEbitdaMgn,
          "PERCENT",
          "WARNING",
          `Concession EBITDA Margin (${(effEbitdaMgn * 100).toFixed(1)}%) is below ${(ebitdaFloor * 100).toFixed(0)}% ${subSector} institutional peer floor.`,
          [...(ebitdaMgnE ? [ebitdaMgnE.ref] : []), ...(ebitdaE ? [ebitdaE.ref] : [])],
        );
      }

      const effDscr = dscrE?.value ?? (cfadsE && debtSvcE && Math.abs(debtSvcE.value) > 0 ? cfadsE.value / Math.abs(debtSvcE.value) : undefined);
      if (effDscr !== undefined && effDscr < 1.35 && !periodFailedKeys.has("INFRA_DSCR_PROOF")) {
        pushCheck(
          "INFRA_DSCR_WATCH",
          `Project DSCR Lock-Up Watch (${pc.label})`,
          ">= 1.35x",
          effDscr,
          "MULTIPLE",
          "WARNING",
          `Project DSCR (${effDscr.toFixed(2)}x) is below 1.35x infrastructure project-finance distribution lock-up cushion.`,
          [...(dscrE ? [dscrE.ref] : []), ...(debtSvcE ? [debtSvcE.ref] : [])],
        );
      }

      const effDistCov = distCovE?.value ?? (fcfE && distPaidE && Math.abs(distPaidE.value) > 0 ? fcfE.value / Math.abs(distPaidE.value) : undefined);
      if (effDistCov !== undefined && effDistCov < 1.0 && !periodFailedKeys.has("INFRA_DIST_COVERAGE_PROOF")) {
        pushCheck(
          "INFRA_DIST_COVERAGE_WATCH",
          `Unfunded Distribution Coverage Watch (${pc.label})`,
          ">= 1.00x",
          effDistCov,
          "MULTIPLE",
          "WARNING",
          `Distribution Coverage (${effDistCov.toFixed(2)}x) is below 1.00x — distributions exceed Free Cash Available for Distribution.`,
          [...(distCovE ? [distCovE.ref] : []), ...(distPaidE ? [distPaidE.ref] : [])],
        );
      }

      const effNetLev = netLevE?.value ?? (netDebtE && ebitdaE && ebitdaE.value > 0 ? netDebtE.value / (ebitdaE.value * annFactor) : undefined);
      const levCap = subSector === "TOLL_ROAD" ? 7.0 : 5.5;
      if (effNetLev !== undefined && effNetLev > levCap && !periodFailedKeys.has("INFRA_NET_LEVERAGE_PROOF")) {
        pushCheck(
          "INFRA_NET_LEVERAGE_WATCH",
          `Infrastructure Net Leverage Watch (${subSector}, ${pc.label})`,
          `<= ${levCap.toFixed(1)}x`,
          effNetLev,
          "MULTIPLE",
          "WARNING",
          `Net Debt / EBITDA (${effNetLev.toFixed(2)}x) exceeds ${levCap.toFixed(1)}x ${subSector} IG credit rating ceiling.`,
          [...(netLevE ? [netLevE.ref] : []), ...(netDebtE ? [netDebtE.ref] : [])],
        );
      }

      if (concLifeE && concLifeE.value > 0 && concLifeE.value < 10 && !periodFailedKeys.has("INFRA_CONCESSION_LIFE_DOMAIN_ERR")) {
        pushCheck(
          "INFRA_CONCESSION_CLIFF_WATCH",
          `Concession Handback Cliff Watch (${pc.label})`,
          ">= 10.0 yrs",
          concLifeE.value,
          "YEARS",
          "WARNING",
          `Remaining Weighted-Avg Concession Life (${concLifeE.value.toFixed(1)} yrs) is under 10 years — elevated handback capex & renewal risk.`,
          [concLifeE.ref],
        );
      }

      const schedItem: InfraPeriodSchedule = {
        sheet: sheet.name,
        period: pc.label,
        currency: periodCcy,
        monthsInPeriod: pc.monthsInPeriod,
        moneyTol,
        subSector,
        passengersPax: paxE?.value,
        aeroRevPerPax: aeroRateE?.value,
        aeroRevenue: aeroRevE?.value,
        commercialRevPerPax: commRateE?.value,
        commercialRevenue: commRevE?.value,
        nonAeroSharePct: nonAeroShareE?.value,
        tollTraffic: tollTrafficE?.value,
        avgTollRate: avgTollE?.value,
        tollRevenue: tollRevE?.value,
        portTeus: portTeusE?.value,
        portRevPerTeu: portRateE?.value,
        portRevenue: portRevE?.value,
        otherConcessionRev: otherRevE?.value,
        ifric12ConstructionRev: ifricRevE?.value,
        ifric12ConstructionCost: ifricCostE?.value,
        ifric12ConstructionMargin: ifricMgnE?.value,
        totalRevenue: totRevE?.value,
        opexExclDa: opexE?.value,
        opexRatioPct: opexRatioE?.value,
        concessionFees: concFeeE?.value,
        concessionFeeRatePct: concFeeRateE?.value,
        ebitda: ebitdaE?.value,
        ebitdaMarginPct: ebitdaMgnE?.value,
        daAmortization: daE?.value,
        ebit: ebitE?.value,
        maintenanceCapex: maintCapexE?.value,
        expansionCapex: expCapexE?.value,
        totalCapex: totCapexE?.value,
        ocf: ocfE?.value,
        fcfFcad: fcfE?.value,
        distributionsPaid: distPaidE?.value,
        distCoverageX: distCovE?.value,
        cfads: cfadsE?.value,
        cashTaxes: cashTaxE?.value,
        debtService: debtSvcE?.value,
        dscrX: dscrE?.value,
        totalDebt: debtE?.value,
        unrestrictedCash: cashE?.value,
        netDebt: netDebtE?.value,
        netLeverageX: netLevE?.value,
        concessionLifeYrs: concLifeE?.value,
      };
      sheetSchedules.push({ ...schedItem, _concessionLifeRef: concLifeE?.ref });
      allSchedule.push(schedItem);
    }

    // Proof 19 (RT94-10): Cross-Period Concession Life Runoff Continuity with clickable [prevRef, curRef] cell traceability!
    for (let i = 1; i < sheetSchedules.length; i++) {
      const prev = sheetSchedules[i - 1]!;
      const cur = sheetSchedules[i]!;
      if (
        prev.monthsInPeriod === 12 &&
        cur.monthsInPeriod === 12 &&
        prev.concessionLifeYrs !== undefined &&
        cur.concessionLifeYrs !== undefined &&
        prev.concessionLifeYrs > 0 &&
        cur.concessionLifeYrs > 0
      ) {
        const expectedRunoff = prev.concessionLifeYrs - 1.0;
        const delta = cur.concessionLifeYrs - expectedRunoff;
        // Pass if natural -1 yr runoff (±0.5 yr) OR positive extension/acquisition; FAIL only if unexplained >1.5 yr sudden drop!
        const status: InfraCheckStatus = delta >= -0.5 ? "PASS" : "FAIL";
        const lifeRefs: InfraCellRef[] = [
          ...(prev._concessionLifeRef ? [prev._concessionLifeRef] : []),
          ...(cur._concessionLifeRef ? [cur._concessionLifeRef] : []),
        ];
        checkSeq++;
        allChecks.push({
          id: `INF-${checkSeq}`,
          sheet: sheet.name,
          period: cur.period,
          accountKey: "INFRA_CONCESSION_LIFE_CONTINUITY",
          label: `Concession Life Runoff Continuity (${prev.period} → ${cur.period})`,
          expected: expectedRunoff,
          actual: cur.concessionLifeYrs,
          variance: delta,
          unit: "YEARS",
          currency: cur.currency,
          status,
          detail:
            status === "PASS"
              ? `Remaining concession life moved from ${prev.concessionLifeYrs.toFixed(1)} yrs to ${cur.concessionLifeYrs.toFixed(1)} yrs (expected runoff ${expectedRunoff.toFixed(1)} yrs${delta > 0.5 ? "; reflects extension/acquisition" : ""}).`
              : `Remaining concession life dropped abruptly from ${prev.concessionLifeYrs.toFixed(1)} yrs to ${cur.concessionLifeYrs.toFixed(1)} yrs (expected ≥ ${expectedRunoff.toFixed(1)} yrs; check early termination or formula error).`,
          refs: lifeRefs,
        });
      }
    }
  }

  // RT94-04: Never rubber-stamp 0-check sheets as PASS / 100/100!
  if (detectedSheets.length === 0 || allSchedule.length === 0 || allChecks.length === 0) {
    return {
      sourceName,
      evaluatedAtIso,
      overallStatus: "NOT_DETECTED",
      detectedSheets: [],
      schedule: [],
      checks: [],
      metrics: emptyMetrics,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      warnings,
    };
  }

  const passCount = allChecks.filter((c) => c.status === "PASS").length;
  const warningCount = allChecks.filter((c) => c.status === "WARNING").length;
  const failCount = allChecks.filter((c) => c.status === "FAIL").length;
  const overallStatus = failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";
  const latest = allSchedule[allSchedule.length - 1]!;
  const latestEbitdaMarginPct =
    latest.ebitdaMarginPct ?? (latest.ebitda !== undefined && latest.totalRevenue && latest.totalRevenue > 0 ? latest.ebitda / latest.totalRevenue : undefined);
  const latestDscrX =
    latest.dscrX ?? (latest.cfads !== undefined && latest.debtService && Math.abs(latest.debtService) > 0 ? latest.cfads / Math.abs(latest.debtService) : undefined);
  const latestDistCoverageX =
    latest.distCoverageX ?? (latest.fcfFcad !== undefined && latest.distributionsPaid && Math.abs(latest.distributionsPaid) > 0 ? latest.fcfFcad / Math.abs(latest.distributionsPaid) : undefined);
  const latestNetLeverageX =
    latest.netLeverageX ?? (latest.netDebt !== undefined && latest.ebitda && latest.ebitda > 0 ? latest.netDebt / latest.ebitda : undefined);

  return {
    sourceName,
    evaluatedAtIso,
    overallStatus,
    detectedSheets,
    schedule: allSchedule,
    checks: allChecks,
    metrics: {
      periodsAnalyzed: allSchedule.length,
      sheetsDetected: detectedSheets.length,
      latestPeriod: latest.period,
      latestCurrency: latest.currency,
      latestSubSector: latest.subSector,
      latestPassengersPax: latest.passengersPax,
      latestTollTraffic: latest.tollTraffic,
      latestPortTeus: latest.portTeus,
      latestTotalRevenue: latest.totalRevenue,
      latestEbitda: latest.ebitda,
      latestEbitdaMarginPct,
      latestDscrX,
      latestDistCoverageX,
      latestNetDebt: latest.netDebt,
      latestNetLeverageX,
      latestConcessionLifeYrs: latest.concessionLifeYrs,
    },
    passCount,
    warningCount,
    failCount,
    warnings,
  };
}

export function buildTransportInfraConcessionsAuditMemoMarkdown(report: InfraAuditReport): string {
  const lines: string[] = [];
  lines.push("# Crossfoot Institutional Transport Infrastructure, Toll Roads, Airports & Ports Audit Memo");
  lines.push("");
  lines.push(`- **Source:** \`${report.sourceName}\``);
  lines.push(`- **Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail)`);
  lines.push(`- **Sheets Detected:** ${report.detectedSheets.join(", ") || "None"} (${report.metrics.periodsAnalyzed} periods)`);
  const ccy = report.metrics.latestCurrency || "USD";
  if (report.metrics.latestTotalRevenue !== undefined) {
    lines.push(
      `- **Latest Period (${report.metrics.latestPeriod ?? "Latest"} · ${report.metrics.latestSubSector ?? "INFRA"} · ${ccy}):** Revenue ${formatInfraMoney(report.metrics.latestTotalRevenue, ccy)}` +
        (report.metrics.latestEbitdaMarginPct !== undefined ? ` · EBITDA Margin ${(report.metrics.latestEbitdaMarginPct * 100).toFixed(1)}%` : "") +
        (report.metrics.latestDscrX !== undefined ? ` · Project DSCR ${report.metrics.latestDscrX.toFixed(2)}x` : "") +
        (report.metrics.latestNetLeverageX !== undefined ? ` · Net Debt/EBITDA ${report.metrics.latestNetLeverageX.toFixed(2)}x` : "") +
        (report.metrics.latestConcessionLifeYrs !== undefined ? ` · Rem. Concession Life ${report.metrics.latestConcessionLifeYrs.toFixed(1)} yrs` : ""),
    );
  }
  lines.push("");
  if (report.checks.length > 0) {
    lines.push("## Concession Audit Proofs & Credit Watches");
    lines.push("| ID | Period | Check | Status | Detail |");
    lines.push("| --- | --- | --- | --- | --- |");
    for (const c of report.checks) {
      lines.push(`| ${c.id} | ${c.period} | ${c.label} | **${c.status}** | ${c.detail.replace(/\|/g, "\\|")} |`);
    }
    lines.push("");
  }
  lines.push(`_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (zero-upload institutional infrastructure concession engine)._`);
  return lines.join("\n");
}
