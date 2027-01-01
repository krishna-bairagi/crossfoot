import { CROSSFOOT_VERSION, type EngagementMetadata, type PdfExtractionResult, type XlsxCellModel, type XlsxSheetModel, type XlsxWorkbookModel } from "./types.ts";
import { detectScaleBanner, parseFinancialNumber } from "./decimal.ts";

export interface LifeSettlementAuditOptions {
  materialityDollars?: number;
  pctTolerance?: number;
  /** Maximum Weighted-Average Life Expectancy (Years). Default 9.0 yrs (Hard Tail-Longevity FAIL > 14.0 yrs). */
  maxLeYrs?: number;
  /** Minimum Actual-to-Expected (A/E) Mortality Ratio (%). Default 85.0% (Hard Longevity Extension FAIL < 70.0%). */
  minAeRatioPct?: number;
  /** Maximum Single-Carrier Exposure (% of Total Face Value). Default 15.0% (Hard Concentration FAIL > 30.0%). */
  maxCarrierPct?: number;
  /** Minimum Premium Reserve Liquidity Runway (Months). Default 24.0 mos (Hard Lapse Risk FAIL < 12.0 mos). */
  minPremReserveMos?: number;
  currency?: string;
}

export type LifeSettlementCheckKind =
  | "LS_VALUATION_BRIDGE"
  | "LS_MORTALITY_LONGEVITY"
  | "LS_LIQUIDITY_LEVERAGE"
  | "LS_POLICY_SCHEDULE"
  | "LS_FORMULA_INTEGRITY";

export interface LifeSettlementCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind?: "xlsx" | "pdf";
}

export interface LifeSettlementCheck {
  id: string;
  kind: LifeSettlementCheckKind;
  category: string;
  title: string;
  status: "PASS" | "WARN" | "FAIL";
  expectedValue?: number;
  actualValue?: number;
  unit?: "MONEY" | "PCT" | "YEARS" | "MONTHS" | "COUNT";
  detail: string;
  refs: LifeSettlementCellRef[];
}

export interface LifeSettlementPolicyRow {
  policyId: string;
  carrier?: string;
  carrierRating?: string;
  insuredAge?: number;
  leMonths?: number;
  faceValue?: number;
  fairValue?: number;
  annualPremium?: number;
  tableIdx?: number;
  ref?: LifeSettlementCellRef;
  faceRef?: LifeSettlementCellRef;
  fvRef?: LifeSettlementCellRef;
}

export interface LifeSettlementMetrics {
  totalFaceValue?: number;
  portfolioFairValue?: number;
  pvDeathBenefits?: number;
  pvFuturePremiums?: number;
  pvServicingCosts?: number;
  fvToFacePct?: number;
  waLifeExpectancyYrs?: number;
  waInsuredAgeYrs?: number;
  actualMaturities?: number;
  expectedMaturities?: number;
  aeMortalityRatioPct?: number;
  discountRateIrrPct?: number;
  annualPremiums?: number;
  monthlyPremiumBurn?: number;
  premiumToFacePct?: number;
  premiumReserve?: number;
  reserveRunwayMonths?: number;
  creditFacilityDebt?: number;
  facilityLtvPct?: number;
  fundNav?: number;
  swapAttachmentPct?: number;
  swapExhaustionPct?: number;
  policyCount: number;
  scheduleSumFaceValue?: number;
  scheduleSumFairValue?: number;
  maxPolicySharePct?: number;
  maxCarrierSharePct?: number;
  lsScore: number;
  lsGrade: "A+" | "A" | "B" | "C" | "D" | "F" | "N/A";
}

export interface LifeSettlementReport {
  version: string;
  sourceName: string;
  periodLabel: string;
  currency: string;
  overallStatus: "PASS" | "WARN" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: LifeSettlementMetrics;
  policies: LifeSettlementPolicyRow[];
  checks: LifeSettlementCheck[];
  warnings: string[];
}

interface ExtractedField {
  value: number;
  ref: LifeSettlementCellRef;
  rawText?: string;
}

const LS_PRIMARY_ANCHOR_RE =
  /\blife[\s-]+settlements?\b|\blongevity[\s-]+swap\b|\bmortality[\s-]+bond\b|\bnet\s+death\s+benefit\b|\bactual[\s-]+to[\s-]+expected\s+mortality\b|\ba\/e\s+mortality\b|\blife\s+expectancy\b|\bpremium\s+reserve\s+runway\b/i;

const LS_ANCHOR_PATTERNS: RegExp[] = [
  /\blife[\s-]+settlements?\b|\blongevity[\s-]+(?:swap|fund|portfolio|risk)\b|\bmortality[\s-]+bond\b/i,
  /\b(?:total\s+)?face\s+value\b|\bnet\s+death\s+benefit\b|\bpv\s+(?:of\s+)?(?:expected\s+)?death\s+benefits?\b/i,
  /\blife\s+expectancy\b|\bwa\s+le\b|\bweighted[\s-]+avg\s+le\b/i,
  /\ba\/e\s+(?:mortality\s+)?ratio\b|\bactual[\s-]+to[\s-]+expected\b|\bactual\s+maturities\b|\bexpected\s+maturities\b/i,
  /\bpv\s+(?:of\s+)?future\s+premiums?\b|\bannual\s+premiums?\b|\bcoi\s+(?:ratio|drag)\b/i,
  /\bpremium\s+reserve\b|\breserve\s+runway\b|\blapse\s+reserve\b/i,
  /\bcarrier\s+(?:rating|exposure|concentration)\b|\binsured\s+age\b/i,
  /\bportfolio\s+fair\s+value\b|\bdiscount\s+rate\s*\(\s*irr\s*\)\b/i,
];

const NON_LS_EXCLUSION_PATTERNS: RegExp[] = [
  /\bmusic[\s-]+catalog\b|\bnet\s+publisher'?s?\s+share\b|\bstreaming\s+royalt(?:y|ies)\b/i,
  /\bequipment[\s-]+lease\b|\bfleet[\s-]+finance\b|\baggregate\s+securitization\s+value\b/i,
  /\blitigation\s+(?:finance|funding|portfolio)\b|\bdamages\s+claimed\b/i,
  /\bmortgage[\s-]+servicing\s+rights?\b|\bmsr\s+valuation\b|\bfhfa\b/i,
  /\bautocall(?:able)?\b|\bequity[\s-]+linked\s+note|\bknock[\s-]+in\s+barrier\b/i,
  /\btimberland\b|\btimo\b|\bstanding\s+timber\b|\bstumpage\b/i,
  /\bcatastrophe\s+bond\b|\bcat\s+bond\b|\bhurricane\s+peril\b|\bstudent\s+loan\b|\bcredit\s+card\s+master\s+trust\b/i,
  /\bpharma\s+royalt|\brnpv\b|\bfda\s+approval\b|\bsaas\s+arr\b|\bproof[\s-]+of[\s-]+reserves\b/i,
  /\bcombined\s+ratio\b|\bloss\s+ratio\b|\bnet\s+smelter\s+return\b|\bwhole[\s-]+business\s+securitiz\b/i,
  /\brisk[\s-]+based\s+capital\b|\brbc\s+ratio\b|\bstatutory\s+reserves?\b|\bdeferred\s+acquisition\s+costs?\b|\bpolicyholder\s+dividends?\b/i,
  /\bdefined\s+benefit\b|\bprojected\s+benefit\s+obligation\b|\bpension\s+liability\b|\bfunded\s+status\b/i,
];

function colToLetter(col: number): string {
  let c = col;
  let out = "";
  while (c > 0) {
    const r = (c - 1) % 26;
    out = String.fromCharCode(65 + r) + out;
    c = Math.floor((c - 1) / 26);
  }
  return out || "A";
}

function ccySymbol(ccy: string): string {
  if (ccy === "USD") return "$";
  if (ccy === "EUR") return "€";
  if (ccy === "GBP") return "£";
  if (ccy === "JPY") return "¥";
  if (ccy === "CAD") return "C$";
  if (ccy === "AUD") return "A$";
  if (ccy === "NZD") return "NZ$";
  if (ccy === "HKD") return "HK$";
  if (ccy === "SGD") return "S$";
  return `${ccy} `;
}

function fmtMoney(v: number | undefined, ccy: string): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  const sym = ccySymbol(ccy);
  const neg = v < 0;
  const a = Math.abs(v);
  const isZeroDec = ccy === "JPY" || ccy === "KRW";
  if (a >= 1e12) return `${neg ? "-" : ""}${sym}${(a / 1e12).toFixed(2)}T`;
  if (a >= 1e9) return `${neg ? "-" : ""}${sym}${(a / 1e9).toFixed(2)}B`;
  if (a >= 1e6) return `${neg ? "-" : ""}${sym}${(a / 1e6).toFixed(2)}M`;
  if (a >= 1e3) return `${neg ? "-" : ""}${sym}${(a / 1e3).toFixed(2)}K`;
  return `${neg ? "-" : ""}${sym}${isZeroDec ? Math.round(a).toLocaleString("en-US") : a.toFixed(2)}`;
}

function fmtPct(v: number | undefined): string {
  return v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}%` : "—";
}

function fmtYrs(v: number | undefined): string {
  return v !== undefined && Number.isFinite(v) ? `${v.toFixed(1)} yrs` : "—";
}

function fmtMos(v: number | undefined): string {
  return v !== undefined && Number.isFinite(v) ? `${v.toFixed(1)} mos` : "—";
}

function detectCurrency(text: string, fallback = "USD"): string {
  if (/\bEUR\b|€|\beuros?\b/i.test(text)) return "EUR";
  if (/\bGBP\b|£|\bpounds?\s+sterling\b/i.test(text)) return "GBP";
  if (/\bCHF\b|\bswiss\s+francs?\b/i.test(text)) return "CHF";
  if (/\bJPY\b|¥|\byen\b/i.test(text)) return "JPY";
  if (/\bCAD\b|C\$/i.test(text)) return "CAD";
  if (/\bAUD\b|A\$/i.test(text)) return "AUD";
  if (/\bUSD\b|\$|\bu\.?s\.?\s*dollars?\b/i.test(text)) return "USD";
  return fallback;
}

function parseCellRawString(cell: XlsxCellModel | undefined): string {
  if (!cell) return "";
  const v = cell.evaluatedValue ?? cell.cachedValue;
  if (typeof v === "string") return v.trim();
  if (typeof v === "number" && Number.isFinite(v)) return String(v);
  return "";
}

function isExcelNumericPercentFormat(cell: XlsxCellModel | undefined): boolean {
  if (!cell) return false;
  const v = cell.evaluatedValue ?? cell.cachedValue;
  if (typeof v !== "number") return false;
  const nf = (cell.numFmt ?? "").toLowerCase();
  return nf.includes("%");
}

function isLiteralPercentString(cell: XlsxCellModel | undefined): boolean {
  if (!cell) return false;
  const v = cell.evaluatedValue ?? cell.cachedValue;
  return typeof v === "string" && /%/.test(v);
}

interface ParsedNumMeta {
  value: number;
  inlineSuffixScaled: boolean;
  isBps: boolean;
  isMonthsUnit: boolean;
  isYearsUnit: boolean;
}

function getNumericCellMeta(cell: XlsxCellModel | undefined, allowDurationUnit = false): ParsedNumMeta | null {
  if (!cell) return null;
  const v = cell.evaluatedValue ?? cell.cachedValue;
  if (typeof v === "number" && Number.isFinite(v)) {
    return { value: v, inlineSuffixScaled: false, isBps: false, isMonthsUnit: false, isYearsUnit: false };
  }
  if (typeof v === "string") {
    const s = v.trim();
    if (!s || /^#/.test(s)) return null;
    if (allowDurationUnit) {
      const yrM = s.match(/^([+-]?\d+(?:\.\d+)?)\s*(?:y|yr|yrs|years?)$/i);
      if (yrM) {
        const n = Number(yrM[1]);
        if (Number.isFinite(n)) return { value: n, inlineSuffixScaled: false, isBps: false, isMonthsUnit: false, isYearsUnit: true };
      }
      const moM = s.match(/^([+-]?\d+(?:\.\d+)?)\s*(?:m|mo|mos|months?)$/i);
      if (moM) {
        const n = Number(moM[1]);
        if (Number.isFinite(n)) return { value: n, inlineSuffixScaled: false, isBps: false, isMonthsUnit: true, isYearsUnit: false };
      }
    }
    const p = parseFinancialNumber(s, { locale: "US" });
    if (p) {
      const raw = Number(p.valueMicro) / 1_000_000;
      if (Number.isFinite(raw)) {
        return { value: raw, inlineSuffixScaled: p.scaleMultiplier > 1n, isBps: p.isBps, isMonthsUnit: false, isYearsUnit: false };
      }
    }
  }
  return null;
}

function detectLabelScale(label: string): number | undefined {
  const b = detectScaleBanner(label);
  if (b !== undefined && b > 1n) return Number(b);
  if (/\(\s*(?:[$€£¥₹₩]|usd|eur|gbp|chf|cad|aud|nzd|hkd|sgd|jpy|krw|inr)?\s*(?:b|bn|billions?)\s*\)/i.test(label)) return 1_000_000_000;
  if (/\(\s*(?:[$€£¥₹₩]|usd|eur|gbp|chf|cad|aud|nzd|hkd|sgd|jpy|krw|inr)?\s*(?:m|mm|mn|millions?)\s*\)/i.test(label)) return 1_000_000;
  if (/\(\s*(?:[$€£¥₹₩]|usd|eur|gbp|chf|cad|aud|nzd|hkd|sgd|jpy|krw|inr)?\s*(?:k|thousands?|000s?)\s*\)/i.test(label)) return 1_000;
  if (/\(\s*(?:in\s+)?(?:actual\s+)?(?:dollars?|usd|eur|gbp|chf|cad|aud|jpy|exact)\s*\)/i.test(label)) return 1;
  return undefined;
}

function detectSheetScale(sheet: XlsxSheetModel): number | undefined {
  const nameSc = detectLabelScale(sheet.name);
  if (nameSc !== undefined) return nameSc;
  for (let r = 1; r <= Math.min(5, sheet.rowCount); r++) {
    for (let c = 1; c <= Math.min(8, sheet.colCount); c++) {
      const txt = parseCellRawString(sheet.cells.get(`${colToLetter(c)}${r}`));
      if (!txt) continue;
      if (c === 1 && matchLsField(txt) && r === 1) {
        const inline = detectLabelScale(txt);
        if (inline !== undefined) return inline;
        continue;
      }
      const sc = detectLabelScale(txt);
      if (sc !== undefined) return sc;
    }
  }
  return undefined;
}

function scaleMoneyValue(
  rawVal: number,
  label: string,
  cellRaw: string,
  sheetScale: number,
  inlineScaled: boolean,
): number {
  if (inlineScaled) return rawVal;
  const lblSc = detectLabelScale(label);
  if (lblSc !== undefined) return rawVal * lblSc;
  const cellSc = detectLabelScale(cellRaw);
  if (cellSc !== undefined) return rawVal * cellSc;
  return rawVal * sheetScale;
}

function normalizePctValue(
  rawVal: number,
  excelPctFmt: boolean,
  litPctStr: boolean,
  isBps: boolean,
  usesDecimalRatio: boolean,
): number {
  if (isBps) return rawVal / 100;
  if (excelPctFmt) return rawVal * 100;
  if (litPctStr) return rawVal;
  if (usesDecimalRatio && Math.abs(rawVal) <= 2.5) return rawVal * 100;
  return rawVal;
}

type FieldKey =
  | "totalFaceValue"
  | "portfolioFairValue"
  | "pvDeathBenefits"
  | "pvFuturePremiums"
  | "pvServicingCosts"
  | "fvToFacePct"
  | "waLifeExpectancyYrs"
  | "waInsuredAgeYrs"
  | "actualMaturities"
  | "expectedMaturities"
  | "aeMortalityRatioPct"
  | "discountRateIrrPct"
  | "annualPremiums"
  | "monthlyPremiumBurn"
  | "premiumToFacePct"
  | "premiumReserve"
  | "reserveRunwayMonths"
  | "creditFacilityDebt"
  | "facilityLtvPct"
  | "fundNav"
  | "swapAttachmentPct"
  | "swapExhaustionPct";

const MONEY_KEYS = new Set<FieldKey>([
  "totalFaceValue",
  "portfolioFairValue",
  "pvDeathBenefits",
  "pvFuturePremiums",
  "pvServicingCosts",
  "actualMaturities",
  "expectedMaturities",
  "annualPremiums",
  "monthlyPremiumBurn",
  "premiumReserve",
  "creditFacilityDebt",
  "fundNav",
]);

const PCT_KEYS = new Set<FieldKey>([
  "fvToFacePct",
  "aeMortalityRatioPct",
  "discountRateIrrPct",
  "premiumToFacePct",
  "facilityLtvPct",
  "swapAttachmentPct",
  "swapExhaustionPct",
]);

function matchLsField(label: string): { key: FieldKey; leInMonths?: boolean } | null {
  const l = label.trim();
  if (!l || l.length > 120) return null;
  const hasPctOrBps = /%|\b(?:pct|percent|ratio|bps)\b/i.test(l);
  const hasMonetarySuffix =
    /\b(?:reserve|adjustment|bonus|penalty|fee|fees|cost|costs|expense|expenses|cushion|surplus|shortfall|collateral|allowance|provision|amount|balance|dollars?)\b|\(\s*(?:[$€£¥₹₩]|usd|eur|gbp|chf|cad|aud|jpy)/i.test(l);

  // Ratio / Percentage fields FIRST (so "FV / Face (%)" doesn't hit Face Value!)
  if (/\b(?:a\/e\s*(?:mortality\s+)?ratio|actual[\s-]+to[\s-]+expected(?:\s+mortality)?(?:\s+ratio)?|mortality\s+a\/e)\b/i.test(l) && !hasMonetarySuffix) {
    return { key: "aeMortalityRatioPct" };
  }
  if (/\b(?:fv\s*(?:\/|to)\s*(?:total\s+)?face|fair\s+value\s*(?:\/|to|%?\s*of)\s*(?:total\s+)?(?:face|death\s+benefit)|purchase\s+price\s*(?:\/|to|%?\s*of)\s*(?:total\s+)?face)\b/i.test(l) && !hasMonetarySuffix) {
    return { key: "fvToFacePct" };
  }
  if (/\b(?:premium\s*(?:\/|to)\s*(?:total\s+)?face|coi\s+(?:ratio|rate|drag)|annual\s+premium\s*%\s*of\s*(?:total\s+)?face)\b/i.test(l) && !hasMonetarySuffix) {
    return { key: "premiumToFacePct" };
  }
  if (/\b(?:discount\s+rate(?:\s*\(\s*irr\s*\))?|valuation\s+irr|portfolio\s+irr|actuarial\s+discount\s+rate)\b/i.test(l) && !hasMonetarySuffix) {
    return { key: "discountRateIrrPct" };
  }
  if (/\b(?:facility\s+ltv|credit\s+facility\s+ltv|portfolio\s+ltv|fund\s+ltv|leverage\s+ratio|ltv\s*\(%\))\b/i.test(l) && !hasMonetarySuffix) {
    return { key: "facilityLtvPct" };
  }
  if (/\b(?:longevity\s+swap\s+attachment|mortality\s+attachment|attachment\s+point)\b/i.test(l) && !hasMonetarySuffix) {
    return { key: "swapAttachmentPct" };
  }
  if (/\b(?:longevity\s+swap\s+exhaustion|mortality\s+exhaustion|exhaustion\s+point)\b/i.test(l) && !hasMonetarySuffix) {
    return { key: "swapExhaustionPct" };
  }

  // Duration / Age fields
  if (
    (/(?:\b(?:weighted[\s-]+avg|weighted[\s-]+average|wa|average|mean)\s+(?:life\s+expectancy|le)\b|\blife\s+expectancy\b|^le(?:\s*\(\s*(?:yrs?|years?|mos?|months?)\s*\))?$)/i.test(l)) &&
    !hasPctOrBps &&
    !hasMonetarySuffix
  ) {
    const inMos = /\(\s*(?:mos?|months?)\s*\)|\bin\s+months?\b/i.test(l);
    return { key: "waLifeExpectancyYrs", leInMonths: inMos };
  }
  if (/\b(?:(?:weighted[\s-]+avg|weighted[\s-]+average|wa|average)\s+)?insured\s+age\b/i.test(l) && !hasPctOrBps && !hasMonetarySuffix) {
    return { key: "waInsuredAgeYrs" };
  }
  if (/\b(?:premium\s+reserve\s+runway|reserve\s+runway|liquidity\s+runway|months?\s+of\s+premium\s+reserve)\b/i.test(l)) {
    return { key: "reserveRunwayMonths" };
  }

  // Specific Monetary fields (ordered specific -> general to avoid shadowing!)
  if (/\b(?:pv\s+(?:of\s+)?(?:expected\s+)?death\s+benefits?|present\s+value\s+of\s+death\s+benefits?)\b/i.test(l) && !hasPctOrBps) {
    return { key: "pvDeathBenefits" };
  }
  if (/\b(?:pv\s+(?:of\s+)?future\s+premiums?|present\s+value\s+of\s+(?:future\s+)?premiums?)\b/i.test(l) && !hasPctOrBps) {
    return { key: "pvFuturePremiums" };
  }
  if (/\b(?:pv\s+(?:of\s+)?(?:servicing|admin(?:istration)?)\s*(?:costs?|fees?|expenses?)?|present\s+value\s+of\s+servicing)\b/i.test(l) && !hasPctOrBps) {
    return { key: "pvServicingCosts" };
  }
  if (/\b(?:actual\s+maturities|actual\s+death\s+claims?|realized\s+maturities)\b/i.test(l) && !hasPctOrBps) {
    return { key: "actualMaturities" };
  }
  if (/\b(?:expected\s+maturities|expected\s+death\s+claims?|modeled\s+maturities)\b/i.test(l) && !hasPctOrBps) {
    return { key: "expectedMaturities" };
  }
  if (/\b(?:monthly\s+premium\s*(?:burn|outflow|cost)?)\b/i.test(l) && !hasPctOrBps) {
    return { key: "monthlyPremiumBurn" };
  }
  if (/\b(?:annual\s+(?:coi\s*\/\s*)?premiums?|annualized\s+premiums?|projected\s+annual\s+premiums?)\b/i.test(l) && !hasPctOrBps) {
    return { key: "annualPremiums" };
  }
  if (/\b(?:premium\s+reserve(?:\s+balance)?|cash\s*(?:&|and)\s*premium\s+reserve|liquidity\s+reserve|escrow\s+reserve)\b/i.test(l) && !hasPctOrBps && !/\brunway|months?\b/i.test(l)) {
    return { key: "premiumReserve" };
  }
  if (/\b(?:credit\s+facility\s+debt|warehouse\s+facility\s+debt|revolving\s+credit\s+facility|total\s+(?:fund\s+)?debt|securitized\s+notes?)\b/i.test(l) && !hasPctOrBps) {
    return { key: "creditFacilityDebt" };
  }
  if (/\b(?:fund\s+nav|net\s+asset\s+value(?:\s*\(\s*nav\s*\))?|portfolio\s+nav)\b/i.test(l) && !hasPctOrBps && !/\bper\s+share\b/i.test(l)) {
    return { key: "fundNav" };
  }
  if (/\b(?:portfolio\s+fair\s+value|life\s+settlement\s+fair\s+value|fair\s+value\s+of\s+policies|total\s+fair\s+value)\b/i.test(l) && !hasPctOrBps) {
    return { key: "portfolioFairValue" };
  }
  if (/\b(?:total\s+(?:net\s+)?(?:face\s+value|death\s+benefit)|aggregate\s+face\s+value|net\s+death\s+benefit|face\s+value)\b/i.test(l) && !hasPctOrBps) {
    return { key: "totalFaceValue" };
  }

  return null;
}

function isSummaryRowLabel(nm: string): boolean {
  return /^(?:(?:grand|portfolio|policy|sub[\s-]*)?\s*total\b.*|consolidated\s+total\b.*|sum(?:\s+of\b.*)?)$/i.test(
    nm.trim(),
  );
}

interface ExtractionBundle {
  fields: Partial<Record<FieldKey, ExtractedField>>;
  policies: LifeSettlementPolicyRow[];
  currency: string;
  periodLabel: string;
  hasDomainAnchor: boolean;
  hasExclusionSignal: boolean;
  formulaErrors: LifeSettlementCellRef[];
  warnings: string[];
}

function extractFromWorkbook(wb: XlsxWorkbookModel, opts: LifeSettlementAuditOptions): ExtractionBundle {
  const fields: Partial<Record<FieldKey, ExtractedField>> = {};
  const policies: LifeSettlementPolicyRow[] = [];
  const formulaErrors: LifeSettlementCellRef[] = [];
  const warnings: string[] = [];
  let periodLabel = "Current";
  let currency = opts.currency?.toUpperCase() || "";
  let allText = `${wb.fileName} `;
  let structuralText = "";
  let hiddenSkipped = 0;
  let staleCount = 0;

  for (const sheet of wb.sheets) {
    if (sheet.hidden) {
      hiddenSkipped++;
      continue;
    }
    allText += `${sheet.name} `;
    structuralText += `${sheet.name} `;
    for (const cell of sheet.cells.values()) {
      const s = parseCellRawString(cell);
      if (s && s.length < 200) allText += `${s} `;
      if (s && ((cell.row <= 3 && s.length <= 160) || (cell.col === 1 && s.length <= 100))) {
        structuralText += `${s} `;
      }
    }
  }
  if (hiddenSkipped > 0) {
    warnings.push(`Skipped ${hiddenSkipped} hidden workbook sheet${hiddenSkipped === 1 ? "" : "s"} from Life-Settlement extraction.`);
  }
  const anchorHits = LS_ANCHOR_PATTERNS.filter((re) => re.test(structuralText)).length;
  const hasPrimaryAnchor = LS_PRIMARY_ANCHOR_RE.test(structuralText);
  const hasExplicitLsTitle = /\blife[\s-]+settlements?\b|\bmortality[\s-]+bond\b/i.test(structuralText);
  const hasDomainAnchor = anchorHits >= 2 && hasPrimaryAnchor;
  const hasExclusionSignal = NON_LS_EXCLUSION_PATTERNS.some((re) => re.test(structuralText)) && !hasExplicitLsTitle;
  if (!currency) currency = detectCurrency(allText, "USD");

  let primarySheetScale = 1;
  for (const s of wb.sheets) {
    if (s.hidden) continue;
    const sc = detectSheetScale(s);
    if (sc !== undefined && sc > 1) {
      primarySheetScale = sc;
      break;
    }
  }

  const seenPolSigs = new Set<string>();
  let polTblIdx = 0;
  const LOW_RATE_KEYS = new Set<FieldKey>(["premiumToFacePct", "discountRateIrrPct"]);

  for (const sheet of wb.sheets) {
    if (sheet.hidden) continue;
    const ownScale = detectSheetScale(sheet);
    const sheetScale = ownScale ?? primarySheetScale;
    const maxR = sheet.rowCount;
    const maxC = sheet.colCount;

    for (const cell of sheet.cells.values()) {
      const errVal = cell.evaluatedValue ?? cell.cachedValue;
      const isErrStr = typeof errVal === "string" && /^#(?:DIV\/0!|N\/A|NAME\?|NULL!|NUM!|REF!|VALUE!|CALC!|SPILL!|GETTING_DATA)$/.test(errVal);
      if (cell.rawType === "error" || cell.staleCheckStatus === "EVAL_ERROR" || isErrStr) {
        formulaErrors.push({ sheet: sheet.name, address: cell.address, label: String(errVal ?? "ERROR"), sourceKind: "xlsx" });
      }
      if (cell.staleCheckStatus === "STALE_CACHE") staleCount++;
    }

    let decVotes = 0;
    let wholeVotes = 0;
    for (let r = 1; r <= maxR; r++) {
      const lbl = parseCellRawString(sheet.cells.get(`A${r}`));
      if (!lbl) continue;
      const m = matchLsField(lbl);
      if (!m || !PCT_KEYS.has(m.key)) continue;
      const explicitPct = /%|\b(?:pct|percent)\b/i.test(lbl);
      for (let c = 2; c <= Math.min(maxC, 8); c++) {
        const cell = sheet.cells.get(`${colToLetter(c)}${r}`);
        const meta = getNumericCellMeta(cell);
        if (!meta || meta.isBps || isExcelNumericPercentFormat(cell) || isLiteralPercentString(cell)) break;
        if (explicitPct) {
          if (Math.abs(meta.value) >= 1.5 && Math.abs(meta.value) <= 500) wholeVotes++;
        } else if (Math.abs(meta.value) > 0 && Math.abs(meta.value) < (LOW_RATE_KEYS.has(m.key) ? 0.35 : 1.5)) decVotes++;
        else if (Math.abs(meta.value) >= 1.5 && Math.abs(meta.value) <= 500) wholeVotes++;
        break;
      }
    }
    const sheetUsesDec = decVotes > wholeVotes && decVotes > 0;

    for (let r = 1; r <= Math.min(3, maxR); r++) {
      for (let c = 2; c <= Math.min(6, maxC); c++) {
        const s = parseCellRawString(sheet.cells.get(`${colToLetter(c)}${r}`));
        if (/^(?:Q[1-4]\s*20\d\d|FY\s*20\d\d|20\d\d|Current|Valuation)$/i.test(s)) {
          periodLabel = s;
          break;
        }
      }
    }

    // Pass 1: Key-Value extraction
    for (let r = 1; r <= maxR; r++) {
      const label = parseCellRawString(sheet.cells.get(`A${r}`));
      if (!label) continue;
      const matched = matchLsField(label);
      if (!matched || fields[matched.key]) continue;

      for (let c = 2; c <= Math.min(maxC, 8); c++) {
        const addr = `${colToLetter(c)}${r}`;
        const cell = sheet.cells.get(addr);
        if (!cell) continue;
        const rawText = parseCellRawString(cell);
        if (/^(?:n\/a|na|—|–|-)$/i.test(rawText)) break;
        const allowDur = matched.key === "waLifeExpectancyYrs" || matched.key === "waInsuredAgeYrs" || matched.key === "reserveRunwayMonths";
        const meta = getNumericCellMeta(cell, allowDur);
        if (!meta) continue;
        if (r === 1 && sheetScale === 1 && ownScale === undefined && MONEY_KEYS.has(matched.key) && Number.isInteger(meta.value) && meta.value >= 1900 && meta.value <= 2100 && !detectLabelScale(label)) {
          continue;
        }
        const excelPct = isExcelNumericPercentFormat(cell);
        const litPct = isLiteralPercentString(cell);
        let val = meta.value;
        if (MONEY_KEYS.has(matched.key)) {
          val = scaleMoneyValue(val, label, rawText, sheetScale, meta.inlineSuffixScaled);
        } else if (PCT_KEYS.has(matched.key)) {
          const explicitPct = /%|\b(?:pct|percent)\b/i.test(label);
          val = normalizePctValue(val, excelPct, litPct, meta.isBps, explicitPct ? false : sheetUsesDec);
        } else if (matched.key === "waLifeExpectancyYrs") {
          if (matched.leInMonths || meta.isMonthsUnit) val = val / 12;
        } else if (matched.key === "reserveRunwayMonths") {
          if (/\(\s*(?:yrs?|years?)\s*\)/i.test(label) && !meta.isMonthsUnit) val = val * 12;
        }
        fields[matched.key] = {
          value: val,
          ref: { sheet: sheet.name, address: addr, label, sourceKind: "xlsx" },
          rawText,
        };
        break;
      }
    }

    // Pass 2: Policy / Carrier Schedule
    for (let r = 1; r <= maxR; r++) {
      let polCol = -1;
      let carrierCol = -1;
      let ratingCol = -1;
      let ageCol = -1;
      let leCol = -1;
      let leColInYrs = false;
      let faceCol = -1;
      let fvCol = -1;
      let premCol = -1;
      let faceHdr = "";
      let fvHdr = "";
      let premHdr = "";

      for (let c = 1; c <= Math.min(maxC, 12); c++) {
        const h = parseCellRawString(sheet.cells.get(`${colToLetter(c)}${r}`));
        if (!h) continue;
        if (polCol < 0 && /^(?:policy(?:\s+id|\s+#|\s+number)?|insured(?:\s+id)?|case\s+id|contract(?:\s+id)?)$/i.test(h)) polCol = c;
        else if (carrierCol < 0 && /^(?:carrier|insurer|issuing\s+carrier|life\s+company)$/i.test(h)) carrierCol = c;
        else if (ratingCol < 0 && /^(?:rating|am\s*best|s&p\s+rating|carrier\s+rating)$/i.test(h)) ratingCol = c;
        else if (ageCol < 0 && /^(?:age|insured\s+age)$/i.test(h)) ageCol = c;
        else if (leCol < 0 && /\b(?:le|life\s+expectancy)\b/i.test(h)) {
          leCol = c;
          leColInYrs = /\(\s*(?:yrs?|years?)\s*\)|\b(?:yrs?|years?)\b/i.test(h);
        } else if (
          faceCol < 0 &&
          /\b(?:face\s+value|death\s+benefit|ndb|face)\b/i.test(h) &&
          !/%|\bpct|\b(?:fv|fair\s+value|market\s+value|price)\s*(?:\/|to|of)\s*(?:total\s+)?(?:face|death\s+benefit|ndb)\b|\/\s*(?:face|death\s+benefit|ndb)\b/i.test(h)
        ) {
          faceCol = c;
          faceHdr = h;
        } else if (
          fvCol < 0 &&
          /\b(?:fair\s+value|valuation|market\s+value|fv)\b/i.test(h) &&
          !/%|\bpct|\b(?:fv|fair\s+value|market\s+value|price)\s*(?:\/|to|of)\s*(?:total\s+)?(?:face|death\s+benefit|ndb)\b|\/\s*(?:face|death\s+benefit|ndb)\b/i.test(h)
        ) {
          fvCol = c;
          fvHdr = h;
        } else if (premCol < 0 && /\b(?:annual\s+premium|premium|coi)\b/i.test(h) && !/%|\bpct|reserve\b/i.test(h)) {
          premCol = c;
          premHdr = h;
        }
      }

      if (polCol > 0 && faceCol > 0) {
        const parsed: LifeSettlementPolicyRow[] = [];
        for (let rr = r + 1; rr <= maxR; rr++) {
          const nm = parseCellRawString(sheet.cells.get(`${colToLetter(polCol)}${rr}`));
          if (!nm || isSummaryRowLabel(nm)) break;
          const faceAddr = `${colToLetter(faceCol)}${rr}`;
          const faceCell = sheet.cells.get(faceAddr);
          const faceMeta = getNumericCellMeta(faceCell);
          if (!faceMeta) continue;
          const faceValue = scaleMoneyValue(faceMeta.value, faceHdr, parseCellRawString(faceCell), sheetScale, faceMeta.inlineSuffixScaled);
          let fairValue: number | undefined;
          let fvRef: LifeSettlementCellRef | undefined;
          if (fvCol > 0) {
            const fvAddr = `${colToLetter(fvCol)}${rr}`;
            const fvCell = sheet.cells.get(fvAddr);
            const fvMeta = getNumericCellMeta(fvCell);
            if (fvMeta) {
              fairValue = scaleMoneyValue(fvMeta.value, fvHdr, parseCellRawString(fvCell), sheetScale, fvMeta.inlineSuffixScaled);
              fvRef = { sheet: sheet.name, address: fvAddr, label: `${nm} Fair Value`, sourceKind: "xlsx" };
            }
          }
          let annualPremium: number | undefined;
          if (premCol > 0) {
            const pmCell = sheet.cells.get(`${colToLetter(premCol)}${rr}`);
            const pmMeta = getNumericCellMeta(pmCell);
            if (pmMeta) annualPremium = Math.abs(scaleMoneyValue(pmMeta.value, premHdr, parseCellRawString(pmCell), sheetScale, pmMeta.inlineSuffixScaled));
          }
          let insuredAge: number | undefined;
          if (ageCol > 0) {
            const am = getNumericCellMeta(sheet.cells.get(`${colToLetter(ageCol)}${rr}`));
            if (am && am.value >= 18 && am.value <= 120) insuredAge = am.value;
          }
          let leMonths: number | undefined;
          if (leCol > 0) {
            const lm = getNumericCellMeta(sheet.cells.get(`${colToLetter(leCol)}${rr}`), true);
            if (lm && lm.value > 0) {
              if (lm.isMonthsUnit) leMonths = lm.value;
              else if (lm.isYearsUnit || leColInYrs) leMonths = lm.value * 12;
              else leMonths = lm.value;
            }
          }
          const faceRef: LifeSettlementCellRef = { sheet: sheet.name, address: faceAddr, label: `${nm} Face Value`, sourceKind: "xlsx" };
          parsed.push({
            policyId: nm,
            carrier: carrierCol > 0 ? parseCellRawString(sheet.cells.get(`${colToLetter(carrierCol)}${rr}`)) || undefined : undefined,
            carrierRating: ratingCol > 0 ? parseCellRawString(sheet.cells.get(`${colToLetter(ratingCol)}${rr}`)) || undefined : undefined,
            insuredAge,
            leMonths,
            faceValue,
            fairValue,
            annualPremium,
            tableIdx: polTblIdx,
            ref: faceRef,
            faceRef,
            fvRef,
          });
        }
        if (parsed.length > 0) {
          const sig = parsed.map((x) => `${x.policyId.toLowerCase()}:${Math.round(x.faceValue ?? 0)}:${Math.round(x.fairValue ?? 0)}`).sort().join("|");
          if (!seenPolSigs.has(sig)) {
            seenPolSigs.add(sig);
            policies.push(...parsed);
            polTblIdx++;
          }
        }
      }
    }
  }

  if (staleCount > 0) {
    warnings.push(`Workbook has ${staleCount} stale cached formula cell${staleCount === 1 ? "" : "s"} — Crossfoot audited using live evaluated values.`);
  }

  return { fields, policies, currency, periodLabel, hasDomainAnchor, hasExclusionSignal, formulaErrors, warnings };
}

function extractFromPdf(pdf: PdfExtractionResult, opts: LifeSettlementAuditOptions): ExtractionBundle {
  const fields: Partial<Record<FieldKey, ExtractedField>> = {};
  const policies: LifeSettlementPolicyRow[] = [];
  const warnings: string[] = [];
  let allText = `${pdf.fileName} `;
  let structuralText = "";
  for (const t of pdf.tables) {
    allText += `${t.title ?? ""} ${t.bannerText ?? ""} ${t.headers.join(" ")} `;
    structuralText += `${t.title ?? ""} ${t.headers.join(" ")} `;
    for (const r of t.rows) {
      allText += `${r.label} `;
      if (r.label.length <= 80) structuralText += `${r.label} `;
    }
  }
  for (const nc of pdf.narrativeClaims) {
    allText += `${nc.label} ${nc.contextSnippet} `;
    if (nc.label.length <= 100) structuralText += `${nc.label} `;
  }
  const anchorHits = LS_ANCHOR_PATTERNS.filter((re) => re.test(structuralText)).length;
  const hasPrimaryAnchor = LS_PRIMARY_ANCHOR_RE.test(structuralText);
  const hasExplicitLsTitle = /\blife[\s-]+settlements?\b|\bmortality[\s-]+bond\b/i.test(structuralText);
  const hasDomainAnchor = anchorHits >= 2 && hasPrimaryAnchor;
  const hasExclusionSignal = NON_LS_EXCLUSION_PATTERNS.some((re) => re.test(structuralText)) && !hasExplicitLsTitle;
  const currency = opts.currency?.toUpperCase() || detectCurrency(allText, "USD");
  let periodLabel = "Current";
  const pm = structuralText.match(/\b(Q[1-4]\s*20\d\d|FY\s*20\d\d)\b/i);
  if (pm) periodLabel = pm[1]!;

  const LOW_RATE_KEYS = new Set<FieldKey>(["premiumToFacePct", "discountRateIrrPct"]);
  const seenPdfSigs = new Set<string>();
  let pdfTblIdx = 0;

  for (let ti = 0; ti < pdf.tables.length; ti++) {
    const t = pdf.tables[ti]!;
    const tblScale = Number(t.bannerScale || 1n);
    const headers = t.headers.map((h) => h.trim());
    const faceCol = headers.findIndex(
      (h) =>
        /\b(?:face\s+value|death\s+benefit|ndb)\b/i.test(h) &&
        !/%|\bpct|\b(?:fv|fair\s+value|market\s+value|price)\s*(?:\/|to|of)\s*(?:total\s+)?(?:face|death\s+benefit|ndb)\b|\/\s*(?:face|death\s+benefit|ndb)\b/i.test(h),
    );
    const fvCol = headers.findIndex(
      (h) =>
        /\b(?:fair\s+value|valuation|market\s+value|fv)\b/i.test(h) &&
        !/%|\bpct|\b(?:fv|fair\s+value|market\s+value|price)\s*(?:\/|to|of)\s*(?:total\s+)?(?:face|death\s+benefit|ndb)\b|\/\s*(?:face|death\s+benefit|ndb)\b/i.test(h),
    );
    if (faceCol >= 0 && fvCol >= 0) {
      const explicitFaceSc = detectLabelScale(headers[faceCol]!);
      const explicitFvSc = detectLabelScale(headers[fvCol]!);
      const parsed: LifeSettlementPolicyRow[] = [];
      for (let ri = 0; ri < t.rows.length; ri++) {
        const row = t.rows[ri]!;
        const lbl = row.label.trim();
        if (!lbl || isSummaryRowLabel(lbl)) continue;
        const fc = row.cells.find((c) => c.colIndex === faceCol && c.parsed && !c.parsed.isPercent && !c.parsed.isBps);
        const vc = row.cells.find((c) => c.colIndex === fvCol && c.parsed && !c.parsed.isPercent && !c.parsed.isBps);
        if (!fc || !vc) continue;
        let faceValue: number;
        if (fc.scaleSource === "banner" && explicitFaceSc !== undefined && explicitFaceSc !== tblScale) {
          faceValue = (Number(fc.parsed.displayedValueMicro) / 1_000_000) * explicitFaceSc;
        } else {
          faceValue = Number(fc.parsed.valueMicro) / 1_000_000;
          if (fc.parsed.scaleMultiplier <= 1n) faceValue = scaleMoneyValue(faceValue, headers[faceCol]!, fc.rawText, tblScale, false);
        }
        let fairValue: number;
        if (vc.scaleSource === "banner" && explicitFvSc !== undefined && explicitFvSc !== tblScale) {
          fairValue = (Number(vc.parsed.displayedValueMicro) / 1_000_000) * explicitFvSc;
        } else {
          fairValue = Number(vc.parsed.valueMicro) / 1_000_000;
          if (vc.parsed.scaleMultiplier <= 1n) fairValue = scaleMoneyValue(fairValue, headers[fvCol]!, vc.rawText, tblScale, false);
        }
        parsed.push({
          policyId: lbl,
          faceValue,
          fairValue,
          tableIdx: pdfTblIdx,
          ref: { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${faceCol + 1}`, label: `${lbl} Face Value`, sourceKind: "pdf" },
          faceRef: { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${faceCol + 1}`, label: `${lbl} Face Value`, sourceKind: "pdf" },
          fvRef: { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${fvCol + 1}`, label: `${lbl} Fair Value`, sourceKind: "pdf" },
        });
      }
      if (parsed.length > 0) {
        const sig = parsed.map((x) => `${x.policyId.toLowerCase()}:${Math.round(x.faceValue ?? 0)}:${Math.round(x.fairValue ?? 0)}`).sort().join("|");
        if (!seenPdfSigs.has(sig)) {
          seenPdfSigs.add(sig);
          policies.push(...parsed);
          pdfTblIdx++;
        }
      }
      continue;
    }

    let pdfDec = 0;
    let pdfWhole = 0;
    for (const row of t.rows) {
      const m = matchLsField(row.label);
      if (!m || !PCT_KEYS.has(m.key)) continue;
      const c0 = row.cells[0];
      if (!c0 || !c0.parsed || c0.parsed.isPercent || c0.parsed.isBps) continue;
      const rawV = Number((c0.scaleSource === "banner" ? c0.parsed.displayedValueMicro : c0.parsed.valueMicro)) / 1_000_000;
      if (/%|\b(?:pct|percent)\b/i.test(row.label)) {
        if (Math.abs(rawV) >= 1.5 && Math.abs(rawV) <= 500) pdfWhole++;
        continue;
      }
      if (Math.abs(rawV) > 0 && Math.abs(rawV) < (LOW_RATE_KEYS.has(m.key) ? 0.35 : 1.5)) pdfDec++;
      else if (Math.abs(rawV) >= 1.5 && Math.abs(rawV) <= 500) pdfWhole++;
    }
    const pdfUsesDec = pdfDec > 0 && pdfDec > pdfWhole;

    for (let ri = 0; ri < t.rows.length; ri++) {
      const row = t.rows[ri]!;
      const matched = matchLsField(row.label);
      if (!matched || fields[matched.key]) continue;
      const isMoney = MONEY_KEYS.has(matched.key);
      const cand = row.cells.find((c) => {
        if (!c.parsed) return false;
        return isMoney
          ? !c.parsed.isPercent && !c.parsed.isBps
          : !(c.parsed.currency && !c.parsed.isPercent && !c.parsed.isBps);
      });
      if (!cand) continue;
      const explicitSc = isMoney ? detectLabelScale(row.label) : undefined;
      let v: number;
      if (isMoney && cand.scaleSource === "banner" && explicitSc !== undefined && explicitSc !== tblScale) {
        v = (Number(cand.parsed.displayedValueMicro) / 1_000_000) * explicitSc;
      } else {
        v = Number((!isMoney && cand.scaleSource === "banner" ? cand.parsed.displayedValueMicro : cand.parsed.valueMicro)) / 1_000_000;
        if (isMoney && cand.parsed.scaleMultiplier <= 1n) {
          v = scaleMoneyValue(v, row.label, cand.rawText, tblScale, false);
        }
      }
      if (!isMoney && PCT_KEYS.has(matched.key)) {
        const explicitPct = /%|\b(?:pct|percent)\b/i.test(row.label);
        v = normalizePctValue(v, false, cand.parsed.isPercent, cand.parsed.isBps, explicitPct ? false : pdfUsesDec);
      } else if (matched.key === "waLifeExpectancyYrs" && matched.leInMonths) {
        v = v / 12;
      } else if (matched.key === "reserveRunwayMonths" && /\(\s*(?:yrs?|years?)\s*\)/i.test(row.label)) {
        v = v * 12;
      }
      fields[matched.key] = {
        value: v,
        ref: { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${cand.colIndex + 1}`, label: row.label, sourceKind: "pdf" },
        rawText: cand.rawText,
      };
    }
  }

  return { fields, policies, currency, periodLabel, hasDomainAnchor, hasExclusionSignal, formulaErrors: [], warnings };
}

function finiteOpt(v: number | undefined, fallback: number): number {
  return v !== undefined && Number.isFinite(v) ? v : fallback;
}

export function runLifeSettlementAudit(
  source: XlsxWorkbookModel | PdfExtractionResult,
  opts: LifeSettlementAuditOptions = {},
): LifeSettlementReport {
  const matDollars = Math.max(0, finiteOpt(opts.materialityDollars, 10_000));
  const pctTol = Math.max(0.05, Math.min(5.0, finiteOpt(opts.pctTolerance, 0.35)));
  const maxLeYrs = Math.max(3, Math.min(18, finiteOpt(opts.maxLeYrs, 9.0)));
  const minAeRatioPct = Math.max(50, Math.min(120, finiteOpt(opts.minAeRatioPct, 85.0)));
  const maxCarrierPct = Math.max(5, Math.min(30, finiteOpt(opts.maxCarrierPct, 15.0)));
  const minPremReserveMos = Math.max(6, Math.min(60, finiteOpt(opts.minPremReserveMos, 24.0)));

  const isXlsx = "sheets" in source;
  const bundle = isXlsx ? extractFromWorkbook(source, opts) : extractFromPdf(source, opts);
  const { fields: f, policies, currency, periodLabel, hasDomainAnchor, hasExclusionSignal, formulaErrors, warnings } = bundle;

  const emptyReport = (reason: string): LifeSettlementReport => ({
    version: CROSSFOOT_VERSION,
    sourceName: source.fileName,
    periodLabel,
    currency,
    overallStatus: "INCOMPLETE",
    passCount: 0,
    warningCount: 0,
    failCount: 0,
    metrics: { policyCount: 0, lsScore: 0, lsGrade: "N/A" },
    policies: [],
    checks: [],
    warnings: [...warnings, reason],
  });

  if (hasExclusionSignal || !hasDomainAnchor || Object.keys(f).length < 2) {
    return emptyReport(
      "No Life-Settlement, Longevity-Swap, or Mortality-Bond actuarial schedule detected (requires >= 2 domain anchors such as Face Value / Net Death Benefit, Life Expectancy, A/E Mortality Ratio, PV Future Premiums, or Premium Reserve Runway).",
    );
  }

  const checks: LifeSettlementCheck[] = [];

  if (formulaErrors.length > 0) {
    checks.push({
      id: "LS-ERR",
      kind: "LS_FORMULA_INTEGRITY",
      category: "Formula & Data Integrity",
      title: "Zero Spreadsheet Formula Errors (#DIV/0!, #REF!, #VALUE!, #NAME?, #N/A, #NUM!)",
      status: "FAIL",
      expectedValue: 0,
      actualValue: formulaErrors.length,
      unit: "COUNT",
      detail: `Detected ${formulaErrors.length} formula error cell${formulaErrors.length === 1 ? "" : "s"} (${formulaErrors.slice(0, 4).map((e) => `${e.sheet}!${e.address} ${e.label}`).join(", ")}).`,
      refs: formulaErrors.slice(0, 8),
    });
  }

  const totalFace = f.totalFaceValue?.value;
  const portFv = f.portfolioFairValue?.value;
  const pvDeath = f.pvDeathBenefits?.value;
  const pvPrem = f.pvFuturePremiums !== undefined ? Math.abs(f.pvFuturePremiums.value) : undefined;
  const pvServ = f.pvServicingCosts !== undefined ? Math.abs(f.pvServicingCosts.value) : undefined;
  const repFvFace = f.fvToFacePct?.value;
  const waLe = f.waLifeExpectancyYrs?.value;
  const waAge = f.waInsuredAgeYrs?.value;
  const actMat = f.actualMaturities?.value;
  const expMat = f.expectedMaturities?.value;
  const repAe = f.aeMortalityRatioPct?.value;
  const irr = f.discountRateIrrPct?.value;
  const annPrem = f.annualPremiums !== undefined ? Math.abs(f.annualPremiums.value) : undefined;
  const moBurn = f.monthlyPremiumBurn !== undefined ? Math.abs(f.monthlyPremiumBurn.value) : undefined;
  const repPremFace = f.premiumToFacePct?.value;
  const premRes = f.premiumReserve?.value;
  const repRunway = f.reserveRunwayMonths?.value;
  const debt = f.creditFacilityDebt !== undefined ? Math.abs(f.creditFacilityDebt.value) : undefined;
  const repLtv = f.facilityLtvPct?.value;
  const fundNav = f.fundNav?.value;
  const swapAtt = f.swapAttachmentPct?.value;
  const swapExh = f.swapExhaustionPct?.value;

  // LS-NEG: Non-negative & bounded actuarial sanity guards (signed deduction/outflow items normalized above)
  const negItems: Array<{ name: string; val: number; ref: LifeSettlementCellRef }> = [];
  for (const [label, fld, strictPos] of [
    ["Total Face Value", f.totalFaceValue, true],
    ["Portfolio Fair Value", f.portfolioFairValue, true],
    ["PV of Death Benefits", f.pvDeathBenefits, true],
    ["FV / Face (%)", f.fvToFacePct, false],
    ["Weighted-Avg Life Expectancy (Yrs)", f.waLifeExpectancyYrs, true],
    ["Weighted-Avg Insured Age (Yrs)", f.waInsuredAgeYrs, true],
    ["Actual Maturities", f.actualMaturities, false],
    ["Expected Maturities", f.expectedMaturities, true],
    ["A/E Mortality Ratio (%)", f.aeMortalityRatioPct, false],
    ["Discount Rate (IRR %)", f.discountRateIrrPct, true],
    ["Premium / Face (%)", f.premiumToFacePct, false],
    ["Premium Reserve", f.premiumReserve, false],
    ["Reserve Runway (Mos)", f.reserveRunwayMonths, false],
    ["Facility LTV (%)", f.facilityLtvPct, false],
  ] as Array<[string, ExtractedField | undefined, boolean]>) {
    if (fld && (!Number.isFinite(fld.value) || (strictPos ? fld.value <= 0 : fld.value < 0))) {
      negItems.push({ name: label, val: fld.value, ref: fld.ref });
    }
  }
  if (f.waInsuredAgeYrs && (f.waInsuredAgeYrs.value < 18 || f.waInsuredAgeYrs.value > 115) && !negItems.some((x) => x.ref === f.waInsuredAgeYrs!.ref)) {
    negItems.push({ name: "Weighted-Avg Insured Age (Yrs)", val: f.waInsuredAgeYrs.value, ref: f.waInsuredAgeYrs.ref });
  }
  if (f.fvToFacePct && f.fvToFacePct.value > 100 && !negItems.some((x) => x.ref === f.fvToFacePct!.ref)) {
    negItems.push({ name: "FV / Face (%)", val: f.fvToFacePct.value, ref: f.fvToFacePct.ref });
  }
  for (const p of policies) {
    if (p.faceValue !== undefined && p.faceValue <= 0 && p.faceRef) negItems.push({ name: `${p.policyId} Face Value`, val: p.faceValue, ref: p.faceRef });
    if (p.fairValue !== undefined && p.fairValue < 0 && p.fvRef) negItems.push({ name: `${p.policyId} Fair Value`, val: p.fairValue, ref: p.fvRef });
  }
  if (negItems.length > 0) {
    checks.push({
      id: "LS-NEG",
      kind: "LS_FORMULA_INTEGRITY",
      category: "Formula & Data Integrity",
      title: "Non-Negative & Actuarial Domain Bounds (Face, Fair Value, LE, Age, Mortality & Reserves)",
      status: "FAIL",
      expectedValue: 0,
      actualValue: negItems.length,
      unit: "COUNT",
      detail: `Invalid negative/out-of-bounds values detected for ${negItems.map((x) => `${x.name} (${x.val})`).join(", ")}.`,
      refs: negItems.map((x) => x.ref),
    });
  }

  // LS-01: Actuarial Fair Value Waterfall: Portfolio FV = PV(Death Benefits) − PV(Future Premiums) − PV(Servicing Costs)
  if (portFv !== undefined && pvDeath !== undefined && (pvPrem !== undefined || pvServ !== undefined)) {
    const expFv = pvDeath - (pvPrem ?? 0) - (pvServ ?? 0);
    const diff = Math.abs(portFv - expFv);
    const tol = Math.max(matDollars, Math.abs(pvDeath) * 0.002);
    checks.push({
      id: "LS-01",
      kind: "LS_VALUATION_BRIDGE",
      category: "Actuarial Fair Value & Discounted Cash Flow Bridge",
      title: "Portfolio Fair Value = PV(Death Benefits) − PV(Future Premiums) − PV(Servicing Costs)",
      status: diff <= tol ? "PASS" : "FAIL",
      expectedValue: expFv,
      actualValue: portFv,
      unit: "MONEY",
      detail:
        diff <= tol
          ? `Portfolio Fair Value (${fmtMoney(portFv, currency)}) ties to PV(Death Benefits ${fmtMoney(pvDeath, currency)}) − PV(Premiums/Servicing) = ${fmtMoney(expFv, currency)}.`
          : `ACTUARIAL DCF BRIDGE BREAK: Reported Fair Value (${fmtMoney(portFv, currency)}) vs PV waterfall (${fmtMoney(expFv, currency)}).`,
      refs: [f.portfolioFairValue!.ref, f.pvDeathBenefits!.ref, f.pvFuturePremiums?.ref, f.pvServicingCosts?.ref].filter(Boolean) as LifeSettlementCellRef[],
    });
  }

  // LS-02A / LS-02: Fair Value / Face Value Ratio (%) & Overvaluation Guard
  const rawFvFace = portFv !== undefined && totalFace !== undefined && totalFace > 0 ? (portFv / totalFace) * 100 : undefined;
  const compFvFace = rawFvFace !== undefined && Number.isFinite(rawFvFace) ? rawFvFace : undefined;
  if (repFvFace !== undefined && compFvFace !== undefined) {
    const diff = Math.abs(repFvFace - compFvFace);
    checks.push({
      id: "LS-02A",
      kind: "LS_VALUATION_BRIDGE",
      category: "Actuarial Fair Value & Discounted Cash Flow Bridge",
      title: "Fair Value / Total Face Value (%) Reconciliation",
      status: diff <= pctTol ? "PASS" : "FAIL",
      expectedValue: compFvFace,
      actualValue: repFvFace,
      unit: "PCT",
      detail:
        diff <= pctTol
          ? `Reported FV/Face (${fmtPct(repFvFace)}) ties to ${fmtMoney(portFv, currency)} / ${fmtMoney(totalFace, currency)} = ${fmtPct(compFvFace)}.`
          : `FV/FACE BREAK: Reported (${fmtPct(repFvFace)}) vs computed ${fmtPct(compFvFace)}.`,
      refs: [f.fvToFacePct!.ref, f.portfolioFairValue!.ref, f.totalFaceValue!.ref],
    });
  }
  const worstFvFace = repFvFace !== undefined && compFvFace !== undefined ? Math.max(repFvFace, compFvFace) : (compFvFace ?? repFvFace);
  if (worstFvFace !== undefined) {
    const st = worstFvFace > 55.0 ? "FAIL" : worstFvFace > 38.0 ? "WARN" : "PASS";
    checks.push({
      id: "LS-02",
      kind: "LS_VALUATION_BRIDGE",
      category: "Actuarial Fair Value & Discounted Cash Flow Bridge",
      title: "Portfolio Mark-to-Face Discipline (<= 38.0% / Hard Overvaluation > 55.0%)",
      status: st,
      expectedValue: 38.0,
      actualValue: worstFvFace,
      unit: "PCT",
      detail:
        st === "PASS"
          ? `Portfolio FV/Face (${fmtPct(worstFvFace)}) is within institutional life-settlement mark discipline (<= 38.0%).`
          : st === "FAIL"
            ? `OVERVALUATION BREACH: FV/Face (${fmtPct(worstFvFace)}) exceeds 55.0% hard mark-to-face ceiling.`
            : `Elevated Mark-to-Face: ${fmtPct(worstFvFace)} exceeds 38.0% watch ceiling (verify LE assumptions).`,
      refs: [f.fvToFacePct?.ref, f.portfolioFairValue?.ref, f.totalFaceValue?.ref].filter(Boolean) as LifeSettlementCellRef[],
    });
  }

  // LS-03: Weighted-Average Life Expectancy (LE) Tail-Longevity Cap
  if (waLe !== undefined) {
    const st = waLe > 14.0 ? "FAIL" : waLe > maxLeYrs ? "WARN" : "PASS";
    checks.push({
      id: "LS-03",
      kind: "LS_MORTALITY_LONGEVITY",
      category: "Mortality Experience, Life Expectancy & Longevity Risk",
      title: `Weighted-Average Life Expectancy Ceiling (<= ${maxLeYrs.toFixed(1)} yrs / Hard Tail Risk > 14.0 yrs)`,
      status: st,
      expectedValue: maxLeYrs,
      actualValue: waLe,
      unit: "YEARS",
      detail:
        st === "PASS"
          ? `Weighted-Average LE (${fmtYrs(waLe)}) is within institutional longevity target (<= ${fmtYrs(maxLeYrs)}).`
          : st === "FAIL"
            ? `EXTREME LONGEVITY TAIL RISK: Weighted-Avg LE (${fmtYrs(waLe)}) exceeds 14.0-year hard ceiling.`
            : `Extended Life Expectancy: ${fmtYrs(waLe)} exceeds ${fmtYrs(maxLeYrs)} target ceiling.`,
      refs: [f.waLifeExpectancyYrs!.ref],
    });
  }

  // LS-04A / LS-04: Actual-to-Expected (A/E) Mortality Ratio (%)
  const rawAe = actMat !== undefined && expMat !== undefined && expMat > 0 ? (actMat / expMat) * 100 : undefined;
  const compAe = rawAe !== undefined && Number.isFinite(rawAe) ? rawAe : undefined;
  if (repAe !== undefined && compAe !== undefined) {
    const diff = Math.abs(repAe - compAe);
    checks.push({
      id: "LS-04A",
      kind: "LS_MORTALITY_LONGEVITY",
      category: "Mortality Experience, Life Expectancy & Longevity Risk",
      title: "Actual-to-Expected (A/E) Mortality Ratio (%) = Actual Maturities / Expected Maturities",
      status: diff <= Math.max(pctTol, 0.5) ? "PASS" : "FAIL",
      expectedValue: compAe,
      actualValue: repAe,
      unit: "PCT",
      detail:
        diff <= Math.max(pctTol, 0.5)
          ? `A/E Mortality Ratio (${fmtPct(repAe)}) ties to ${fmtMoney(actMat, currency)} / ${fmtMoney(expMat, currency)} = ${fmtPct(compAe)}.`
          : `A/E MORTALITY RATIO BREAK: Reported (${fmtPct(repAe)}) vs computed ${fmtPct(compAe)}.`,
      refs: [f.aeMortalityRatioPct!.ref, f.actualMaturities!.ref, f.expectedMaturities!.ref],
    });
  }
  const worstAe = repAe !== undefined && compAe !== undefined ? Math.min(repAe, compAe) : (compAe ?? repAe);
  if (worstAe !== undefined) {
    const st = worstAe < 70.0 ? "FAIL" : worstAe < minAeRatioPct ? "WARN" : "PASS";
    checks.push({
      id: "LS-04",
      kind: "LS_MORTALITY_LONGEVITY",
      category: "Mortality Experience, Life Expectancy & Longevity Risk",
      title: `Actual-to-Expected (A/E) Mortality Floor (>= ${minAeRatioPct.toFixed(1)}% / Hard Extension < 70.0%)`,
      status: st,
      expectedValue: minAeRatioPct,
      actualValue: worstAe,
      unit: "PCT",
      detail:
        st === "PASS"
          ? `A/E Mortality Ratio (${fmtPct(worstAe)}) tracks actuarial mortality tables (>= ${fmtPct(minAeRatioPct)}).`
          : st === "FAIL"
            ? `LONGEVITY EXTENSION BREACH: A/E Mortality (${fmtPct(worstAe)}) fell below 70.0% — LE underwriters materially underestimated survival.`
            : `Soft Mortality Experience: A/E Ratio (${fmtPct(worstAe)}) is below ${fmtPct(minAeRatioPct)} watch floor.`,
      refs: [f.aeMortalityRatioPct?.ref, f.actualMaturities?.ref, f.expectedMaturities?.ref].filter(Boolean) as LifeSettlementCellRef[],
    });
  }

  // LS-05 / LS-05A: Actuarial Discount Rate (IRR) Floor & COI / Premium-to-Face Drag
  if (irr !== undefined) {
    const st = irr < 7.0 ? "FAIL" : irr < 10.0 ? "WARN" : "PASS";
    checks.push({
      id: "LS-05",
      kind: "LS_VALUATION_BRIDGE",
      category: "Actuarial Fair Value & Discounted Cash Flow Bridge",
      title: "Actuarial Valuation Discount Rate (IRR) Floor (>= 10.0% / Aggressive < 7.0%)",
      status: st,
      expectedValue: 10.0,
      actualValue: irr,
      unit: "PCT",
      detail:
        st === "PASS"
          ? `Valuation Discount Rate (${fmtPct(irr)}) satisfies institutional life-settlement IRR discipline (>= 10.0%).`
          : st === "FAIL"
            ? `AGGRESSIVE IRR MARKUP: Discount Rate (${fmtPct(irr)}) is below 7.0% hard valuation floor.`
            : `Tight Valuation IRR: ${fmtPct(irr)} is below 10.0% institutional benchmark.`,
      refs: [f.discountRateIrrPct!.ref],
    });
  }
  const rawPremFace = annPrem !== undefined && totalFace !== undefined && totalFace > 0 ? (annPrem / totalFace) * 100 : undefined;
  const compPremFace = rawPremFace !== undefined && Number.isFinite(rawPremFace) ? rawPremFace : undefined;
  if (repPremFace !== undefined && compPremFace !== undefined) {
    const diff = Math.abs(repPremFace - compPremFace);
    checks.push({
      id: "LS-05A",
      kind: "LS_LIQUIDITY_LEVERAGE",
      category: "Premium Burden, Reserve Runway & Credit Facility",
      title: "Annual Premium / Total Face Value (%) Reconciliation",
      status: diff <= pctTol ? "PASS" : "FAIL",
      expectedValue: compPremFace,
      actualValue: repPremFace,
      unit: "PCT",
      detail:
        diff <= pctTol
          ? `Premium-to-Face (${fmtPct(repPremFace)}) ties to ${fmtMoney(annPrem, currency)} / ${fmtMoney(totalFace, currency)} = ${fmtPct(compPremFace)}.`
          : `PREMIUM/FACE BREAK: Reported (${fmtPct(repPremFace)}) vs computed ${fmtPct(compPremFace)}.`,
      refs: [f.premiumToFacePct!.ref, f.annualPremiums!.ref, f.totalFaceValue!.ref],
    });
  }
  const worstPremFace = repPremFace !== undefined && compPremFace !== undefined ? Math.max(repPremFace, compPremFace) : (compPremFace ?? repPremFace);
  if (worstPremFace !== undefined) {
    const st = worstPremFace > 8.0 ? "FAIL" : worstPremFace > 5.0 ? "WARN" : "PASS";
    checks.push({
      id: "LS-05B",
      kind: "LS_LIQUIDITY_LEVERAGE",
      category: "Premium Burden, Reserve Runway & Credit Facility",
      title: "Annual COI / Premium-to-Face Drag Ceiling (<= 5.0% / Hard COI Spike > 8.0%)",
      status: st,
      expectedValue: 5.0,
      actualValue: worstPremFace,
      unit: "PCT",
      detail:
        st === "PASS"
          ? `Annual Premium-to-Face (${fmtPct(worstPremFace)}) is sustainable (<= 5.0%).`
          : st === "FAIL"
            ? `COI DRAG BREACH: Annual Premium/Face (${fmtPct(worstPremFace)}) exceeds 8.0% lapse-risk ceiling.`
            : `Elevated COI Burden: ${fmtPct(worstPremFace)} exceeds 5.0% watch threshold.`,
      refs: [f.premiumToFacePct?.ref, f.annualPremiums?.ref, f.totalFaceValue?.ref].filter(Boolean) as LifeSettlementCellRef[],
    });
  }

  // LS-06A / LS-06: Premium Reserve Liquidity Runway (Months)
  const effMoBurn = moBurn ?? (annPrem !== undefined && annPrem > 0 ? annPrem / 12 : undefined);
  const rawRunway = premRes !== undefined && effMoBurn !== undefined && effMoBurn > 0 ? premRes / effMoBurn : undefined;
  const compRunway = rawRunway !== undefined && Number.isFinite(rawRunway) ? rawRunway : undefined;
  if (repRunway !== undefined && compRunway !== undefined) {
    const diff = Math.abs(repRunway - compRunway);
    checks.push({
      id: "LS-06A",
      kind: "LS_LIQUIDITY_LEVERAGE",
      category: "Premium Burden, Reserve Runway & Credit Facility",
      title: "Premium Reserve Runway (Months) = Premium Reserve / Monthly Premium Burn",
      status: diff <= Math.max(0.5, compRunway * 0.02) ? "PASS" : "FAIL",
      expectedValue: compRunway,
      actualValue: repRunway,
      unit: "MONTHS",
      detail:
        diff <= Math.max(0.5, compRunway * 0.02)
          ? `Reserve Runway (${fmtMos(repRunway)}) ties to ${fmtMoney(premRes, currency)} / ${fmtMoney(effMoBurn, currency)}/mo = ${fmtMos(compRunway)}.`
          : `RESERVE RUNWAY BREAK: Reported (${fmtMos(repRunway)}) vs computed ${fmtMos(compRunway)}.`,
      refs: [f.reserveRunwayMonths!.ref, f.premiumReserve!.ref, f.monthlyPremiumBurn?.ref ?? f.annualPremiums?.ref].filter(Boolean) as LifeSettlementCellRef[],
    });
  }
  const worstRunway = repRunway !== undefined && compRunway !== undefined ? Math.min(repRunway, compRunway) : (compRunway ?? repRunway);
  if (worstRunway !== undefined) {
    const st = worstRunway < 12.0 ? "FAIL" : worstRunway < minPremReserveMos ? "WARN" : "PASS";
    checks.push({
      id: "LS-06",
      kind: "LS_LIQUIDITY_LEVERAGE",
      category: "Premium Burden, Reserve Runway & Credit Facility",
      title: `Premium Reserve Liquidity Runway Floor (>= ${minPremReserveMos.toFixed(1)} mos / Hard Lapse Risk < 12.0 mos)`,
      status: st,
      expectedValue: minPremReserveMos,
      actualValue: worstRunway,
      unit: "MONTHS",
      detail:
        st === "PASS"
          ? `Premium Reserve Runway (${fmtMos(worstRunway)}) protects policy portfolio against lapse (>= ${fmtMos(minPremReserveMos)}).`
          : st === "FAIL"
            ? `CRITICAL LAPSE LIQUIDITY BREACH: Reserve Runway (${fmtMos(worstRunway)}) fell below 12.0-month hard floor.`
            : `Tight Liquidity Buffer: Reserve Runway (${fmtMos(worstRunway)}) is below ${fmtMos(minPremReserveMos)} target.`,
      refs: [f.reserveRunwayMonths?.ref, f.premiumReserve?.ref, f.annualPremiums?.ref].filter(Boolean) as LifeSettlementCellRef[],
    });
  }

  // LS-07A / LS-07B / LS-07C: Fund NAV Bridge & Credit Facility LTV
  if (fundNav !== undefined && portFv !== undefined && (premRes !== undefined || debt !== undefined)) {
    const expNav = portFv + (premRes ?? 0) - (debt ?? 0);
    const diff = Math.abs(fundNav - expNav);
    const tol = Math.max(matDollars, Math.abs(portFv) * 0.002);
    checks.push({
      id: "LS-07A",
      kind: "LS_LIQUIDITY_LEVERAGE",
      category: "Premium Burden, Reserve Runway & Credit Facility",
      title: "Fund NAV = Portfolio Fair Value + Premium Reserve − Credit Facility Debt",
      status: diff <= tol ? "PASS" : "FAIL",
      expectedValue: expNav,
      actualValue: fundNav,
      unit: "MONEY",
      detail:
        diff <= tol
          ? `Fund NAV (${fmtMoney(fundNav, currency)}) ties to FV (${fmtMoney(portFv, currency)}) + Reserve (${fmtMoney(premRes ?? 0, currency)}) − Debt (${fmtMoney(debt ?? 0, currency)}).`
          : `FUND NAV BRIDGE BREAK: Reported NAV (${fmtMoney(fundNav, currency)}) vs implied ${fmtMoney(expNav, currency)}.`,
      refs: [f.fundNav!.ref, f.portfolioFairValue!.ref, f.premiumReserve?.ref, f.creditFacilityDebt?.ref].filter(Boolean) as LifeSettlementCellRef[],
    });
  }
  const rawLtv = debt !== undefined && portFv !== undefined && portFv > 0 ? (debt / portFv) * 100 : undefined;
  const compLtv = rawLtv !== undefined && Number.isFinite(rawLtv) ? rawLtv : undefined;
  if (repLtv !== undefined && compLtv !== undefined) {
    const diff = Math.abs(repLtv - compLtv);
    checks.push({
      id: "LS-07B",
      kind: "LS_LIQUIDITY_LEVERAGE",
      category: "Premium Burden, Reserve Runway & Credit Facility",
      title: "Credit Facility LTV (%) = Credit Facility Debt / Portfolio Fair Value",
      status: diff <= pctTol ? "PASS" : "FAIL",
      expectedValue: compLtv,
      actualValue: repLtv,
      unit: "PCT",
      detail:
        diff <= pctTol
          ? `Facility LTV (${fmtPct(repLtv)}) ties to ${fmtMoney(debt, currency)} / ${fmtMoney(portFv, currency)} = ${fmtPct(compLtv)}.`
          : `FACILITY LTV BREAK: Reported (${fmtPct(repLtv)}) vs computed ${fmtPct(compLtv)}.`,
      refs: [f.facilityLtvPct!.ref, f.creditFacilityDebt!.ref, f.portfolioFairValue!.ref],
    });
  }
  const worstLtv = repLtv !== undefined && compLtv !== undefined ? Math.max(repLtv, compLtv) : (compLtv ?? repLtv);
  if (worstLtv !== undefined) {
    const st = worstLtv > 50.0 ? "FAIL" : worstLtv > 35.0 ? "WARN" : "PASS";
    checks.push({
      id: "LS-07",
      kind: "LS_LIQUIDITY_LEVERAGE",
      category: "Premium Burden, Reserve Runway & Credit Facility",
      title: "Portfolio Credit Facility LTV Ceiling (<= 35.0% / Hard Covenant Breach > 50.0%)",
      status: st,
      expectedValue: 35.0,
      actualValue: worstLtv,
      unit: "PCT",
      detail:
        st === "PASS"
          ? `Facility LTV (${fmtPct(worstLtv)}) is comfortably within life-settlement borrowing cap (<= 35.0%).`
          : st === "FAIL"
            ? `FACILITY LTV BREACH: LTV (${fmtPct(worstLtv)}) exceeded 50.0% hard margin-call limit.`
            : `Elevated Facility Leverage: LTV (${fmtPct(worstLtv)}) exceeds 35.0% target.`,
      refs: [f.facilityLtvPct?.ref, f.creditFacilityDebt?.ref, f.portfolioFairValue?.ref].filter(Boolean) as LifeSettlementCellRef[],
    });
  }

  // LS-08: Longevity Swap / Mortality Bond Attachment < Exhaustion Ordering
  if (swapAtt !== undefined && swapExh !== undefined) {
    const validOrder = swapAtt > 0 && swapExh > swapAtt;
    checks.push({
      id: "LS-08",
      kind: "LS_MORTALITY_LONGEVITY",
      category: "Mortality Experience, Life Expectancy & Longevity Risk",
      title: "Longevity Swap / Mortality Bond Attachment < Exhaustion Ordering",
      status: validOrder ? "PASS" : "FAIL",
      expectedValue: swapAtt,
      actualValue: swapExh,
      unit: "PCT",
      detail: validOrder
        ? `Longevity layer attachment (${fmtPct(swapAtt)}) is strictly below exhaustion (${fmtPct(swapExh)}).`
        : `INVALID LONGEVITY LAYER: Attachment (${fmtPct(swapAtt)}) must be positive and strictly below Exhaustion (${fmtPct(swapExh)}).`,
      refs: [f.swapAttachmentPct!.ref, f.swapExhaustionPct!.ref],
    });
  }

  // LS-09A..D: Multi-Policy Schedule Tie-Out & Single-Insured / Carrier Concentration
  let scheduleSumFaceValue: number | undefined;
  let scheduleSumFairValue: number | undefined;
  let maxPolicySharePct: number | undefined;
  let maxCarrierSharePct: number | undefined;

  if (policies.length > 0) {
    const groups = new Map<number, LifeSettlementPolicyRow[]>();
    for (const p of policies) {
      const k = p.tableIdx ?? 0;
      const arr = groups.get(k) ?? [];
      arr.push(p);
      groups.set(k, arr);
    }
    const gList = [...groups.values()];

    if (totalFace !== undefined) {
      let bestSum = 0;
      let bestDiff = Infinity;
      let bestGrp = gList[0]!;
      for (const grp of gList) {
        const s = grp.reduce((a, x) => a + (x.faceValue ?? 0), 0);
        const d = Math.abs(s - totalFace);
        if (d < bestDiff) {
          bestDiff = d;
          bestSum = s;
          bestGrp = grp;
        }
      }
      scheduleSumFaceValue = bestSum;
      const tol = Math.max(matDollars, Math.abs(totalFace) * 0.005);
      checks.push({
        id: "LS-09A",
        kind: "LS_POLICY_SCHEDULE",
        category: "Policy Schedule & Carrier Concentration",
        title: "Policy Schedule Sum of Face Values = Reported Total Face Value",
        status: bestDiff <= tol ? "PASS" : "FAIL",
        expectedValue: totalFace,
        actualValue: bestSum,
        unit: "MONEY",
        detail:
          bestDiff <= tol
            ? `${bestGrp.length} policies sum to ${fmtMoney(bestSum, currency)}, tying to reported Total Face Value (${fmtMoney(totalFace, currency)}).`
            : `POLICY SCHEDULE FACE BREAK: Sum of ${bestGrp.length} policies (${fmtMoney(bestSum, currency)}) vs reported Total Face Value (${fmtMoney(totalFace, currency)}).`,
        refs: [f.totalFaceValue!.ref, ...bestGrp.slice(0, 4).map((x) => x.faceRef).filter(Boolean) as LifeSettlementCellRef[]],
      });
    } else {
      scheduleSumFaceValue = gList[0]!.reduce((a, x) => a + (x.faceValue ?? 0), 0);
    }

    const fvGroups = gList.filter((grp) => grp.some((x) => x.fairValue !== undefined));
    if (portFv !== undefined && fvGroups.length > 0) {
      let bestSum = 0;
      let bestDiff = Infinity;
      let bestGrp = fvGroups[0]!;
      for (const grp of fvGroups) {
        const s = grp.reduce((a, x) => a + (x.fairValue ?? 0), 0);
        const d = Math.abs(s - portFv);
        if (d < bestDiff) {
          bestDiff = d;
          bestSum = s;
          bestGrp = grp;
        }
      }
      scheduleSumFairValue = bestSum;
      const tol = Math.max(matDollars, Math.abs(portFv) * 0.005);
      checks.push({
        id: "LS-09B",
        kind: "LS_POLICY_SCHEDULE",
        category: "Policy Schedule & Carrier Concentration",
        title: "Policy Schedule Sum of Fair Values = Reported Portfolio Fair Value",
        status: bestDiff <= tol ? "PASS" : "FAIL",
        expectedValue: portFv,
        actualValue: bestSum,
        unit: "MONEY",
        detail:
          bestDiff <= tol
            ? `${bestGrp.length} policies sum to ${fmtMoney(bestSum, currency)}, tying to reported Portfolio Fair Value (${fmtMoney(portFv, currency)}).`
            : `POLICY SCHEDULE FV BREAK: Sum of ${bestGrp.length} policies (${fmtMoney(bestSum, currency)}) vs reported Portfolio FV (${fmtMoney(portFv, currency)}).`,
        refs: [f.portfolioFairValue!.ref, ...bestGrp.slice(0, 4).map((x) => x.fvRef).filter(Boolean) as LifeSettlementCellRef[]],
      });
    }

    let worstPolShare = -1;
    let worstPolId = "";
    let worstPolRef: LifeSettlementCellRef | undefined;
    let worstCarShare = -1;
    let worstCarName = "";
    let worstCarRefs: LifeSettlementCellRef[] = [];

    for (const grp of gList) {
      if (grp.length < 1) continue;
      const gFace = grp.reduce((a, x) => a + (x.faceValue ?? 0), 0);
      const denom = totalFace && totalFace > 0 ? totalFace : gFace;
      if (denom <= 0) continue;

      const byCar = new Map<string, { display: string; amt: number; refs: LifeSettlementCellRef[] }>();
      for (const p of grp) {
        const sh = ((p.faceValue ?? 0) / denom) * 100;
        if (sh > worstPolShare) {
          worstPolShare = sh;
          worstPolId = p.policyId;
          worstPolRef = p.faceRef ?? p.ref;
        }
        if (p.carrier && p.faceValue !== undefined) {
          const disp = p.carrier.trim();
          if (!disp || /^(?:[-—–]+|n\/a|na|tbd|none|other|all\s+other|misc(?:ellaneous)?|unknown|unassigned|various(?:\s+(?:carriers?|insurers?))?|multiple(?:\s+(?:carriers?|insurers?))?)$/i.test(disp)) continue;
          const ck = disp.toLowerCase();
          const cur = byCar.get(ck) ?? { display: disp, amt: 0, refs: [] };
          cur.amt += p.faceValue;
          if (p.faceRef && cur.refs.length < 4) cur.refs.push(p.faceRef);
          byCar.set(ck, cur);
        }
      }
      for (const e of byCar.values()) {
        const sh = (e.amt / denom) * 100;
        if (sh > worstCarShare) {
          worstCarShare = sh;
          worstCarName = e.display;
          worstCarRefs = e.refs;
        }
      }
    }

    if (worstPolId && worstPolShare >= 0) {
      maxPolicySharePct = worstPolShare;
      const st = maxPolicySharePct > 15.0 ? "FAIL" : maxPolicySharePct > 10.0 ? "WARN" : "PASS";
      checks.push({
        id: "LS-09C",
        kind: "LS_POLICY_SCHEDULE",
        category: "Policy Schedule & Carrier Concentration",
        title: "Single-Insured / Policy Face Concentration Cap (<= 10.0% / Hard Lumpiness > 15.0%)",
        status: st,
        expectedValue: 10.0,
        actualValue: maxPolicySharePct,
        unit: "PCT",
        detail:
          st === "PASS"
            ? `Largest single policy (${worstPolId}: ${fmtPct(maxPolicySharePct)}) is within mortality-diversification cap (<= 10.0%).`
            : st === "FAIL"
              ? `MORTALITY LUMPINESS BREACH: Single policy ${worstPolId} represents ${fmtPct(maxPolicySharePct)} (> 15.0%) of Total Face Value.`
              : `Elevated Single-Policy Concentration: ${worstPolId} is ${fmtPct(maxPolicySharePct)} of Total Face Value.`,
        refs: worstPolRef ? [worstPolRef] : [],
      });
    }

    if (worstCarName && worstCarShare >= 0) {
      maxCarrierSharePct = worstCarShare;
      const st = maxCarrierSharePct > 30.0 ? "FAIL" : maxCarrierSharePct > maxCarrierPct ? "WARN" : "PASS";
      checks.push({
        id: "LS-09D",
        kind: "LS_POLICY_SCHEDULE",
        category: "Policy Schedule & Carrier Concentration",
        title: `Single-Carrier Counterparty Exposure Cap (<= ${maxCarrierPct.toFixed(1)}% / Hard Cap 30.0%)`,
        status: st,
        expectedValue: maxCarrierPct,
        actualValue: maxCarrierSharePct,
        unit: "PCT",
        detail:
          st === "PASS"
            ? `Largest issuing carrier (${worstCarName}: ${fmtPct(maxCarrierSharePct)}) is within counterparty diversification cap (${fmtPct(maxCarrierPct)}).`
            : st === "FAIL"
              ? `CARRIER COUNTERPARTY BREACH: ${worstCarName} represents ${fmtPct(maxCarrierSharePct)} (> 30.0%) of Total Face Value.`
              : `Elevated Carrier Concentration: ${worstCarName} is ${fmtPct(maxCarrierSharePct)} of Total Face Value.`,
        refs: worstCarRefs,
      });
    }
  }

  if (checks.length === 0) {
    return emptyReport("Life-Settlement anchors detected, but insufficient actuarial metrics were present to compute deterministic checks.");
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARN").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: LifeSettlementReport["overallStatus"] = failCount > 0 ? "FAIL" : warningCount > 0 ? "WARN" : "PASS";

  let lsScore = Math.max(0, Math.round(100 - failCount * 20 - warningCount * 7));
  if (formulaErrors.length > 0 || negItems.length > 0) lsScore = Math.min(lsScore, 40);
  else if (failCount > 0) lsScore = Math.min(lsScore, 45);
  const lsGrade: LifeSettlementMetrics["lsGrade"] =
    lsScore >= 95 ? "A+" : lsScore >= 90 ? "A" : lsScore >= 80 ? "B" : lsScore >= 70 ? "C" : lsScore >= 60 ? "D" : "F";

  return {
    version: CROSSFOOT_VERSION,
    sourceName: source.fileName,
    periodLabel,
    currency,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      totalFaceValue: totalFace,
      portfolioFairValue: portFv,
      pvDeathBenefits: pvDeath,
      pvFuturePremiums: pvPrem,
      pvServicingCosts: pvServ,
      fvToFacePct: repFvFace ?? compFvFace,
      waLifeExpectancyYrs: waLe,
      waInsuredAgeYrs: waAge,
      actualMaturities: actMat,
      expectedMaturities: expMat,
      aeMortalityRatioPct: repAe ?? compAe,
      discountRateIrrPct: irr,
      annualPremiums: annPrem,
      monthlyPremiumBurn: effMoBurn,
      premiumToFacePct: repPremFace ?? compPremFace,
      premiumReserve: premRes,
      reserveRunwayMonths: repRunway ?? compRunway,
      creditFacilityDebt: debt,
      facilityLtvPct: repLtv ?? compLtv,
      fundNav: fundNav ?? (portFv !== undefined && debt !== undefined ? portFv + (premRes ?? 0) - debt : undefined),
      swapAttachmentPct: swapAtt,
      swapExhaustionPct: swapExh,
      policyCount: policies.length,
      scheduleSumFaceValue,
      scheduleSumFairValue,
      maxPolicySharePct,
      maxCarrierSharePct,
      lsScore,
      lsGrade,
    },
    policies,
    checks,
    warnings,
  };
}

function escapeMd(s: string): string {
  return s
    .replace(/[\x00-\x1f\x7f-\x9f\u00AD\u061C\u200B-\u200F\u2028-\u202E\u2060-\u2069\uFEFF]/g, "")
    .replace(/[|]/g, "\\|")
    .replace(/\r?\n/g, " ");
}

export function renderLifeSettlementMarkdown(report: LifeSettlementReport, engagement?: EngagementMetadata): string {
  const m = report.metrics;
  const ccy = report.currency || "USD";
  const lines: string[] = [
    `# Crossfoot Institutional Life-Settlement, Longevity-Swap & Mortality-Bond Audit (v${report.version})`,
    "",
    `- **Life-Settlement Fund / Issuer:** ${escapeMd(engagement?.clientName || report.sourceName)}`,
    `- **Period:** ${escapeMd(engagement?.engagementPeriod || report.periodLabel)} | **Currency:** ${escapeMd(ccy)}`,
    `- **Integrity Score:** **${m.lsScore}/100 (${m.lsGrade})** — **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail)`,
    "",
    "## Executive Actuarial, Mortality & Liquidity Metrics",
    "| Metric | Value | Metric | Value |",
    "|---|---:|---|---:|",
    `| Total Face Value | ${fmtMoney(m.totalFaceValue, ccy)} | Portfolio Fair Value | ${fmtMoney(m.portfolioFairValue, ccy)} |`,
    `| FV / Face Ratio | ${fmtPct(m.fvToFacePct)} | Valuation IRR (Discount Rate) | ${fmtPct(m.discountRateIrrPct)} |`,
    `| Weighted-Avg LE / Age | ${fmtYrs(m.waLifeExpectancyYrs)} / ${fmtYrs(m.waInsuredAgeYrs)} | A/E Mortality Ratio | ${fmtPct(m.aeMortalityRatioPct)} |`,
    `| Annual Premiums / COI Drag | ${fmtMoney(m.annualPremiums, ccy)} (${fmtPct(m.premiumToFacePct)}) | Premium Reserve / Runway | ${fmtMoney(m.premiumReserve, ccy)} (${fmtMos(m.reserveRunwayMonths)}) |`,
    `| Credit Facility Debt / LTV | ${fmtMoney(m.creditFacilityDebt, ccy)} (${fmtPct(m.facilityLtvPct)}) | Fund NAV | ${fmtMoney(m.fundNav, ccy)} |`,
    "",
    "## Deterministic Actuarial Proof Ledger",
    "| ID | Category | Proof | Status | Detail |",
    "|---|---|---|---|---|",
  ];
  for (const c of report.checks) {
    lines.push(`| ${escapeMd(c.id)} | ${escapeMd(c.category)} | ${escapeMd(c.title)} | **${c.status === "WARN" ? "WATCH" : c.status}** | ${escapeMd(c.detail)} |`);
  }
  if (report.warnings.length > 0) {
    lines.push("", "## Audit Scope Notes");
    for (const w of report.warnings) lines.push(`- ${escapeMd(w)}`);
  }
  return lines.join("\n");
}
