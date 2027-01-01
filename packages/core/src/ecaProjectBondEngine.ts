import { CROSSFOOT_VERSION, type EngagementMetadata, type PdfExtractionResult, type XlsxCellModel, type XlsxSheetModel, type XlsxWorkbookModel } from "./types.ts";
import { detectScaleBanner, parseFinancialNumber } from "./decimal.ts";

export interface EcaProjectBondAuditOptions {
  materialityDollars?: number;
  pctTolerance?: number;
  /** Maximum OECD ECA Export-Content Cover (%). Default 85.0% (Hard OECD Cap Breach > 95.0%). */
  maxEcaCoverPct?: number;
  /** Minimum Buyer Cash Down Payment (% of Eligible Export Contract). Default 15.0% (Hard OECD Breach < 10.0%). */
  minDownPaymentPct?: number;
  /** Minimum Project ADSCR (x). Default 1.30x (Hard Lock-Up / Default Breach < 1.10x). */
  minEcaDscrX?: number;
  /** Maximum OECD Consensus Repayment Tenor (Years). Default 15.0 yrs (Hard Ceiling > 22.0 yrs). */
  maxRepaymentTenorYrs?: number;
  currency?: string;
}

export type EcaProjectBondCheckKind =
  | "ECA_OECD_COVER"
  | "ECA_PRICING_COVERAGE"
  | "ECA_SOVEREIGN_TENOR"
  | "ECA_SYNDICATE_SCHEDULE"
  | "ECA_FORMULA_INTEGRITY";

export interface EcaProjectBondCellRef {
  sheet: string;
  address: string;
  label?: string;
  sourceKind?: "xlsx" | "pdf";
}

export interface EcaProjectBondCheck {
  id: string;
  kind: EcaProjectBondCheckKind;
  category: string;
  title: string;
  status: "PASS" | "WARN" | "FAIL";
  expectedValue?: number;
  actualValue?: number;
  unit?: "MONEY" | "PCT" | "MULT" | "YEARS" | "MONTHS" | "BPS" | "COUNT";
  detail: string;
  refs: EcaProjectBondCellRef[];
}

export interface EcaTrancheRow {
  trancheName: string;
  agency?: string;
  sovereignRating?: string;
  principal?: number;
  ecaCoveredAmt?: number;
  coverPct?: number;
  marginBps?: number;
  tenorYrs?: number;
  tableIdx?: number;
  ref?: EcaProjectBondCellRef;
  prinRef?: EcaProjectBondCellRef;
  covRef?: EcaProjectBondCellRef;
}

export interface EcaProjectBondMetrics {
  exportContractValue?: number;
  buyerDownPayment?: number;
  downPaymentPct?: number;
  totalExportFacility?: number;
  ecaCoveredTranche?: number;
  commercialTranche?: number;
  ecaCoverPct?: number;
  cirrBaseRatePct?: number;
  commercialMarginPct?: number;
  annualizedEcaPremiumPct?: number;
  allInFundingCostPct?: number;
  cfads?: number;
  annualDebtService?: number;
  adscrX?: number;
  llcrX?: number;
  dsraBalance?: number;
  dsraCoverageMonths?: number;
  politicalRiskCoverPct?: number;
  sovereignCdsBps?: number;
  repaymentTenorYrs?: number;
  trancheCount: number;
  scheduleSumPrincipal?: number;
  scheduleSumCovered?: number;
  maxAgencySharePct?: number;
  ecaScore: number;
  ecaGrade: "A+" | "A" | "B" | "C" | "D" | "F" | "N/A";
}

export interface EcaProjectBondReport {
  version: string;
  sourceName: string;
  periodLabel: string;
  currency: string;
  overallStatus: "PASS" | "WARN" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: EcaProjectBondMetrics;
  tranches: EcaTrancheRow[];
  checks: EcaProjectBondCheck[];
  warnings: string[];
}

interface ExtractedField {
  value: number;
  ref: EcaProjectBondCellRef;
  rawText?: string;
}

const ECA_PRIMARY_ANCHOR_RE =
  /\bexport[\s-]+credit\b|\beca[\s-]+(?:covered|guaranteed|tranche|facility|premium|project[\s-]+bond|cover)\b|\boecd\s+(?:arrangement|consensus|cirr)\b|\bcirr\b|\b(?:us\s+exim|euler\s+hermes|sace|bpifrance|jbic|k[\s-]*sure|ukef|kexim|export\s+development\s+canada|edc\s+(?:canada|tranche|cover|guaranteed|facility))\b|\bsovereign[\s-]+guaranteed\s+project\b|\beligible\s+export\s+contract\b/i;

const ECA_ANCHOR_PATTERNS: RegExp[] = [
  /\bexport[\s-]+credit\b|\beca[\s-]+(?:covered|guaranteed|facility|tranche|premium|project[\s-]+bond|cover)\b|\bsovereign[\s-]+guaranteed\s+project\b/i,
  /\beligible\s+export\s+contract\b|\bexport\s+contract\s+value\b|\btotal\s+export\s+facility\b/i,
  /\bbuyer\s+(?:cash\s+)?down\s+payment\b|\boecd\s+(?:down\s+payment|arrangement|consensus|tenor)\b/i,
  /\bcirr\b|\bannualized\s+eca\s+premium\b|\beca\s+(?:exposure|guarantee)\s+(?:fee|premium)\b/i,
  /\bpolitical[\s-]+risk\s+cover\b|\bcommercial\s+(?:uncovered\s+)?tranche\b/i,
  /\b(?:us\s+exim|euler\s+hermes|sace|bpifrance|jbic|k[\s-]*sure|ukef|kexim|export\s+development\s+canada)\b/i,
  /\badscr\b|\bllcr\b|\bcfads\b|\bdsra\b/i,
  /\brepayment\s+tenor\b|\bsovereign\s+5y\s+cds\b/i,
];

const NON_ECA_EXCLUSION_PATTERNS: RegExp[] = [
  /\blife[\s-]+settlements?\b|\blongevity[\s-]+swap\b|\ba\/e\s+mortality\b/i,
  /\bmusic[\s-]+catalog\b|\bnet\s+publisher'?s?\s+share\b|\bstreaming\s+royalt(?:y|ies)\b/i,
  /\bequipment[\s-]+lease\b|\bfleet[\s-]+finance\b|\baggregate\s+securitization\s+value\b/i,
  /\blitigation\s+(?:finance|funding|portfolio)\b|\bdamages\s+claimed\b/i,
  /\bmortgage[\s-]+servicing\s+rights?\b|\bmsr\s+valuation\b|\bfhfa\b/i,
  /\bautocall(?:able)?\b|\bequity[\s-]+linked\s+note|\bknock[\s-]+in\s+barrier\b/i,
  /\btimberland\b|\btimo\b|\bstanding\s+timber\b|\bcatastrophe\s+bond\b|\bstudent\s+loan\b|\bcredit\s+card\s+master\s+trust\b/i,
  /\bpharma\s+royalt|\brnpv\b|\bsaas\s+arr\b|\bproof[\s-]+of[\s-]+reserves\b|\bwhole[\s-]+business\s+securitiz\b/i,
  /\bmunicipal\s+revenue\s+bond\b|\bmuni\s+revenue\b|\btax[\s-]+exempt\s+revenue\s+bond\b|\bpublic[\s-]+private\s+partnership\b|\bppp\s+concession\b|\bsupply[\s-]+chain\s+finance\b|\bdebt[\s-]+to[\s-]+gdp\b/i,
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

function fmtMult(v: number | undefined): string {
  return v !== undefined && Number.isFinite(v) ? `${v.toFixed(2)}x` : "—";
}

function fmtYrs(v: number | undefined): string {
  return v !== undefined && Number.isFinite(v) ? `${v.toFixed(1)} yrs` : "—";
}

function fmtMos(v: number | undefined): string {
  return v !== undefined && Number.isFinite(v) ? `${v.toFixed(1)} mos` : "—";
}

function fmtBps(v: number | undefined): string {
  return v !== undefined && Number.isFinite(v) ? `${Math.round(v)} bps` : "—";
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
  return (cell.numFmt ?? "").toLowerCase().includes("%");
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

function getNumericCellMeta(cell: XlsxCellModel | undefined, allowDurationOrMult = false): ParsedNumMeta | null {
  if (!cell) return null;
  const v = cell.evaluatedValue ?? cell.cachedValue;
  if (typeof v === "number" && Number.isFinite(v)) {
    return { value: v, inlineSuffixScaled: false, isBps: false, isMonthsUnit: false, isYearsUnit: false };
  }
  if (typeof v === "string") {
    const s = v.trim();
    if (!s || /^#/.test(s)) return null;
    if (allowDurationOrMult) {
      const xM = s.match(/^([+-]?\d+(?:\.\d+)?)\s*x$/i);
      if (xM) {
        const n = Number(xM[1]);
        if (Number.isFinite(n)) return { value: n, inlineSuffixScaled: false, isBps: false, isMonthsUnit: false, isYearsUnit: false };
      }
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
      if (c === 1 && matchEcaField(txt) && r === 1) {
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

function scaleMoneyValue(rawVal: number, label: string, cellRaw: string, sheetScale: number, inlineScaled: boolean): number {
  if (inlineScaled) return rawVal;
  const lblSc = detectLabelScale(label);
  if (lblSc !== undefined) return rawVal * lblSc;
  const cellSc = detectLabelScale(cellRaw);
  if (cellSc !== undefined) return rawVal * cellSc;
  return rawVal * sheetScale;
}

function normalizePctValue(rawVal: number, excelPctFmt: boolean, litPctStr: boolean, isBps: boolean, usesDecimalRatio: boolean): number {
  if (isBps) return rawVal / 100;
  if (excelPctFmt) return rawVal * 100;
  if (litPctStr) return rawVal;
  if (usesDecimalRatio && Math.abs(rawVal) <= 2.5) return rawVal * 100;
  return rawVal;
}

type FieldKey =
  | "exportContractValue"
  | "buyerDownPayment"
  | "downPaymentPct"
  | "totalExportFacility"
  | "ecaCoveredTranche"
  | "commercialTranche"
  | "ecaCoverPct"
  | "cirrBaseRatePct"
  | "commercialMarginPct"
  | "annualizedEcaPremiumPct"
  | "allInFundingCostPct"
  | "cfads"
  | "annualDebtService"
  | "adscrX"
  | "llcrX"
  | "dsraBalance"
  | "dsraCoverageMonths"
  | "politicalRiskCoverPct"
  | "sovereignCdsBps"
  | "repaymentTenorYrs";

const MONEY_KEYS = new Set<FieldKey>([
  "exportContractValue",
  "buyerDownPayment",
  "totalExportFacility",
  "ecaCoveredTranche",
  "commercialTranche",
  "cfads",
  "annualDebtService",
  "dsraBalance",
]);

const PCT_KEYS = new Set<FieldKey>([
  "downPaymentPct",
  "ecaCoverPct",
  "cirrBaseRatePct",
  "commercialMarginPct",
  "annualizedEcaPremiumPct",
  "allInFundingCostPct",
  "politicalRiskCoverPct",
]);

function matchEcaField(label: string): { key: FieldKey } | null {
  const l = label.trim();
  if (!l || l.length > 120) return null;
  const hasPctOrBps = /%|\b(?:pct|percent|ratio|bps|rate|spread|margin)\b/i.test(l);
  const hasMonetarySuffix =
    /\b(?:reserve(?!\s+coverage)|adjustment|bonus|penalty|shortfall|surplus|cushion|collateral|amount|balance|dollars?|proceeds|tranche|facility|principal)\b|\(\s*(?:[$€£¥₹₩]|usd|eur|gbp|chf|cad|aud|jpy)/i.test(l);

  // Ratio / Rate / Bps / Multiple / Duration fields FIRST
  if (/\b(?:sovereign\s+(?:5y\s+)?cds|guarantor\s+(?:5y\s+)?cds|5y\s+sovereign\s+cds)\b/i.test(l) && !hasMonetarySuffix) {
    return { key: "sovereignCdsBps" };
  }
  if (/\b(?:political[\s-]+risk\s+cover(?:age)?|sovereign\s+political\s+cover)\b/i.test(l) && !hasMonetarySuffix) {
    return { key: "politicalRiskCoverPct" };
  }
  if (/\b(?:eca|oecd)[\s-]+cover(?:age|ed)?\s*(?:\(\s*%\s*\)|%|(?:ratio|pct|percent)\b)/i.test(l) && !hasMonetarySuffix) {
    return { key: "ecaCoverPct" };
  }
  if (/\b(?:(?:buyer\s+)?(?:cash\s+)?down\s+payment\s*(?:\(\s*%\s*\)|%|(?:ratio|pct|percent)\b))/i.test(l) && !hasMonetarySuffix) {
    return { key: "downPaymentPct" };
  }
  if (/\b(?:cirr(?:\s+base)?\s+rate|oecd\s+cirr|base\s+interest\s+rate|benchmark\s+cirr)\b/i.test(l) && !hasMonetarySuffix) {
    return { key: "cirrBaseRatePct" };
  }
  if (/\b(?:commercial\s+(?:bank\s+)?margin|lender\s+margin|credit\s+margin)\b/i.test(l) && !hasMonetarySuffix) {
    return { key: "commercialMarginPct" };
  }
  if (
    /\b(?:annualized\s+eca\s+(?:premium|fee)|eca\s+(?:guarantee\s+|exposure\s+)?(?:premium|fee)\s*(?:rate\b|\(\s*(?:%|bps)\s*\)|%|bps\b)|oecd\s+premium\s+rate\b)/i.test(l) &&
    !hasMonetarySuffix
  ) {
    return { key: "annualizedEcaPremiumPct" };
  }
  if (/\b(?:all[\s-]+in\s+(?:funding\s+)?cost|all[\s-]+in\s+(?:interest\s+|debt\s+)?rate|total\s+funding\s+cost\s*(?:\(\s*%\s*\)|%))/i.test(l) && !hasMonetarySuffix) {
    return { key: "allInFundingCostPct" };
  }
  if (/\b(?:adscr|annual\s+dscr|project\s+dscr|debt\s+service\s+coverage\s+ratio)\b/i.test(l) && !hasMonetarySuffix) {
    return { key: "adscrX" };
  }
  if (/\b(?:llcr|loan\s+life\s+coverage\s+ratio)\b/i.test(l) && !hasMonetarySuffix) {
    return { key: "llcrX" };
  }
  if (/\b(?:dsra\s+(?:coverage|runway|months?)|debt\s+service\s+reserve\s+(?:coverage|months?))\b/i.test(l) && !hasMonetarySuffix && !/\bratio\b|\(\s*x\s*\)/i.test(l)) {
    return { key: "dsraCoverageMonths" };
  }
  if (/\b(?:(?:oecd\s+)?repayment\s+tenor|door[\s-]+to[\s-]+door\s+tenor|facility\s+tenor|amortization\s+tenor)\b/i.test(l) && !hasMonetarySuffix) {
    return { key: "repaymentTenorYrs" };
  }

  // Monetary fields (ordered specific -> general)
  if (/\b(?:eligible\s+export\s+contract(?:\s+value)?|export\s+contract\s+value|epc\s+export\s+contract)\b/i.test(l) && !hasPctOrBps) {
    return { key: "exportContractValue" };
  }
  if (/\b(?:buyer\s+down\s+payment|cash\s+down\s+payment|oecd\s+down\s+payment)\b/i.test(l) && !hasPctOrBps) {
    return { key: "buyerDownPayment" };
  }
  if (/\b(?:eca[\s-]+covered\s+(?:tranche|facility|debt|principal)|eca\s+guaranteed\s+(?:tranche|debt|principal))\b/i.test(l) && !hasPctOrBps) {
    return { key: "ecaCoveredTranche" };
  }
  if (/\b(?:commercial\s+(?:uncovered\s+)?tranche|uncovered\s+(?:commercial\s+)?tranche|uncovered\s+debt)\b/i.test(l) && !hasPctOrBps) {
    return { key: "commercialTranche" };
  }
  if (/\b(?:total\s+export\s+facility|total\s+project\s+(?:debt|facility)|total\s+eca\s+financing|aggregate\s+facility\s+principal)\b/i.test(l) && !hasPctOrBps) {
    return { key: "totalExportFacility" };
  }
  if (/\b(?:cfads|cash\s+flow\s+available\s+for\s+debt\s+service)\b/i.test(l) && !hasPctOrBps) {
    return { key: "cfads" };
  }
  if (/\b(?:annual\s+debt\s+service|total\s+debt\s+service|scheduled\s+debt\s+service)\b/i.test(l) && !hasPctOrBps) {
    return { key: "annualDebtService" };
  }
  if (/\b(?:dsra(?:\s+balance)?|debt\s+service\s+reserve\s+account(?:\s+balance)?)\b/i.test(l) && !hasPctOrBps && !/\b(?:coverage|months?|mos)\b/i.test(l)) {
    return { key: "dsraBalance" };
  }

  return null;
}

function isSummaryRowLabel(nm: string): boolean {
  return /^(?:(?:grand|portfolio|facility|tranche|syndicate|aggregate|combined|sub[\s-]*)?\s*total\b.*|consolidated\s+total\b.*|sum(?:\s+of\b.*)?)$/i.test(
    nm.trim(),
  );
}

interface ExtractionBundle {
  fields: Partial<Record<FieldKey, ExtractedField>>;
  tranches: EcaTrancheRow[];
  currency: string;
  periodLabel: string;
  hasDomainAnchor: boolean;
  hasExclusionSignal: boolean;
  formulaErrors: EcaProjectBondCellRef[];
  warnings: string[];
}

function extractFromWorkbook(wb: XlsxWorkbookModel, opts: EcaProjectBondAuditOptions): ExtractionBundle {
  const fields: Partial<Record<FieldKey, ExtractedField>> = {};
  const tranches: EcaTrancheRow[] = [];
  const formulaErrors: EcaProjectBondCellRef[] = [];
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
    warnings.push(`Skipped ${hiddenSkipped} hidden workbook sheet${hiddenSkipped === 1 ? "" : "s"} from ECA Project-Bond extraction.`);
  }
  const anchorHits = ECA_ANCHOR_PATTERNS.filter((re) => re.test(structuralText)).length;
  const hasPrimaryAnchor = ECA_PRIMARY_ANCHOR_RE.test(structuralText);
  const hasExplicitEcaTitle = /\bexport[\s-]+credit\b|\beca\s+(?:project|facility|financing|bond)\b|\bsovereign[\s-]+guaranteed\s+project\b/i.test(structuralText);
  const hasDomainAnchor = anchorHits >= 2 && hasPrimaryAnchor;
  const hasExclusionSignal = NON_ECA_EXCLUSION_PATTERNS.some((re) => re.test(structuralText)) && !hasExplicitEcaTitle;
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

  const seenTrSigs = new Set<string>();
  let trTblIdx = 0;
  const LOW_RATE_KEYS = new Set<FieldKey>(["cirrBaseRatePct", "commercialMarginPct", "annualizedEcaPremiumPct", "allInFundingCostPct"]);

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
      const m = matchEcaField(lbl);
      if (!m || !PCT_KEYS.has(m.key)) continue;
      const explicitPct = /%|\b(?:pct|percent)\b/i.test(lbl);
      for (let c = 2; c <= Math.min(maxC, 8); c++) {
        const cell = sheet.cells.get(`${colToLetter(c)}${r}`);
        const meta = getNumericCellMeta(cell);
        if (!meta || meta.isBps || isExcelNumericPercentFormat(cell) || isLiteralPercentString(cell)) break;
        if (explicitPct) {
          if (Math.abs(meta.value) >= 1.5 && Math.abs(meta.value) <= 500) wholeVotes++;
        } else if (Math.abs(meta.value) > 0 && Math.abs(meta.value) < (LOW_RATE_KEYS.has(m.key) ? 0.25 : 1.0)) decVotes++;
        else if (Math.abs(meta.value) >= 1.0 && Math.abs(meta.value) <= 500) wholeVotes++;
        break;
      }
    }
    const sheetUsesDec = decVotes > wholeVotes && decVotes > 0;

    for (let r = 1; r <= Math.min(3, maxR); r++) {
      for (let c = 2; c <= Math.min(6, maxC); c++) {
        const s = parseCellRawString(sheet.cells.get(`${colToLetter(c)}${r}`));
        if (/^(?:Q[1-4]\s*20\d\d|FY\s*20\d\d|20\d\d|Current|Closing)$/i.test(s)) {
          periodLabel = s;
          break;
        }
      }
    }

    // Pass 1: Key-Value extraction
    for (let r = 1; r <= maxR; r++) {
      const label = parseCellRawString(sheet.cells.get(`A${r}`));
      if (!label) continue;
      const matched = matchEcaField(label);
      if (!matched || fields[matched.key]) continue;

      for (let c = 2; c <= Math.min(maxC, 8); c++) {
        const addr = `${colToLetter(c)}${r}`;
        const cell = sheet.cells.get(addr);
        if (!cell) continue;
        const rawText = parseCellRawString(cell);
        if (/^(?:n\/a|na|—|–|-)$/i.test(rawText)) break;
        const allowDur = matched.key === "adscrX" || matched.key === "llcrX" || matched.key === "dsraCoverageMonths" || matched.key === "repaymentTenorYrs";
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
          const labelBps = !excelPct && !litPct && /\(\s*bps\s*\)|\bbps\b/i.test(label);
          val = normalizePctValue(val, excelPct, litPct, meta.isBps || labelBps, explicitPct ? false : sheetUsesDec);
        } else if (matched.key === "sovereignCdsBps") {
          if (excelPct) val = val * 10_000;
          else if (litPct) val = val * 100;
        } else if (matched.key === "repaymentTenorYrs") {
          if (meta.isMonthsUnit || /\(\s*(?:mos?|months?)\s*\)/i.test(label)) val = val / 12;
        } else if (matched.key === "dsraCoverageMonths") {
          if ((meta.isYearsUnit || /\(\s*(?:yrs?|years?)\s*\)/i.test(label)) && !meta.isMonthsUnit) val = val * 12;
        }
        fields[matched.key] = {
          value: val,
          ref: { sheet: sheet.name, address: addr, label, sourceKind: "xlsx" },
          rawText,
        };
        break;
      }
    }

    // Pass 2: Multi-ECA / Project-Bond Tranche Schedule
    for (let r = 1; r <= maxR; r++) {
      let trCol = -1;
      let agCol = -1;
      let ratCol = -1;
      let prinCol = -1;
      let covCol = -1;
      let covPctCol = -1;
      let mgnCol = -1;
      let tenCol = -1;
      let tenHdr = "";
      let prinHdr = "";
      let covHdr = "";

      for (let c = 1; c <= Math.min(maxC, 12); c++) {
        const h = parseCellRawString(sheet.cells.get(`${colToLetter(c)}${r}`));
        if (!h) continue;
        if (trCol < 0 && /^(?:tranche(?:\s+name)?|facility(?:\s+tranche)?|series|bond\s+tranche)$/i.test(h)) trCol = c;
        else if (agCol < 0 && /^(?:eca|agency|export\s+credit\s+agency|guarantor|eca\s+guarantor)$/i.test(h)) agCol = c;
        else if (ratCol < 0 && /^(?:rating|sovereign\s+rating|credit\s+rating)$/i.test(h)) ratCol = c;
        else if (covPctCol < 0 && /\b(?:(?:eca[\s-]+)?cover(?:age|ed)?\s*(?:\(\s*%\s*\)|%|pct\b))/i.test(h)) covPctCol = c;
        else if (prinCol < 0 && /\b(?:principal|commitment|facility\s+amount|tranche\s+amount|size)\b/i.test(h) && !/%|\bpct|covered\b/i.test(h)) {
          prinCol = c;
          prinHdr = h;
        } else if (covCol < 0 && /\b(?:eca[\s-]+covered|covered\s+amount|guaranteed\s+amount|covered\s+principal)\b/i.test(h) && !/%|\bpct\b/i.test(h)) {
          covCol = c;
          covHdr = h;
        } else if (mgnCol < 0 && /\b(?:margin|spread)\b/i.test(h)) mgnCol = c;
        else if (tenCol < 0 && /\b(?:tenor|maturity)\b/i.test(h)) {
          tenCol = c;
          tenHdr = h;
        }
      }

      if (trCol > 0 && prinCol > 0) {
        const parsed: EcaTrancheRow[] = [];
        for (let rr = r + 1; rr <= maxR; rr++) {
          const nm = parseCellRawString(sheet.cells.get(`${colToLetter(trCol)}${rr}`));
          if (!nm || isSummaryRowLabel(nm)) break;
          const prinAddr = `${colToLetter(prinCol)}${rr}`;
          const prinCell = sheet.cells.get(prinAddr);
          const prinMeta = getNumericCellMeta(prinCell);
          if (!prinMeta) continue;
          const principal = scaleMoneyValue(prinMeta.value, prinHdr, parseCellRawString(prinCell), sheetScale, prinMeta.inlineSuffixScaled);
          let ecaCoveredAmt: number | undefined;
          let covRef: EcaProjectBondCellRef | undefined;
          if (covCol > 0) {
            const covAddr = `${colToLetter(covCol)}${rr}`;
            const covCell = sheet.cells.get(covAddr);
            const covMeta = getNumericCellMeta(covCell);
            if (covMeta) {
              ecaCoveredAmt = scaleMoneyValue(covMeta.value, covHdr, parseCellRawString(covCell), sheetScale, covMeta.inlineSuffixScaled);
              covRef = { sheet: sheet.name, address: covAddr, label: `${nm} ECA Covered`, sourceKind: "xlsx" };
            }
          }
          let coverPct: number | undefined;
          if (covPctCol > 0) {
            const cpCell = sheet.cells.get(`${colToLetter(covPctCol)}${rr}`);
            const cpMeta = getNumericCellMeta(cpCell);
            if (cpMeta) {
              coverPct = normalizePctValue(cpMeta.value, isExcelNumericPercentFormat(cpCell), isLiteralPercentString(cpCell), cpMeta.isBps, sheetUsesDec);
            }
          }
          let marginBps: number | undefined;
          if (mgnCol > 0) {
            const mm = getNumericCellMeta(sheet.cells.get(`${colToLetter(mgnCol)}${rr}`));
            if (mm) marginBps = mm.value;
          }
          let tenorYrs: number | undefined;
          if (tenCol > 0) {
            const tm = getNumericCellMeta(sheet.cells.get(`${colToLetter(tenCol)}${rr}`), true);
            if (tm && tm.value > 0) {
              const tenInMos = /\(\s*(?:mos?|months?)\s*\)|\b(?:mos?|months?)\b/i.test(tenHdr);
              tenorYrs = tm.isYearsUnit ? tm.value : tm.isMonthsUnit || tenInMos ? tm.value / 12 : tm.value;
            }
          }
          const prinRef: EcaProjectBondCellRef = { sheet: sheet.name, address: prinAddr, label: `${nm} Principal`, sourceKind: "xlsx" };
          parsed.push({
            trancheName: nm,
            agency: agCol > 0 ? parseCellRawString(sheet.cells.get(`${colToLetter(agCol)}${rr}`)) || undefined : undefined,
            sovereignRating: ratCol > 0 ? parseCellRawString(sheet.cells.get(`${colToLetter(ratCol)}${rr}`)) || undefined : undefined,
            principal,
            ecaCoveredAmt,
            coverPct,
            marginBps,
            tenorYrs,
            tableIdx: trTblIdx,
            ref: prinRef,
            prinRef,
            covRef,
          });
        }
        if (parsed.length > 0) {
          const sig = parsed.map((x) => `${x.trancheName.toLowerCase()}:${Math.round(x.principal ?? 0)}:${Math.round(x.ecaCoveredAmt ?? 0)}`).sort().join("|");
          if (!seenTrSigs.has(sig)) {
            seenTrSigs.add(sig);
            tranches.push(...parsed);
            trTblIdx++;
          }
        }
      }
    }
  }

  if (staleCount > 0) {
    warnings.push(`Workbook has ${staleCount} stale cached formula cell${staleCount === 1 ? "" : "s"} — Crossfoot audited using live evaluated values.`);
  }

  return { fields, tranches, currency, periodLabel, hasDomainAnchor, hasExclusionSignal, formulaErrors, warnings };
}

function extractFromPdf(pdf: PdfExtractionResult, opts: EcaProjectBondAuditOptions): ExtractionBundle {
  const fields: Partial<Record<FieldKey, ExtractedField>> = {};
  const tranches: EcaTrancheRow[] = [];
  const warnings: string[] = [];
  let allText = `${pdf.fileName} `;
  let structuralText = "";
  for (const t of pdf.tables) {
    allText += `${t.title ?? ""} ${t.bannerText ?? ""} ${t.headers.join(" ")} `;
    structuralText += `${t.title ?? ""} ${t.headers.join(" ")} `;
    for (const r of t.rows) {
      allText += `${r.label} `;
      if (r.label.length <= 100) structuralText += `${r.label} `;
    }
  }
  for (const nc of pdf.narrativeClaims) {
    allText += `${nc.label} ${nc.contextSnippet} `;
    if (nc.label.length <= 100) structuralText += `${nc.label} `;
  }
  const anchorHits = ECA_ANCHOR_PATTERNS.filter((re) => re.test(structuralText)).length;
  const hasPrimaryAnchor = ECA_PRIMARY_ANCHOR_RE.test(structuralText);
  const hasExplicitEcaTitle = /\bexport[\s-]+credit\b|\beca\s+(?:project|facility|financing|bond)\b|\bsovereign[\s-]+guaranteed\s+project\b/i.test(structuralText);
  const hasDomainAnchor = anchorHits >= 2 && hasPrimaryAnchor;
  const hasExclusionSignal = NON_ECA_EXCLUSION_PATTERNS.some((re) => re.test(structuralText)) && !hasExplicitEcaTitle;
  const currency = opts.currency?.toUpperCase() || detectCurrency(allText, "USD");
  let periodLabel = "Current";
  const pm = structuralText.match(/\b(Q[1-4]\s*20\d\d|FY\s*20\d\d)\b/i);
  if (pm) periodLabel = pm[1]!;

  const LOW_RATE_KEYS = new Set<FieldKey>(["cirrBaseRatePct", "commercialMarginPct", "annualizedEcaPremiumPct", "allInFundingCostPct"]);
  const seenPdfSigs = new Set<string>();
  let pdfTblIdx = 0;

  for (let ti = 0; ti < pdf.tables.length; ti++) {
    const t = pdf.tables[ti]!;
    const tblScale = Number(t.bannerScale || 1n);
    const headers = t.headers.map((h) => h.trim());
    const agCol = headers.findIndex((h) => /^(?:eca|agency|export\s+credit\s+agency|guarantor|eca\s+guarantor)$/i.test(h));
    const prinCol = headers.findIndex((h) => /\b(?:principal|commitment|facility\s+amount|tranche\s+amount)\b/i.test(h) && !/%|\bpct|covered\b/i.test(h));
    const covCol = headers.findIndex((h) => /\b(?:eca[\s-]+covered|covered\s+amount|guaranteed\s+amount)\b/i.test(h) && !/%|\bpct\b/i.test(h));
    if (prinCol >= 0 && covCol >= 0) {
      const explicitPrinSc = detectLabelScale(headers[prinCol]!);
      const explicitCovSc = detectLabelScale(headers[covCol]!);
      const parsed: EcaTrancheRow[] = [];
      for (let ri = 0; ri < t.rows.length; ri++) {
        const row = t.rows[ri]!;
        const lbl = row.label.trim();
        if (!lbl || isSummaryRowLabel(lbl)) continue;
        const pc = row.cells.find((c) => c.colIndex === prinCol && c.parsed && !c.parsed.isPercent && !c.parsed.isBps);
        const cc = row.cells.find((c) => c.colIndex === covCol && c.parsed && !c.parsed.isPercent && !c.parsed.isBps);
        if (!pc || !cc) continue;
        let principal: number;
        if (pc.scaleSource === "banner" && explicitPrinSc !== undefined && explicitPrinSc !== tblScale) {
          principal = (Number(pc.parsed.displayedValueMicro) / 1_000_000) * explicitPrinSc;
        } else {
          principal = Number(pc.parsed.valueMicro) / 1_000_000;
          if (pc.parsed.scaleMultiplier <= 1n) principal = scaleMoneyValue(principal, headers[prinCol]!, pc.rawText, tblScale, false);
        }
        let ecaCoveredAmt: number;
        if (cc.scaleSource === "banner" && explicitCovSc !== undefined && explicitCovSc !== tblScale) {
          ecaCoveredAmt = (Number(cc.parsed.displayedValueMicro) / 1_000_000) * explicitCovSc;
        } else {
          ecaCoveredAmt = Number(cc.parsed.valueMicro) / 1_000_000;
          if (cc.parsed.scaleMultiplier <= 1n) ecaCoveredAmt = scaleMoneyValue(ecaCoveredAmt, headers[covCol]!, cc.rawText, tblScale, false);
        }
        const agCell = agCol >= 0 ? row.cells.find((c) => c.colIndex === agCol) : undefined;
        parsed.push({
          trancheName: lbl,
          agency: agCell?.rawText.trim() || undefined,
          principal,
          ecaCoveredAmt,
          tableIdx: pdfTblIdx,
          ref: { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${prinCol + 1}`, label: `${lbl} Principal`, sourceKind: "pdf" },
          prinRef: { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${prinCol + 1}`, label: `${lbl} Principal`, sourceKind: "pdf" },
          covRef: { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${covCol + 1}`, label: `${lbl} ECA Covered`, sourceKind: "pdf" },
        });
      }
      if (parsed.length > 0) {
        const sig = parsed.map((x) => `${x.trancheName.toLowerCase()}:${Math.round(x.principal ?? 0)}:${Math.round(x.ecaCoveredAmt ?? 0)}`).sort().join("|");
        if (!seenPdfSigs.has(sig)) {
          seenPdfSigs.add(sig);
          tranches.push(...parsed);
          pdfTblIdx++;
        }
      }
      continue;
    }

    let pdfDec = 0;
    let pdfWhole = 0;
    for (const row of t.rows) {
      const m = matchEcaField(row.label);
      if (!m || !PCT_KEYS.has(m.key)) continue;
      const c0 = row.cells[0];
      if (!c0 || !c0.parsed || c0.parsed.isPercent || c0.parsed.isBps) continue;
      const rawV = Number((c0.scaleSource === "banner" ? c0.parsed.displayedValueMicro : c0.parsed.valueMicro)) / 1_000_000;
      if (/%|\b(?:pct|percent)\b/i.test(row.label)) {
        if (Math.abs(rawV) >= 1.5 && Math.abs(rawV) <= 500) pdfWhole++;
        continue;
      }
      if (Math.abs(rawV) > 0 && Math.abs(rawV) < (LOW_RATE_KEYS.has(m.key) ? 0.25 : 1.0)) pdfDec++;
      else if (Math.abs(rawV) >= 1.0 && Math.abs(rawV) <= 500) pdfWhole++;
    }
    const pdfUsesDec = pdfDec > 0 && pdfDec > pdfWhole;

    for (let ri = 0; ri < t.rows.length; ri++) {
      const row = t.rows[ri]!;
      const matched = matchEcaField(row.label);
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
        const labelBps = !cand.parsed.isPercent && /\(\s*bps\s*\)|\bbps\b/i.test(row.label);
        v = normalizePctValue(v, false, cand.parsed.isPercent, cand.parsed.isBps || labelBps, explicitPct ? false : pdfUsesDec);
      } else if (matched.key === "sovereignCdsBps") {
        if (cand.parsed.isPercent) v = v * 100;
      } else if (matched.key === "repaymentTenorYrs" && /\(\s*(?:mos?|months?)\s*\)/i.test(row.label)) {
        v = v / 12;
      } else if (matched.key === "dsraCoverageMonths" && /\(\s*(?:yrs?|years?)\s*\)/i.test(row.label)) {
        v = v * 12;
      }
      fields[matched.key] = {
        value: v,
        ref: { sheet: `PDF p.${t.page}`, address: `T${ti + 1}R${ri + 1}C${cand.colIndex + 1}`, label: row.label, sourceKind: "pdf" },
        rawText: cand.rawText,
      };
    }
  }

  return { fields, tranches, currency, periodLabel, hasDomainAnchor, hasExclusionSignal, formulaErrors: [], warnings };
}

function finiteOpt(v: number | undefined, fallback: number): number {
  return v !== undefined && Number.isFinite(v) ? v : fallback;
}

export function runEcaProjectBondAudit(
  source: XlsxWorkbookModel | PdfExtractionResult,
  opts: EcaProjectBondAuditOptions = {},
): EcaProjectBondReport {
  const matDollars = Math.max(0, finiteOpt(opts.materialityDollars, 10_000));
  const pctTol = Math.max(0.05, Math.min(5.0, finiteOpt(opts.pctTolerance, 0.35)));
  const maxEcaCoverPct = Math.max(50, Math.min(95, finiteOpt(opts.maxEcaCoverPct, 85.0)));
  const minDownPaymentPct = Math.max(5, Math.min(35, finiteOpt(opts.minDownPaymentPct, 15.0)));
  const minEcaDscrX = Math.max(1.0, Math.min(2.5, finiteOpt(opts.minEcaDscrX, 1.3)));
  const maxRepaymentTenorYrs = Math.max(5, Math.min(22, finiteOpt(opts.maxRepaymentTenorYrs, 15.0)));

  const isXlsx = "sheets" in source;
  const bundle = isXlsx ? extractFromWorkbook(source, opts) : extractFromPdf(source, opts);
  const { fields: f, tranches, currency, periodLabel, hasDomainAnchor, hasExclusionSignal, formulaErrors, warnings } = bundle;

  const emptyReport = (reason: string): EcaProjectBondReport => ({
    version: CROSSFOOT_VERSION,
    sourceName: source.fileName,
    periodLabel,
    currency,
    overallStatus: "INCOMPLETE",
    passCount: 0,
    warningCount: 0,
    failCount: 0,
    metrics: { trancheCount: 0, ecaScore: 0, ecaGrade: "N/A" },
    tranches: [],
    checks: [],
    warnings: [...warnings, reason],
  });

  if (hasExclusionSignal || !hasDomainAnchor || Object.keys(f).length < 2) {
    return emptyReport(
      "No Export-Credit Agency (ECA) or Sovereign-Guaranteed Project-Bond schedule detected (requires >= 2 domain anchors such as Eligible Export Contract, ECA Covered Tranche, OECD CIRR / Down Payment, Political Risk Cover, or ADSCR / DSRA).",
    );
  }

  const checks: EcaProjectBondCheck[] = [];

  if (formulaErrors.length > 0) {
    checks.push({
      id: "ECA-ERR",
      kind: "ECA_FORMULA_INTEGRITY",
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

  const contractVal = f.exportContractValue?.value;
  const downPay = f.buyerDownPayment !== undefined ? Math.abs(f.buyerDownPayment.value) : undefined;
  const repDownPct = f.downPaymentPct?.value;
  const totalFac = f.totalExportFacility?.value;
  const ecaCov = f.ecaCoveredTranche?.value;
  const commTr = f.commercialTranche?.value;
  const repCovPct = f.ecaCoverPct?.value;
  const cirr = f.cirrBaseRatePct?.value;
  const commMgn = f.commercialMarginPct?.value;
  const ecaPrem = f.annualizedEcaPremiumPct?.value;
  const repAllIn = f.allInFundingCostPct?.value;
  const cfads = f.cfads?.value;
  const debtSvc = f.annualDebtService !== undefined ? Math.abs(f.annualDebtService.value) : undefined;
  const repAdscr = f.adscrX?.value;
  const llcr = f.llcrX?.value;
  const dsraBal = f.dsraBalance?.value;
  const repDsraMos = f.dsraCoverageMonths?.value;
  const polCov = f.politicalRiskCoverPct?.value;
  const sovCds = f.sovereignCdsBps?.value;
  const tenorYrs = f.repaymentTenorYrs?.value;

  // ECA-NEG: Non-negative & bounded sanity guards
  const negItems: Array<{ name: string; val: number; ref: EcaProjectBondCellRef }> = [];
  for (const [label, fld, strictPos] of [
    ["Eligible Export Contract Value", f.exportContractValue, true],
    ["Total Export Facility", f.totalExportFacility, true],
    ["ECA Covered Tranche", f.ecaCoveredTranche, false],
    ["Commercial Uncovered Tranche", f.commercialTranche, false],
    ["ECA Cover (%)", f.ecaCoverPct, false],
    ["Buyer Down Payment (%)", f.downPaymentPct, false],
    ["CIRR Base Rate (%)", f.cirrBaseRatePct, false],
    ["Commercial Margin (%)", f.commercialMarginPct, false],
    ["Annualized ECA Premium (%)", f.annualizedEcaPremiumPct, false],
    ["All-In Funding Cost (%)", f.allInFundingCostPct, false],
    ["ADSCR (x)", f.adscrX, false],
    ["LLCR (x)", f.llcrX, false],
    ["DSRA Balance", f.dsraBalance, false],
    ["DSRA Coverage (Mos)", f.dsraCoverageMonths, false],
    ["Political Risk Cover (%)", f.politicalRiskCoverPct, false],
    ["Sovereign 5Y CDS (bps)", f.sovereignCdsBps, false],
    ["Repayment Tenor (Yrs)", f.repaymentTenorYrs, true],
  ] as Array<[string, ExtractedField | undefined, boolean]>) {
    if (fld && (!Number.isFinite(fld.value) || (strictPos ? fld.value <= 0 : fld.value < 0))) {
      negItems.push({ name: label, val: fld.value, ref: fld.ref });
    }
  }
  for (const [label, fld] of [
    ["ECA Cover (%)", f.ecaCoverPct],
    ["Buyer Down Payment (%)", f.downPaymentPct],
    ["Political Risk Cover (%)", f.politicalRiskCoverPct],
  ] as Array<[string, ExtractedField | undefined]>) {
    if (fld && fld.value > 100 && !negItems.some((x) => x.ref === fld.ref)) {
      negItems.push({ name: label, val: fld.value, ref: fld.ref });
    }
  }
  for (const t of tranches) {
    if (t.principal !== undefined && t.principal <= 0 && t.prinRef) negItems.push({ name: `${t.trancheName} Principal`, val: t.principal, ref: t.prinRef });
    if (t.ecaCoveredAmt !== undefined && t.ecaCoveredAmt < 0 && t.covRef) negItems.push({ name: `${t.trancheName} Covered`, val: t.ecaCoveredAmt, ref: t.covRef });
  }
  if (negItems.length > 0) {
    checks.push({
      id: "ECA-NEG",
      kind: "ECA_FORMULA_INTEGRITY",
      category: "Formula & Data Integrity",
      title: "Non-Negative & OECD Domain Bounds (Contract, Tranches, Cover %, Tenor & Reserves)",
      status: "FAIL",
      expectedValue: 0,
      actualValue: negItems.length,
      unit: "COUNT",
      detail: `Invalid negative/out-of-bounds values detected for ${negItems.map((x) => `${x.name} (${x.val})`).join(", ")}.`,
      refs: negItems.map((x) => x.ref),
    });
  }

  // ECA-01A: Total Export Facility = ECA Covered Tranche + Commercial Uncovered Tranche
  if (totalFac !== undefined && ecaCov !== undefined && commTr !== undefined) {
    const expFac = ecaCov + commTr;
    const diff = Math.abs(totalFac - expFac);
    const tol = Math.max(matDollars, Math.abs(totalFac) * 0.002);
    checks.push({
      id: "ECA-01A",
      kind: "ECA_OECD_COVER",
      category: "OECD Export-Credit Cover & Down Payment Compliance",
      title: "Total Export Facility = ECA Covered Tranche + Commercial Uncovered Tranche",
      status: diff <= tol ? "PASS" : "FAIL",
      expectedValue: expFac,
      actualValue: totalFac,
      unit: "MONEY",
      detail:
        diff <= tol
          ? `Total Export Facility (${fmtMoney(totalFac, currency)}) ties to ECA Covered (${fmtMoney(ecaCov, currency)}) + Commercial (${fmtMoney(commTr, currency)}).`
          : `EXPORT FACILITY BRIDGE BREAK: Reported (${fmtMoney(totalFac, currency)}) vs Covered + Commercial (${fmtMoney(expFac, currency)}).`,
      refs: [f.totalExportFacility!.ref, f.ecaCoveredTranche!.ref, f.commercialTranche!.ref],
    });
  }

  // ECA-01B / ECA-01: OECD Export-Content ECA Cover (%) <= 85% (Hard Cap > 95%)
  // RT173-05: Only compute ECA Cover (%) against Eligible Export Contract Value (never fall back to net loan facility!)
  const rawCovPct = ecaCov !== undefined && contractVal !== undefined && contractVal > 0 ? (ecaCov / contractVal) * 100 : undefined;
  const compCovPct = rawCovPct !== undefined && Number.isFinite(rawCovPct) ? rawCovPct : undefined;
  if (repCovPct !== undefined && compCovPct !== undefined) {
    const diff = Math.abs(repCovPct - compCovPct);
    checks.push({
      id: "ECA-01B",
      kind: "ECA_OECD_COVER",
      category: "OECD Export-Credit Cover & Down Payment Compliance",
      title: "ECA Cover (%) = ECA Covered Tranche / Eligible Export Contract Value",
      status: diff <= pctTol ? "PASS" : "FAIL",
      expectedValue: compCovPct,
      actualValue: repCovPct,
      unit: "PCT",
      detail:
        diff <= pctTol
          ? `Reported ECA Cover (${fmtPct(repCovPct)}) ties to ${fmtMoney(ecaCov, currency)} / ${fmtMoney(contractVal, currency)} = ${fmtPct(compCovPct)}.`
          : `ECA COVER RATIO BREAK: Reported (${fmtPct(repCovPct)}) vs computed ${fmtPct(compCovPct)}.`,
      refs: [f.ecaCoverPct!.ref, f.ecaCoveredTranche!.ref, f.exportContractValue!.ref],
    });
  }
  const worstCovPct = repCovPct !== undefined && compCovPct !== undefined ? Math.max(repCovPct, compCovPct) : (compCovPct ?? repCovPct);
  if (worstCovPct !== undefined) {
    const st = worstCovPct > 95.0 ? "FAIL" : worstCovPct > maxEcaCoverPct ? "WARN" : "PASS";
    checks.push({
      id: "ECA-01",
      kind: "ECA_OECD_COVER",
      category: "OECD Export-Credit Cover & Down Payment Compliance",
      title: `OECD Arrangement ECA Cover Cap (<= ${maxEcaCoverPct.toFixed(1)}% / Hard Breach > 95.0%)`,
      status: st,
      expectedValue: maxEcaCoverPct,
      actualValue: worstCovPct,
      unit: "PCT",
      detail:
        st === "PASS"
          ? `ECA Cover (${fmtPct(worstCovPct)}) complies with OECD Arrangement export-content cap (${fmtPct(maxEcaCoverPct)}).`
          : st === "FAIL"
            ? `OECD COVER CAP BREACH: ECA Cover (${fmtPct(worstCovPct)}) exceeds 95.0% maximum statutory limit.`
            : `Elevated ECA Cover: ${fmtPct(worstCovPct)} exceeds ${fmtPct(maxEcaCoverPct)} OECD standard ceiling (verify local-cost waiver).`,
      refs: [f.ecaCoverPct?.ref, f.ecaCoveredTranche?.ref, f.exportContractValue?.ref].filter(Boolean) as EcaProjectBondCellRef[],
    });
  }

  // ECA-02A / ECA-02: Buyer Cash Down Payment >= 15% OECD Rule (Hard Breach < 10%)
  const rawDownPct = downPay !== undefined && contractVal !== undefined && contractVal > 0 ? (downPay / contractVal) * 100 : undefined;
  const compDownPct = rawDownPct !== undefined && Number.isFinite(rawDownPct) ? rawDownPct : undefined;
  if (repDownPct !== undefined && compDownPct !== undefined) {
    const diff = Math.abs(repDownPct - compDownPct);
    checks.push({
      id: "ECA-02A",
      kind: "ECA_OECD_COVER",
      category: "OECD Export-Credit Cover & Down Payment Compliance",
      title: "Buyer Down Payment (%) = Buyer Cash Down Payment / Eligible Export Contract",
      status: diff <= pctTol ? "PASS" : "FAIL",
      expectedValue: compDownPct,
      actualValue: repDownPct,
      unit: "PCT",
      detail:
        diff <= pctTol
          ? `Buyer Down Payment (${fmtPct(repDownPct)}) ties to ${fmtMoney(downPay, currency)} / ${fmtMoney(contractVal, currency)} = ${fmtPct(compDownPct)}.`
          : `DOWN PAYMENT RATIO BREAK: Reported (${fmtPct(repDownPct)}) vs computed ${fmtPct(compDownPct)}.`,
      refs: [f.downPaymentPct!.ref, f.buyerDownPayment!.ref, f.exportContractValue!.ref],
    });
  }
  const worstDownPct = repDownPct !== undefined && compDownPct !== undefined ? Math.min(repDownPct, compDownPct) : (compDownPct ?? repDownPct);
  if (worstDownPct !== undefined) {
    const st = worstDownPct < 10.0 ? "FAIL" : worstDownPct < minDownPaymentPct ? "WARN" : "PASS";
    checks.push({
      id: "ECA-02",
      kind: "ECA_OECD_COVER",
      category: "OECD Export-Credit Cover & Down Payment Compliance",
      title: `OECD Minimum Buyer Down Payment Floor (>= ${minDownPaymentPct.toFixed(1)}% / Hard Breach < 10.0%)`,
      status: st,
      expectedValue: minDownPaymentPct,
      actualValue: worstDownPct,
      unit: "PCT",
      detail:
        st === "PASS"
          ? `Buyer Down Payment (${fmtPct(worstDownPct)}) satisfies OECD cash-equity floor (>= ${fmtPct(minDownPaymentPct)}).`
          : st === "FAIL"
            ? `OECD DOWN PAYMENT BREACH: Buyer cash equity (${fmtPct(worstDownPct)}) is below 10.0% minimum consensus rule.`
            : `Thin Buyer Down Payment: ${fmtPct(worstDownPct)} is below ${fmtPct(minDownPaymentPct)} OECD standard.`,
      refs: [f.downPaymentPct?.ref, f.buyerDownPayment?.ref, f.exportContractValue?.ref].filter(Boolean) as EcaProjectBondCellRef[],
    });
  }

  // ECA-03A / ECA-03: All-In Funding Cost Bridge = CIRR + Commercial Margin + Annualized ECA Premium
  if (repAllIn !== undefined && cirr !== undefined && (commMgn !== undefined || ecaPrem !== undefined)) {
    const expAllIn = cirr + (commMgn ?? 0) + (ecaPrem ?? 0);
    const diff = Math.abs(repAllIn - expAllIn);
    checks.push({
      id: "ECA-03A",
      kind: "ECA_PRICING_COVERAGE",
      category: "CIRR Pricing, Project Coverage & DSRA",
      title: "All-In Funding Cost (%) = CIRR Base Rate + Commercial Margin + Annualized ECA Premium",
      status: diff <= Math.max(pctTol, 0.15) ? "PASS" : "FAIL",
      expectedValue: expAllIn,
      actualValue: repAllIn,
      unit: "PCT",
      detail:
        diff <= Math.max(pctTol, 0.15)
          ? `All-In Funding Cost (${fmtPct(repAllIn)}) ties to CIRR (${fmtPct(cirr)}) + Margin (${fmtPct(commMgn ?? 0)}) + ECA Premium (${fmtPct(ecaPrem ?? 0)}) = ${fmtPct(expAllIn)}.`
          : `ALL-IN COST BRIDGE BREAK: Reported (${fmtPct(repAllIn)}) vs sum of components (${fmtPct(expAllIn)}).`,
      refs: [f.allInFundingCostPct!.ref, f.cirrBaseRatePct!.ref, f.commercialMarginPct?.ref, f.annualizedEcaPremiumPct?.ref].filter(Boolean) as EcaProjectBondCellRef[],
    });
  }
  if (ecaPrem !== undefined) {
    const st = ecaPrem > 10.0 ? "FAIL" : ecaPrem > 6.0 ? "WARN" : "PASS";
    checks.push({
      id: "ECA-03",
      kind: "ECA_PRICING_COVERAGE",
      category: "CIRR Pricing, Project Coverage & DSRA",
      title: "Annualized ECA Exposure Premium Discipline (<= 6.0% / Sovereign Distress > 10.0%)",
      status: st,
      expectedValue: 6.0,
      actualValue: ecaPrem,
      unit: "PCT",
      detail:
        st === "PASS"
          ? `Annualized ECA Premium (${fmtPct(ecaPrem)}) is within OECD country-risk pricing norms (<= 6.0%).`
          : st === "FAIL"
            ? `SOVEREIGN RISK PREMIUM DISTRESS: Annualized ECA Premium (${fmtPct(ecaPrem)}) exceeds 10.0% OECD Category 7 distress threshold.`
            : `Elevated ECA Exposure Fee: ${fmtPct(ecaPrem)} exceeds 6.0% watch ceiling.`,
      refs: [f.annualizedEcaPremiumPct!.ref],
    });
  }

  // ECA-04A / ECA-04 / ECA-04B: ADSCR & LLCR Coverage
  const rawAdscr = cfads !== undefined && debtSvc !== undefined && debtSvc > 0 ? cfads / debtSvc : undefined;
  const compAdscr = rawAdscr !== undefined && Number.isFinite(rawAdscr) ? rawAdscr : undefined;
  if (repAdscr !== undefined && compAdscr !== undefined) {
    const diff = Math.abs(repAdscr - compAdscr);
    checks.push({
      id: "ECA-04A",
      kind: "ECA_PRICING_COVERAGE",
      category: "CIRR Pricing, Project Coverage & DSRA",
      title: "Annual Debt Service Coverage Ratio (ADSCR) = CFADS / Annual Debt Service",
      status: diff <= 0.05 ? "PASS" : "FAIL",
      expectedValue: compAdscr,
      actualValue: repAdscr,
      unit: "MULT",
      detail:
        diff <= 0.05
          ? `ADSCR (${fmtMult(repAdscr)}) ties to CFADS (${fmtMoney(cfads, currency)}) / Debt Service (${fmtMoney(debtSvc, currency)}) = ${fmtMult(compAdscr)}.`
          : `ADSCR BRIDGE BREAK: Reported (${fmtMult(repAdscr)}) vs computed ${fmtMult(compAdscr)}.`,
      refs: [f.adscrX!.ref, f.cfads!.ref, f.annualDebtService!.ref],
    });
  }
  const worstAdscr = repAdscr !== undefined && compAdscr !== undefined ? Math.min(repAdscr, compAdscr) : (compAdscr ?? repAdscr);
  if (worstAdscr !== undefined) {
    const st = worstAdscr < 1.1 ? "FAIL" : worstAdscr < minEcaDscrX ? "WARN" : "PASS";
    checks.push({
      id: "ECA-04",
      kind: "ECA_PRICING_COVERAGE",
      category: "CIRR Pricing, Project Coverage & DSRA",
      title: `Project ADSCR Floor (>= ${minEcaDscrX.toFixed(2)}x / Hard Default Lock-Up < 1.10x)`,
      status: st,
      expectedValue: minEcaDscrX,
      actualValue: worstAdscr,
      unit: "MULT",
      detail:
        st === "PASS"
          ? `Project ADSCR (${fmtMult(worstAdscr)}) satisfies ECA financing covenant (>= ${fmtMult(minEcaDscrX)}).`
          : st === "FAIL"
            ? `ECA ADSCR LOCK-UP BREACH: Coverage (${fmtMult(worstAdscr)}) fell below 1.10x hard default trigger.`
            : `Tight Project Coverage: ADSCR (${fmtMult(worstAdscr)}) is below ${fmtMult(minEcaDscrX)} distribution lock-up.`,
      refs: [f.adscrX?.ref, f.cfads?.ref, f.annualDebtService?.ref].filter(Boolean) as EcaProjectBondCellRef[],
    });
  }
  if (llcr !== undefined) {
    const st = llcr < 1.15 ? "FAIL" : llcr < 1.35 ? "WARN" : "PASS";
    checks.push({
      id: "ECA-04B",
      kind: "ECA_PRICING_COVERAGE",
      category: "CIRR Pricing, Project Coverage & DSRA",
      title: "Loan Life Coverage Ratio (LLCR) Floor (>= 1.35x / Hard Breach < 1.15x)",
      status: st,
      expectedValue: 1.35,
      actualValue: llcr,
      unit: "MULT",
      detail:
        st === "PASS"
          ? `Project LLCR (${fmtMult(llcr)}) provides strong life-of-loan debt protection (>= 1.35x).`
          : st === "FAIL"
            ? `LLCR COVENANT BREACH: LLCR (${fmtMult(llcr)}) fell below 1.15x hard minimum.`
            : `Tight LLCR Cushion: ${fmtMult(llcr)} is below 1.35x institutional project-bond floor.`,
      refs: [f.llcrX!.ref],
    });
  }

  // ECA-05A / ECA-05: DSRA Liquidity Coverage (Months)
  const rawDsraMos = dsraBal !== undefined && debtSvc !== undefined && debtSvc > 0 ? dsraBal / (debtSvc / 12) : undefined;
  const compDsraMos = rawDsraMos !== undefined && Number.isFinite(rawDsraMos) ? rawDsraMos : undefined;
  if (repDsraMos !== undefined && compDsraMos !== undefined) {
    const diff = Math.abs(repDsraMos - compDsraMos);
    checks.push({
      id: "ECA-05A",
      kind: "ECA_PRICING_COVERAGE",
      category: "CIRR Pricing, Project Coverage & DSRA",
      title: "DSRA Coverage (Months) = DSRA Balance / Monthly Debt Service",
      status: diff <= 0.35 ? "PASS" : "FAIL",
      expectedValue: compDsraMos,
      actualValue: repDsraMos,
      unit: "MONTHS",
      detail:
        diff <= 0.35
          ? `DSRA Coverage (${fmtMos(repDsraMos)}) ties to ${fmtMoney(dsraBal, currency)} / (${fmtMoney(debtSvc, currency)} / 12) = ${fmtMos(compDsraMos)}.`
          : `DSRA COVERAGE BREAK: Reported (${fmtMos(repDsraMos)}) vs computed ${fmtMos(compDsraMos)}.`,
      refs: [f.dsraCoverageMonths!.ref, f.dsraBalance!.ref, f.annualDebtService!.ref],
    });
  }
  const worstDsraMos = repDsraMos !== undefined && compDsraMos !== undefined ? Math.min(repDsraMos, compDsraMos) : (compDsraMos ?? repDsraMos);
  if (worstDsraMos !== undefined) {
    const st = worstDsraMos < 3.0 ? "FAIL" : worstDsraMos < 6.0 ? "WARN" : "PASS";
    checks.push({
      id: "ECA-05",
      kind: "ECA_PRICING_COVERAGE",
      category: "CIRR Pricing, Project Coverage & DSRA",
      title: "Debt Service Reserve Account (DSRA) Floor (>= 6.0 mos / Hard Breach < 3.0 mos)",
      status: st,
      expectedValue: 6.0,
      actualValue: worstDsraMos,
      unit: "MONTHS",
      detail:
        st === "PASS"
          ? `DSRA (${fmtMos(worstDsraMos)}) meets standard 6-month project-bond liquidity reserve.`
          : st === "FAIL"
            ? `DSRA LIQUIDITY BREACH: Reserve (${fmtMos(worstDsraMos)}) fell below 3.0-month hard floor.`
            : `Partial DSRA Funding: ${fmtMos(worstDsraMos)} is below 6.0-month full reserve requirement.`,
      refs: [f.dsraCoverageMonths?.ref, f.dsraBalance?.ref, f.annualDebtService?.ref].filter(Boolean) as EcaProjectBondCellRef[],
    });
  }

  // ECA-06A / ECA-06B: Political-Risk Cover & Sovereign Guarantor 5Y CDS
  if (polCov !== undefined) {
    const st = polCov < 85.0 ? "FAIL" : polCov < 95.0 ? "WARN" : "PASS";
    checks.push({
      id: "ECA-06A",
      kind: "ECA_SOVEREIGN_TENOR",
      category: "Sovereign Credit, Political-Risk Cover & OECD Tenor",
      title: "ECA Political-Risk Cover Floor (>= 95.0% Standard / Uninsured Gap < 85.0%)",
      status: st,
      expectedValue: 95.0,
      actualValue: polCov,
      unit: "PCT",
      detail:
        st === "PASS"
          ? `Political-Risk Cover (${fmtPct(polCov)}) meets institutional sovereign-guarantee standard (>= 95.0%).`
          : st === "FAIL"
            ? `UNINSURED POLITICAL RISK GAP: Cover (${fmtPct(polCov)}) is below 85.0% hard project-bond threshold.`
            : `Sub-Standard Political Cover: ${fmtPct(polCov)} leaves >5% sovereign risk uncovered.`,
      refs: [f.politicalRiskCoverPct!.ref],
    });
  }
  if (sovCds !== undefined) {
    const st = sovCds > 500 ? "FAIL" : sovCds > 250 ? "WARN" : "PASS";
    checks.push({
      id: "ECA-06B",
      kind: "ECA_SOVEREIGN_TENOR",
      category: "Sovereign Credit, Political-Risk Cover & OECD Tenor",
      title: "Sovereign Guarantor 5Y CDS Spread Guard (<= 250 bps / Distress > 500 bps)",
      status: st,
      expectedValue: 250,
      actualValue: sovCds,
      unit: "BPS",
      detail:
        st === "PASS"
          ? `Sovereign Guarantor 5Y CDS (${fmtBps(sovCds)}) indicates strong investment-grade guarantee quality.`
          : st === "FAIL"
            ? `SOVEREIGN GUARANTOR DISTRESS: 5Y CDS (${fmtBps(sovCds)}) exceeds 500 bps credit-impairment trigger.`
            : `Widened Sovereign Spread: 5Y CDS (${fmtBps(sovCds)}) exceeds 250 bps watch ceiling.`,
      refs: [f.sovereignCdsBps!.ref],
    });
  }

  // ECA-07: OECD Maximum Repayment Tenor Compliance
  if (tenorYrs !== undefined) {
    const st = tenorYrs > 22.0 ? "FAIL" : tenorYrs > maxRepaymentTenorYrs ? "WARN" : "PASS";
    checks.push({
      id: "ECA-07",
      kind: "ECA_SOVEREIGN_TENOR",
      category: "Sovereign Credit, Political-Risk Cover & OECD Tenor",
      title: `OECD Repayment Tenor Cap (<= ${maxRepaymentTenorYrs.toFixed(1)} yrs / Hard Consensus Cap > 22.0 yrs)`,
      status: st,
      expectedValue: maxRepaymentTenorYrs,
      actualValue: tenorYrs,
      unit: "YEARS",
      detail:
        st === "PASS"
          ? `Repayment Tenor (${fmtYrs(tenorYrs)}) complies with OECD Arrangement consensus limit (<= ${fmtYrs(maxRepaymentTenorYrs)}).`
          : st === "FAIL"
            ? `OECD TENOR BREACH: Repayment Tenor (${fmtYrs(tenorYrs)}) exceeds 22.0-year hard Climate/Clean-Tech consensus cap.`
            : `Extended Repayment Tenor: ${fmtYrs(tenorYrs)} exceeds ${fmtYrs(maxRepaymentTenorYrs)} standard sector cap.`,
      refs: [f.repaymentTenorYrs!.ref],
    });
  }

  // ECA-08A..C: Multi-Tranche / Multi-ECA Syndicate Schedule Tie-Out & Agency Concentration
  let scheduleSumPrincipal: number | undefined;
  let scheduleSumCovered: number | undefined;
  let maxAgencySharePct: number | undefined;

  if (tranches.length > 0) {
    const groups = new Map<number, EcaTrancheRow[]>();
    for (const tr of tranches) {
      const k = tr.tableIdx ?? 0;
      const arr = groups.get(k) ?? [];
      arr.push(tr);
      groups.set(k, arr);
    }
    const gList = [...groups.values()];

    if (totalFac !== undefined) {
      let bestSum = 0;
      let bestDiff = Infinity;
      let bestGrp = gList[0]!;
      for (const grp of gList) {
        const s = grp.reduce((a, x) => a + (x.principal ?? 0), 0);
        const d = Math.abs(s - totalFac);
        if (d < bestDiff) {
          bestDiff = d;
          bestSum = s;
          bestGrp = grp;
        }
      }
      scheduleSumPrincipal = bestSum;
      const tol = Math.max(matDollars, Math.abs(totalFac) * 0.005);
      checks.push({
        id: "ECA-08A",
        kind: "ECA_SYNDICATE_SCHEDULE",
        category: "Multi-ECA Syndicate & Tranche Schedule",
        title: "Tranche Schedule Sum of Principals = Reported Total Export Facility",
        status: bestDiff <= tol ? "PASS" : "FAIL",
        expectedValue: totalFac,
        actualValue: bestSum,
        unit: "MONEY",
        detail:
          bestDiff <= tol
            ? `${bestGrp.length} tranches sum to ${fmtMoney(bestSum, currency)}, tying to Total Export Facility (${fmtMoney(totalFac, currency)}).`
            : `TRANCHE SCHEDULE BREAK: Sum of ${bestGrp.length} tranches (${fmtMoney(bestSum, currency)}) vs Total Facility (${fmtMoney(totalFac, currency)}).`,
        refs: [f.totalExportFacility!.ref, ...bestGrp.slice(0, 4).map((x) => x.prinRef).filter(Boolean) as EcaProjectBondCellRef[]],
      });
    } else {
      scheduleSumPrincipal = gList[0]!.reduce((a, x) => a + (x.principal ?? 0), 0);
    }

    const covGroups = gList.filter((grp) => grp.some((x) => x.ecaCoveredAmt !== undefined));
    if (ecaCov !== undefined && covGroups.length > 0) {
      let bestSum = 0;
      let bestDiff = Infinity;
      let bestGrp = covGroups[0]!;
      for (const grp of covGroups) {
        const s = grp.reduce((a, x) => a + (x.ecaCoveredAmt ?? 0), 0);
        const d = Math.abs(s - ecaCov);
        if (d < bestDiff) {
          bestDiff = d;
          bestSum = s;
          bestGrp = grp;
        }
      }
      scheduleSumCovered = bestSum;
      const tol = Math.max(matDollars, Math.abs(ecaCov) * 0.005);
      checks.push({
        id: "ECA-08B",
        kind: "ECA_SYNDICATE_SCHEDULE",
        category: "Multi-ECA Syndicate & Tranche Schedule",
        title: "Tranche Schedule Sum of ECA Covered Amounts = Reported ECA Covered Tranche",
        status: bestDiff <= tol ? "PASS" : "FAIL",
        expectedValue: ecaCov,
        actualValue: bestSum,
        unit: "MONEY",
        detail:
          bestDiff <= tol
            ? `Schedule covered amounts sum to ${fmtMoney(bestSum, currency)}, tying to ECA Covered Tranche (${fmtMoney(ecaCov, currency)}).`
            : `ECA COVERED SCHEDULE BREAK: Sum (${fmtMoney(bestSum, currency)}) vs reported ECA Covered Tranche (${fmtMoney(ecaCov, currency)}).`,
        refs: [f.ecaCoveredTranche!.ref, ...bestGrp.slice(0, 4).map((x) => x.covRef).filter(Boolean) as EcaProjectBondCellRef[]],
      });
    }

    let worstAgShare = -1;
    let worstAgName = "";
    let worstAgRefs: EcaProjectBondCellRef[] = [];
    for (const grp of gList) {
      const hasAnyCov = grp.some((x) => x.ecaCoveredAmt !== undefined);
      const denom = ecaCov && ecaCov > 0 ? ecaCov : grp.reduce((a, x) => a + (hasAnyCov ? (x.ecaCoveredAmt ?? 0) : (x.principal ?? 0)), 0);
      if (denom <= 0) continue;
      const byAg = new Map<string, { display: string; amt: number; refs: EcaProjectBondCellRef[] }>();
      for (const tr of grp) {
        const amt = tr.ecaCoveredAmt ?? 0;
        if (!tr.agency || amt <= 0) continue;
        const disp = tr.agency.trim();
        if (!disp || /^(?:[-—–]+|n\/a|na|tbd|none|uncovered|commercial(?:\s+banks?)?|other|all\s+other|misc(?:ellaneous)?|unknown|various(?:\s+agencies?)?|multiple)$/i.test(disp)) {
          continue;
        }
        const ak = disp.toLowerCase();
        const cur = byAg.get(ak) ?? { display: disp, amt: 0, refs: [] };
        cur.amt += amt;
        if (tr.covRef && cur.refs.length < 4) cur.refs.push(tr.covRef);
        byAg.set(ak, cur);
      }
      if (byAg.size >= 2) {
        for (const e of byAg.values()) {
          const sh = (e.amt / denom) * 100;
          if (sh > worstAgShare) {
            worstAgShare = sh;
            worstAgName = e.display;
            worstAgRefs = e.refs;
          }
        }
      }
    }
    if (worstAgName && worstAgShare >= 0) {
      maxAgencySharePct = worstAgShare;
      const st = maxAgencySharePct > 75.0 ? "FAIL" : maxAgencySharePct > 55.0 ? "WARN" : "PASS";
      checks.push({
        id: "ECA-08C",
        kind: "ECA_SYNDICATE_SCHEDULE",
        category: "Multi-ECA Syndicate & Tranche Schedule",
        title: "Multi-ECA Syndicate Agency Concentration Cap (<= 55.0% / Hard Cap 75.0%)",
        status: st,
        expectedValue: 55.0,
        actualValue: maxAgencySharePct,
        unit: "PCT",
        detail:
          st === "PASS"
            ? `Largest ECA guarantor (${worstAgName}: ${fmtPct(maxAgencySharePct)}) is well balanced across syndicate.`
            : st === "FAIL"
              ? `SINGLE-ECA CONCENTRATION BREACH: ${worstAgName} accounts for ${fmtPct(maxAgencySharePct)} (> 75.0%) of ECA-covered debt.`
              : `Elevated Single-ECA Share: ${worstAgName} represents ${fmtPct(maxAgencySharePct)} of ECA-covered debt.`,
        refs: worstAgRefs,
      });
    }
  }

  if (checks.length === 0) {
    return emptyReport("ECA Project-Bond anchors detected, but insufficient quantitative metrics were present to compute deterministic checks.");
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARN").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: EcaProjectBondReport["overallStatus"] = failCount > 0 ? "FAIL" : warningCount > 0 ? "WARN" : "PASS";

  let ecaScore = Math.max(0, Math.round(100 - failCount * 20 - warningCount * 7));
  if (formulaErrors.length > 0 || negItems.length > 0) ecaScore = Math.min(ecaScore, 40);
  else if (failCount > 0) ecaScore = Math.min(ecaScore, 45);
  const ecaGrade: EcaProjectBondMetrics["ecaGrade"] =
    ecaScore >= 95 ? "A+" : ecaScore >= 90 ? "A" : ecaScore >= 80 ? "B" : ecaScore >= 70 ? "C" : ecaScore >= 60 ? "D" : "F";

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
      exportContractValue: contractVal,
      buyerDownPayment: downPay,
      downPaymentPct: repDownPct ?? compDownPct,
      totalExportFacility: totalFac,
      ecaCoveredTranche: ecaCov,
      commercialTranche: commTr,
      ecaCoverPct: repCovPct ?? compCovPct,
      cirrBaseRatePct: cirr,
      commercialMarginPct: commMgn,
      annualizedEcaPremiumPct: ecaPrem,
      allInFundingCostPct: repAllIn,
      cfads,
      annualDebtService: debtSvc,
      adscrX: repAdscr ?? compAdscr,
      llcrX: llcr,
      dsraBalance: dsraBal,
      dsraCoverageMonths: repDsraMos ?? compDsraMos,
      politicalRiskCoverPct: polCov,
      sovereignCdsBps: sovCds,
      repaymentTenorYrs: tenorYrs,
      trancheCount: tranches.length,
      scheduleSumPrincipal,
      scheduleSumCovered,
      maxAgencySharePct,
      ecaScore,
      ecaGrade,
    },
    tranches,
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

export function renderEcaProjectBondMarkdown(report: EcaProjectBondReport, engagement?: EngagementMetadata): string {
  const m = report.metrics;
  const ccy = report.currency || "USD";
  const lines: string[] = [
    `# Crossfoot Institutional Export-Credit Agency (ECA) & Sovereign Project-Bond Audit (v${report.version})`,
    "",
    `- **Project / Sovereign Borrower:** ${escapeMd(engagement?.clientName || report.sourceName)}`,
    `- **Period:** ${escapeMd(engagement?.engagementPeriod || report.periodLabel)} | **Currency:** ${escapeMd(ccy)}`,
    `- **Integrity Score:** **${m.ecaScore}/100 (${m.ecaGrade})** — **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Watch · ${report.failCount} Fail)`,
    "",
    "## Executive OECD Cover, Pricing & Project Coverage Metrics",
    "| Metric | Value | Metric | Value |",
    "|---|---:|---|---:|",
    `| Export Contract Value | ${fmtMoney(m.exportContractValue, ccy)} | Buyer Down Payment | ${fmtMoney(m.buyerDownPayment, ccy)} (${fmtPct(m.downPaymentPct)}) |`,
    `| Total Export Facility | ${fmtMoney(m.totalExportFacility, ccy)} | ECA Covered Tranche | ${fmtMoney(m.ecaCoveredTranche, ccy)} (${fmtPct(m.ecaCoverPct)}) |`,
    `| CIRR / Margin / ECA Premium | ${fmtPct(m.cirrBaseRatePct)} / ${fmtPct(m.commercialMarginPct)} / ${fmtPct(m.annualizedEcaPremiumPct)} | All-In Funding Cost | ${fmtPct(m.allInFundingCostPct)} |`,
    `| ADSCR / LLCR | ${fmtMult(m.adscrX)} / ${fmtMult(m.llcrX)} | DSRA Balance / Coverage | ${fmtMoney(m.dsraBalance, ccy)} (${fmtMos(m.dsraCoverageMonths)}) |`,
    `| Political Cover / Sov 5Y CDS | ${fmtPct(m.politicalRiskCoverPct)} / ${fmtBps(m.sovereignCdsBps)} | Repayment Tenor | ${fmtYrs(m.repaymentTenorYrs)} |`,
    "",
    "## Deterministic OECD & Project-Bond Proof Ledger",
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
