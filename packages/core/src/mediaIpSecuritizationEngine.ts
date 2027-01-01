// Crossfoot v16.8.0 — Enterprise Platform Super-Engine #46:
// Institutional Music Catalog, Film Library & Sports Media Rights IP Securitization
// (Whole-Business Securitization / WBS, Net Publisher Share [NPS] & Net Label Share [NLS]
// Decay Curve, Streaming/Sync/Performance Mix, Advance-Rate LTV, DSCR, Cash-Trap & Rapid-Amort Sweep)

import type { EngagementMetadata, PdfExtractionResult, XlsxCellModel, XlsxSheetModel, XlsxWorkbookModel } from "./types.ts";
import { CROSSFOOT_VERSION } from "./types.ts";
import { detectScaleBanner } from "./decimal.ts";

export type MediaIpCurrencyCode = string;
export type MediaIpSourceKind = "xlsx" | "pdf";

function getCellColumn(address: string): number {
  const m = /^([A-Za-z]+)/.exec(address);
  if (!m) return 1;
  let n = 0;
  for (const ch of m[1]!.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n;
}

function getCellRow(address: string): number {
  const m = /(\d+)$/.exec(address);
  return m ? Number(m[1]) : 1;
}

function detectCurrencyFromText(text: string): string | undefined {
  if (/\bEUR\b|€/.test(text)) return "EUR";
  if (/\bGBP\b|£/.test(text)) return "GBP";
  if (/\bJPY\b|¥/.test(text)) return "JPY";
  if (/\bCAD\b|C\$/.test(text)) return "CAD";
  if (/\bAUD\b|A\$/.test(text)) return "AUD";
  if (/\bCHF\b/.test(text)) return "CHF";
  if (/\bUSD\b|\$/.test(text)) return "USD";
  return undefined;
}

function detectSheetScaleFactor(sheet: XlsxSheetModel): number {
  for (const c of sheet.cells.values()) {
    if (c.row > 12) continue;
    const v = c.evaluatedValue ?? c.cachedValue;
    if (typeof v !== "string") continue;
    const b = detectScaleBanner(v);
    if (b && b > 1n) return Number(b);
  }
  return 1;
}

export type MediaIpCheckStatus = "PASS" | "WARN" | "FAIL";

export type MediaIpCheckKind =
  | "IP_VALUATION_LTV"
  | "IP_MIX_DECAY"
  | "IP_WATERFALL_DSCR"
  | "IP_CONCENTRATION"
  | "IP_ASSET_SCHEDULE"
  | "IP_FORMULA_INTEGRITY";

export interface MediaIpCellRef {
  sheet: string;
  address: string;
  label: string;
  sourceKind?: MediaIpSourceKind;
}

export interface MediaIpCheck {
  id: string;
  kind: MediaIpCheckKind;
  sheetName: string;
  category: string;
  title: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit: "MONEY" | "PCT" | "MULTIPLE" | "YEARS" | "MONTHS" | "COUNT";
  currency?: MediaIpCurrencyCode;
  status: MediaIpCheckStatus;
  detail: string;
  refs: MediaIpCellRef[];
  severity: "GREEN" | "AMBER" | "RED";
}

export interface MediaIpCatalogRow {
  catalogName: string;
  row: number;
  tableIdx: number;
  assetClass?: string;
  annualCashFlow?: number;
  valuationMultipleX?: number;
  appraisedValuation?: number;
  allocatedDebt?: number;
  catalogLtvPct?: number;
  vintageYears?: number;
  streamingPct?: number;
  refs: {
    annualCashFlow?: MediaIpCellRef;
    valuationMultipleX?: MediaIpCellRef;
    appraisedValuation?: MediaIpCellRef;
    allocatedDebt?: MediaIpCellRef;
    catalogLtvPct?: MediaIpCellRef;
    vintageYears?: MediaIpCellRef;
    streamingPct?: MediaIpCellRef;
  };
}

export interface MediaIpSecuritizationMetrics {
  currency: MediaIpCurrencyCode;
  netPublisherShare?: number;
  netLabelShare?: number;
  totalCatalogCashFlow?: number;
  catalogMultipleX?: number;
  catalogValuation?: number;
  securitizedDebt?: number;
  ipAdvanceRateLtvPct?: number;
  streamingSharePct?: number;
  syncPerformanceSharePct?: number;
  catalogWeightedAgeYears?: number;
  annualDecayRatePct?: number;
  adminServicingFeePct?: number;
  annualAdminFee?: number;
  netSecuritizedCashFlow?: number;
  annualDebtService?: number;
  wbsDscrX?: number;
  cashTrapTriggerDscrX?: number;
  rapidAmortTriggerDscrX?: number;
  topArtistConcentrationPct?: number;
  debtReserveMonths?: number;
  catalogCount: number;
  scheduleTotalCashFlow?: number;
  scheduleTotalValuation?: number;
  scheduleTotalAllocatedDebt?: number;
  mediaIpScore: number;
  mediaIpGrade: "A+" | "A" | "B" | "C" | "D" | "F" | "N/A";
}

export interface MediaIpSecuritizationReport {
  version: string;
  sourceName: string;
  sourceKind: MediaIpSourceKind;
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARN" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: MediaIpSecuritizationMetrics;
  checks: MediaIpCheck[];
  catalogs: MediaIpCatalogRow[];
  warnings: string[];
}

export interface MediaIpSecuritizationOptions {
  materiality?: number;
  currency?: MediaIpCurrencyCode;
  maxIpLtvPct?: number;
  maxIpMultipleX?: number;
  minCatalogAgeYears?: number;
  minWbsDscrX?: number;
  maxTopArtistPct?: number;
  minReserveMonths?: number;
}

interface ExtractedMetric {
  value: number;
  ref: MediaIpCellRef;
  sheet: string;
}

interface ParsedCellNum {
  value: number;
  inlineScaled: boolean;
  isBps: boolean;
}

function parseCellNumeric(cell: XlsxCellModel | undefined): ParsedCellNum | undefined {
  if (!cell) return undefined;
  const raw = cell.evaluatedValue ?? cell.cachedValue;
  if (typeof raw === "number" && Number.isFinite(raw)) {
    return { value: raw, inlineScaled: Boolean(cell.inlineSuffixScaled), isBps: Boolean(cell.isBpsFmt) };
  }
  if (typeof raw === "string") {
    const t = raw.trim();
    if (!t || /^#(REF|DIV\/0|VALUE|NAME\?|N\/A|NUM|NULL)!?/i.test(t)) return undefined;
    if (cell.isZeroDash || /^[-\u2013\u2014]$/.test(t)) return { value: 0, inlineScaled: false, isBps: false };
    const neg = /^\(.*\)$/.test(t);
    let inner = t.replace(/^\((.*)\)$/, "$1").trim();
    const isBps = Boolean(cell.isBpsFmt) || /\bbps\b$/i.test(inner);
    // Strip ISO currency prefix (USD, EUR, GBP, CAD, AUD, CHF, JPY, etc.) and currency symbols (C$, A$, $, €, £, ¥, ₹)
    inner = inner.replace(/^(?:USD|EUR|GBP|CAD|AUD|NZD|CHF|JPY|INR|SGD|HKD|SEK|NOK|DKK|CNY|BRL|MXN|ZAR)\s*/i, "");
    inner = inner.replace(/^(?:C\$|A\$|US\$|S\$|HK\$|[$€£¥₹])\s*/i, "");
    // Check inline magnitude suffix (K, M, MM, MN, B, BN, T)
    let mult = 1;
    let inlineScaled = Boolean(cell.inlineSuffixScaled);
    const magM = /^([+-]?[\d,]+(?:\.\d+)?)\s*(T|BN|B|MM|MN|M|K)\b$/i.exec(inner);
    if (magM) {
      const suf = magM[2]!.toUpperCase();
      mult = suf === "T" ? 1e12 : suf === "B" || suf === "BN" ? 1e9 : suf === "M" || suf === "MM" || suf === "MN" ? 1e6 : 1e3;
      inner = magM[1]!;
      inlineScaled = true;
    } else {
      inner = inner.replace(/(?:x|yrs?|years?|mos?|months?|%|bps)$/i, "").trim();
    }
    const cleaned = inner.replace(/[,\s]/g, "");
    if (!/^[+-]?\d+(?:\.\d+)?$/.test(cleaned)) return undefined;
    const n = Number(cleaned);
    if (!Number.isFinite(n)) return undefined;
    let out = (neg ? -n : n) * mult;
    if (cell.isPercentFmt && !t.includes("%") && !isBps && !inlineScaled) out *= 100;
    return { value: out, inlineScaled, isBps };
  }
  return undefined;
}

function getParsedCellVal(cell: XlsxCellModel | undefined): number | undefined {
  return parseCellNumeric(cell)?.value;
}

function isPctFmt(cell: XlsxCellModel | undefined): boolean {
  if (!cell) return false;
  if (cell.isPercentFmt) return true;
  if (cell.numFmt && cell.numFmt.includes("%")) return true;
  const raw = cell.evaluatedValue ?? cell.cachedValue;
  return typeof raw === "string" && raw.trim().endsWith("%");
}

function cellHasError(cell: XlsxCellModel | undefined): boolean {
  if (!cell) return false;
  const v = cell.evaluatedValue ?? cell.cachedValue;
  if (typeof v === "string" && /^#(REF|DIV\/0|VALUE|NAME\?|N\/A|NUM|NULL)!?/i.test(v.trim())) return true;
  if (cell.staleCheckStatus === "EVAL_ERROR") return true;
  return false;
}

function normalizePct(val: number, cell: XlsxCellModel | undefined, label: string, parsed?: ParsedCellNum): number {
  if (parsed?.isBps || cell?.isBpsFmt) {
    return val / 100;
  }
  if (isPctFmt(cell)) {
    const raw = cell?.evaluatedValue ?? cell?.cachedValue;
    if (typeof raw === "number") return raw * 100;
    return val;
  }
  if (/\(%|pct|percent|share|rate|ltv|decay|concentration/i.test(label) && val > 0 && val <= 1.0) {
    return val * 100;
  }
  return val;
}

function detectLabelUnitScale(label: string, sheetScale: number, cell?: XlsxCellModel, inlineScaled?: boolean): number {
  if (inlineScaled || cell?.inlineSuffixScaled || (cell?.numFmtScale && cell.numFmtScale > 1n)) return 1;
  const bannerScale = detectScaleBanner(label);
  if (bannerScale && bannerScale > 1n) return Number(bannerScale);
  if (/\(\s*(?:[$€£¥₹]|usd|eur|gbp|cad|aud|chf|jpy)?\s*(?:b|bn|billions?)\s*\)/i.test(label)) return 1_000_000_000;
  if (/\(\s*(?:[$€£¥₹]|usd|eur|gbp|cad|aud|chf|jpy)?\s*(?:m|mm|mn|millions?)\s*\)/i.test(label)) return 1_000_000;
  if (/\(\s*(?:[$€£¥₹]|usd|eur|gbp|cad|aud|chf|jpy)?\s*(?:k|'000|000s?|thousands?)\s*\)/i.test(label)) return 1_000;
  return sheetScale;
}

export function formatMediaIpMoney(val: number | undefined, currency: MediaIpCurrencyCode = "USD"): string {
  if (val === undefined || !Number.isFinite(val)) return "—";
  const sym = currency === "EUR" ? "€" : currency === "GBP" ? "£" : currency === "JPY" ? "¥" : "$";
  const sign = val < 0 ? "-" : "";
  const abs = Math.abs(val);
  if (abs >= 1_000_000_000) return `${sign}${sym}${(abs / 1_000_000_000).toFixed(2)}B`;
  if (abs >= 1_000_000) return `${sign}${sym}${(abs / 1_000_000).toFixed(2)}M`;
  if (abs >= 1_000) return `${sign}${sym}${(abs / 1_000).toFixed(1)}K`;
  return `${sign}${sym}${abs.toFixed(2)}`;
}

function escapeMd(s: string): string {
  return s
    .replace(/[\u200B-\u200F\u202A-\u202E\u2066-\u2069\uFEFF]/g, "")
    .replace(/\\/g, "\\\\")
    .replace(/\|/g, "\\|")
    .replace(/([_*`[\]<>])/g, "\\$1");
}

function computeMediaIpGrade(score: number): "A+" | "A" | "B" | "C" | "D" | "F" {
  if (score >= 95) return "A+";
  if (score >= 85) return "A";
  if (score >= 75) return "B";
  if (score >= 65) return "C";
  if (score >= 50) return "D";
  return "F";
}

function isMediaIpRelevantSheet(sheet: XlsxSheetModel): boolean {
  const nameMatch =
    /(?:^|[\s_-])(?:music|film|media[\s_-]*ip|media[\s_-]*rights|sports[\s_-]*rights|wbs|nps|nls|ip[\s_-]*catalog|ip[\s_-]*catalogue|ip[\s_-]*wbs|ip[\s_-]*securit|catalog[\s_-]*wbs|catalog[\s_-]*abs|royalty[\s_-]*abs|music[\s_-]*publishing|record[\s_-]*label)(?=$|[\s_-])/i.test(
      sheet.name,
    );
  let mediaHits = 0;
  let pharmaHits = 0;
  for (const c of sheet.cells.values()) {
    const v = c.evaluatedValue ?? c.cachedValue;
    if (typeof v !== "string") continue;
    if (
      /net\s+publisher\s+share|\bnps\b|net\s+label\s+share|\bnls\b|music\s+catalog|music\s+publishing|recorded\s+music|master\s+rights|film\s+library|sports\s+media\s+rights|media\s+rights\s+wbs|whole[\s-]*business\s+securit|ip\s+securit|streaming\s+(?:revenue\s+)?share|sync\s*(?:&|and|\/)?\s*performance|(?:catalog|catalogue|library)\s+(?:vintage|age|decay|multiple|valuation)|rapid[\s-]*amort(?:ization)?\s+(?:trigger|dscr)|cash[\s-]*trap\s+(?:trigger|dscr)|top\s+(?:single\s+)?(?:artist|songwriter|franchise)\s+(?:concentration|share)/i.test(
        v,
      )
    ) {
      mediaHits++;
    }
    if (/\b(?:pharma|biotech|fda|nda|bla|clinical\s+trial|drug\s+pipeline|patent\s+cliff|loe\s+runway|rdscr|rnpv)\b/i.test(v)) {
      pharmaHits++;
    }
  }
  if (pharmaHits > 0 && mediaHits === 0) return false;
  return nameMatch || mediaHits >= 2;
}

interface LabelRule {
  key: keyof Omit<
    MediaIpSecuritizationMetrics,
    "currency" | "catalogCount" | "scheduleTotalCashFlow" | "scheduleTotalValuation" | "scheduleTotalAllocatedDebt" | "mediaIpScore" | "mediaIpGrade"
  >;
  kind: "MONEY" | "PCT" | "MULTIPLE" | "YEARS" | "MONTHS";
  pattern: RegExp;
  exclude?: RegExp;
}

const MEDIA_IP_LABEL_RULES: LabelRule[] = [
  {
    key: "netPublisherShare",
    kind: "MONEY",
    pattern: /(?:annual\s+)?net\s+publisher\s+share|\bpublishing\s+(?:net\s+)?(?:cash\s+flow|nps|royalt)/i,
    exclude: /share\s*\(%|\bpercent|\bpct\b|multiple|decay|fee/i,
  },
  {
    key: "netLabelShare",
    kind: "MONEY",
    pattern: /(?:annual\s+)?net\s+label\s+share|\b(?:recorded\s+music|master\s+rights?)\s+(?:net\s+)?(?:cash\s+flow|nls|royalt)/i,
    exclude: /share\s*\(%|\bpercent|\bpct\b|multiple|decay|fee/i,
  },
  {
    key: "totalCatalogCashFlow",
    kind: "MONEY",
    pattern: /(?:total\s+)?(?:annual\s+)?(?:catalog|catalogue|ip|library|media\s+rights)\s+(?:nps\/nls\s+|royalty\s+|gross\s+)?cash\s+flow|\btotal\s+(?:nps\s*\+\s*nls|catalog\s+nps)/i,
    exclude: /net\s+securit|cfads|available\s+for\s+debt|after\s+admin/i,
  },
  {
    key: "catalogMultipleX",
    kind: "MULTIPLE",
    pattern: /(?:appraised\s+|blended\s+|implied\s+)?(?:catalog|catalogue|music|film|library|media\s+rights|ip|nps\/nls)\s+(?:valuation\s+)?multiple/i,
    exclude: /leverage|debt\s*\/|dscr/i,
  },
  {
    key: "catalogValuation",
    kind: "MONEY",
    pattern: /(?:appraised\s+|total\s+)?(?:music\s+catalog|catalog|catalogue|film\s+library|media\s+rights|ip\s+catalog)\s+(?:fair\s+market\s+)?(?:valuation|fmv|value)/i,
    exclude: /multiple|ltv|advance|%|pct|decay/i,
  },
  {
    key: "securitizedDebt",
    kind: "MONEY",
    pattern: /(?:wbs|ip\s+abs|securitized|senior\s+securitized|music\s+abs)\s+(?:notes?|debt)(?:\s+balance)?|\btotal\s+securitized\s+(?:notes?|debt)/i,
    exclude: /service|dscr|ltv|advance|reserve|rate|coupon|interest\s+only/i,
  },
  {
    key: "ipAdvanceRateLtvPct",
    kind: "PCT",
    pattern: /(?:securitization|wbs|ip|catalog)\s+(?:advance\s+rate|ltv)|\badvance\s+rate\s*\/\s*ltv/i,
    exclude: /cap|limit|max/i,
  },
  {
    key: "streamingSharePct",
    kind: "PCT",
    pattern: /streaming\s+(?:revenue\s+|royalty\s+|catalog\s+)?share|digital\s+streaming\s+mix/i,
    exclude: /\(\$|usd|eur|gbp|\$m/i,
  },
  {
    key: "syncPerformanceSharePct",
    kind: "PCT",
    pattern: /(?:sync|synch)(?:\s*[,&\/]\s*|\s+and\s+)(?:performance|mechanical|broadcast|other)(?:\s+(?:&\s+mechanical|&\s+other|revenue|royalty))?\s*(?:share|mix)?/i,
    exclude: /\(\$|usd|eur|gbp|\$m/i,
  },
  {
    key: "catalogWeightedAgeYears",
    kind: "YEARS",
    pattern: /(?:weighted\s+avg\.?\s+|weighted\s+average\s+|wtd\.?\s+avg\.?\s+)?(?:catalog|catalogue|library|dollar[\s-]*weighted)\s+(?:vintage|age|dollar[\s-]*age)/i,
    exclude: /decay|multiple/i,
  },
  {
    key: "annualDecayRatePct",
    kind: "PCT",
    pattern: /(?:modeled\s+|annual\s+|expected\s+)?(?:catalog|catalogue|ip|royalty)\s+(?:annual\s+)?decay\s+rate|\bannual\s+decay\s+rate/i,
  },
  {
    key: "adminServicingFeePct",
    kind: "PCT",
    pattern: /(?:admin(?:istration)?|servicing)(?:\s*(?:&|and|\/)\s*(?:servicing|admin(?:istration)?))?\s+fee\s*(?:rate|%|\(%)/i,
    exclude: /annual\s+admin.*\(\$/i,
  },
  {
    key: "annualAdminFee",
    kind: "MONEY",
    pattern: /(?:annual\s+)?(?:admin(?:istration)?|servicing)(?:\s*(?:&|and|\/)\s*(?:servicing|admin(?:istration)?))?\s+(?:fee|expense|cost)(?!\s*(?:rate|\(%))/i,
    exclude: /rate|\(%|\bpct\b/i,
  },
  {
    key: "netSecuritizedCashFlow",
    kind: "MONEY",
    pattern: /(?:net\s+securitized\s+cash\s+flow|securitized\s+cfads|net\s+cfads|cash\s+flow\s+available\s+for\s+(?:wbs\s+)?debt\s+service)/i,
    exclude: /dscr|ratio|multiple|%/i,
  },
  {
    key: "annualDebtService",
    kind: "MONEY",
    pattern: /(?:annual\s+)?(?:wbs|securitized|abs|ip)\s+(?:scheduled\s+)?debt\s+service|\bannual\s+debt\s+service\b/i,
    exclude: /coverage|dscr|ratio|reserve/i,
  },
  {
    key: "wbsDscrX",
    kind: "MULTIPLE",
    pattern: /(?:wbs|securitized|abs|catalog|ip)\s+(?:debt\s+service\s+coverage|dscr)|\bdebt\s+service\s+coverage\s+ratio\b/i,
    exclude: /cash[\s-]*trap|rapid[\s-]*amort|trigger|covenant|minimum|floor/i,
  },
  {
    key: "cashTrapTriggerDscrX",
    kind: "MULTIPLE",
    pattern: /cash[\s-]*trap\s+(?:trigger\s+)?dscr|dscr\s+cash[\s-]*trap\s+trigger/i,
  },
  {
    key: "rapidAmortTriggerDscrX",
    kind: "MULTIPLE",
    pattern: /rapid[\s-]*amort(?:ization)?\s+(?:trigger\s+|sweep\s+)?dscr|dscr\s+rapid[\s-]*amort(?:ization)?\s+trigger/i,
  },
  {
    key: "topArtistConcentrationPct",
    kind: "PCT",
    pattern: /(?:top|largest)\s+(?:single\s+)?(?:artist|songwriter|writer|franchise|title|ip)\s+(?:concentration|share)/i,
    exclude: /\(\$|usd|eur|gbp|\$m/i,
  },
  {
    key: "debtReserveMonths",
    kind: "MONTHS",
    pattern: /(?:interest|debt\s+service)\s+reserve\s+(?:account\s+)?(?:coverage|months?)|liquidity\s+reserve\s+(?:coverage|months?)/i,
    exclude: /\(\$|usd|eur|gbp|\$m/i,
  },
];

function parseCatalogSchedule(
  sheet: XlsxSheetModel,
  sourceKind: MediaIpSourceKind,
  tableCounter: { next: number },
  sheetHasMediaContext: boolean,
): MediaIpCatalogRow[] {
  const rowsByNum = new Map<number, XlsxCellModel[]>();
  for (const c of sheet.cells.values()) {
    const r = getCellRow(c.address);
    const list = rowsByNum.get(r) ?? [];
    list.push(c);
    rowsByNum.set(r, list);
  }
  const sortedRows = [...rowsByNum.keys()].sort((a, b) => a - b);
  const sheetScale = detectSheetScaleFactor(sheet);
  const results: MediaIpCatalogRow[] = [];

  for (let i = 0; i < sortedRows.length; i++) {
    const rNum = sortedRows[i]!;
    const cells = rowsByNum.get(rNum) ?? [];
    const cols: {
      name?: number;
      assetClass?: number;
      cashFlow?: number;
      cashFlowScale?: number;
      cashFlowIsNpsNls?: boolean;
      multiple?: number;
      valuation?: number;
      valuationScale?: number;
      debt?: number;
      debtScale?: number;
      ltv?: number;
      vintage?: number;
      streaming?: number;
    } = {};

    for (const c of cells) {
      const v = c.evaluatedValue ?? c.cachedValue;
      if (typeof v !== "string") continue;
      const h = v.trim();
      const col = getCellColumn(c.address);
      if (/(?:catalog|catalogue|library|franchise|artist|rights\s+pool)\s*(?:name|title|id)?$/i.test(h)) {
        if (cols.name === undefined) cols.name = col;
      } else if (/^(?:asset\s+class|rights\s+type|genre|segment|category)$/i.test(h)) {
        cols.assetClass = col;
      } else if (/(?:annual\s+)?(?:nps\/nls|nps|nls|catalog|catalogue|music|film|media\s+rights|royalty)\s*(?:cash\s*flow|cf|income)/i.test(h) && !/share|%|pct/i.test(h)) {
        cols.cashFlow = col;
        cols.cashFlowScale = detectLabelUnitScale(h, sheetScale);
        if (/\b(?:nps|nls|catalog|catalogue|music|film|media)\b/i.test(h)) cols.cashFlowIsNpsNls = true;
      } else if (/(?:valuation\s+)?multiple/i.test(h)) {
        cols.multiple = col;
      } else if (/(?:appraised\s+)?(?:valuation|fmv|fair\s+value)/i.test(h) && !/multiple|ltv|%/i.test(h)) {
        cols.valuation = col;
        cols.valuationScale = detectLabelUnitScale(h, sheetScale);
      } else if (/(?:allocated\s+|securitized\s+|wbs\s+)?(?:debt|notes?)/i.test(h) && !/service|dscr|ltv|%/i.test(h)) {
        cols.debt = col;
        cols.debtScale = detectLabelUnitScale(h, sheetScale);
      } else if (/(?:catalog\s+|advance\s+)?ltv|advance\s+rate/i.test(h)) {
        cols.ltv = col;
      } else if (/(?:catalog\s+|dollar\s+)?(?:vintage|age)/i.test(h)) {
        cols.vintage = col;
      } else if (/streaming/i.test(h) && /%|share|pct|mix/i.test(h)) {
        cols.streaming = col;
      }
    }

    // RT158-04: Require unmistakable Media/Music/Film IP columns (not bare Pharma Royalty Asset + Cash Flow + Valuation!)
    const hasUnmistakableIpHeader =
      Boolean(cols.cashFlowIsNpsNls) || cols.vintage !== undefined || cols.streaming !== undefined || sheetHasMediaContext;
    const hasIpDistinctive =
      cols.name !== undefined &&
      cols.cashFlow !== undefined &&
      hasUnmistakableIpHeader &&
      (cols.valuation !== undefined || cols.multiple !== undefined || cols.vintage !== undefined || cols.streaming !== undefined);

    if (!hasIpDistinctive) continue;
    const tableIdx = tableCounter.next++;

    for (let j = i + 1; j < sortedRows.length; j++) {
      const dr = sortedRows[j]!;
      const dCells = rowsByNum.get(dr) ?? [];
      const byCol = new Map<number, XlsxCellModel>();
      for (const dc of dCells) byCol.set(getCellColumn(dc.address), dc);

      const nameCell = byCol.get(cols.name!);
      const nameRaw = nameCell ? (nameCell.evaluatedValue ?? nameCell.cachedValue) : undefined;
      if (typeof nameRaw !== "string" || !nameRaw.trim()) break;
      const name = nameRaw.trim();
      if (/^(?:total|subtotal|blended|weighted|summary|portfolio\s+total|all\s+catalogs)/i.test(name)) break;
      if (/(?:catalog|catalogue|library|franchise)\s*(?:name|title)$/i.test(name)) {
        i = j - 1;
        break;
      }

      const cfCell = cols.cashFlow !== undefined ? byCol.get(cols.cashFlow) : undefined;
      const multCell = cols.multiple !== undefined ? byCol.get(cols.multiple) : undefined;
      const valCell = cols.valuation !== undefined ? byCol.get(cols.valuation) : undefined;
      const debtCell = cols.debt !== undefined ? byCol.get(cols.debt) : undefined;
      const ltvCell = cols.ltv !== undefined ? byCol.get(cols.ltv) : undefined;
      const vintCell = cols.vintage !== undefined ? byCol.get(cols.vintage) : undefined;
      const strCell = cols.streaming !== undefined ? byCol.get(cols.streaming) : undefined;
      const clsCell = cols.assetClass !== undefined ? byCol.get(cols.assetClass) : undefined;

      const cfParsed = parseCellNumeric(cfCell);
      const multParsed = parseCellNumeric(multCell);
      const valParsed = parseCellNumeric(valCell);
      const debtParsed = parseCellNumeric(debtCell);
      const ltvParsed = parseCellNumeric(ltvCell);
      const vintParsed = parseCellNumeric(vintCell);
      const strParsed = parseCellNumeric(strCell);

      if (cfParsed === undefined && valParsed === undefined && debtParsed === undefined) break;

      const cfScaled =
        cfParsed !== undefined
          ? cfParsed.value * (cfParsed.inlineScaled || (cfCell?.numFmtScale && cfCell.numFmtScale > 1n) ? 1 : (cols.cashFlowScale ?? sheetScale))
          : undefined;
      const valScaled =
        valParsed !== undefined
          ? valParsed.value * (valParsed.inlineScaled || (valCell?.numFmtScale && valCell.numFmtScale > 1n) ? 1 : (cols.valuationScale ?? sheetScale))
          : undefined;
      const debtScaled =
        debtParsed !== undefined
          ? debtParsed.value * (debtParsed.inlineScaled || (debtCell?.numFmtScale && debtCell.numFmtScale > 1n) ? 1 : (cols.debtScale ?? sheetScale))
          : undefined;
      const ltvPct = ltvParsed !== undefined ? normalizePct(ltvParsed.value, ltvCell, "ltv (%)", ltvParsed) : undefined;
      const streamingPct = strParsed !== undefined ? normalizePct(strParsed.value, strCell, "streaming (%)", strParsed) : undefined;

      results.push({
        catalogName: name,
        row: dr,
        tableIdx,
        assetClass: clsCell && typeof (clsCell.evaluatedValue ?? clsCell.cachedValue) === "string" ? String(clsCell.evaluatedValue ?? clsCell.cachedValue).trim() : undefined,
        annualCashFlow: cfScaled,
        valuationMultipleX: multParsed?.value,
        appraisedValuation: valScaled,
        allocatedDebt: debtScaled,
        catalogLtvPct: ltvPct,
        vintageYears: vintParsed?.value,
        streamingPct,
        refs: {
          annualCashFlow: cfCell ? { sheet: sheet.name, address: cfCell.address, label: name, sourceKind } : undefined,
          valuationMultipleX: multCell ? { sheet: sheet.name, address: multCell.address, label: name, sourceKind } : undefined,
          appraisedValuation: valCell ? { sheet: sheet.name, address: valCell.address, label: name, sourceKind } : undefined,
          allocatedDebt: debtCell ? { sheet: sheet.name, address: debtCell.address, label: name, sourceKind } : undefined,
          catalogLtvPct: ltvCell ? { sheet: sheet.name, address: ltvCell.address, label: name, sourceKind } : undefined,
          vintageYears: vintCell ? { sheet: sheet.name, address: vintCell.address, label: name, sourceKind } : undefined,
          streamingPct: strCell ? { sheet: sheet.name, address: strCell.address, label: name, sourceKind } : undefined,
        },
      });
    }
  }
  return results;
}

export interface MediaIpSecuritizationAuditInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfModel?: PdfExtractionResult;
  options?: MediaIpSecuritizationOptions;
}

function pdfToSyntheticWorkbook(pdf: PdfExtractionResult): XlsxWorkbookModel {
  const sheets: XlsxSheetModel[] = [];
  const colLetter = (c: number): string => {
    let s = "";
    let n = c;
    while (n > 0) {
      const r = (n - 1) % 26;
      s = String.fromCharCode(65 + r) + s;
      n = Math.floor((n - 1) / 26);
    }
    return s;
  };
  for (let tIdx = 0; tIdx < pdf.tables.length; tIdx++) {
    const tbl = pdf.tables[tIdx]!;
    const cells = new Map<string, XlsxCellModel>();
    const sheetName = `Page ${tbl.page} Table ${tIdx + 1}`;
    let maxCol = 1;
    let rNum = 1;
    if (tbl.title) {
      cells.set("A1", {
        sheet: sheetName,
        address: "A1",
        row: 1,
        col: 1,
        rawType: "string",
        cachedValue: tbl.title,
        numFmtScale: 1n,
        isPercentFmt: false,
        staleCheckStatus: "N/A",
      });
      rNum++;
    }
    const effBannerText =
      tbl.bannerText ||
      (tbl.bannerScale === 1_000_000_000n
        ? "($ in billions)"
        : tbl.bannerScale === 1_000_000n
          ? "($ in millions)"
          : tbl.bannerScale === 1_000n
            ? "($ in thousands)"
            : "");
    if (effBannerText) {
      const bAddr = `A${rNum}`;
      cells.set(bAddr, {
        sheet: sheetName,
        address: bAddr,
        row: rNum,
        col: 1,
        rawType: "string",
        cachedValue: effBannerText,
        numFmtScale: 1n,
        isPercentFmt: false,
        staleCheckStatus: "N/A",
      });
      rNum++;
    }
    if (tbl.headers.length > 0) {
      // RT158-02: extractor.ts outputs numeric column headers only (no row-label header in col A).
      const firstIsLabelHeader = /^(?:catalog|catalogue|library|franchise|artist|name|item|metric|description)/i.test(tbl.headers[0] ?? "");
      const headerStartCol = firstIsLabelHeader ? 1 : 2;
      if (!firstIsLabelHeader && tbl.headers.length >= 2) {
        const lhAddr = `A${rNum}`;
        cells.set(lhAddr, {
          sheet: sheetName,
          address: lhAddr,
          row: rNum,
          col: 1,
          rawType: "string",
          cachedValue: "Catalog Name",
          numFmtScale: 1n,
          isPercentFmt: false,
          staleCheckStatus: "N/A",
        });
      }
      if (tbl.headers.length + headerStartCol - 1 > maxCol) maxCol = tbl.headers.length + headerStartCol - 1;
      for (let hIdx = 0; hIdx < tbl.headers.length; hIdx++) {
        const cPos = hIdx + headerStartCol;
        const addr = `${colLetter(cPos)}${rNum}`;
        cells.set(addr, {
          sheet: sheetName,
          address: addr,
          row: rNum,
          col: cPos,
          rawType: "string",
          cachedValue: tbl.headers[hIdx]!,
          numFmtScale: 1n,
          isPercentFmt: false,
          staleCheckStatus: "N/A",
        });
      }
      rNum++;
    }
    for (const row of tbl.rows) {
      if (row.label) {
        const lAddr = `A${rNum}`;
        cells.set(lAddr, {
          sheet: sheetName,
          address: lAddr,
          row: rNum,
          col: 1,
          rawType: "string",
          cachedValue: row.label,
          numFmtScale: 1n,
          isPercentFmt: false,
          staleCheckStatus: "N/A",
        });
      }
      for (let cIdx = 0; cIdx < row.cells.length; cIdx++) {
        const cell = row.cells[cIdx]!;
        // RT158-02: Preserve sparse column index (`cell.colIndex`) rather than shifting left!
        const cPos = (typeof cell.colIndex === "number" && cell.colIndex >= 0 ? cell.colIndex : cIdx) + 2;
        if (cPos > maxCol) maxCol = cPos;
        const addr = `${colLetter(cPos)}${rNum}`;
        const rawText = cell.rawText ?? "";
        const isPct = Boolean(cell.parsed?.isPercent) || /%/.test(rawText);
        const isBps = Boolean(cell.parsed?.isBps) || /\bbps\b/i.test(rawText);
        let val: string | number = rawText;
        let inlineScaled = false;
        if (cell.parsed && cell.parsed.valueMicro !== undefined) {
          const baseNum = Number(cell.parsed.valueMicro) / 1_000_000;
          if (isPct) {
            // RT158-01: Convert PDF percentage points to decimal fraction matching Excel/CSV!
            val = baseNum / 100;
          } else if (isBps) {
            val = baseNum;
          } else {
            // RT158-05: Only mark inlineSuffixScaled when the cell itself was already scaled (banner/suffix/row_override);
            // leave raw unscaled cells with inlineSuffixScaled=false so money-only rules & schedule money columns apply tbl.bannerText / label ($M) without corrupting multiples/years!
            const hasInlineScale = cell.scaleSource !== "none" || cell.parsed.scaleMultiplier > 1n;
            val = baseNum;
            inlineScaled = hasInlineScale;
          }
        }
        cells.set(addr, {
          sheet: sheetName,
          address: addr,
          row: rNum,
          col: cPos,
          rawType: typeof val === "number" ? "number" : "string",
          cachedValue: val,
          numFmtScale: 1n,
          isPercentFmt: isPct,
          isBpsFmt: isBps,
          inlineSuffixScaled: inlineScaled,
          staleCheckStatus: "N/A",
        });
      }
      rNum++;
    }
    sheets.push({
      name: sheetName,
      hidden: false,
      rowCount: rNum - 1,
      colCount: maxCol,
      cells,
      headersByCol: new Map(),
      labelsByRow: new Map(),
    });
  }
  return {
    fileName: pdf.fileName,
    sha256Hex: pdf.sha256Hex ?? "",
    sheets,
    definedNames: new Map(),
    structuralFindings: [],
    unsupportedFormulaCount: 0,
    warnings: [],
  };
}

export function runMediaIpSecuritizationAudit(
  workbookOrInput: XlsxWorkbookModel | MediaIpSecuritizationAuditInput,
  optionsArg: MediaIpSecuritizationOptions = {},
): MediaIpSecuritizationReport {
  let workbook: XlsxWorkbookModel;
  let options: MediaIpSecuritizationOptions;
  let sourceKind: MediaIpSourceKind = "xlsx";
  if ("sheets" in workbookOrInput) {
    workbook = workbookOrInput;
    options = optionsArg;
  } else {
    options = workbookOrInput.options ?? optionsArg;
    if (workbookOrInput.xlsxModel) {
      workbook = workbookOrInput.xlsxModel;
      sourceKind = "xlsx";
    } else if (workbookOrInput.pdfModel) {
      workbook = pdfToSyntheticWorkbook(workbookOrInput.pdfModel);
      sourceKind = "pdf";
    } else {
      return {
        version: CROSSFOOT_VERSION,
        sourceName: "unknown",
        sourceKind: "xlsx",
        evaluatedAtIso: new Date().toISOString(),
        overallStatus: "INCOMPLETE",
        passCount: 0,
        warningCount: 0,
        failCount: 0,
        metrics: { currency: options.currency ?? "USD", catalogCount: 0, mediaIpScore: 0, mediaIpGrade: "N/A" },
        checks: [],
        catalogs: [],
        warnings: ["No workbook or PDF provided for Media IP Securitization audit."],
      };
    }
  }
  const materiality = Math.max(0, options.materiality ?? 1_000);
  const maxIpLtvPct = options.maxIpLtvPct ?? 70;
  const maxIpMultipleX = options.maxIpMultipleX ?? 20;
  const minCatalogAgeYears = options.minCatalogAgeYears ?? 5;
  const minWbsDscrX = options.minWbsDscrX ?? 1.35;
  const maxTopArtistPct = options.maxTopArtistPct ?? 25;
  const minReserveMonths = options.minReserveMonths ?? 3;

  const warnings: string[] = [];
  const checks: MediaIpCheck[] = [];
  const extracted = new Map<LabelRule["key"], ExtractedMetric>();
  const catalogs: MediaIpCatalogRow[] = [];
  const errorRefs: MediaIpCellRef[] = [];

  let detectedCurrency: MediaIpCurrencyCode | undefined = options.currency;
  const relevantSheets = workbook.sheets.filter(isMediaIpRelevantSheet);
  const tableCounter = { next: 0 };

  for (const sheet of relevantSheets) {
    const sheetScale = detectSheetScaleFactor(sheet);
    const rowsByNum = new Map<number, XlsxCellModel[]>();
    let sheetHasMediaContext =
      /(?:^|[\s_-])(?:music|film|media[\s_-]*ip|media[\s_-]*rights|wbs|nps|nls|ip[\s_-]*catalog|ip[\s_-]*wbs)(?=$|[\s_-])/i.test(
        sheet.name,
      );
    for (const c of sheet.cells.values()) {
      if (cellHasError(c)) {
        errorRefs.push({ sheet: sheet.name, address: c.address, label: String(c.evaluatedValue ?? c.cachedValue ?? "#ERR"), sourceKind });
      }
      const v = c.evaluatedValue ?? c.cachedValue;
      if (typeof v === "string") {
        if (!detectedCurrency) {
          const d = detectCurrencyFromText(v);
          if (d) detectedCurrency = d;
        }
        if (
          !sheetHasMediaContext &&
          /net\s+publisher\s+share|\bnps\b|net\s+label\s+share|\bnls\b|music\s+catalog|music\s+publishing|recorded\s+music|film\s+library|media\s+rights|whole[\s-]*business\s+securit|\bwbs\b|streaming\s+(?:revenue\s+)?share/i.test(
            v,
          )
        ) {
          sheetHasMediaContext = true;
        }
      }
      const r = getCellRow(c.address);
      const list = rowsByNum.get(r) ?? [];
      list.push(c);
      rowsByNum.set(r, list);
    }

    const parsedSchedule = parseCatalogSchedule(sheet, sourceKind, tableCounter, sheetHasMediaContext);
    catalogs.push(...parsedSchedule);

    for (const [, rowCells] of rowsByNum) {
      rowCells.sort((a, b) => getCellColumn(a.address) - getCellColumn(b.address));
      let labelCell: XlsxCellModel | undefined;
      let labelText = "";
      for (const c of rowCells) {
        const v = c.evaluatedValue ?? c.cachedValue;
        if (typeof v === "string" && v.trim().length > 1 && !/^[-+]?\d/.test(v.trim())) {
          labelCell = c;
          labelText = v.trim();
          break;
        }
      }
      if (!labelCell || !labelText) continue;
      const labelCol = getCellColumn(labelCell.address);

      let valCell: XlsxCellModel | undefined;
      let parsedNum: ParsedCellNum | undefined;
      for (const c of rowCells) {
        if (getCellColumn(c.address) <= labelCol) continue;
        const p = parseCellNumeric(c);
        if (p !== undefined) {
          valCell = c;
          parsedNum = p;
          break;
        }
      }
      if (!valCell || !parsedNum) continue;

      for (const rule of MEDIA_IP_LABEL_RULES) {
        if (extracted.has(rule.key)) continue;
        if (!rule.pattern.test(labelText)) continue;
        if (rule.exclude && rule.exclude.test(labelText)) continue;

        let val = parsedNum.value;
        if (rule.kind === "MONEY") {
          val = parsedNum.value * detectLabelUnitScale(labelText, sheetScale, valCell, parsedNum.inlineScaled);
        } else if (rule.kind === "PCT") {
          val = normalizePct(parsedNum.value, valCell, labelText, parsedNum);
        }
        extracted.set(rule.key, {
          value: val,
          ref: { sheet: sheet.name, address: valCell.address, label: labelText, sourceKind },
          sheet: sheet.name,
        });
        break;
      }
    }
  }

  const currency: MediaIpCurrencyCode = detectedCurrency ?? "USD";
  const getM = (k: LabelRule["key"]) => extracted.get(k);

  // RT158-04: Strict domain-specificity gate — require unmistakable Music/Film/Media IP Securitization anchors
  // (generic Valuation Multiple / Catalog Value / Net CFADS / Debt Service alone NEVER qualify!)
  const hasMediaIpSpecific =
    extracted.has("netPublisherShare") ||
    extracted.has("netLabelShare") ||
    extracted.has("totalCatalogCashFlow") ||
    extracted.has("streamingSharePct") ||
    extracted.has("syncPerformanceSharePct") ||
    extracted.has("catalogWeightedAgeYears") ||
    extracted.has("annualDecayRatePct") ||
    extracted.has("cashTrapTriggerDscrX") ||
    extracted.has("rapidAmortTriggerDscrX") ||
    extracted.has("topArtistConcentrationPct") ||
    catalogs.length > 0;

  const hasEnoughSignals = extracted.size >= 3 || catalogs.length > 0;

  if (!hasMediaIpSpecific || !hasEnoughSignals) {
    return {
      version: CROSSFOOT_VERSION,
      sourceName: workbook.fileName,
      sourceKind,
      evaluatedAtIso: new Date().toISOString(),
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: {
        currency,
        catalogCount: 0,
        mediaIpScore: 0,
        mediaIpGrade: "N/A",
      },
      checks: [],
      catalogs: [],
      warnings: [
        "No Music Catalog, Film Library, or Sports Media Rights IP Securitization (WBS / NPS / NLS / DSCR) structure detected in this workbook.",
      ],
    };
  }

  const pushCheck = (c: Omit<MediaIpCheck, "severity">) => {
    const severity: "GREEN" | "AMBER" | "RED" = c.status === "PASS" ? "GREEN" : c.status === "WARN" ? "AMBER" : "RED";
    checks.push({ ...c, severity });
  };

  const primarySheet = extracted.values().next().value?.sheet ?? relevantSheets[0]?.name ?? workbook.sheets[0]?.name ?? "Media_IP";

  // 0. Fail-closed formula integrity gate
  if (errorRefs.length > 0) {
    pushCheck({
      id: "IP-FORMULA-ERRORS",
      kind: "IP_FORMULA_INTEGRITY",
      sheetName: errorRefs[0]!.sheet,
      category: "Formula Integrity",
      title: "Zero Formula Error Cells on Media IP Securitization Sheets",
      expectedValue: 0,
      actualValue: errorRefs.length,
      variance: errorRefs.length,
      unit: "COUNT",
      currency,
      status: "FAIL",
      detail: `Detected ${errorRefs.length} formula error cell(s): ${errorRefs.slice(0, 5).map((r) => `${r.sheet}!${r.address} (${r.label})`).join(", ")}.`,
      refs: errorRefs.slice(0, 8),
    });
  }

  const nps = getM("netPublisherShare");
  const nls = getM("netLabelShare");
  const totCf = getM("totalCatalogCashFlow");
  const multX = getM("catalogMultipleX");
  const valM = getM("catalogValuation");
  const debtM = getM("securitizedDebt");
  const ltvPct = getM("ipAdvanceRateLtvPct");
  const streamPct = getM("streamingSharePct");
  const syncPct = getM("syncPerformanceSharePct");
  const ageYrs = getM("catalogWeightedAgeYears");
  const decayPct = getM("annualDecayRatePct");
  const feePct = getM("adminServicingFeePct");
  const feeAmt = getM("annualAdminFee");
  const cfads = getM("netSecuritizedCashFlow");
  const debtSvc = getM("annualDebtService");
  const dscrX = getM("wbsDscrX");
  const cashTrapX = getM("cashTrapTriggerDscrX");
  const rapidAmortX = getM("rapidAmortTriggerDscrX");
  const topArtistPct = getM("topArtistConcentrationPct");
  const reserveMos = getM("debtReserveMonths");

  const moneyTol = (refAmt: number) => Math.max(materiality, Math.abs(refAmt) * 0.002);

  // 1. NPS + NLS = Total Catalog Cash Flow
  if (nps && nls && totCf) {
    const expected = nps.value + nls.value;
    const diff = totCf.value - expected;
    const ok = Math.abs(diff) <= moneyTol(expected) && nps.value >= 0 && nls.value >= 0 && totCf.value > 0;
    pushCheck({
      id: "IP-CASHFLOW-SUM-PROOF",
      kind: "IP_VALUATION_LTV",
      sheetName: totCf.sheet,
      category: "Catalog Cash Flow & Valuation",
      title: "Total Catalog Cash Flow Proof (NPS + NLS)",
      expectedValue: expected,
      actualValue: totCf.value,
      variance: diff,
      unit: "MONEY",
      currency,
      status: ok ? "PASS" : "FAIL",
      detail: `NPS (${formatMediaIpMoney(nps.value, currency)}) + NLS (${formatMediaIpMoney(nls.value, currency)}) = ${formatMediaIpMoney(expected, currency)} vs Reported ${formatMediaIpMoney(totCf.value, currency)}.`,
      refs: [nps.ref, nls.ref, totCf.ref],
    });
  }

  // 2. Total Catalog Cash Flow × Valuation Multiple = Appraised Catalog Valuation
  const effCf = totCf?.value ?? (nps && nls ? nps.value + nls.value : undefined);
  if (effCf !== undefined && multX && valM) {
    const expected = effCf * multX.value;
    const diff = valM.value - expected;
    const ok = Math.abs(diff) <= moneyTol(expected) && multX.value > 0 && valM.value > 0;
    pushCheck({
      id: "IP-VALUATION-MULTIPLE-PROOF",
      kind: "IP_VALUATION_LTV",
      sheetName: valM.sheet,
      category: "Catalog Cash Flow & Valuation",
      title: "Appraised Catalog Valuation Proof (Annual Cash Flow × Multiple)",
      expectedValue: expected,
      actualValue: valM.value,
      variance: diff,
      unit: "MONEY",
      currency,
      status: ok ? "PASS" : "FAIL",
      detail: `${formatMediaIpMoney(effCf, currency)} × ${multX.value.toFixed(2)}x = ${formatMediaIpMoney(expected, currency)} vs Reported ${formatMediaIpMoney(valM.value, currency)}.`,
      refs: [...(totCf ? [totCf.ref] : []), multX.ref, valM.ref],
    });
  }

  // 3. Appraised Multiple Sanity Cap
  if (multX) {
    const status: MediaIpCheckStatus =
      multX.value <= 0 || multX.value > maxIpMultipleX
        ? "FAIL"
        : multX.value > maxIpMultipleX * 0.9
          ? "WARN"
          : "PASS";
    pushCheck({
      id: "IP-VALUATION-MULTIPLE-CAP",
      kind: "IP_VALUATION_LTV",
      sheetName: multX.sheet,
      category: "Catalog Cash Flow & Valuation",
      title: `Catalog Valuation Multiple Discipline (<= ${maxIpMultipleX.toFixed(1)}x NPS/NLS)`,
      expectedValue: maxIpMultipleX,
      actualValue: multX.value,
      variance: multX.value - maxIpMultipleX,
      unit: "MULTIPLE",
      currency,
      status,
      detail: `Appraised multiple ${multX.value.toFixed(2)}x vs institutional ceiling ${maxIpMultipleX.toFixed(1)}x.`,
      refs: [multX.ref],
    });
  }

  // 4. Advance-Rate LTV Proof & Cap (RT158-06: never silently skip on valM <= 0 or trust understated reported LTV!)
  if (debtM && valM && valM.value > 0) {
    const impliedLtv = (debtM.value / valM.value) * 100;
    if (ltvPct) {
      const diff = ltvPct.value - impliedLtv;
      const ok = Math.abs(diff) <= 0.35 && debtM.value >= 0;
      pushCheck({
        id: "IP-ADVANCE-LTV-PROOF",
        kind: "IP_VALUATION_LTV",
        sheetName: ltvPct.sheet,
        category: "Catalog Cash Flow & Valuation",
        title: "WBS Advance Rate / LTV Proof (Securitized Debt / Catalog Valuation)",
        expectedValue: impliedLtv,
        actualValue: ltvPct.value,
        variance: diff,
        unit: "PCT",
        currency,
        status: ok ? "PASS" : "FAIL",
        detail: `${formatMediaIpMoney(debtM.value, currency)} / ${formatMediaIpMoney(valM.value, currency)} = ${impliedLtv.toFixed(2)}% vs Reported ${ltvPct.value.toFixed(2)}%.`,
        refs: [debtM.ref, valM.ref, ltvPct.ref],
      });
    }
    const worstCaseLtv = ltvPct ? Math.max(ltvPct.value, impliedLtv) : impliedLtv;
    const status: MediaIpCheckStatus =
      debtM.value <= 0 || worstCaseLtv <= 0 || worstCaseLtv > maxIpLtvPct
        ? "FAIL"
        : worstCaseLtv > Math.max(0, maxIpLtvPct - 5)
          ? "WARN"
          : "PASS";
    pushCheck({
      id: "IP-ADVANCE-LTV-CAP",
      kind: "IP_VALUATION_LTV",
      sheetName: (ltvPct ?? debtM).sheet,
      category: "Catalog Cash Flow & Valuation",
      title: `Securitization Advance Rate / LTV Cap (<= ${maxIpLtvPct.toFixed(1)}%)`,
      expectedValue: maxIpLtvPct,
      actualValue: worstCaseLtv,
      variance: worstCaseLtv - maxIpLtvPct,
      unit: "PCT",
      currency,
      status,
      detail: `Securitized Advance Rate ${worstCaseLtv.toFixed(2)}% (worst of reported & implied) vs ceiling ${maxIpLtvPct.toFixed(1)}%.`,
      refs: ltvPct ? [ltvPct.ref, debtM.ref, valM.ref] : [debtM.ref, valM.ref],
    });
  } else if (debtM && valM && valM.value <= 0 && debtM.value > 0) {
    pushCheck({
      id: "IP-ADVANCE-LTV-CAP",
      kind: "IP_VALUATION_LTV",
      sheetName: valM.sheet,
      category: "Catalog Cash Flow & Valuation",
      title: `Securitization Advance Rate / LTV Cap (<= ${maxIpLtvPct.toFixed(1)}%)`,
      expectedValue: maxIpLtvPct,
      actualValue: undefined,
      variance: undefined,
      unit: "PCT",
      currency,
      status: "FAIL",
      detail: `Non-positive Appraised Catalog Valuation (${formatMediaIpMoney(valM.value, currency)}) with ${formatMediaIpMoney(debtM.value, currency)} of WBS debt implies infinite/invalid LTV.`,
      refs: [debtM.ref, valM.ref],
    });
  } else if (ltvPct) {
    const status: MediaIpCheckStatus = ltvPct.value <= 0 || ltvPct.value > maxIpLtvPct ? "FAIL" : ltvPct.value > Math.max(0, maxIpLtvPct - 5) ? "WARN" : "PASS";
    pushCheck({
      id: "IP-ADVANCE-LTV-CAP",
      kind: "IP_VALUATION_LTV",
      sheetName: ltvPct.sheet,
      category: "Catalog Cash Flow & Valuation",
      title: `Securitization Advance Rate / LTV Cap (<= ${maxIpLtvPct.toFixed(1)}%)`,
      expectedValue: maxIpLtvPct,
      actualValue: ltvPct.value,
      variance: ltvPct.value - maxIpLtvPct,
      unit: "PCT",
      currency,
      status,
      detail: `Securitized Advance Rate ${ltvPct.value.toFixed(2)}% vs ceiling ${maxIpLtvPct.toFixed(1)}%.`,
      refs: [ltvPct.ref],
    });
  }

  // 5. Revenue Mix (Streaming + Sync/Performance <= 100%)
  if (streamPct && syncPct) {
    const sumMix = streamPct.value + syncPct.value;
    const ok = streamPct.value >= 0 && syncPct.value >= 0 && sumMix <= 100.25;
    pushCheck({
      id: "IP-REV-MIX-PROOF",
      kind: "IP_MIX_DECAY",
      sheetName: streamPct.sheet,
      category: "Revenue Mix, Vintage & Decay Curve",
      title: "Streaming + Sync/Performance Revenue Mix Bounds (<= 100%)",
      expectedValue: 100,
      actualValue: sumMix,
      variance: sumMix - 100,
      unit: "PCT",
      currency,
      status: ok ? "PASS" : "FAIL",
      detail: `Streaming (${streamPct.value.toFixed(1)}%) + Sync/Performance (${syncPct.value.toFixed(1)}%) = ${sumMix.toFixed(1)}%.`,
      refs: [streamPct.ref, syncPct.ref],
    });
  }

  // 6. Streaming Share Quality Gate
  if (streamPct) {
    const status: MediaIpCheckStatus =
      streamPct.value < 0 || streamPct.value > 100
        ? "FAIL"
        : streamPct.value < 45
          ? "WARN"
          : "PASS";
    pushCheck({
      id: "IP-STREAMING-FLOOR",
      kind: "IP_MIX_DECAY",
      sheetName: streamPct.sheet,
      category: "Revenue Mix, Vintage & Decay Curve",
      title: "Recurring Streaming Revenue Share Stability (>= 45%)",
      expectedValue: 45,
      actualValue: streamPct.value,
      variance: streamPct.value - 45,
      unit: "PCT",
      currency,
      status,
      detail: `Streaming share ${streamPct.value.toFixed(1)}% (institutional recurring floor >= 45.0%).`,
      refs: [streamPct.ref],
    });
  }

  // 7. Catalog Vintage / Seasoning Floor
  if (ageYrs) {
    const status: MediaIpCheckStatus =
      ageYrs.value < minCatalogAgeYears
        ? "FAIL"
        : ageYrs.value < minCatalogAgeYears + 2
          ? "WARN"
          : "PASS";
    pushCheck({
      id: "IP-CATALOG-AGE-SEASONING",
      kind: "IP_MIX_DECAY",
      sheetName: ageYrs.sheet,
      category: "Revenue Mix, Vintage & Decay Curve",
      title: `Weighted Average Catalog Seasoning (>= ${minCatalogAgeYears.toFixed(1)} yrs)`,
      expectedValue: minCatalogAgeYears,
      actualValue: ageYrs.value,
      variance: ageYrs.value - minCatalogAgeYears,
      unit: "YEARS",
      currency,
      status,
      detail: `Dollar-weighted catalog age ${ageYrs.value.toFixed(1)} yrs vs institutional seasoning floor ${minCatalogAgeYears.toFixed(1)} yrs.`,
      refs: [ageYrs.ref],
    });
  }

  // 8. Annual Decay Rate Sanity & Anti-Manipulation Gate
  if (decayPct) {
    const zeroDecayOnYoungCatalog = decayPct.value === 0 && ageYrs !== undefined && ageYrs.value < minCatalogAgeYears;
    const status: MediaIpCheckStatus =
      decayPct.value < 0 || decayPct.value > 15 || zeroDecayOnYoungCatalog
        ? "FAIL"
        : decayPct.value > 8
          ? "WARN"
          : "PASS";
    pushCheck({
      id: "IP-DECAY-RATE-SANITY",
      kind: "IP_MIX_DECAY",
      sheetName: decayPct.sheet,
      category: "Revenue Mix, Vintage & Decay Curve",
      title: "Modeled Annual Catalog Decay Rate Sanity (<= 15.0%)",
      expectedValue: 8,
      actualValue: decayPct.value,
      variance: decayPct.value - 8,
      unit: "PCT",
      currency,
      status,
      detail: zeroDecayOnYoungCatalog
        ? `Modeled 0.00% decay on unseasoned ${ageYrs!.value.toFixed(1)}-yr catalog violates front-line decay curve assumptions.`
        : `Annual decay rate ${decayPct.value.toFixed(2)}% (watch > 8.0%, fail > 15.0% or negative).`,
      refs: ageYrs ? [decayPct.ref, ageYrs.ref] : [decayPct.ref],
    });
  }

  // 9. Admin & Servicing Fee Proof
  if (effCf !== undefined && feePct && feeAmt) {
    const expectedFee = effCf * (feePct.value / 100);
    const diff = feeAmt.value - expectedFee;
    const ok = Math.abs(diff) <= moneyTol(expectedFee) && feePct.value >= 0 && feePct.value <= 40 && feeAmt.value >= 0;
    pushCheck({
      id: "IP-ADMIN-FEE-PROOF",
      kind: "IP_WATERFALL_DSCR",
      sheetName: feeAmt.sheet,
      category: "Waterfall, CFADS & WBS DSCR",
      title: "Admin & Servicing Fee Proof (Catalog Cash Flow × Fee Rate)",
      expectedValue: expectedFee,
      actualValue: feeAmt.value,
      variance: diff,
      unit: "MONEY",
      currency,
      status: ok ? "PASS" : "FAIL",
      detail: `${formatMediaIpMoney(effCf, currency)} × ${feePct.value.toFixed(2)}% = ${formatMediaIpMoney(expectedFee, currency)} vs Reported ${formatMediaIpMoney(feeAmt.value, currency)}.`,
      refs: [...(totCf ? [totCf.ref] : []), feePct.ref, feeAmt.ref],
    });
  }

  // 10. CFADS Bridge Proof (Total Catalog Cash Flow - Admin Fee = Net Securitized Cash Flow)
  if (effCf !== undefined && feeAmt && cfads) {
    const expectedCfads = effCf - feeAmt.value;
    const diff = cfads.value - expectedCfads;
    const ok = Math.abs(diff) <= moneyTol(expectedCfads) && feeAmt.value >= 0;
    pushCheck({
      id: "IP-CFADS-BRIDGE-PROOF",
      kind: "IP_WATERFALL_DSCR",
      sheetName: cfads.sheet,
      category: "Waterfall, CFADS & WBS DSCR",
      title: "Net Securitized CFADS Bridge (Total Cash Flow − Admin Fee)",
      expectedValue: expectedCfads,
      actualValue: cfads.value,
      variance: diff,
      unit: "MONEY",
      currency,
      status: ok ? "PASS" : "FAIL",
      detail: `${formatMediaIpMoney(effCf, currency)} − ${formatMediaIpMoney(feeAmt.value, currency)} = ${formatMediaIpMoney(expectedCfads, currency)} vs Reported ${formatMediaIpMoney(cfads.value, currency)}.`,
      refs: [...(totCf ? [totCf.ref] : []), feeAmt.ref, cfads.ref],
    });
  }

  // 11. WBS DSCR Proof & Covenant / Cash-Trap / Rapid-Amortization Gates (RT158-06: use worst-case conservative DSCR!)
  const effCfads = cfads?.value ?? (effCf !== undefined && feeAmt ? effCf - feeAmt.value : undefined);
  let effectiveDscr = dscrX?.value;
  if (effCfads !== undefined && debtSvc && debtSvc.value > 0) {
    const impliedDscr = effCfads / debtSvc.value;
    if (dscrX) {
      const diff = dscrX.value - impliedDscr;
      const ok = Math.abs(diff) <= 0.03;
      pushCheck({
        id: "IP-WBS-DSCR-PROOF",
        kind: "IP_WATERFALL_DSCR",
        sheetName: dscrX.sheet,
        category: "Waterfall, CFADS & WBS DSCR",
        title: "WBS DSCR Proof (Net Securitized CFADS / Annual Debt Service)",
        expectedValue: impliedDscr,
        actualValue: dscrX.value,
        variance: diff,
        unit: "MULTIPLE",
        currency,
        status: ok ? "PASS" : "FAIL",
        detail: `${formatMediaIpMoney(effCfads, currency)} / ${formatMediaIpMoney(debtSvc.value, currency)} = ${impliedDscr.toFixed(2)}x vs Reported ${dscrX.value.toFixed(2)}x.`,
        refs: [...(cfads ? [cfads.ref] : []), debtSvc.ref, dscrX.ref],
      });
      effectiveDscr = Math.min(dscrX.value, impliedDscr);
    } else {
      effectiveDscr = impliedDscr;
    }
  } else if (debtSvc && debtSvc.value <= 0) {
    pushCheck({
      id: "IP-WBS-DSCR-PROOF",
      kind: "IP_WATERFALL_DSCR",
      sheetName: debtSvc.sheet,
      category: "Waterfall, CFADS & WBS DSCR",
      title: "Annual WBS Debt Service Positivity Check",
      expectedValue: 1,
      actualValue: debtSvc.value,
      variance: debtSvc.value,
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `Reported Annual Debt Service (${formatMediaIpMoney(debtSvc.value, currency)}) must be strictly positive.`,
      refs: [debtSvc.ref],
    });
  }

  // Trigger hierarchy check (Cash-Trap >= Rapid Amortization)
  if (cashTrapX && rapidAmortX) {
    const ok = cashTrapX.value >= rapidAmortX.value && rapidAmortX.value >= 1.0;
    pushCheck({
      id: "IP-TRIGGER-HIERARCHY",
      kind: "IP_WATERFALL_DSCR",
      sheetName: cashTrapX.sheet,
      category: "Waterfall, CFADS & WBS DSCR",
      title: "Indenture Trigger Hierarchy (Cash-Trap DSCR >= Rapid-Amort DSCR >= 1.00x)",
      expectedValue: rapidAmortX.value,
      actualValue: cashTrapX.value,
      variance: cashTrapX.value - rapidAmortX.value,
      unit: "MULTIPLE",
      currency,
      status: ok ? "PASS" : "FAIL",
      detail: `Cash-Trap Trigger (${cashTrapX.value.toFixed(2)}x) vs Rapid-Amortization Trigger (${rapidAmortX.value.toFixed(2)}x).`,
      refs: [cashTrapX.ref, rapidAmortX.ref],
    });
  }

  if (effectiveDscr !== undefined) {
    const trapThresh = cashTrapX?.value ?? 1.2;
    const rapidThresh = rapidAmortX?.value ?? 1.1;
    const trapStatus: MediaIpCheckStatus =
      effectiveDscr < rapidThresh ? "FAIL" : effectiveDscr < trapThresh ? "WARN" : "PASS";
    pushCheck({
      id: "IP-CASH-TRAP-GATE",
      kind: "IP_WATERFALL_DSCR",
      sheetName: (dscrX ?? cfads ?? debtSvc)?.sheet ?? primarySheet,
      category: "Waterfall, CFADS & WBS DSCR",
      title: `Cash-Trap (${trapThresh.toFixed(2)}x) & Rapid-Amort (${rapidThresh.toFixed(2)}x) Sweep Gate`,
      expectedValue: trapThresh,
      actualValue: effectiveDscr,
      variance: effectiveDscr - trapThresh,
      unit: "MULTIPLE",
      currency,
      status: trapStatus,
      detail:
        effectiveDscr < rapidThresh
          ? `WBS DSCR (${effectiveDscr.toFixed(2)}x) breached Rapid-Amortization trigger (${rapidThresh.toFixed(2)}x) — 100% turbo sweep active.`
          : effectiveDscr < trapThresh
            ? `WBS DSCR (${effectiveDscr.toFixed(2)}x) breached Cash-Trap trigger (${trapThresh.toFixed(2)}x) — equity distributions locked.`
            : `WBS DSCR (${effectiveDscr.toFixed(2)}x) clears Cash-Trap (${trapThresh.toFixed(2)}x) and Rapid-Amort (${rapidThresh.toFixed(2)}x) triggers.`,
      refs: [...(dscrX ? [dscrX.ref] : []), ...(cashTrapX ? [cashTrapX.ref] : []), ...(rapidAmortX ? [rapidAmortX.ref] : [])],
    });

    const floorStatus: MediaIpCheckStatus =
      effectiveDscr < Math.max(1.0, minWbsDscrX - 0.15) ? "FAIL" : effectiveDscr < minWbsDscrX ? "WARN" : "PASS";
    pushCheck({
      id: "IP-DSCR-FLOOR-COVENANT",
      kind: "IP_WATERFALL_DSCR",
      sheetName: (dscrX ?? cfads ?? debtSvc)?.sheet ?? primarySheet,
      category: "Waterfall, CFADS & WBS DSCR",
      title: `Institutional WBS DSCR Floor (>= ${minWbsDscrX.toFixed(2)}x)`,
      expectedValue: minWbsDscrX,
      actualValue: effectiveDscr,
      variance: effectiveDscr - minWbsDscrX,
      unit: "MULTIPLE",
      currency,
      status: floorStatus,
      detail: `WBS DSCR ${effectiveDscr.toFixed(2)}x vs underwriting floor ${minWbsDscrX.toFixed(2)}x.`,
      refs: dscrX ? [dscrX.ref] : [],
    });
  }

  // 12. Interest / Liquidity Reserve Account Floor
  if (reserveMos) {
    const status: MediaIpCheckStatus =
      reserveMos.value < minReserveMonths ? "FAIL" : reserveMos.value < minReserveMonths * 2 ? "WARN" : "PASS";
    pushCheck({
      id: "IP-RESERVE-ACCOUNT-FLOOR",
      kind: "IP_WATERFALL_DSCR",
      sheetName: reserveMos.sheet,
      category: "Waterfall, CFADS & WBS DSCR",
      title: `Interest Reserve Account Liquidity Floor (>= ${minReserveMonths.toFixed(1)} mos)`,
      expectedValue: minReserveMonths,
      actualValue: reserveMos.value,
      variance: reserveMos.value - minReserveMonths,
      unit: "MONTHS",
      currency,
      status,
      detail: `Interest reserve coverage ${reserveMos.value.toFixed(1)} months vs minimum ${minReserveMonths.toFixed(1)} months.`,
      refs: [reserveMos.ref],
    });
  }

  // 13. Top Single Artist / Franchise Concentration Cap
  if (topArtistPct) {
    const status: MediaIpCheckStatus =
      topArtistPct.value < 0 || topArtistPct.value > 100 || topArtistPct.value > maxTopArtistPct
        ? "FAIL"
        : topArtistPct.value > Math.max(0, maxTopArtistPct - 5)
          ? "WARN"
          : "PASS";
    pushCheck({
      id: "IP-TOP-ARTIST-CONCENTRATION",
      kind: "IP_CONCENTRATION",
      sheetName: topArtistPct.sheet,
      category: "Concentration & Franchise Risk",
      title: `Top Single Artist / Franchise Concentration (<= ${maxTopArtistPct.toFixed(1)}%)`,
      expectedValue: maxTopArtistPct,
      actualValue: topArtistPct.value,
      variance: topArtistPct.value - maxTopArtistPct,
      unit: "PCT",
      currency,
      status,
      detail: `Top single artist/franchise accounts for ${topArtistPct.value.toFixed(1)}% of catalog cash flow vs cap ${maxTopArtistPct.toFixed(1)}%.`,
      refs: [topArtistPct.ref],
    });
  }

  // 14. Catalog Schedule Per-Row Proofs + Primary Table #1 Headline Reconciliation
  let schedCf = 0;
  let schedVal = 0;
  let schedDebt = 0;
  let hasSchedCf = false;
  let hasSchedVal = false;
  let hasSchedDebt = false;
  const primaryCatalogs = catalogs.filter((c) => c.tableIdx === 0);
  const seenNamesByTable = new Map<number, Map<string, MediaIpCatalogRow>>();

  for (let idx = 0; idx < catalogs.length; idx++) {
    const row = catalogs[idx]!;
    const rowSheet = row.refs.annualCashFlow?.sheet ?? row.refs.appraisedValuation?.sheet ?? primarySheet;

    // RT158-08: Detect duplicate catalog rows within the same schedule table (collateral double-counting)
    const normName = row.catalogName.trim().toLowerCase().replace(/\s+/g, " ");
    const seenMap = seenNamesByTable.get(row.tableIdx) ?? new Map<string, MediaIpCatalogRow>();
    const prevRow = seenMap.get(normName);
    if (prevRow) {
      pushCheck({
        id: `IP-SCHED-DUP-CATALOG-${idx + 1}`,
        kind: "IP_ASSET_SCHEDULE",
        sheetName: rowSheet,
        category: "IP Catalog Schedule",
        title: `${row.catalogName}: Duplicate Catalog Collateral Row`,
        expectedValue: 1,
        actualValue: 2,
        variance: 1,
        unit: "COUNT",
        currency,
        status: "FAIL",
        detail: `Duplicate catalog "${row.catalogName}" on row ${row.row} (already listed on row ${prevRow.row}) risks double-counting IP collateral.`,
        refs: [prevRow.refs.annualCashFlow, row.refs.annualCashFlow].filter((x): x is MediaIpCellRef => Boolean(x)),
      });
    } else {
      seenMap.set(normName, row);
      seenNamesByTable.set(row.tableIdx, seenMap);
    }

    if (row.tableIdx === 0) {
      if (row.annualCashFlow !== undefined) {
        schedCf += row.annualCashFlow;
        hasSchedCf = true;
      }
      if (row.appraisedValuation !== undefined) {
        schedVal += row.appraisedValuation;
        hasSchedVal = true;
      }
      if (row.allocatedDebt !== undefined) {
        schedDebt += row.allocatedDebt;
        hasSchedDebt = true;
      }
    }

    if (row.annualCashFlow !== undefined && row.annualCashFlow <= 0) {
      pushCheck({
        id: `IP-ROW-${idx + 1}-CF-POS`,
        kind: "IP_ASSET_SCHEDULE",
        sheetName: rowSheet,
        category: "IP Catalog Schedule",
        title: `${row.catalogName}: Positive Annual Cash Flow`,
        expectedValue: 1,
        actualValue: row.annualCashFlow,
        variance: row.annualCashFlow,
        unit: "MONEY",
        currency,
        status: "FAIL",
        detail: `${row.catalogName} reports non-positive annual cash flow (${formatMediaIpMoney(row.annualCashFlow, currency)}).`,
        refs: row.refs.annualCashFlow ? [row.refs.annualCashFlow] : [],
      });
    }

    if (row.annualCashFlow !== undefined && row.valuationMultipleX !== undefined && row.appraisedValuation !== undefined) {
      const expVal = row.annualCashFlow * row.valuationMultipleX;
      const diff = row.appraisedValuation - expVal;
      const ok = Math.abs(diff) <= moneyTol(expVal) && row.valuationMultipleX > 0 && row.appraisedValuation > 0;
      pushCheck({
        id: `IP-ROW-${idx + 1}-VAL`,
        kind: "IP_ASSET_SCHEDULE",
        sheetName: rowSheet,
        category: "IP Catalog Schedule",
        title: `${row.catalogName}: Valuation Proof (Cash Flow × Multiple)`,
        expectedValue: expVal,
        actualValue: row.appraisedValuation,
        variance: diff,
        unit: "MONEY",
        currency,
        status: ok ? "PASS" : "FAIL",
        detail: `${formatMediaIpMoney(row.annualCashFlow, currency)} × ${row.valuationMultipleX.toFixed(2)}x = ${formatMediaIpMoney(expVal, currency)} vs Reported ${formatMediaIpMoney(row.appraisedValuation, currency)}.`,
        refs: [row.refs.annualCashFlow, row.refs.valuationMultipleX, row.refs.appraisedValuation].filter((x): x is MediaIpCellRef => Boolean(x)),
      });
    }

    if (row.allocatedDebt !== undefined && row.appraisedValuation !== undefined && row.appraisedValuation > 0 && row.catalogLtvPct !== undefined) {
      const expLtv = (row.allocatedDebt / row.appraisedValuation) * 100;
      const diff = row.catalogLtvPct - expLtv;
      const ok = Math.abs(diff) <= 0.35 && row.catalogLtvPct >= 0 && row.catalogLtvPct <= 120;
      pushCheck({
        id: `IP-ROW-${idx + 1}-LTV`,
        kind: "IP_ASSET_SCHEDULE",
        sheetName: rowSheet,
        category: "IP Catalog Schedule",
        title: `${row.catalogName}: Catalog Advance Rate / LTV Proof`,
        expectedValue: expLtv,
        actualValue: row.catalogLtvPct,
        variance: diff,
        unit: "PCT",
        currency,
        status: ok ? "PASS" : "FAIL",
        detail: `${formatMediaIpMoney(row.allocatedDebt, currency)} / ${formatMediaIpMoney(row.appraisedValuation, currency)} = ${expLtv.toFixed(2)}% vs Reported ${row.catalogLtvPct.toFixed(2)}%.`,
        refs: [row.refs.allocatedDebt, row.refs.appraisedValuation, row.refs.catalogLtvPct].filter((x): x is MediaIpCellRef => Boolean(x)),
      });
    }

    if (row.vintageYears !== undefined && row.vintageYears < 0) {
      pushCheck({
        id: `IP-ROW-${idx + 1}-AGE`,
        kind: "IP_ASSET_SCHEDULE",
        sheetName: rowSheet,
        category: "IP Catalog Schedule",
        title: `${row.catalogName}: Non-Negative Catalog Vintage`,
        expectedValue: 0,
        actualValue: row.vintageYears,
        variance: row.vintageYears,
        unit: "YEARS",
        currency,
        status: "FAIL",
        detail: `${row.catalogName} reports negative vintage (${row.vintageYears.toFixed(1)} yrs).`,
        refs: row.refs.vintageYears ? [row.refs.vintageYears] : row.refs.annualCashFlow ? [row.refs.annualCashFlow] : [],
      });
    }

    if (row.streamingPct !== undefined && (row.streamingPct < 0 || row.streamingPct > 100)) {
      pushCheck({
        id: `IP-ROW-${idx + 1}-STREAM`,
        kind: "IP_ASSET_SCHEDULE",
        sheetName: rowSheet,
        category: "IP Catalog Schedule",
        title: `${row.catalogName}: Streaming Share Bounds [0%, 100%]`,
        expectedValue: 100,
        actualValue: row.streamingPct,
        variance: row.streamingPct,
        unit: "PCT",
        currency,
        status: "FAIL",
        detail: `${row.catalogName} streaming share (${row.streamingPct.toFixed(1)}%) out of [0%, 100%] bounds.`,
        refs: row.refs.streamingPct ? [row.refs.streamingPct] : row.refs.annualCashFlow ? [row.refs.annualCashFlow] : [],
      });
    }
  }

  if (primaryCatalogs.length > 0 && hasSchedCf && totCf) {
    const diff = schedCf - totCf.value;
    pushCheck({
      id: "IP-SCHED-HEADLINE-CF",
      kind: "IP_ASSET_SCHEDULE",
      sheetName: totCf.sheet,
      category: "IP Catalog Schedule",
      title: "Schedule Catalog Cash Flow vs Headline Annual Cash Flow",
      expectedValue: totCf.value,
      actualValue: schedCf,
      variance: diff,
      unit: "MONEY",
      currency,
      status: Math.abs(diff) <= moneyTol(totCf.value) ? "PASS" : "FAIL",
      detail: `Primary Schedule Cash Flow (${formatMediaIpMoney(schedCf, currency)}) vs Headline (${formatMediaIpMoney(totCf.value, currency)}).`,
      refs: [totCf.ref],
    });
  }
  if (primaryCatalogs.length > 0 && hasSchedVal && valM) {
    const diff = schedVal - valM.value;
    pushCheck({
      id: "IP-SCHED-HEADLINE-VAL",
      kind: "IP_ASSET_SCHEDULE",
      sheetName: valM.sheet,
      category: "IP Catalog Schedule",
      title: "Schedule Appraised Valuation vs Headline Catalog Valuation",
      expectedValue: valM.value,
      actualValue: schedVal,
      variance: diff,
      unit: "MONEY",
      currency,
      status: Math.abs(diff) <= moneyTol(valM.value) ? "PASS" : "FAIL",
      detail: `Primary Schedule Valuation (${formatMediaIpMoney(schedVal, currency)}) vs Headline (${formatMediaIpMoney(valM.value, currency)}).`,
      refs: [valM.ref],
    });
  }
  if (primaryCatalogs.length > 0 && hasSchedDebt && debtM) {
    const diff = schedDebt - debtM.value;
    pushCheck({
      id: "IP-SCHED-HEADLINE-DEBT",
      kind: "IP_ASSET_SCHEDULE",
      sheetName: debtM.sheet,
      category: "IP Catalog Schedule",
      title: "Schedule Allocated Debt vs Headline Securitized Debt",
      expectedValue: debtM.value,
      actualValue: schedDebt,
      variance: diff,
      unit: "MONEY",
      currency,
      status: Math.abs(diff) <= moneyTol(debtM.value) ? "PASS" : "FAIL",
      detail: `Primary Schedule Debt (${formatMediaIpMoney(schedDebt, currency)}) vs Headline (${formatMediaIpMoney(debtM.value, currency)}).`,
      refs: [debtM.ref],
    });
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARN").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;

  let score = 100 - failCount * 16 - warningCount * 6;
  if (errorRefs.length > 0) score = Math.min(score, 40);
  if (failCount >= 3) score = Math.min(score, 45);
  score = Math.max(0, Math.min(100, Math.round(score)));

  const overallStatus: "PASS" | "WARN" | "FAIL" | "INCOMPLETE" =
    checks.length === 0 ? "INCOMPLETE" : failCount > 0 ? "FAIL" : warningCount > 0 ? "WARN" : "PASS";

  return {
    version: CROSSFOOT_VERSION,
    sourceName: workbook.fileName,
    sourceKind,
    evaluatedAtIso: new Date().toISOString(),
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      currency,
      netPublisherShare: nps?.value,
      netLabelShare: nls?.value,
      totalCatalogCashFlow: totCf?.value,
      catalogMultipleX: multX?.value,
      catalogValuation: valM?.value,
      securitizedDebt: debtM?.value,
      ipAdvanceRateLtvPct: ltvPct?.value ?? (debtM && valM && valM.value > 0 ? (debtM.value / valM.value) * 100 : undefined),
      streamingSharePct: streamPct?.value,
      syncPerformanceSharePct: syncPct?.value,
      catalogWeightedAgeYears: ageYrs?.value,
      annualDecayRatePct: decayPct?.value,
      adminServicingFeePct: feePct?.value,
      annualAdminFee: feeAmt?.value,
      netSecuritizedCashFlow: cfads?.value,
      annualDebtService: debtSvc?.value,
      wbsDscrX: effectiveDscr,
      cashTrapTriggerDscrX: cashTrapX?.value,
      rapidAmortTriggerDscrX: rapidAmortX?.value,
      topArtistConcentrationPct: topArtistPct?.value,
      debtReserveMonths: reserveMos?.value,
      catalogCount: catalogs.length,
      scheduleTotalCashFlow: hasSchedCf ? schedCf : undefined,
      scheduleTotalValuation: hasSchedVal ? schedVal : undefined,
      scheduleTotalAllocatedDebt: hasSchedDebt ? schedDebt : undefined,
      mediaIpScore: checks.length > 0 ? score : 0,
      mediaIpGrade: checks.length > 0 ? computeMediaIpGrade(score) : "N/A",
    },
    checks,
    catalogs,
    warnings,
  };
}

export function renderMediaIpSecuritizationMarkdown(
  report: MediaIpSecuritizationReport,
  engagement?: EngagementMetadata,
): string {
  const m = report.metrics;
  const lines: string[] = [
    "# Crossfoot Institutional Music Catalog, Film Library & Media Rights IP Securitization Audit Memo",
    "",
    `- **Engine Version:** v${escapeMd(report.version)}`,
    ...(engagement?.clientName ? [`- **Issuer / SPV:** ${escapeMd(engagement.clientName)}`] : []),
    ...(engagement?.engagementPeriod ? [`- **Period:** ${escapeMd(engagement.engagementPeriod)}`] : []),
    ...(engagement?.preparedBy || engagement?.reviewer
      ? [`- **Sign-Off:** Prepared By ${escapeMd(engagement.preparedBy || "—")} · Reviewer ${escapeMd(engagement.reviewer || "—")}`]
      : []),
    `- **Source:** ${escapeMd(report.sourceName)}`,
    `- **Overall Verdict:** **${report.overallStatus}** — Media IP WBS Integrity Score **${m.mediaIpScore}/100 (${m.mediaIpGrade})** (${report.passCount} Pass / ${report.warningCount} Watch / ${report.failCount} Fail)`,
    "",
    `## Key Catalog Valuation, Decay Curve & WBS Indenture Metrics (${m.currency})`,
    "",
    "| Metric | Value |",
    "| --- | --- |",
    `| Net Publisher Share (NPS) / Net Label Share (NLS) | ${formatMediaIpMoney(m.netPublisherShare, m.currency)} / ${formatMediaIpMoney(m.netLabelShare, m.currency)} |`,
    `| Total Annual Catalog Cash Flow | ${formatMediaIpMoney(m.totalCatalogCashFlow, m.currency)} |`,
    `| Appraised Valuation / Multiple | ${formatMediaIpMoney(m.catalogValuation, m.currency)} (${m.catalogMultipleX !== undefined ? `${m.catalogMultipleX.toFixed(2)}x` : "—"}) |`,
    `| WBS Securitized Debt / Advance Rate LTV | ${formatMediaIpMoney(m.securitizedDebt, m.currency)} (${m.ipAdvanceRateLtvPct !== undefined ? `${m.ipAdvanceRateLtvPct.toFixed(2)}%` : "—"}) |`,
    `| Streaming / Sync & Performance Mix | ${m.streamingSharePct !== undefined ? `${m.streamingSharePct.toFixed(1)}%` : "—"} / ${m.syncPerformanceSharePct !== undefined ? `${m.syncPerformanceSharePct.toFixed(1)}%` : "—"} |`,
    `| Catalog Seasoning / Annual Decay Rate | ${m.catalogWeightedAgeYears !== undefined ? `${m.catalogWeightedAgeYears.toFixed(1)} yrs` : "—"} / ${m.annualDecayRatePct !== undefined ? `${m.annualDecayRatePct.toFixed(2)}%` : "—"} |`,
    `| Net Securitized CFADS / Annual Debt Service | ${formatMediaIpMoney(m.netSecuritizedCashFlow, m.currency)} / ${formatMediaIpMoney(m.annualDebtService, m.currency)} |`,
    `| WBS DSCR (Cash-Trap / Rapid-Amort) | ${m.wbsDscrX !== undefined ? `${m.wbsDscrX.toFixed(2)}x` : "—"} (${m.cashTrapTriggerDscrX !== undefined ? `${m.cashTrapTriggerDscrX.toFixed(2)}x` : "—"} / ${m.rapidAmortTriggerDscrX !== undefined ? `${m.rapidAmortTriggerDscrX.toFixed(2)}x` : "—"}) |`,
    `| Top Artist Concentration / Interest Reserve | ${m.topArtistConcentrationPct !== undefined ? `${m.topArtistConcentrationPct.toFixed(1)}%` : "—"} / ${m.debtReserveMonths !== undefined ? `${m.debtReserveMonths.toFixed(1)} mos` : "—"} |`,
    "",
    `## Deterministic Audit Proofs (${report.checks.length} Checks)`,
    "",
    "| ID | Category | Proof | Status | Detail |",
    "| --- | --- | --- | --- | --- |",
  ];
  for (const c of report.checks) {
    lines.push(`| ${escapeMd(c.id)} | ${escapeMd(c.category)} | ${escapeMd(c.title)} | **${c.status}** | ${escapeMd(c.detail)} |`);
  }
  return lines.join("\n") + "\n";
}
