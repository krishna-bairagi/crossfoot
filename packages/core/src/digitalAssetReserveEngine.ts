// Crossfoot v17.0.0 — Enterprise Platform Super-Engine #48:
// Institutional Crypto Exchange, Stablecoin Issuer & Digital-Asset Custodian Proof-of-Reserves (PoR)
// (GENIUS Act / MiCA 1:1 Reserve Backing, HQLA T-Bill/Cash Composition, WAM <= 93-Day Maturity,
// SVB Bank Concentration Cap, Non-Rehypothecation, Merkle Verified Liabilities & Custodian Schedule)

import type { EngagementMetadata, PdfExtractionResult, XlsxCellModel, XlsxSheetModel, XlsxWorkbookModel } from "./types.ts";
import { CROSSFOOT_VERSION } from "./types.ts";
import { detectScaleBanner } from "./decimal.ts";

export type DigitalReserveCheckStatus = "PASS" | "WARN" | "FAIL";

export type DigitalReserveCheckKind =
  | "POR_RESERVE_SOLVENCY"
  | "POR_LIQUIDITY_CONCENTRATION"
  | "POR_CUSTODY_MERKLE"
  | "POR_CUSTODIAN_SCHEDULE"
  | "POR_FORMULA_INTEGRITY";

export interface DigitalReserveCellRef {
  sheet: string;
  address: string;
  label: string;
  sourceKind?: "xlsx" | "pdf";
}

export interface DigitalReserveCheck {
  id: string;
  kind: DigitalReserveCheckKind;
  sheetName: string;
  category: string;
  title: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit: "MONEY" | "PCT" | "DAYS" | "COUNT";
  currency?: string;
  status: DigitalReserveCheckStatus;
  detail: string;
  refs: DigitalReserveCellRef[];
  severity: "GREEN" | "AMBER" | "RED";
}

export interface DigitalReserveCustodianRow {
  custodianName: string;
  row: number;
  tableIdx: number;
  assetType?: string;
  reserveBalance?: number;
  reserveSharePct?: number;
  wamDays?: number;
  encumberedPct?: number;
  refs: {
    reserveBalance?: DigitalReserveCellRef;
    reserveSharePct?: DigitalReserveCellRef;
    wamDays?: DigitalReserveCellRef;
    encumberedPct?: DigitalReserveCellRef;
  };
}

export interface DigitalAssetReserveMetrics {
  currency: string;
  treasuryBillsAndRepo?: number;
  cashAndBankDeposits?: number;
  moneyMarketFunds?: number;
  otherRiskAssets?: number;
  totalReserveAssets?: number;
  circulatingTokenLiabilities?: number;
  merkleVerifiedLiabilities?: number;
  netExcessReserves?: number;
  reserveBackingRatioPct?: number;
  hqlaSharePct?: number;
  riskAssetSharePct?: number;
  sameDayLiquidityPct?: number;
  reserveWamDays?: number;
  weightedAvgYieldPct?: number;
  annualReserveYieldIncome?: number;
  singleBankConcentrationPct?: number;
  encumberedReservePct?: number;
  attestationAgeDays?: number;
  custodianCount: number;
  scheduleTotalReserves?: number;
  porScore: number;
  porGrade: "A+" | "A" | "B" | "C" | "D" | "F" | "N/A";
}

export interface DigitalAssetReserveReport {
  version: string;
  sourceName: string;
  sourceKind: "xlsx" | "pdf";
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARN" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: DigitalAssetReserveMetrics;
  checks: DigitalReserveCheck[];
  custodians: DigitalReserveCustodianRow[];
  warnings: string[];
}

export interface DigitalAssetReserveOptions {
  materiality?: number;
  currency?: string;
  minBackingRatioPct?: number;
  minHqlaPct?: number;
  maxRiskAssetPct?: number;
  maxWamDays?: number;
  maxSingleBankPct?: number;
  minSameDayPct?: number;
  maxAttestAgeDays?: number;
}

export interface DigitalAssetReserveAuditInput {
  xlsxModel?: XlsxWorkbookModel;
  pdfModel?: PdfExtractionResult;
  options?: DigitalAssetReserveOptions;
}

interface ExtractedPorMetric {
  value: number;
  ref: DigitalReserveCellRef;
  sheet: string;
}

interface ParsedPorNum {
  value: number;
  inlineScaled: boolean;
  isBps: boolean;
}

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
  if (/\bEUR\b|\bEURC\b|€/.test(text)) return "EUR";
  if (/\bGBP\b|£/.test(text)) return "GBP";
  if (/\bJPY\b|¥/.test(text)) return "JPY";
  if (/\bCAD\b|C\$/.test(text)) return "CAD";
  if (/\bAUD\b|A\$/.test(text)) return "AUD";
  if (/\bCHF\b/.test(text)) return "CHF";
  if (/\bUSD\b|\bUSDC\b|\bUSDT\b|\bPYUSD\b|\$/.test(text)) return "USD";
  return undefined;
}

function detectSheetScaleFactor(sheet: XlsxSheetModel): number {
  const rowsByNum = new Map<number, XlsxCellModel[]>();
  for (const c of sheet.cells.values()) {
    if (c.row > 12) continue;
    const list = rowsByNum.get(c.row) ?? [];
    list.push(c);
    rowsByNum.set(c.row, list);
  }
  const sortedRows = [...rowsByNum.keys()].sort((a, b) => a - b);
  for (const r of sortedRows) {
    const rowCells = rowsByNum.get(r) ?? [];
    const hasNumericData = rowCells.some((c) => typeof (c.evaluatedValue ?? c.cachedValue) === "number");
    if (hasNumericData) continue;
    for (const c of rowCells) {
      const v = c.evaluatedValue ?? c.cachedValue;
      if (typeof v !== "string") continue;
      const b = detectScaleBanner(v);
      if (b && b > 1n) return Number(b);
    }
  }
  return 1;
}

function parseCellNumeric(cell: XlsxCellModel | undefined): ParsedPorNum | undefined {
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
    const isBps = Boolean(cell.isBpsFmt) || /(?:\b|\d)bps$/i.test(inner);
    inner = inner.replace(/^(?:USD|EUR|GBP|CAD|AUD|NZD|CHF|JPY|INR|SGD|HKD|SEK|NOK|DKK|CNY|BRL|MXN|ZAR)\s*/i, "");
    inner = inner.replace(/^(?:C\$|A\$|US\$|S\$|HK\$|[$€£¥₹])\s*/i, "");
    let mult = 1;
    let inlineScaled = Boolean(cell.inlineSuffixScaled);
    const magM = /^([+-]?[\d,]+(?:\.\d+)?)\s*(T|BN|B|MM|MN|M|K)\b$/i.exec(inner);
    if (magM) {
      const suf = magM[2]!.toUpperCase();
      mult = suf === "T" ? 1e12 : suf === "B" || suf === "BN" ? 1e9 : suf === "M" || suf === "MM" || suf === "MN" ? 1e6 : 1e3;
      inner = magM[1]!;
      inlineScaled = true;
    } else {
      inner = inner.replace(/(?:x|days?|d|%|bps)$/i, "").trim();
    }
    const cleaned = inner.replace(/[,\s]/g, "");
    if (!/^[+-]?\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$/.test(cleaned)) return undefined;
    const n = Number(cleaned);
    if (!Number.isFinite(n)) return undefined;
    let out = (neg ? -n : n) * mult;
    if (cell.isPercentFmt && !t.includes("%") && !isBps && !inlineScaled) out *= 100;
    return { value: out, inlineScaled, isBps };
  }
  return undefined;
}

function isPctFmt(cell: XlsxCellModel | undefined): boolean {
  if (!cell) return false;
  if (cell.isPercentFmt) return true;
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

function normalizePct(val: number, cell: XlsxCellModel | undefined, parsed?: ParsedPorNum, key?: string): number {
  if (parsed?.isBps || cell?.isBpsFmt) return val / 100;
  if (isPctFmt(cell)) {
    const raw = cell?.evaluatedValue ?? cell?.cachedValue;
    if (typeof raw === "number") return raw * 100;
    return val;
  }
  // RT160-01: Only convert unformatted decimal-fraction reserveBackingRatioPct (~1.01 -> 101%) — NEVER blindly 100x-scale <1% shares/risk/bank/yield values!
  if (val > 0 && val <= 1.5 && key === "reserveBackingRatioPct") return val * 100;
  return val;
}

function detectLabelUnitScale(label: string, sheetScale: number, cell?: XlsxCellModel, inlineScaled?: boolean): number {
  if (inlineScaled || cell?.inlineSuffixScaled || (cell?.numFmtScale && cell.numFmtScale > 1n)) return 1;
  if (/\(\s*(?:[$€£¥₹]|usd|eur|gbp|cad|aud|chf|jpy)\s*\)/i.test(label)) return 1;
  const bannerScale = detectScaleBanner(label);
  if (bannerScale && bannerScale > 1n) return Number(bannerScale);
  if (/\(\s*(?:[$€£¥₹]|usd|eur|gbp|cad|aud|chf|jpy)?\s*(?:b|bn|billions?)\s*\)/i.test(label)) return 1_000_000_000;
  if (/\(\s*(?:[$€£¥₹]|usd|eur|gbp|cad|aud|chf|jpy)?\s*(?:m|mm|mn|millions?)\s*\)/i.test(label)) return 1_000_000;
  if (/\(\s*(?:[$€£¥₹]|usd|eur|gbp|cad|aud|chf|jpy)?\s*(?:k|'000|000s?|thousands?)\s*\)/i.test(label)) return 1_000;
  return sheetScale;
}

export function formatDigitalReserveMoney(val: number | undefined, currency = "USD"): string {
  if (val === undefined || !Number.isFinite(val)) return "—";
  const prefix =
    currency === "USD"
      ? "$"
      : currency === "EUR"
        ? "€"
        : currency === "GBP"
          ? "£"
          : currency === "JPY"
            ? "¥"
            : currency === "CAD"
              ? "C$"
              : currency === "AUD"
                ? "A$"
                : currency === "INR"
                  ? "₹"
                  : `${currency} `;
  const sign = val < 0 ? "-" : "";
  const abs = Math.abs(val);
  if (abs >= 1_000_000_000) return `${sign}${prefix}${(abs / 1_000_000_000).toFixed(2)}B`;
  if (abs >= 1_000_000) return `${sign}${prefix}${(abs / 1_000_000).toFixed(2)}M`;
  if (abs >= 1_000) return `${sign}${prefix}${(abs / 1_000).toFixed(1)}K`;
  return `${sign}${prefix}${abs.toFixed(2)}`;
}

function escapeMd(s: string): string {
  return s
    .replace(/[\u200B-\u200F\u202A-\u202E\u2066-\u2069\uFEFF]/g, "")
    .replace(/\\/g, "\\\\")
    .replace(/\|/g, "\\|")
    .replace(/([_*`[\]<>])/g, "\\$1");
}

function computePorGrade(score: number): "A+" | "A" | "B" | "C" | "D" | "F" {
  if (score >= 95) return "A+";
  if (score >= 85) return "A";
  if (score >= 75) return "B";
  if (score >= 65) return "C";
  if (score >= 50) return "D";
  return "F";
}

function isDigitalReserveRelevantSheet(sheet: XlsxSheetModel): { relevant: boolean; explicitPor: boolean } {
  const nameMatch =
    /(?:^|[\s_-])(?:proof[\s_-]*of[\s_-]*reserves?|por|stablecoin|digital[\s_-]*asset|crypto[\s_-]*reserve|token[\s_-]*reserve|reserve[\s_-]*attest|usdc|usdt|pyusd|mica[\s_-]*reserve|genius[\s_-]*reserve)(?=$|[\s_-])/i.test(
      sheet.name,
    );
  const excludedName =
    /(?:^|[\s_-])(?:basel|bank[\s_-]*capital|lcr|insurance|insurer|reins|pension|ldi|cmbs|rmbs|clo|auto[\s_-]*abs|music|pharma|gpu|tax[\s_-]*equity|treasury[\s_-]*pool|cash[\s_-]*pool|mmf|sovereign|fx[\s_-]*reserve|broker[\s_-]*dealer|15c3)(?=$|[\s_-])/i.test(
      sheet.name,
    );
  let explicitPorHits = nameMatch ? 1 : 0;
  let genericReserveHits = 0;
  let otherHits = excludedName ? 1 : 0;
  for (const c of sheet.cells.values()) {
    const v = c.evaluatedValue ?? c.cachedValue;
    if (typeof v !== "string") continue;
    // RT160-03: Only genuinely crypto/stablecoin/PoR anchors belong in explicitPorHits (NEVER generic "rehypothecat"!)
    if (
      /proof[\s-]*of[\s-]*reserves?|stablecoin|circulating\s+tokens?|tokens?\s+in\s+circulation|merkle\s+(?:tree|root|verified)\s+liabilit|genius\s+act|mica\s+reserve|\b(?:usdc|usdt|pyusd|eurc)\b|digital\s+asset\s+custod/i.test(
        v,
      )
    ) {
      explicitPorHits++;
    } else if (
      /reserve\s+(?:backing|coverage)\s+ratio|total\s+stablecoin\s+reserve|net\s+excess\s+reserves|rehypothecat|encumbered\s+reserves?/i.test(
        v,
      )
    ) {
      genericReserveHits++;
    }
    if (
      /\b(?:basel\s+iii|basel\s+iv|cet1|lcr\s+ratio|liquidity\s+coverage\s+ratio|nsfr|naic\s+rbc|solvency\s+ii|pbo|erisa|cmbs|rmbs|clo\s+trustee|auto\s+loan\s+abs|music\s+catalog|gpu\s+spv|pharma|tax[\s-]*equity|rule\s*2a-?7\s+(?:government\s+)?mmf|15c3-?3|broker[\s-]*dealer|corporate\s+treasury|cash\s+pool|sovereign\s+fx|central\s+bank|general\s+account)\b/i.test(
        v,
      )
    ) {
      otherHits++;
    }
  }
  if (otherHits > 0 && explicitPorHits === 0) return { relevant: false, explicitPor: false };
  return {
    relevant: explicitPorHits >= 1 || genericReserveHits >= 2,
    explicitPor: explicitPorHits >= 1,
  };
}

interface PorLabelRule {
  key: keyof Omit<DigitalAssetReserveMetrics, "currency" | "custodianCount" | "scheduleTotalReserves" | "porScore" | "porGrade"> | "overnightTreasuryRepo";
  kind: "MONEY" | "PCT" | "DAYS";
  pattern: RegExp;
  exclude?: RegExp;
}

const DIGITAL_RESERVE_LABEL_RULES: PorLabelRule[] = [
  {
    key: "treasuryBillsAndRepo",
    kind: "MONEY",
    pattern: /(?:u\.?s\.?\s+)?(?:treasury\s+bills?|t-?bills?)(?:\s*(?:&|and|\/)\s*(?:overnight\s+)?(?:treasury\s+)?repos?)?|\bshort[\s-]*term\s+treasur(?:y|ies)\b/i,
    exclude: /%|pct|share|yield|wam|maturity|days?/i,
  },
  {
    key: "overnightTreasuryRepo",
    kind: "MONEY",
    pattern: /(?:overnight\s+|reverse\s+)?(?:u\.?s\.?\s+)?treasury\s+repos?|\bovernight\s+reverse\s+repos?\b/i,
    exclude: /t-?bills?|treasury\s+bills?|%|pct|share|yield|wam|maturity|days?/i,
  },
  {
    key: "cashAndBankDeposits",
    kind: "MONEY",
    pattern: /(?:cash\s*(?:&|and)\s*(?:segregated\s+)?(?:bank\s+)?deposits?|segregated\s+cash|bank\s+(?:cash\s+)?deposits?|\bfiat\s+cash\b)/i,
    exclude: /%|pct|share|concentration|limit/i,
  },
  {
    key: "moneyMarketFunds",
    kind: "MONEY",
    pattern: /(?:government\s+|2a-?7\s+|treasury\s+)?money\s+market\s+funds?|\bmmf\s+holdings?\b/i,
    exclude: /%|pct|share|yield/i,
  },
  {
    key: "otherRiskAssets",
    kind: "MONEY",
    // RT160-10: Never match bare "Other Assets" — require reserve/non-HQLA/risk/illiquid/commercial paper/corporate debt/crypto/secured loans!
    pattern: /(?:other\s+(?:reserve|non[\s-]*hqla|risk|illiquid)|non[\s-]*hqla|risk|illiquid|corporate\s+debt|commercial\s+paper|secured\s+loans?|crypto)\s+(?:reserve\s+)?assets?/i,
    exclude: /%|pct|share|cap|limit/i,
  },
  {
    key: "totalReserveAssets",
    kind: "MONEY",
    pattern: /total\s+(?:stablecoin\s+|custody\s+|backing\s+)?reserve\s+assets?|\btotal\s+reserves\b/i,
    exclude: /%|pct|ratio|excess|net\s+excess|yield|income|wam/i,
  },
  {
    key: "circulatingTokenLiabilities",
    kind: "MONEY",
    pattern: /(?:total\s+)?(?:circulating\s+tokens?|tokens?\s+in\s+circulation|token\s+liabilities|stablecoin\s+liabilities|customer\s+custody\s+liabilities)/i,
    exclude: /merkle|%|pct|ratio/i,
  },
  {
    key: "merkleVerifiedLiabilities",
    kind: "MONEY",
    pattern: /merkle(?:\s+tree|\s+root)?\s+verified\s+(?:token\s+|customer\s+)?liabilities/i,
    exclude: /%|pct/i,
  },
  {
    key: "netExcessReserves",
    kind: "MONEY",
    pattern: /(?:net\s+)?excess\s+reserves?|\breserve\s+surplus\b/i,
    exclude: /%|pct|ratio/i,
  },
  {
    key: "reserveBackingRatioPct",
    kind: "PCT",
    // RT160-07: Support "Reserve Coverage Ratio (%)" and "Token Backing Ratio (%)"!
    pattern: /(?:reserve\s+(?:backing|coverage)|token\s+backing|backing|collateralization|proof[\s-]*of[\s-]*reserves?|por)\s+ratio/i,
    exclude: /amount|balance|dollars?|\$|€|£|¥/i,
  },
  {
    key: "hqlaSharePct",
    kind: "PCT",
    pattern: /(?:hqla|t-?bill\s*(?:&|and)\s*cash|high[\s-]*quality\s+liquid\s+assets?)\s*(?:share|ratio|%|pct|\(%)/i,
    exclude: /amount|balance|dollars?|\$|€|£|¥/i,
  },
  {
    key: "riskAssetSharePct",
    kind: "PCT",
    // RT160-07: Support plural "Non-HQLA Assets (%)" / "Risk Assets (%)" / "Illiquid Assets (%)"!
    pattern: /(?:non[\s-]*hqla(?:\s+assets?)?|risk\s+assets?|illiquid\s+assets?|other\s+reserve\s+assets?)\s*(?:share|concentration|%|pct|\(%)/i,
    exclude: /amount|balance|dollars?|\$|€|£|¥/i,
  },
  {
    key: "sameDayLiquidityPct",
    kind: "PCT",
    pattern: /(?:same[\s-]*day|t\+0|overnight|immediate)\s+liquid(?:ity)?(?:\s+cash)?\s*(?:share|coverage|ratio|%|pct|\(%)/i,
    exclude: /amount|balance|dollars?|\$|€|£|¥/i,
  },
  {
    key: "reserveWamDays",
    kind: "DAYS",
    pattern: /(?:reserve\s+|portfolio\s+)?(?:weighted\s+avg\.?\s+|weighted\s+average\s+)?(?:maturity|\bwam\b)(?:\s*\(days?\))?/i,
    // RT160-10: Exclude Date / Years / Schedule so "Maturity Date" or "Debt Maturity (Years)" never binds as WAM days!
    exclude: /%|pct|yield|date|years?|yrs?|schedule/i,
  },
  {
    key: "weightedAvgYieldPct",
    kind: "PCT",
    pattern: /(?:weighted\s+avg\.?\s+|weighted\s+average\s+|portfolio\s+)?reserve\s+yield(?:\s*\(%|\s*%)?/i,
    exclude: /income|revenue|amount|dollars?|\$|€|£|¥/i,
  },
  {
    key: "annualReserveYieldIncome",
    kind: "MONEY",
    pattern: /(?:annual(?:ized)?\s+)?reserve\s+(?:yield|interest)\s+(?:income|revenue)/i,
    exclude: /%|pct|rate/i,
  },
  {
    key: "singleBankConcentrationPct",
    kind: "PCT",
    pattern: /(?:top\s+|largest\s+|max\s+)?single\s+(?:bank|custodian|counterparty)\s+(?:concentration|exposure|share)/i,
    exclude: /amount|balance|dollars?|\$|€|£|¥/i,
  },
  {
    key: "encumberedReservePct",
    kind: "PCT",
    // RT160-07: Support plural "Encumbered Reserves (%)" / "Rehypothecated Reserves (%)" / "Encumbered/Pledged (%)"!
    pattern: /(?:rehypothecated|encumbered|pledged|lent[\s-]*out)(?:\s*(?:\/|&|and)\s*(?:rehypothecated|encumbered|pledged))?\s+(?:reserves?\s*)?(?:share|ratio|%|pct|\(%)/i,
    exclude: /amount|balance|dollars?|\$|€|£|¥/i,
  },
  {
    key: "attestationAgeDays",
    kind: "DAYS",
    pattern: /(?:attestation|audit\s+report|por\s+snapshot)\s+(?:age|staleness|days?\s+since)/i,
    exclude: /%|pct/i,
  },
];

function parseCustodianSchedule(
  sheet: XlsxSheetModel,
  sourceKind: "xlsx" | "pdf",
  tableCounter: { next: number },
  sheetHasPorContext: boolean,
): DigitalReserveCustodianRow[] {
  const rowsByNum = new Map<number, XlsxCellModel[]>();
  for (const c of sheet.cells.values()) {
    const r = getCellRow(c.address);
    const list = rowsByNum.get(r) ?? [];
    list.push(c);
    rowsByNum.set(r, list);
  }
  const sortedRows = [...rowsByNum.keys()].sort((a, b) => a - b);
  const sheetScale = detectSheetScaleFactor(sheet);
  const results: DigitalReserveCustodianRow[] = [];

  for (let i = 0; i < sortedRows.length; i++) {
    const rNum = sortedRows[i]!;
    const cells = rowsByNum.get(rNum) ?? [];
    const cols: {
      name?: number;
      assetType?: number;
      balance?: number;
      balanceScale?: number;
      share?: number;
      wam?: number;
      encumbered?: number;
    } = {};

    for (const c of cells) {
      const v = c.evaluatedValue ?? c.cachedValue;
      if (typeof v !== "string") continue;
      const h = v.trim();
      const col = getCellColumn(c.address);
      if (/(?:custodian|bank|institution|counterparty|wallet|account|depository)\s*(?:name|id)?$/i.test(h)) {
        if (cols.name === undefined) cols.name = col;
      } else if (/^(?:asset\s+type|instrument|holding\s+type|reserve\s+class|category)$/i.test(h)) {
        if (cols.assetType === undefined) cols.assetType = col;
      } else if (/(?:reserve\s+|holding\s+|custody\s+|usd\s+|fair\s+)?(?:balance|value|amount)/i.test(h) && !/%|pct|share/i.test(h)) {
        if (cols.balance === undefined) {
          cols.balance = col;
          cols.balanceScale = detectLabelUnitScale(h, sheetScale);
        }
      } else if (/(?:reserve\s+)?(?:share|weight|allocation|%)/i.test(h) && !/encumbered|rehyp|yield/i.test(h)) {
        if (cols.share === undefined) cols.share = col;
      } else if (/(?:\bwam\b|maturity|days)/i.test(h) && !/date|years?|yrs?/i.test(h)) {
        if (cols.wam === undefined) cols.wam = col;
      } else if (/encumbered|rehyp|pledged/i.test(h)) {
        if (cols.encumbered === undefined) cols.encumbered = col;
      }
    }

    const hasPorDistinctive =
      cols.name !== undefined &&
      cols.balance !== undefined &&
      (sheetHasPorContext || cols.encumbered !== undefined || cols.wam !== undefined) &&
      (cols.share !== undefined || cols.wam !== undefined || cols.encumbered !== undefined || cols.assetType !== undefined);

    if (!hasPorDistinctive) continue;
    const tableIdx = tableCounter.next++;

    let consecutiveBlanks = 0;
    let consecutiveSectionHeaders = 0;
    const tableRows: Array<{
      row: DigitalReserveCustodianRow;
      shCell?: XlsxCellModel;
      shParsed?: ParsedPorNum;
    }> = [];
    for (let j = i + 1; j < sortedRows.length; j++) {
      const dr = sortedRows[j]!;
      const dCells = rowsByNum.get(dr) ?? [];
      const byCol = new Map<number, XlsxCellModel>();
      for (const dc of dCells) byCol.set(getCellColumn(dc.address), dc);

      let headerMatchCount = 0;
      for (const dc of dCells) {
        const dv = dc.evaluatedValue ?? dc.cachedValue;
        if (
          typeof dv === "string" &&
          /(?:custodian|reserve\s+balance|reserve\s+share|encumbered|\bwam\b|asset\s+type)/i.test(dv.trim())
        ) {
          headerMatchCount++;
        }
      }
      if (headerMatchCount >= 2) {
        i = j - 1;
        break;
      }

      const nameCell = byCol.get(cols.name!);
      const nameRaw = nameCell ? (nameCell.evaluatedValue ?? nameCell.cachedValue) : undefined;
      if (typeof nameRaw !== "string" || !nameRaw.trim()) {
        consecutiveBlanks++;
        if (consecutiveBlanks > 2) break;
        continue;
      }
      consecutiveBlanks = 0;
      const name = nameRaw.trim();
      if (/^(?:subtotal|sub-total)/i.test(name)) continue;
      if (/^(?:total|grand\s+total|summary|all\s+reserves|all\s+custodians)/i.test(name)) break;

      const balCell = cols.balance !== undefined ? byCol.get(cols.balance) : undefined;
      const shCell = cols.share !== undefined ? byCol.get(cols.share) : undefined;
      const wamCell = cols.wam !== undefined ? byCol.get(cols.wam) : undefined;
      const encCell = cols.encumbered !== undefined ? byCol.get(cols.encumbered) : undefined;
      const typeCell = cols.assetType !== undefined ? byCol.get(cols.assetType) : undefined;

      const balParsed = parseCellNumeric(balCell);
      const shParsed = parseCellNumeric(shCell);
      const wamParsed = parseCellNumeric(wamCell);
      const encParsed = parseCellNumeric(encCell);

      // RT160-13: Skip non-numeric section subheader rows inside custodian schedules instead of truncating!
      if (balParsed === undefined && shParsed === undefined && wamParsed === undefined && encParsed === undefined) {
        consecutiveSectionHeaders++;
        if (consecutiveSectionHeaders > 3) break;
        continue;
      }
      consecutiveSectionHeaders = 0;

      const balScaled =
        balParsed !== undefined
          ? balParsed.value * (balParsed.inlineScaled || (balCell?.numFmtScale && balCell.numFmtScale > 1n) ? 1 : (cols.balanceScale ?? sheetScale))
          : undefined;

      tableRows.push({
        shCell,
        shParsed,
        row: {
          custodianName: name,
          row: dr,
          tableIdx,
          assetType: typeCell && typeof (typeCell.evaluatedValue ?? typeCell.cachedValue) === "string" ? String(typeCell.evaluatedValue ?? typeCell.cachedValue).trim() : undefined,
          reserveBalance: balScaled,
          reserveSharePct: shParsed !== undefined ? normalizePct(shParsed.value, shCell, shParsed) : undefined,
          wamDays: wamParsed?.value,
          encumberedPct: encParsed !== undefined ? normalizePct(encParsed.value, encCell, encParsed, "encumberedReservePct") : undefined,
          refs: {
            reserveBalance: balCell ? { sheet: sheet.name, address: balCell.address, label: name, sourceKind } : undefined,
            reserveSharePct: shCell ? { sheet: sheet.name, address: shCell.address, label: name, sourceKind } : undefined,
            wamDays: wamCell ? { sheet: sheet.name, address: wamCell.address, label: name, sourceKind } : undefined,
            encumberedPct: encCell ? { sheet: sheet.name, address: encCell.address, label: name, sourceKind } : undefined,
          },
        },
      });
    }

    // RT160-01: Column-level decimal-fraction detection for unformatted Reserve Share (%) column!
    const unfmtShares = tableRows.filter((tr) => tr.shParsed !== undefined && !isPctFmt(tr.shCell) && !tr.shParsed.isBps && !tr.shCell?.isBpsFmt);
    const allFractions =
      unfmtShares.length > 0 &&
      unfmtShares.every((tr) => tr.row.reserveSharePct !== undefined && tr.row.reserveSharePct >= 0 && tr.row.reserveSharePct <= 1.0) &&
      unfmtShares.reduce((s, tr) => s + (tr.row.reserveSharePct ?? 0), 0) <= 1.05;
    if (allFractions) {
      for (const tr of unfmtShares) {
        if (tr.row.reserveSharePct !== undefined) tr.row.reserveSharePct *= 100;
      }
    }
    for (const tr of tableRows) results.push(tr.row);
  }
  return results;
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
      // RT160-09: Match all supported custodian/counterparty/depository/entity/issuer/asset label headers!
      const firstIsLabelHeader =
        /^(?:custodian|bank|institution|counterparty|depository|entity|issuer|holder|asset|wallet|account|metric|item|description)/i.test(
          tbl.headers[0] ?? "",
        );
      const headerStartCol = firstIsLabelHeader ? 1 : 2;
      if (!firstIsLabelHeader && tbl.headers.length >= 2) {
        const lhAddr = `A${rNum}`;
        cells.set(lhAddr, {
          sheet: sheetName,
          address: lhAddr,
          row: rNum,
          col: 1,
          rawType: "string",
          cachedValue: "Custodian",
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
            val = baseNum / 100;
          } else if (isBps) {
            val = baseNum;
          } else {
            val = baseNum;
            inlineScaled = cell.scaleSource !== "none" || cell.parsed.scaleMultiplier > 1n;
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

export function runDigitalAssetReserveAudit(
  workbookOrInput: XlsxWorkbookModel | DigitalAssetReserveAuditInput,
  optionsArg: DigitalAssetReserveOptions = {},
): DigitalAssetReserveReport {
  let workbook: XlsxWorkbookModel;
  let options: DigitalAssetReserveOptions;
  let sourceKind: "xlsx" | "pdf" = "xlsx";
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
        metrics: { currency: options.currency ?? "USD", custodianCount: 0, porScore: 0, porGrade: "N/A" },
        checks: [],
        custodians: [],
        warnings: ["No workbook or PDF provided for Digital-Asset Proof-of-Reserves audit."],
      };
    }
  }

  // RT160-14: Guard every SDK threshold option with Number.isFinite and statutory bounds matching CLI!
  const clampOpt = (v: number | undefined, def: number, min: number, max: number): number =>
    v !== undefined && Number.isFinite(v) ? Math.min(max, Math.max(min, v)) : def;
  const hasExplicitMateriality = options.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0;
  const materiality = hasExplicitMateriality ? options.materiality! : 1_000;
  const minBackingRatioPct = clampOpt(options.minBackingRatioPct, 100, 100, 150);
  const minHqlaPct = clampOpt(options.minHqlaPct, 80, 50, 100);
  const maxRiskAssetPct = clampOpt(options.maxRiskAssetPct, 5, 0, 20);
  const maxWamDays = clampOpt(options.maxWamDays, 93, 1, 93);
  const maxSingleBankPct = clampOpt(options.maxSingleBankPct, 25, 5, 50);
  const minSameDayPct = clampOpt(options.minSameDayPct, 15, 5, 100);
  const maxAttestAgeDays = clampOpt(options.maxAttestAgeDays, 31, 1, 90);

  const warnings: string[] = [];
  const checks: DigitalReserveCheck[] = [];
  const extracted = new Map<PorLabelRule["key"], ExtractedPorMetric>();
  const custodians: DigitalReserveCustodianRow[] = [];
  const errorRefs: DigitalReserveCellRef[] = [];

  let detectedCurrency: string | undefined = options.currency;
  const sheetChecks = workbook.sheets.map((sh) => ({ sh, res: isDigitalReserveRelevantSheet(sh) }));
  const primaryRelevant = sheetChecks.filter((x) => x.res.relevant).map((x) => x.sh);
  const workbookHasExplicitPor = sheetChecks.some((x) => x.res.explicitPor);
  const relevantSet = new Set(primaryRelevant);
  const relevantSheets = [...primaryRelevant];
  if (primaryRelevant.length > 0) {
    for (const sh of workbook.sheets) {
      if (relevantSet.has(sh)) continue;
      const sibName = /(?:^|[\s_-])(?:custodian|custodians|custody|holdings|reserve[\s_-]*schedule|bank[\s_-]*accounts|treasury[\s_-]*schedule)(?=$|[\s_-])/i.test(
        sh.name,
      );
      let hasCustHeader = false;
      for (const c of sh.cells.values()) {
        const v = c.evaluatedValue ?? c.cachedValue;
        if (typeof v === "string" && /custodian|reserve\s+balance|encumbered|rehypothecat/i.test(v)) {
          hasCustHeader = true;
          break;
        }
      }
      if (sibName || hasCustHeader) {
        relevantSheets.push(sh);
        relevantSet.add(sh);
      }
    }
  }
  const tableCounter = { next: 0 };

  for (const sheet of relevantSheets) {
    const sheetScale = detectSheetScaleFactor(sheet);
    const rowsByNum = new Map<number, XlsxCellModel[]>();
    const sheetHasPorContext = primaryRelevant.length > 0;

    for (const c of sheet.cells.values()) {
      if (cellHasError(c)) {
        errorRefs.push({ sheet: sheet.name, address: c.address, label: String(c.evaluatedValue ?? c.cachedValue ?? "#ERR"), sourceKind });
      }
      const v = c.evaluatedValue ?? c.cachedValue;
      if (typeof v === "string" && !detectedCurrency) {
        const d = detectCurrencyFromText(v);
        if (d) detectedCurrency = d;
      }
      const r = getCellRow(c.address);
      const list = rowsByNum.get(r) ?? [];
      list.push(c);
      rowsByNum.set(r, list);
    }

    const parsedSchedule = parseCustodianSchedule(sheet, sourceKind, tableCounter, sheetHasPorContext);
    custodians.push(...parsedSchedule);

    for (const [, rowCells] of rowsByNum) {
      rowCells.sort((a, b) => getCellColumn(a.address) - getCellColumn(b.address));
      let labelCell: XlsxCellModel | undefined;
      let labelText = "";
      for (const c of rowCells) {
        const v = c.evaluatedValue ?? c.cachedValue;
        if (typeof v === "string" && v.trim().length > 1 && /[A-Za-z]/.test(v) && !/^[-+]?[\d,.\s$€£¥₹%]+$/.test(v.trim())) {
          labelCell = c;
          labelText = v.trim();
          break;
        }
      }
      if (!labelCell || !labelText) continue;
      const labelCol = getCellColumn(labelCell.address);

      let valCell: XlsxCellModel | undefined;
      let parsedNum: ParsedPorNum | undefined;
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

      for (const rule of DIGITAL_RESERVE_LABEL_RULES) {
        if (extracted.has(rule.key)) continue;
        if (!rule.pattern.test(labelText)) continue;
        if (rule.exclude && rule.exclude.test(labelText)) continue;

        let val = parsedNum.value;
        if (rule.kind === "MONEY") {
          val = parsedNum.value * detectLabelUnitScale(labelText, sheetScale, valCell, parsedNum.inlineScaled);
        } else if (rule.kind === "PCT") {
          val = normalizePct(parsedNum.value, valCell, parsedNum, rule.key);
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

  const currency = detectedCurrency ?? "USD";
  const getM = (k: PorLabelRule["key"]) => extracted.get(k);

  // RT160-03: Require unmistakable PoR/Stablecoin anchors (NEVER generic Total Reserves / HQLA / WAM / Custodians alone!)
  const hasPorSpecific =
    workbookHasExplicitPor ||
    extracted.has("circulatingTokenLiabilities") ||
    extracted.has("merkleVerifiedLiabilities") ||
    extracted.has("reserveBackingRatioPct");

  const hasEnoughSignals = extracted.size >= 3 || (workbookHasExplicitPor && custodians.length > 0);

  if (!hasPorSpecific || !hasEnoughSignals) {
    return {
      version: CROSSFOOT_VERSION,
      sourceName: workbook.fileName,
      sourceKind,
      evaluatedAtIso: new Date().toISOString(),
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: { currency, custodianCount: 0, porScore: 0, porGrade: "N/A" },
      checks: [],
      custodians: [],
      warnings: [
        "No Stablecoin / Crypto Exchange / Digital-Asset Custodian Proof-of-Reserves (PoR / 1:1 Reserve Backing / Merkle Liabilities) structure detected.",
      ],
    };
  }

  const pushCheck = (c: Omit<DigitalReserveCheck, "severity">) => {
    const severity: "GREEN" | "AMBER" | "RED" = c.status === "PASS" ? "GREEN" : c.status === "WARN" ? "AMBER" : "RED";
    checks.push({ ...c, severity });
  };

  const primarySheet = extracted.values().next().value?.sheet ?? relevantSheets[0]?.name ?? workbook.sheets[0]?.name ?? "Proof_of_Reserves";
  // RT160-04: Respect explicit materiality strictly (including materiality=0); cap default rounding tolerance tightly so $100M shortfalls NEVER pass!
  const moneyTol = (refAmt: number) =>
    hasExplicitMateriality ? materiality : Math.max(1_000, Math.min(250_000, Math.abs(refAmt) * 0.0001));
  const merkleTol = () => (hasExplicitMateriality ? materiality : 1_000);

  // 0. Fail-closed formula integrity gate
  if (errorRefs.length > 0) {
    pushCheck({
      id: "POR-FORMULA-ERRORS",
      kind: "POR_FORMULA_INTEGRITY",
      sheetName: errorRefs[0]!.sheet,
      category: "Formula Integrity",
      title: "Zero Formula Error Cells on Proof-of-Reserves Sheets",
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

  const tbillsRaw = getM("treasuryBillsAndRepo");
  const repoOnly = getM("overnightTreasuryRepo");
  // RT160-12: Aggregate split T-Bills + Overnight Treasury Repo rows seamlessly!
  const tbills: ExtractedPorMetric | undefined =
    tbillsRaw && repoOnly
      ? { value: tbillsRaw.value + repoOnly.value, ref: tbillsRaw.ref, sheet: tbillsRaw.sheet }
      : (tbillsRaw ?? repoOnly);
  const cash = getM("cashAndBankDeposits");
  const mmf = getM("moneyMarketFunds");
  const riskAssets = getM("otherRiskAssets");
  const totRes = getM("totalReserveAssets");
  const liab = getM("circulatingTokenLiabilities");
  const merkleLiab = getM("merkleVerifiedLiabilities");
  const netExcess = getM("netExcessReserves");
  const backRatio = getM("reserveBackingRatioPct");
  const hqlaPct = getM("hqlaSharePct");
  const riskPct = getM("riskAssetSharePct");
  const sameDayPct = getM("sameDayLiquidityPct");
  const wamDays = getM("reserveWamDays");
  const yieldPct = getM("weightedAvgYieldPct");
  const yieldInc = getM("annualReserveYieldIncome");
  const bankConcPct = getM("singleBankConcentrationPct");
  const encPct = getM("encumberedReservePct");
  const attestDays = getM("attestationAgeDays");

  // 1. Reserve Composition Sum Proof (T-Bills + Repo + Cash + MMF + Other Risk = Total Reserve Assets)
  const compList = [tbillsRaw, repoOnly, cash, mmf, riskAssets].filter((x): x is ExtractedPorMetric => Boolean(x));
  if (totRes && totRes.value <= 0) {
    pushCheck({
      id: "POR-TOTAL-RESERVES-POS",
      kind: "POR_RESERVE_SOLVENCY",
      sheetName: totRes.sheet,
      category: "1:1 Reserve Backing & Solvency",
      title: "Total Reserve Assets Positivity Gate",
      expectedValue: 1,
      actualValue: totRes.value,
      variance: totRes.value,
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `Reported Total Reserve Assets (${formatDigitalReserveMoney(totRes.value, currency)}) must be strictly positive.`,
      refs: [totRes.ref],
    });
  }
  if (liab && liab.value <= 0) {
    pushCheck({
      id: "POR-LIABILITIES-POS",
      kind: "POR_RESERVE_SOLVENCY",
      sheetName: liab.sheet,
      category: "1:1 Reserve Backing & Solvency",
      title: "Circulating Token Liabilities Positivity Gate",
      expectedValue: 1,
      actualValue: liab.value,
      variance: liab.value,
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `Reported Circulating Token Liabilities (${formatDigitalReserveMoney(liab.value, currency)}) must be strictly positive.`,
      refs: [liab.ref],
    });
  }

  // RT160-06: Run composition proof whenever >= 1 reserve bucket is disclosed alongside Total Reserves!
  const sumComp = compList.reduce((s, c) => s + c.value, 0);
  if (totRes && compList.length >= 1) {
    const allNonNeg = compList.every((c) => c.value >= 0);
    const diff = totRes.value - sumComp;
    pushCheck({
      id: "POR-RESERVE-SUM-PROOF",
      kind: "POR_RESERVE_SOLVENCY",
      sheetName: totRes.sheet,
      category: "1:1 Reserve Backing & Solvency",
      title: "Total Reserve Assets Composition Proof (T-Bills + Cash + MMF + Other)",
      expectedValue: sumComp,
      actualValue: totRes.value,
      variance: diff,
      unit: "MONEY",
      currency,
      status: allNonNeg && Math.abs(diff) <= moneyTol(totRes.value) && totRes.value > 0 ? "PASS" : "FAIL",
      detail: `Sum of Reserve Buckets (${formatDigitalReserveMoney(sumComp, currency)}) vs Reported Total Reserves (${formatDigitalReserveMoney(totRes.value, currency)}).`,
      refs: [...compList.map((c) => c.ref), totRes.ref],
    });
  }

  // 2. Net Excess Reserves Proof (Total Reserve Assets - Circulating Token Liabilities)
  if (totRes && liab && netExcess) {
    const expExcess = totRes.value - liab.value;
    const diff = netExcess.value - expExcess;
    pushCheck({
      id: "POR-EXCESS-RESERVES-PROOF",
      kind: "POR_RESERVE_SOLVENCY",
      sheetName: netExcess.sheet,
      category: "1:1 Reserve Backing & Solvency",
      title: "Net Excess Reserves Proof (Total Reserves − Token Liabilities)",
      expectedValue: expExcess,
      actualValue: netExcess.value,
      variance: diff,
      unit: "MONEY",
      currency,
      status: Math.abs(diff) <= moneyTol(totRes.value) && expExcess >= -moneyTol(totRes.value) ? "PASS" : "FAIL",
      detail: `${formatDigitalReserveMoney(totRes.value, currency)} − ${formatDigitalReserveMoney(liab.value, currency)} = ${formatDigitalReserveMoney(expExcess, currency)} vs Reported ${formatDigitalReserveMoney(netExcess.value, currency)}.`,
      refs: [totRes.ref, liab.ref, netExcess.ref],
    });
  }

  // 3. 1:1 Reserve Backing Ratio Proof & Statutory Solvency Gate (RT160-05: fail when liab <= 0 or totRes <= 0!)
  let impliedBackRatio: number | undefined;
  const invalidBackingDenom = (liab !== undefined && liab.value <= 0) || (totRes !== undefined && totRes.value <= 0);
  if (totRes && liab && liab.value > 0) {
    impliedBackRatio = (totRes.value / liab.value) * 100;
    if (backRatio) {
      const diff = backRatio.value - impliedBackRatio;
      pushCheck({
        id: "POR-BACKING-RATIO-PROOF",
        kind: "POR_RESERVE_SOLVENCY",
        sheetName: backRatio.sheet,
        category: "1:1 Reserve Backing & Solvency",
        title: "Reserve Backing Ratio Proof (Total Reserves / Circulating Liabilities)",
        expectedValue: impliedBackRatio,
        actualValue: backRatio.value,
        variance: diff,
        unit: "PCT",
        currency,
        status: Math.abs(diff) <= 0.15 && totRes.value > 0 ? "PASS" : "FAIL",
        detail: `${formatDigitalReserveMoney(totRes.value, currency)} / ${formatDigitalReserveMoney(liab.value, currency)} = ${impliedBackRatio.toFixed(2)}% vs Reported ${backRatio.value.toFixed(2)}%.`,
        refs: [totRes.ref, liab.ref, backRatio.ref],
      });
    }
  }
  const worstCaseBackRatio =
    backRatio !== undefined && impliedBackRatio !== undefined
      ? Math.min(backRatio.value, impliedBackRatio)
      : (backRatio?.value ?? impliedBackRatio);
  if (worstCaseBackRatio !== undefined || invalidBackingDenom) {
    const status: DigitalReserveCheckStatus =
      invalidBackingDenom || worstCaseBackRatio === undefined || worstCaseBackRatio < minBackingRatioPct
        ? "FAIL"
        : worstCaseBackRatio < minBackingRatioPct + 0.5
          ? "WARN"
          : "PASS";
    pushCheck({
      id: "POR-BACKING-SOLVENCY-GATE",
      kind: "POR_RESERVE_SOLVENCY",
      sheetName: (backRatio ?? totRes ?? liab)?.sheet ?? primarySheet,
      category: "1:1 Reserve Backing & Solvency",
      title: `GENIUS Act / MiCA 1:1 Reserve Backing Gate (>= ${minBackingRatioPct.toFixed(2)}%)`,
      expectedValue: minBackingRatioPct,
      actualValue: invalidBackingDenom ? undefined : worstCaseBackRatio,
      variance: invalidBackingDenom || worstCaseBackRatio === undefined ? undefined : worstCaseBackRatio - minBackingRatioPct,
      unit: "PCT",
      currency,
      status,
      detail: invalidBackingDenom
        ? "Cannot confirm 1:1 reserve backing with non-positive reserves or token liabilities."
        : `Reserve Backing Ratio ${worstCaseBackRatio!.toFixed(2)}% (conservative) vs statutory minimum ${minBackingRatioPct.toFixed(2)}%.`,
      refs: [...(backRatio ? [backRatio.ref] : []), ...(totRes ? [totRes.ref] : []), ...(liab ? [liab.ref] : [])],
    });
  }

  // 4. HQLA Share Proof & Floor + Risk Asset Share Proof & Cap (RT160-05 & RT160-06!)
  const invalidTotRes = totRes !== undefined && totRes.value <= 0;
  let impliedHqlaPct: number | undefined;
  if (totRes && totRes.value > 0 && (tbills || cash)) {
    const hqlaAmt = (tbills?.value ?? 0) + (cash?.value ?? 0);
    impliedHqlaPct = (hqlaAmt / totRes.value) * 100;
    if (hqlaPct) {
      const diff = hqlaPct.value - impliedHqlaPct;
      pushCheck({
        id: "POR-HQLA-SHARE-PROOF",
        kind: "POR_RESERVE_SOLVENCY",
        sheetName: hqlaPct.sheet,
        category: "1:1 Reserve Backing & Solvency",
        title: "HQLA Composition Proof ((T-Bills/Repo + Cash) / Total Reserves)",
        expectedValue: impliedHqlaPct,
        actualValue: hqlaPct.value,
        variance: diff,
        unit: "PCT",
        currency,
        status: Math.abs(diff) <= 0.25 && (tbills?.value ?? 0) >= 0 && (cash?.value ?? 0) >= 0 ? "PASS" : "FAIL",
        detail: `HQLA (${formatDigitalReserveMoney(hqlaAmt, currency)}) / Total Reserves (${formatDigitalReserveMoney(totRes.value, currency)}) = ${impliedHqlaPct.toFixed(2)}% vs Reported ${hqlaPct.value.toFixed(2)}%.`,
        refs: [...(tbillsRaw ? [tbillsRaw.ref] : []), ...(repoOnly ? [repoOnly.ref] : []), ...(cash ? [cash.ref] : []), totRes.ref, hqlaPct.ref],
      });
    }
  }
  const worstCaseHqla =
    hqlaPct !== undefined && impliedHqlaPct !== undefined ? Math.min(hqlaPct.value, impliedHqlaPct) : (hqlaPct?.value ?? impliedHqlaPct);
  if (worstCaseHqla !== undefined) {
    const status: DigitalReserveCheckStatus =
      invalidTotRes || worstCaseHqla < 0 || worstCaseHqla > 100 || worstCaseHqla < minHqlaPct
        ? "FAIL"
        : worstCaseHqla < Math.min(100, minHqlaPct + 10)
          ? "WARN"
          : "PASS";
    pushCheck({
      id: "POR-HQLA-FLOOR-GATE",
      kind: "POR_RESERVE_SOLVENCY",
      sheetName: (hqlaPct ?? tbills ?? cash)?.sheet ?? primarySheet,
      category: "1:1 Reserve Backing & Solvency",
      title: `High-Quality Liquid Asset (HQLA) Floor (>= ${minHqlaPct.toFixed(1)}%)`,
      expectedValue: minHqlaPct,
      actualValue: worstCaseHqla,
      variance: worstCaseHqla - minHqlaPct,
      unit: "PCT",
      currency,
      status,
      detail: invalidTotRes
        ? "Cannot verify HQLA Share against non-positive Total Reserve Assets."
        : `HQLA Share ${worstCaseHqla.toFixed(2)}% vs floor ${minHqlaPct.toFixed(1)}% (valid [0%, 100%]).`,
      refs: [...(hqlaPct ? [hqlaPct.ref] : []), ...(tbillsRaw ? [tbillsRaw.ref] : []), ...(cash ? [cash.ref] : []), ...(totRes ? [totRes.ref] : [])],
    });
  }

  let impliedRiskPct: number | undefined;
  if (totRes && totRes.value > 0) {
    if (riskAssets) {
      impliedRiskPct = (riskAssets.value / totRes.value) * 100;
    } else if (compList.length >= 1) {
      // RT160-06: Unexplained reserve residual when otherRiskAssets is omitted acts as conservative lower bound on non-HQLA/unclassified assets!
      const unexplained = totRes.value - sumComp;
      if (unexplained > moneyTol(totRes.value)) {
        impliedRiskPct = (unexplained / totRes.value) * 100;
      }
    }
    if (impliedRiskPct !== undefined && riskPct) {
      const diff = riskPct.value - impliedRiskPct;
      pushCheck({
        id: "POR-RISK-ASSET-PROOF",
        kind: "POR_RESERVE_SOLVENCY",
        sheetName: riskPct.sheet,
        category: "1:1 Reserve Backing & Solvency",
        title: "Non-HQLA / Risk Asset Share Proof (Other/Unclassified Risk Assets / Total Reserves)",
        expectedValue: impliedRiskPct,
        actualValue: riskPct.value,
        variance: diff,
        unit: "PCT",
        currency,
        status: Math.abs(diff) <= 0.25 && (riskAssets?.value ?? 0) >= 0 ? "PASS" : "FAIL",
        detail: `Implied Non-HQLA/Unclassified Share (${impliedRiskPct.toFixed(2)}%) vs Reported ${riskPct.value.toFixed(2)}%.`,
        refs: [...(riskAssets ? [riskAssets.ref] : []), totRes.ref, riskPct.ref],
      });
    }
  }
  const worstCaseRisk =
    riskPct !== undefined && impliedRiskPct !== undefined ? Math.max(riskPct.value, impliedRiskPct) : (riskPct?.value ?? impliedRiskPct);
  if (worstCaseRisk !== undefined) {
    const status: DigitalReserveCheckStatus =
      invalidTotRes || worstCaseRisk < 0 || worstCaseRisk > 100 || worstCaseRisk > maxRiskAssetPct
        ? "FAIL"
        : worstCaseRisk > maxRiskAssetPct * 0.5
          ? "WARN"
          : "PASS";
    pushCheck({
      id: "POR-RISK-ASSET-CAP",
      kind: "POR_RESERVE_SOLVENCY",
      sheetName: (riskPct ?? riskAssets ?? totRes)?.sheet ?? primarySheet,
      category: "1:1 Reserve Backing & Solvency",
      title: `Non-HQLA / Risk Asset Cap (<= ${maxRiskAssetPct.toFixed(1)}%)`,
      expectedValue: maxRiskAssetPct,
      actualValue: worstCaseRisk,
      variance: worstCaseRisk - maxRiskAssetPct,
      unit: "PCT",
      currency,
      status,
      detail: invalidTotRes
        ? "Cannot verify Non-HQLA Risk Asset Cap against non-positive Total Reserve Assets."
        : `Non-HQLA / Risk Assets ${worstCaseRisk.toFixed(2)}% (conservative) vs statutory cap ${maxRiskAssetPct.toFixed(1)}%.`,
      refs: [...(riskPct ? [riskPct.ref] : []), ...(riskAssets ? [riskAssets.ref] : []), ...(totRes ? [totRes.ref] : [])],
    });
  }

  // Pre-compute primary custodian schedule totals, max bank concentration & weighted WAM (RT160-02!)
  const primaryCustodians = custodians.filter((c) => c.tableIdx === 0);
  let schedRes = 0;
  let hasSchedRes = false;
  let schedWamWeightedNum = 0;
  let schedWamWeightDen = 0;
  const custTotalsByName = new Map<string, { name: string; total: number; ref?: DigitalReserveCellRef }>();
  for (const row of primaryCustodians) {
    if (row.reserveBalance !== undefined && row.reserveBalance > 0) {
      schedRes += row.reserveBalance;
      hasSchedRes = true;
      const k = row.custodianName.trim().toLowerCase().replace(/\s+/g, " ");
      const cur = custTotalsByName.get(k) ?? { name: row.custodianName, total: 0, ref: row.refs.reserveBalance };
      cur.total += row.reserveBalance;
      custTotalsByName.set(k, cur);
      if (row.wamDays !== undefined && Number.isFinite(row.wamDays)) {
        schedWamWeightedNum += row.reserveBalance * row.wamDays;
        schedWamWeightDen += row.reserveBalance;
      }
    }
  }
  const schedWeightedWam = schedWamWeightDen > 0 ? schedWamWeightedNum / schedWamWeightDen : undefined;
  let impliedMaxBankPct: number | undefined;
  let topBankEntry: { name: string; total: number; ref?: DigitalReserveCellRef } | undefined;
  const concDenom = totRes && totRes.value > 0 ? totRes.value : hasSchedRes && schedRes > 0 ? schedRes : undefined;
  if (concDenom && custTotalsByName.size > 0) {
    for (const entry of custTotalsByName.values()) {
      const pct = (entry.total / concDenom) * 100;
      if (impliedMaxBankPct === undefined || pct > impliedMaxBankPct) {
        impliedMaxBankPct = pct;
        topBankEntry = entry;
      }
    }
  }

  // 5. Duration WAM, Yield Proof/Sanity, Same-Day Liquidity & Single Bank Concentration (RT160-02 & RT160-11!)
  if (wamDays && schedWeightedWam !== undefined) {
    const diff = wamDays.value - schedWeightedWam;
    if (Math.abs(diff) > 5.0) {
      pushCheck({
        id: "POR-SCHED-WAM-PROOF",
        kind: "POR_LIQUIDITY_CONCENTRATION",
        sheetName: wamDays.sheet,
        category: "Liquidity, Duration & Bank Concentration",
        title: "Headline Reserve WAM vs Balance-Weighted Custodian Schedule WAM",
        expectedValue: schedWeightedWam,
        actualValue: wamDays.value,
        variance: diff,
        unit: "DAYS",
        currency,
        status: "FAIL",
        detail: `Schedule balance-weighted WAM (${schedWeightedWam.toFixed(1)}d) disagrees with Headline WAM (${wamDays.value.toFixed(1)}d).`,
        refs: [wamDays.ref],
      });
    }
  }
  const worstCaseWam =
    wamDays !== undefined && schedWeightedWam !== undefined
      ? Math.max(wamDays.value, schedWeightedWam)
      : (wamDays?.value ?? schedWeightedWam);
  if (worstCaseWam !== undefined) {
    const status: DigitalReserveCheckStatus =
      worstCaseWam < 0 || (wamDays !== undefined && wamDays.value < 0) || worstCaseWam > maxWamDays
        ? "FAIL"
        : worstCaseWam > Math.min(60, maxWamDays)
          ? "WARN"
          : "PASS";
    pushCheck({
      id: "POR-WAM-MATURITY-CAP",
      kind: "POR_LIQUIDITY_CONCENTRATION",
      sheetName: wamDays?.sheet ?? primarySheet,
      category: "Liquidity, Duration & Bank Concentration",
      title: `GENIUS Act / Rule 2a-7 Reserve WAM Cap (<= ${maxWamDays} days)`,
      expectedValue: maxWamDays,
      actualValue: worstCaseWam,
      variance: worstCaseWam - maxWamDays,
      unit: "DAYS",
      currency,
      status,
      detail: `Reserve portfolio WAM ${worstCaseWam.toFixed(1)} days (conservative) vs cap ${maxWamDays} days.`,
      refs: wamDays ? [wamDays.ref] : [],
    });
  }

  if (totRes && totRes.value > 0 && yieldPct && yieldInc) {
    const expInc = totRes.value * (yieldPct.value / 100);
    const diff = yieldInc.value - expInc;
    pushCheck({
      id: "POR-YIELD-INCOME-PROOF",
      kind: "POR_LIQUIDITY_CONCENTRATION",
      sheetName: yieldInc.sheet,
      category: "Liquidity, Duration & Bank Concentration",
      title: "Annualized Reserve Yield Income Proof (Total Reserves × Weighted Avg Yield)",
      expectedValue: expInc,
      actualValue: yieldInc.value,
      variance: diff,
      unit: "MONEY",
      currency,
      status: Math.abs(diff) <= moneyTol(expInc) && yieldPct.value >= 0 && yieldPct.value <= 25 && yieldInc.value >= 0 ? "PASS" : "FAIL",
      detail: `${formatDigitalReserveMoney(totRes.value, currency)} × ${yieldPct.value.toFixed(2)}% = ${formatDigitalReserveMoney(expInc, currency)} vs Reported ${formatDigitalReserveMoney(yieldInc.value, currency)}.`,
      refs: [totRes.ref, yieldPct.ref, yieldInc.ref],
    });
  } else if (yieldPct && (yieldPct.value < 0 || yieldPct.value > 25)) {
    // RT160-11: Standalone yield rate sanity gate when yieldInc is omitted
    pushCheck({
      id: "POR-YIELD-SANITY",
      kind: "POR_LIQUIDITY_CONCENTRATION",
      sheetName: yieldPct.sheet,
      category: "Liquidity, Duration & Bank Concentration",
      title: "Weighted Average Reserve Yield Bounds [0%, 25%]",
      expectedValue: 5,
      actualValue: yieldPct.value,
      variance: yieldPct.value,
      unit: "PCT",
      currency,
      status: "FAIL",
      detail: `Reported reserve yield (${yieldPct.value.toFixed(2)}%) outside [0%, 25%] institutional T-Bill/cash bounds.`,
      refs: [yieldPct.ref],
    });
  } else if (yieldInc && (yieldInc.value < 0 || (totRes && totRes.value > 0 && yieldInc.value > totRes.value * 0.25))) {
    // RT160-11: Standalone yield income sanity gate when yieldPct is omitted
    pushCheck({
      id: "POR-YIELD-SANITY",
      kind: "POR_LIQUIDITY_CONCENTRATION",
      sheetName: yieldInc.sheet,
      category: "Liquidity, Duration & Bank Concentration",
      title: "Annualized Reserve Yield Income Sanity Gate",
      expectedValue: 0,
      actualValue: yieldInc.value,
      variance: yieldInc.value,
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `Reported reserve yield income (${formatDigitalReserveMoney(yieldInc.value, currency)}) is negative or implies >25% yield.`,
      refs: [yieldInc.ref],
    });
  }

  if (sameDayPct) {
    const status: DigitalReserveCheckStatus =
      sameDayPct.value < 0 || sameDayPct.value > 100 || sameDayPct.value < minSameDayPct
        ? "FAIL"
        : sameDayPct.value < minSameDayPct + 10
          ? "WARN"
          : "PASS";
    pushCheck({
      id: "POR-SAMEDAY-LIQUIDITY-FLOOR",
      kind: "POR_LIQUIDITY_CONCENTRATION",
      sheetName: sameDayPct.sheet,
      category: "Liquidity, Duration & Bank Concentration",
      title: `Same-Day / T+0 Liquid Cash & Overnight Repo Floor (>= ${minSameDayPct.toFixed(1)}%)`,
      expectedValue: minSameDayPct,
      actualValue: sameDayPct.value,
      variance: sameDayPct.value - minSameDayPct,
      unit: "PCT",
      currency,
      status,
      detail: `Same-day liquid coverage ${sameDayPct.value.toFixed(2)}% vs minimum ${minSameDayPct.toFixed(1)}%.`,
      refs: [sameDayPct.ref],
    });
  }

  // RT160-02: Reconcile single-bank concentration against cash/bank deposit custodian exposures (note: T-Bill/MMF custody is bankruptcy-remote; check cash/bank deposit rows AND overall schedule if all rows are bank deposits!)
  let impliedMaxCashBankPct: number | undefined;
  let topCashBankEntry: { name: string; total: number; ref?: DigitalReserveCellRef } | undefined;
  if (concDenom && primaryCustodians.length > 0) {
    const bankDepositsByName = new Map<string, { name: string; total: number; ref?: DigitalReserveCellRef }>();
    for (const row of primaryCustodians) {
      if (row.reserveBalance === undefined || row.reserveBalance <= 0) continue;
      // Treat rows explicitly marked as Cash/Deposit OR rows with no assetType / non-Treasury-custody as bank counterparty exposure
      const isBankruptRemoteCustody =
        row.assetType !== undefined && /t-?bill|treasury|2a-?7|mmf|money\s+market|govt|government|repo/i.test(row.assetType);
      if (isBankruptRemoteCustody) continue;
      const k = row.custodianName.trim().toLowerCase().replace(/\s+/g, " ");
      const cur = bankDepositsByName.get(k) ?? { name: row.custodianName, total: 0, ref: row.refs.reserveBalance };
      cur.total += row.reserveBalance;
      bankDepositsByName.set(k, cur);
    }
    for (const entry of bankDepositsByName.values()) {
      const pct = (entry.total / concDenom) * 100;
      if (impliedMaxCashBankPct === undefined || pct > impliedMaxCashBankPct) {
        impliedMaxCashBankPct = pct;
        topCashBankEntry = entry;
      }
    }
  }
  if (bankConcPct && impliedMaxCashBankPct !== undefined && impliedMaxCashBankPct - bankConcPct.value > 0.5) {
    pushCheck({
      id: "POR-SCHED-BANK-CONC-PROOF",
      kind: "POR_LIQUIDITY_CONCENTRATION",
      sheetName: bankConcPct.sheet,
      category: "Liquidity, Duration & Bank Concentration",
      title: "Headline Single Bank Concentration vs Custodian Cash Exposure",
      expectedValue: impliedMaxCashBankPct,
      actualValue: bankConcPct.value,
      variance: bankConcPct.value - impliedMaxCashBankPct,
      unit: "PCT",
      currency,
      status: "FAIL",
      detail: `Custodian "${topCashBankEntry!.name}" holds ${impliedMaxCashBankPct.toFixed(2)}% in bank deposits, exceeding reported Top Single Bank Concentration (${bankConcPct.value.toFixed(2)}%).`,
      refs: [bankConcPct.ref, ...(topCashBankEntry?.ref ? [topCashBankEntry.ref] : [])],
    });
  }
  const worstCaseBankConc =
    bankConcPct !== undefined && impliedMaxCashBankPct !== undefined
      ? Math.max(bankConcPct.value, impliedMaxCashBankPct)
      : (bankConcPct?.value ?? impliedMaxCashBankPct);
  if (worstCaseBankConc !== undefined) {
    const status: DigitalReserveCheckStatus =
      worstCaseBankConc < 0 || worstCaseBankConc > 100 || worstCaseBankConc > maxSingleBankPct
        ? "FAIL"
        : worstCaseBankConc > Math.max(0, maxSingleBankPct - 5)
          ? "WARN"
          : "PASS";
    pushCheck({
      id: "POR-SINGLE-BANK-CAP",
      kind: "POR_LIQUIDITY_CONCENTRATION",
      sheetName: bankConcPct?.sheet ?? primarySheet,
      category: "Liquidity, Duration & Bank Concentration",
      title: `Single Bank / Custodian Concentration Cap (<= ${maxSingleBankPct.toFixed(1)}%)`,
      expectedValue: maxSingleBankPct,
      actualValue: worstCaseBankConc,
      variance: worstCaseBankConc - maxSingleBankPct,
      unit: "PCT",
      currency,
      status,
      detail: `Top single bank exposure ${worstCaseBankConc.toFixed(2)}% (conservative) vs cap ${maxSingleBankPct.toFixed(1)}%.`,
      refs: [...(bankConcPct ? [bankConcPct.ref] : []), ...(topCashBankEntry?.ref ? [topCashBankEntry.ref] : [])],
    });
  }

  // 6. Custody Non-Rehypothecation, Merkle Liability Tie-Out & Attestation Freshness
  if (encPct) {
    pushCheck({
      id: "POR-ZERO-REHYPOTHECATION",
      kind: "POR_CUSTODY_MERKLE",
      sheetName: encPct.sheet,
      category: "Custody Segregation & Merkle Proof",
      title: "Strict Zero Rehypothecation / Unencumbered Reserves (== 0.00%)",
      expectedValue: 0,
      actualValue: encPct.value,
      variance: encPct.value,
      unit: "PCT",
      currency,
      status: encPct.value === 0 ? "PASS" : "FAIL",
      detail:
        encPct.value === 0
          ? "0.00% of reserve assets are rehypothecated or encumbered."
          : `VIOLATION: ${encPct.value.toFixed(2)}% of reserve assets are rehypothecated / encumbered.`,
      refs: [encPct.ref],
    });
  }

  if (merkleLiab && liab) {
    const diff = merkleLiab.value - liab.value;
    pushCheck({
      id: "POR-MERKLE-LIABILITY-TIEOUT",
      kind: "POR_CUSTODY_MERKLE",
      sheetName: merkleLiab.sheet,
      category: "Custody Segregation & Merkle Proof",
      title: "Merkle Verified Liabilities vs Circulating Token Liabilities",
      expectedValue: liab.value,
      actualValue: merkleLiab.value,
      variance: diff,
      unit: "MONEY",
      currency,
      status: Math.abs(diff) <= merkleTol() && merkleLiab.value > 0 && liab.value > 0 ? "PASS" : "FAIL",
      detail: `Merkle Tree Verified (${formatDigitalReserveMoney(merkleLiab.value, currency)}) vs Reported Circulating (${formatDigitalReserveMoney(liab.value, currency)}).`,
      refs: [merkleLiab.ref, liab.ref],
    });
  }

  if (attestDays) {
    const status: DigitalReserveCheckStatus =
      attestDays.value < 0 || attestDays.value > maxAttestAgeDays ? "FAIL" : attestDays.value > 21 ? "WARN" : "PASS";
    pushCheck({
      id: "POR-ATTESTATION-FRESHNESS",
      kind: "POR_CUSTODY_MERKLE",
      sheetName: attestDays.sheet,
      category: "Custody Segregation & Merkle Proof",
      title: `Independent CPA Attestation Freshness (<= ${maxAttestAgeDays} days)`,
      expectedValue: maxAttestAgeDays,
      actualValue: attestDays.value,
      variance: attestDays.value - maxAttestAgeDays,
      unit: "DAYS",
      currency,
      status,
      detail: `Last PoR attestation age is ${attestDays.value.toFixed(0)} days vs ${maxAttestAgeDays}-day monthly statutory cadence.`,
      refs: [attestDays.ref],
    });
  }

  // 7. Custodian Schedule Proofs (RT160-02: row share % proof, share sum 100%, row WAM <= maxWamDays, dup check & reconciliation!)
  const seenCustByTable = new Map<number, Map<string, DigitalReserveCustodianRow>>();
  let primaryShareSum = 0;
  let primaryShareCount = 0;

  for (let idx = 0; idx < custodians.length; idx++) {
    const row = custodians[idx]!;
    const rowSheet = row.refs.reserveBalance?.sheet ?? primarySheet;

    const normKey = `${row.custodianName.trim().toLowerCase().replace(/\s+/g, " ")}|${(row.assetType ?? "").trim().toLowerCase()}`;
    const seenMap = seenCustByTable.get(row.tableIdx) ?? new Map<string, DigitalReserveCustodianRow>();
    const prev = seenMap.get(normKey);
    if (prev) {
      pushCheck({
        id: `POR-SCHED-DUP-ROW-${idx + 1}`,
        kind: "POR_CUSTODIAN_SCHEDULE",
        sheetName: rowSheet,
        category: "Custodian Reserve Schedule",
        title: `${row.custodianName}: Duplicate Custodian Holding Row`,
        expectedValue: 1,
        actualValue: 2,
        variance: 1,
        unit: "COUNT",
        currency,
        status: "FAIL",
        detail: `Duplicate custodian holding "${row.custodianName}" on row ${row.row} (already listed on row ${prev.row}) risks reserve double-counting.`,
        refs: [prev.refs.reserveBalance, row.refs.reserveBalance].filter((x): x is DigitalReserveCellRef => Boolean(x)),
      });
    } else {
      seenMap.set(normKey, row);
      seenCustByTable.set(row.tableIdx, seenMap);
    }

    if (row.reserveBalance !== undefined && row.reserveBalance <= 0) {
      pushCheck({
        id: `POR-CUST-${idx + 1}-BAL`,
        kind: "POR_CUSTODIAN_SCHEDULE",
        sheetName: rowSheet,
        category: "Custodian Reserve Schedule",
        title: `${row.custodianName}: Positive Reserve Balance`,
        expectedValue: 1,
        actualValue: row.reserveBalance,
        variance: row.reserveBalance,
        unit: "MONEY",
        currency,
        status: "FAIL",
        detail: `${row.custodianName} reports non-positive balance (${formatDigitalReserveMoney(row.reserveBalance, currency)}).`,
        refs: row.refs.reserveBalance ? [row.refs.reserveBalance] : [],
      });
    }

    if (row.reserveSharePct !== undefined) {
      if (row.tableIdx === 0) {
        primaryShareSum += row.reserveSharePct;
        primaryShareCount++;
      }
      if (row.reserveSharePct < 0 || row.reserveSharePct > 100) {
        pushCheck({
          id: `POR-CUST-${idx + 1}-SHARE`,
          kind: "POR_CUSTODIAN_SCHEDULE",
          sheetName: rowSheet,
          category: "Custodian Reserve Schedule",
          title: `${row.custodianName}: Reserve Share Bounds [0%, 100%]`,
          expectedValue: 100,
          actualValue: row.reserveSharePct,
          variance: row.reserveSharePct,
          unit: "PCT",
          currency,
          status: "FAIL",
          detail: `${row.custodianName} reserve share (${row.reserveSharePct.toFixed(2)}%) out of [0%, 100%] bounds.`,
          refs: row.refs.reserveSharePct ? [row.refs.reserveSharePct] : [],
        });
      } else if (row.tableIdx === 0 && hasSchedRes && schedRes > 0 && row.reserveBalance !== undefined) {
        const expShare = (row.reserveBalance / schedRes) * 100;
        if (Math.abs(row.reserveSharePct - expShare) > 0.35) {
          pushCheck({
            id: `POR-CUST-${idx + 1}-SHARE-PROOF`,
            kind: "POR_CUSTODIAN_SCHEDULE",
            sheetName: rowSheet,
            category: "Custodian Reserve Schedule",
            title: `${row.custodianName}: Reserve Share (%) Proof (Balance / Schedule Total)`,
            expectedValue: expShare,
            actualValue: row.reserveSharePct,
            variance: row.reserveSharePct - expShare,
            unit: "PCT",
            currency,
            status: "FAIL",
            detail: `${row.custodianName} Balance (${formatDigitalReserveMoney(row.reserveBalance, currency)}) / Total (${formatDigitalReserveMoney(schedRes, currency)}) = ${expShare.toFixed(2)}% vs Reported ${row.reserveSharePct.toFixed(2)}%.`,
            refs: [row.refs.reserveBalance, row.refs.reserveSharePct].filter((x): x is DigitalReserveCellRef => Boolean(x)),
          });
        }
      }
    }

    if (row.wamDays !== undefined && (row.wamDays < 0 || row.wamDays > maxWamDays)) {
      pushCheck({
        id: `POR-CUST-${idx + 1}-WAM`,
        kind: "POR_CUSTODIAN_SCHEDULE",
        sheetName: rowSheet,
        category: "Custodian Reserve Schedule",
        title: `${row.custodianName}: Holding WAM Cap (<= ${maxWamDays} days)`,
        expectedValue: maxWamDays,
        actualValue: row.wamDays,
        variance: row.wamDays - maxWamDays,
        unit: "DAYS",
        currency,
        status: "FAIL",
        detail: `${row.custodianName} holding WAM (${row.wamDays.toFixed(0)} days) exceeds statutory ${maxWamDays}-day ceiling (or is negative).`,
        refs: row.refs.wamDays ? [row.refs.wamDays] : [],
      });
    }

    if (row.encumberedPct !== undefined && row.encumberedPct !== 0) {
      pushCheck({
        id: `POR-CUST-${idx + 1}-ENC`,
        kind: "POR_CUSTODIAN_SCHEDULE",
        sheetName: rowSheet,
        category: "Custodian Reserve Schedule",
        title: `${row.custodianName}: Zero Encumbered / Rehypothecated Share`,
        expectedValue: 0,
        actualValue: row.encumberedPct,
        variance: row.encumberedPct,
        unit: "PCT",
        currency,
        status: "FAIL",
        detail: `${row.custodianName} reports ${row.encumberedPct.toFixed(2)}% encumbered/rehypothecated reserves.`,
        refs: row.refs.encumberedPct ? [row.refs.encumberedPct] : [],
      });
    }
  }

  if (primaryCustodians.length > 0 && primaryShareCount === primaryCustodians.length && Math.abs(primaryShareSum - 100) > 0.75) {
    pushCheck({
      id: "POR-SCHED-SHARE-SUM",
      kind: "POR_CUSTODIAN_SCHEDULE",
      sheetName: primarySheet,
      category: "Custodian Reserve Schedule",
      title: "Custodian Schedule Reserve Shares Sum to 100.0%",
      expectedValue: 100,
      actualValue: primaryShareSum,
      variance: primaryShareSum - 100,
      unit: "PCT",
      currency,
      status: "FAIL",
      detail: `Primary custodian schedule shares sum to ${primaryShareSum.toFixed(2)}% (expected 100.00%).`,
      refs: [],
    });
  }

  if (primaryCustodians.length > 0 && hasSchedRes && totRes) {
    const diff = schedRes - totRes.value;
    pushCheck({
      id: "POR-SCHED-HEADLINE-RESERVES",
      kind: "POR_CUSTODIAN_SCHEDULE",
      sheetName: totRes.sheet,
      category: "Custodian Reserve Schedule",
      title: "Custodian Schedule Total vs Headline Total Reserve Assets",
      expectedValue: totRes.value,
      actualValue: schedRes,
      variance: diff,
      unit: "MONEY",
      currency,
      status: Math.abs(diff) <= moneyTol(totRes.value) ? "PASS" : "FAIL",
      detail: `Primary Custodian Schedule (${formatDigitalReserveMoney(schedRes, currency)}) vs Headline Reserves (${formatDigitalReserveMoney(totRes.value, currency)}).`,
      refs: [totRes.ref],
    });
  }

  if (hasSchedRes) {
    const totalsByTbl = new Map<number, number>();
    for (const c of custodians) {
      if (c.reserveBalance !== undefined) {
        totalsByTbl.set(c.tableIdx, (totalsByTbl.get(c.tableIdx) ?? 0) + c.reserveBalance);
      }
    }
    for (const [tblIdx, tblSum] of totalsByTbl.entries()) {
      if (tblIdx === 0) continue;
      if (Math.abs(tblSum - schedRes) > moneyTol(schedRes)) {
        pushCheck({
          id: `POR-SCHED-MULTI-TABLE-DIFF-${tblIdx + 1}`,
          kind: "POR_CUSTODIAN_SCHEDULE",
          sheetName: primarySheet,
          category: "Custodian Reserve Schedule",
          title: `Secondary Custodian Schedule #${tblIdx + 1} Disagrees with Primary Schedule`,
          expectedValue: schedRes,
          actualValue: tblSum,
          variance: tblSum - schedRes,
          unit: "MONEY",
          currency,
          status: "FAIL",
          detail: `Schedule #${tblIdx + 1} Total (${formatDigitalReserveMoney(tblSum, currency)}) disagrees with Primary Schedule (${formatDigitalReserveMoney(schedRes, currency)}).`,
          refs: [],
        });
      }
    }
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
      treasuryBillsAndRepo: tbills?.value,
      cashAndBankDeposits: cash?.value,
      moneyMarketFunds: mmf?.value,
      otherRiskAssets: riskAssets?.value,
      totalReserveAssets: totRes?.value,
      circulatingTokenLiabilities: liab?.value,
      merkleVerifiedLiabilities: merkleLiab?.value,
      netExcessReserves: netExcess?.value ?? (totRes && liab ? totRes.value - liab.value : undefined),
      reserveBackingRatioPct: worstCaseBackRatio,
      hqlaSharePct: worstCaseHqla,
      riskAssetSharePct: worstCaseRisk,
      sameDayLiquidityPct: sameDayPct?.value,
      reserveWamDays: wamDays?.value,
      weightedAvgYieldPct: yieldPct?.value,
      annualReserveYieldIncome: yieldInc?.value,
      singleBankConcentrationPct: bankConcPct?.value,
      encumberedReservePct: encPct?.value,
      attestationAgeDays: attestDays?.value,
      custodianCount: custodians.length,
      scheduleTotalReserves: hasSchedRes ? schedRes : undefined,
      porScore: checks.length > 0 ? score : 0,
      porGrade: checks.length > 0 ? computePorGrade(score) : "N/A",
    },
    checks,
    custodians,
    warnings,
  };
}

export function renderDigitalAssetReserveMarkdown(
  report: DigitalAssetReserveReport,
  engagement?: EngagementMetadata,
): string {
  const m = report.metrics;
  const lines: string[] = [
    "# Crossfoot Institutional Digital-Asset & Stablecoin Proof-of-Reserves (PoR) Audit Memo",
    "",
    `- **Engine Version:** v${escapeMd(report.version)}`,
    ...(engagement?.clientName ? [`- **Issuer / Custodian:** ${escapeMd(engagement.clientName)}`] : []),
    ...(engagement?.engagementPeriod ? [`- **Snapshot Date / Period:** ${escapeMd(engagement.engagementPeriod)}`] : []),
    ...(engagement?.preparedBy || engagement?.reviewer
      ? [`- **Sign-Off:** Prepared By ${escapeMd(engagement.preparedBy || "—")} · Reviewer ${escapeMd(engagement.reviewer || "—")}`]
      : []),
    `- **Source:** ${escapeMd(report.sourceName)}`,
    `- **Overall Verdict:** **${report.overallStatus}** — Proof-of-Reserves Integrity Score **${m.porScore}/100 (${m.porGrade})** (${report.passCount} Pass / ${report.warningCount} Watch / ${report.failCount} Fail)`,
    "",
    `## Key Reserve Backing, HQLA & Custody Metrics (${m.currency})`,
    "",
    "| Metric | Value |",
    "| --- | --- |",
    `| Total Reserve Assets / Circulating Liabilities | ${formatDigitalReserveMoney(m.totalReserveAssets, m.currency)} / ${formatDigitalReserveMoney(m.circulatingTokenLiabilities, m.currency)} |`,
    `| Net Excess Reserves / Backing Ratio | ${formatDigitalReserveMoney(m.netExcessReserves, m.currency)} (${m.reserveBackingRatioPct !== undefined ? `${m.reserveBackingRatioPct.toFixed(2)}%` : "—"}) |`,
    `| T-Bills & Repo / Cash & Deposits / MMF / Risk Assets | ${formatDigitalReserveMoney(m.treasuryBillsAndRepo, m.currency)} / ${formatDigitalReserveMoney(m.cashAndBankDeposits, m.currency)} / ${formatDigitalReserveMoney(m.moneyMarketFunds, m.currency)} / ${formatDigitalReserveMoney(m.otherRiskAssets, m.currency)} |`,
    `| HQLA Share / Risk Asset Share / Same-Day Liquid | ${m.hqlaSharePct !== undefined ? `${m.hqlaSharePct.toFixed(2)}%` : "—"} / ${m.riskAssetSharePct !== undefined ? `${m.riskAssetSharePct.toFixed(2)}%` : "—"} / ${m.sameDayLiquidityPct !== undefined ? `${m.sameDayLiquidityPct.toFixed(2)}%` : "—"} |`,
    `| Reserve WAM (days) / Single Bank Max (%) | ${m.reserveWamDays !== undefined ? `${m.reserveWamDays.toFixed(1)}d` : "—"} / ${m.singleBankConcentrationPct !== undefined ? `${m.singleBankConcentrationPct.toFixed(2)}%` : "—"} |`,
    `| Encumbered Reserves (%) / Attestation Age (days) | ${m.encumberedReservePct !== undefined ? `${m.encumberedReservePct.toFixed(2)}%` : "—"} / ${m.attestationAgeDays !== undefined ? `${m.attestationAgeDays.toFixed(0)}d` : "—"} |`,
    `| Merkle Verified Liabilities | ${formatDigitalReserveMoney(m.merkleVerifiedLiabilities, m.currency)} |`,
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
