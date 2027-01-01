// Crossfoot v17.1.0 — Enterprise Platform Super-Engine #49:
// Institutional Municipal & Infrastructure Tax-Exempt Revenue Bond Indenture Engine
// (Airports, Toll Roads, Seaports, Water-Sewer & Public Power Revenue Bonds:
// Gross Pledged Revenues − O&M = Net Pledged Revenues, Senior & All-In Rate Covenants,
// Additional Bonds Test [ABT] MADS Coverage, IRS §148(d) 3-Prong DSRF Lesser-of-Rule,
// Days Cash on Hand [DCOH], R&R Flow-of-Funds Waterfall, Debt-to-Plant & Multi-Series Schedule)

import type { EngagementMetadata, PdfExtractionResult, XlsxCellModel, XlsxSheetModel, XlsxWorkbookModel } from "./types.ts";
import { CROSSFOOT_VERSION } from "./types.ts";
import { detectScaleBanner } from "./decimal.ts";

export type MuniRevCheckStatus = "PASS" | "WARN" | "FAIL";

export type MuniRevCheckKind =
  | "MUNI_REVENUE_PLEDGE"
  | "MUNI_RATE_COVENANT"
  | "MUNI_ABT_DSRF"
  | "MUNI_LIQUIDITY_WATERFALL"
  | "MUNI_BOND_SCHEDULE"
  | "MUNI_FORMULA_INTEGRITY";

export interface MuniRevCellRef {
  sheet: string;
  address: string;
  label: string;
  sourceKind?: "xlsx" | "pdf";
}

export interface MuniRevCheck {
  id: string;
  kind: MuniRevCheckKind;
  sheetName: string;
  category: string;
  title: string;
  expectedValue?: number;
  actualValue?: number;
  variance?: number;
  unit: "MONEY" | "PCT" | "MULTIPLE" | "DAYS" | "COUNT";
  currency?: string;
  status: MuniRevCheckStatus;
  detail: string;
  refs: MuniRevCellRef[];
  severity: "GREEN" | "AMBER" | "RED";
}

export interface MuniBondSeriesRow {
  seriesName: string;
  row: number;
  tableIdx: number;
  lienTier?: string;
  parOutstanding?: number;
  couponPct?: number;
  annualDebtService?: number;
  madsContribution?: number;
  finalMaturityYear?: number;
  refs: {
    parOutstanding?: MuniRevCellRef;
    couponPct?: MuniRevCellRef;
    annualDebtService?: MuniRevCellRef;
    madsContribution?: MuniRevCellRef;
    finalMaturityYear?: MuniRevCellRef;
  };
}

export interface MuniRevenueBondMetrics {
  currency: string;
  grossOperatingRevenues?: number;
  omExpenses?: number;
  netPledgedRevenues?: number;
  seniorDebtService?: number;
  subordinateDebtService?: number;
  totalAllInDebtService?: number;
  seniorDscr?: number;
  allInDscr?: number;
  proFormaMads?: number;
  abtCoverageRatio?: number;
  totalRevenueBondsPar?: number;
  avgAnnualDebtService?: number;
  dsrfRequired?: number;
  dsrfIrs3ProngCap?: number;
  dsrfFunded?: number;
  unrestrictedCash?: number;
  daysCashOnHand?: number;
  renewalReplacementDeposit?: number;
  residualSurplusCashFlow?: number;
  netPlantInService?: number;
  debtToPlantPct?: number;
  seriesCount: number;
  scheduleTotalPar?: number;
  scheduleTotalAnnualDs?: number;
  scheduleSeniorAnnualDs?: number;
  scheduleSubAnnualDs?: number;
  muniRevScore: number;
  muniRevGrade: "A+" | "A" | "B" | "C" | "D" | "F" | "N/A";
}

export interface MuniRevenueBondReport {
  version: string;
  sourceName: string;
  sourceKind: "xlsx" | "pdf";
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARN" | "FAIL" | "INCOMPLETE";
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: MuniRevenueBondMetrics;
  checks: MuniRevCheck[];
  series: MuniBondSeriesRow[];
  warnings: string[];
}

export interface MuniRevenueBondOptions {
  /** Senior Lien Rate Covenant minimum DSCR (default 1.25x). */
  minSeniorDscr?: number;
  /** All-In (Senior + Subordinate) minimum DSCR (default 1.10x). */
  minAllInDscr?: number;
  /** Additional Bonds Test (ABT) minimum MADS coverage (default 1.25x). */
  minAbtCoverage?: number;
  /** Minimum Days Cash on Hand liquidity threshold (default 180 days). */
  minDaysCash?: number;
  /** Maximum Debt-to-Net-Plant leverage percentage (default 80%). */
  maxDebtToPlantPct?: number;
  /** Explicit absolute dollar materiality tolerance (default dynamic). */
  materiality?: number;
  /** Optional ISO-4217 currency override. */
  currency?: string;
}

const ISO_CCY_PREFIX: Record<string, string> = {
  USD: "$",
  EUR: "€",
  GBP: "£",
  JPY: "¥",
  CAD: "C$",
  AUD: "A$",
  CHF: "CHF ",
  CNY: "CN¥",
  INR: "₹",
  SGD: "S$",
  HKD: "HK$",
};

export function formatMuniRevMoney(v: number | undefined, currency = "USD"): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  const prefix = ISO_CCY_PREFIX[currency.toUpperCase()] ?? `${currency.toUpperCase()} `;
  const sign = v < 0 ? "-" : "";
  const abs = Math.abs(v);
  if (abs >= 1e9) return `${sign}${prefix}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${prefix}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${prefix}${(abs / 1e3).toFixed(1)}K`;
  return `${sign}${prefix}${abs.toFixed(2)}`;
}
const fmtMoney = formatMuniRevMoney;

function fmtPct(v: number | undefined, dp = 2): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  return `${v.toFixed(dp)}%`;
}

function fmtMult(v: number | undefined, dp = 2): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  return `${v.toFixed(dp)}x`;
}

function fmtDays(v: number | undefined, dp = 1): string {
  if (v === undefined || !Number.isFinite(v)) return "—";
  return `${v.toFixed(dp)} days`;
}

function colToLetter(col: number): string {
  let s = "";
  let c = col;
  while (c > 0) {
    const rem = (c - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    c = Math.floor((c - 1) / 26);
  }
  return s || "A";
}

function parseNumLoose(raw: unknown): number | undefined {
  if (typeof raw === "number") return Number.isFinite(raw) ? raw : undefined;
  if (typeof raw !== "string") return undefined;
  const s = raw.trim();
  if (!s || /^[-—–]+$/.test(s) || /^n\/?a$/i.test(s)) return undefined;
  // Detect bps suffix e.g. "475bps" or "475 bps"
  const bpsM = s.match(/^\(?([-+]?\d+(?:,\d{3})*(?:\.\d+)?)\s*bps?\)?$/i);
  if (bpsM) {
    const neg = s.startsWith("(") && s.endsWith(")");
    const n = Number(bpsM[1]!.replace(/,/g, ""));
    return Number.isFinite(n) ? (neg ? -n : n) / 100 : undefined;
  }
  const negParen = s.startsWith("(") && s.endsWith(")");
  let clean = negParen ? s.slice(1, -1).trim() : s;
  let unitMul = 1;
  if (/[bB](?:n)?$/.test(clean) && !/[eE][+-]?\d+$/.test(clean)) {
    unitMul = 1e9;
    clean = clean.replace(/[bB](?:n)?$/, "").trim();
  } else if (/[mM](?:m)?$/.test(clean) && !/[eE][+-]?\d+$/.test(clean)) {
    unitMul = 1e6;
    clean = clean.replace(/[mM](?:m)?$/, "").trim();
  } else if (/[kK]$/.test(clean) && !/[eE][+-]?\d+$/.test(clean)) {
    unitMul = 1e3;
    clean = clean.replace(/[kK]$/, "").trim();
  }
  clean = clean
    .replace(/^(?:USD|EUR|GBP|CAD|AUD|CHF|JPY|CNY|INR|SGD|HKD)\s*/i, "")
    .replace(/^[C|A|S|HK]?[$€£¥₹]\s*/, "")
    .replace(/[xX×%]$/, "")
    .replace(/\s*(?:days?|yrs?|years?)$/i, "")
    .replace(/,/g, "")
    .trim();
  if (!/^[-+]?(?:\d+\.?\d*|\.\d+)(?:[eE][-+]?\d+)?$/.test(clean)) return undefined;
  const val = Number(clean);
  if (!Number.isFinite(val)) return undefined;
  const signed = negParen && val > 0 ? -val : val;
  return signed * unitMul;
}

function getCellNum(cell: XlsxCellModel | undefined): number | undefined {
  if (!cell) return undefined;
  if (cell.evaluatedValue !== undefined && typeof cell.evaluatedValue === "number" && Number.isFinite(cell.evaluatedValue)) {
    return cell.evaluatedValue;
  }
  if (cell.cachedValue !== undefined && typeof cell.cachedValue === "number" && Number.isFinite(cell.cachedValue)) {
    return cell.cachedValue;
  }
  const strCandidate =
    typeof cell.evaluatedValue === "string"
      ? cell.evaluatedValue
      : typeof cell.cachedValue === "string"
        ? cell.cachedValue
        : undefined;
  return strCandidate !== undefined ? parseNumLoose(strCandidate) : undefined;
}

function getCellText(cell: XlsxCellModel | undefined): string {
  if (!cell) return "";
  const v = cell.evaluatedValue ?? cell.cachedValue;
  if (v === null || v === undefined) return "";
  return String(v).trim();
}

function isErrorCell(cell: XlsxCellModel | undefined): boolean {
  if (!cell) return false;
  if (cell.staleCheckStatus === "EVAL_ERROR") return true;
  const v = cell.evaluatedValue ?? cell.cachedValue;
  return typeof v === "string" && /^#(?:REF!|DIV\/0!|VALUE!|NAME\?|N\/A|NUM!|NULL!|CALC!|SPILL!)$/.test(v.trim());
}

function isLabelString(s: string): boolean {
  const t = s.trim();
  if (!t || t.length < 2) return false;
  if (!/[A-Za-z]/.test(t)) return false;
  if (/^[-+]?[\d,.\s$€£¥₹%xX×]+$/.test(t)) return false;
  if (/^\d{4}(?:-\d{2}-\d{2})?$/.test(t)) return false;
  return true;
}

function detectLabelScale(label: string): number | undefined {
  const l = label.toLowerCase();
  if (/\(\s*(?:\$|€|£|¥|usd|eur|gbp|cad|aud)?\s*(?:bn|b|billions?)\s*\)|\bin\s+billions?\b/i.test(l)) return 1e9;
  if (/\(\s*(?:\$|€|£|¥|usd|eur|gbp|cad|aud)?\s*(?:mm|m|millions?)\s*\)|\bin\s+millions?\b/i.test(l)) return 1e6;
  if (/\(\s*(?:\$|€|£|¥|usd|eur|gbp|cad|aud)?\s*(?:k|000s?|thousands?)\s*\)|\bin\s+thousands?\b/i.test(l)) return 1e3;
  return undefined;
}

function detectCurrency(text: string): string | undefined {
  if (/\bEUR\b|€/.test(text)) return "EUR";
  if (/\bGBP\b|£/.test(text)) return "GBP";
  if (/\bCAD\b|C\$/.test(text)) return "CAD";
  if (/\bAUD\b|A\$/.test(text)) return "AUD";
  if (/\bCHF\b/.test(text)) return "CHF";
  if (/\bJPY\b|¥/.test(text)) return "JPY";
  if (/\bUSD\b|\$/.test(text)) return "USD";
  return undefined;
}

function detectSheetScale(sheet: XlsxSheetModel): { scale: number; currency?: string } {
  let bannerText = sheet.name + " ";
  for (const cell of sheet.cells.values()) {
    if (cell.row <= 5) {
      const t = getCellText(cell);
      if (t) bannerText += " " + t;
    }
  }
  const sb = detectScaleBanner(bannerText);
  const scale = sb ? Number(sb) : 1;
  return { scale: Number.isFinite(scale) && scale > 0 ? scale : 1, currency: detectCurrency(bannerText) };
}

function normalizePercentScalar(val: number, cell: XlsxCellModel | undefined, rawText: string, maxThreshold = 1): number {
  if (cell?.isPercentFmt) return val * 100;
  if (/%/.test(rawText)) return val;
  if (Math.abs(val) > 0 && Math.abs(val) <= maxThreshold && maxThreshold <= 1 && !/\bbps\b/i.test(rawText)) {
    return val * 100;
  }
  return val;
}

interface ExtractedField {
  value: number;
  ref: MuniRevCellRef;
  sheetName: string;
}

// RT161-01 & RT161-08: Shared money scale helper honoring inlineSuffixScaled and evaluatedValue/cachedValue string suffixes!
function effectiveMoneyScale(cell: XlsxCellModel | undefined, colScale: number): number {
  if (!cell) return colScale;
  if (cell.inlineSuffixScaled) return 1;
  const rawStr =
    typeof cell.evaluatedValue === "string"
      ? cell.evaluatedValue
      : typeof cell.cachedValue === "string"
        ? cell.cachedValue
        : undefined;
  if (
    rawStr !== undefined &&
    /(?:\d\s*[bBmMkK](?:n|m)?)\s*\)?$/.test(rawStr.trim()) &&
    !/[eE][+-]?\d+$/.test(rawStr.trim())
  ) {
    return 1;
  }
  return colScale;
}

// RT161-04: Strict domain rejection for unrelated corporate, REIT, GO muni, hospital, utility 10-K, SPV & structured finance models!
const REJECT_DOMAIN_RE =
  /(?:stablecoin|proof[\s_-]?of[\s_-]?reserves|merkle[\s_-]?tree|circulating\s+tokens?|rehypothecat|genius\s+act|mica\b|imf\s+r[\s-]?g|primary\s+fiscal\s+balance|sovereign\s+external\s+debt|gasb\s+68|unfunded\s+pension|availability\s+payment|unitary\s+charge|handback\s+reserve|p3\s+concession|auto\s+abs|equipment\s+abs|consumer\s+credit\s+abs|hard\s+credit\s+enhancement|cumulative\s+net\s+loss|60\+?\s*day\s+delinquency|saas\s+arr|net\s+dollar\s+retention|basel\s+iii|cet1\s+ratio|output\s+floor|gpu\s+spv|h100|b200|take[\s-]?or[\s-]?pay|music\s+catalog|nps\s+decay|tax[\s-]?equity\s+flip|hlbv\b|pharma\s+royalty|rnpv\b|corporate\s+(?:ig\s+)?bonds?|investment[\s-]?grade\s+(?:bond|notes?|corporate)|senior\s+unsecured\s+notes?|investor[\s-]?owned\s+utility|regulated\s+electric\s+10[\s-]?k|10[\s-]?k\s+utility|solar\s+spv|wind\s+spv|project\s+finance\s+(?:solar|wind|spv)|power\s+purchase\s+agreement|\bppa\s+tariff\b|hospital\s+(?:balance\s+sheet|health\s+system|operations)|patient\s+service\s+revenue|medicaid|medicare|\breit\b|\bffo\b|\baffo\b|funds\s+from\s+operations|unencumbered\s+asset\s+pool|general\s+obligation|\bgo\s+bonds?\b|ad\s+valorem\s+tax|full\s+faith\s+and\s+credit|assessed\s+valuation)/i;

// RT161-04: Require genuine municipal enterprise revenue bond indenture anchors (never standalone DCOH/MADS/DSRF/Rate Covenant/Senior Lien)!
const MUNI_REV_ANCHOR_RE =
  /(?:net\s+pledged\s+revenues?|pledged\s+revenues?|additional\s+bonds\s+test|\babt\s+coverage(?:\s+ratio)?\b|\babt\s+ratio\b|master\s+bond\s+resolution|revenue\s+bond\s+indenture|tax[\s-]?exempt\s+revenue\s+bond|enterprise\s+revenue\s+bond|airport\s+revenue\s+bond|toll(?:\s+road|\s*way)?\s+revenue\s+bond|seaport\s+revenue\s+bond|water\s*(?:&|and)?\s*sewer\s+revenue\s+bond|public\s+power\s+revenue\s+bond|municipal\s+revenue\s+bond)/i;

const SUMMARY_METRIC_HINT_RE =
  /\b(?:gross\s+(?:operating|pledged|enterprise|system)\s+revenues?|o\s*&\s*m\s+expenses?|operating\s*(?:&|and)\s*maintenance|net\s+pledged\s+revenues?|senior(?:\s+lien)?\s+(?:annual\s+)?(?:debt\s+service|dscr)|subordinate(?:\s+lien)?\s+(?:annual\s+)?debt\s+service|all[\s-]?in\s+(?:annual\s+)?(?:debt\s+service|dscr)|pro[\s-]?forma\s+mads|additional\s+bonds\s+test|dsrf\s+(?:requirement|funded)|days\s+cash\s+on\s+hand|unrestricted\s+cash|renewal\s*(?:&|and)\s*replacement|residual\s+surplus|net\s+(?:utility|infrastructure|system)?\s*plant|debt[\s-]?to[\s-]?plant)\b/i;

const MUNI_SHEET_PRIORITY_RE =
  /(?:^|[\s_-])(?:muni|revenue[\s_-]?bond|indenture|pledged|waterfall|dscr|abt|dsrf|bond[\s_-]?schedule|debt[\s_-]?schedule|series|airport|toll|water|sewer|utility|authority|port)(?=$|[\s_-])/i;

function extractSummaryFromSheet(
  sheet: XlsxSheetModel,
  sourceKind: "xlsx" | "pdf",
  fields: Record<string, ExtractedField>,
  detectedCurrencyRef: { currency?: string },
): void {
  const { scale: sheetScale, currency: sheetCcy } = detectSheetScale(sheet);
  if (sheetCcy && !detectedCurrencyRef.currency) detectedCurrencyRef.currency = sheetCcy;

  // Determine row range
  const rowsMap = new Map<number, XlsxCellModel[]>();
  for (const cell of sheet.cells.values()) {
    let arr = rowsMap.get(cell.row);
    if (!arr) {
      arr = [];
      rowsMap.set(cell.row, arr);
    }
    arr.push(cell);
  }
  const sortedRows = Array.from(rowsMap.keys()).sort((a, b) => a - b);

  // Skip rows that belong to a multi-series bond table header
  // RT161-07: Track row contiguity, series column & summary-metric transitions so a table without a Total row never swallows summary rows below it!
  let inSeriesTable = false;
  let seriesColIdx = 1;
  let prevSeriesRow = -1;
  for (const r of sortedRows) {
    const cells = rowsMap.get(r)!.sort((a, b) => a.col - b.col);
    const joinedRow = cells.map((c) => getCellText(c)).join(" | ");
    if (
      /(?:bond\s+series|series\s+name|issue\s+series)/i.test(joinedRow) &&
      /(?:par\s+outstanding|principal|coupon|annual\s+debt\s+service|annual\s+ds|lien)/i.test(joinedRow)
    ) {
      inSeriesTable = true;
      prevSeriesRow = r;
      const sc = cells.find((c) => /\b(?:bond\s+series|series\s+name|issue\s+series|series)\b/i.test(getCellText(c)));
      seriesColIdx = sc?.col ?? cells[0]?.col ?? 1;
      continue;
    }
    if (inSeriesTable) {
      const seriesCell = cells.find((c) => c.col === seriesColIdx) ?? cells[0];
      const seriesTxt = getCellText(seriesCell);
      if (cells.length === 0 || /^(?:total|grand\s+total|all\s+series|combined\s+total)\b/i.test(seriesTxt)) {
        inSeriesTable = false;
        continue;
      }
      const hasRowGap = prevSeriesRow >= 0 && r > prevSeriesRow + 1;
      const looksLikeSummaryRow = cells.length <= 2 && SUMMARY_METRIC_HINT_RE.test(seriesTxt);
      if (hasRowGap || looksLikeSummaryRow) {
        inSeriesTable = false;
        // Fall through to parse this row as a summary row!
      } else {
        prevSeriesRow = r;
        continue;
      }
    }

    // Find label cell (usually col 1 or first non-numeric text cell) and rightmost numeric value cell
    let labelCell: XlsxCellModel | undefined;
    for (const c of cells) {
      const txt = getCellText(c);
      if (isLabelString(txt)) {
        labelCell = c;
        break;
      }
    }
    if (!labelCell) continue;
    const label = getCellText(labelCell);

    // Find rightmost numeric cell to the right of labelCell
    let valCell: XlsxCellModel | undefined;
    let rawNum: number | undefined;
    for (let i = cells.length - 1; i >= 0; i--) {
      const c = cells[i]!;
      if (c.col <= labelCell.col) break;
      const n = getCellNum(c);
      if (n !== undefined) {
        valCell = c;
        rawNum = n;
        break;
      }
    }
    if (!valCell || rawNum === undefined) continue;

    const rawText = getCellText(valCell);
    const labelScale = detectLabelScale(label);
    const moneyScale = labelScale ?? sheetScale;
    const rowCcy = detectCurrency(label) ?? detectCurrency(rawText);
    if (rowCcy && !detectedCurrencyRef.currency) detectedCurrencyRef.currency = rowCcy;

    // RT161-01 & RT161-08: Shared suffix/PDF-scale check across evaluatedValue & cachedValue!
    const effScale = effectiveMoneyScale(valCell, moneyScale);

    const ref: MuniRevCellRef = {
      sheet: sheet.name,
      address: `${colToLetter(valCell.col)}${valCell.row}`,
      label,
      sourceKind,
    };

    const setField = (key: string, value: number, overwrite = false) => {
      if (overwrite || fields[key] === undefined) {
        fields[key] = { value, ref, sheetName: sheet.name };
      }
    };

    const l = label.toLowerCase();

    // Exclude dates / years / footnotes
    if (/\b(?:maturity\s+date|issue\s+date|dated\s+date|fiscal\s+year\s+end|closing\s+date)\b/i.test(l)) continue;

    // 1. Gross Operating / Pledged Revenues
    if (
      /\b(?:gross\s+(?:operating|pledged|enterprise|system|toll|airport|utility)\s+revenues?|total\s+(?:gross\s+)?(?:operating|pledged)\s+revenues?)\b/i.test(l) &&
      !/\b(?:net\s+pledged|growth|%|ratio|change|per\s+)\b/i.test(l)
    ) {
      setField("grossOperatingRevenues", rawNum * effScale);
      continue;
    }

    // 2. O&M Expenses (Operating & Maintenance Expenses excl. D&A) — RT161-02: Preserve sign so negative O&M is caught!
    if (
      /\b(?:o\s*&\s*m\s+expenses?|operating\s*(?:&|and)\s*maintenance\s+(?:expenses?|costs?)|total\s+o\s*&\s*m|system\s+o\s*&\s*m|operating\s+expenses?\s*\(?(?:ex(?:cl)?\.?\s*d\s*&\s*a|excl\.?\s*depreciation)\)?)\b/i.test(l) &&
      !/\b(?:ratio|%|margin|per\s+day|daily|days\s+cash)\b/i.test(l)
    ) {
      setField("omExpenses", rawNum * effScale);
      continue;
    }

    // 3. Net Pledged Revenues Available for Debt Service
    if (
      /\b(?:net\s+pledged\s+revenues?|net\s+revenues?\s+available\s+for\s+debt\s+service|revenues?\s+available\s+for\s+debt\s+service|net\s+system\s+revenues?)\b/i.test(l) &&
      !/\b(?:ratio|%|margin|coverage|dscr)\b/i.test(l)
    ) {
      setField("netPledgedRevenues", rawNum * effScale);
      continue;
    }

    // 4. Senior Lien DSCR (must match before Senior Debt Service)
    if (
      /\b(?:senior(?:\s+lien)?\s+(?:debt\s+service\s+coverage|dscr|coverage\s+ratio)|first\s+lien\s+(?:dscr|coverage))\b/i.test(l) &&
      !/\b(?:covenant|minimum|required|target|threshold)\b/i.test(l)
    ) {
      setField("seniorDscr", rawNum);
      continue;
    }

    // 5. All-In / Total DSCR (must match before Total Debt Service)
    if (
      /\b(?:all[\s-]?in\s+(?:debt\s+service\s+coverage|dscr|coverage\s+ratio)|total\s+(?:debt\s+service\s+coverage|dscr)|combined\s+(?:debt\s+service\s+coverage|dscr))\b/i.test(l) &&
      !/\b(?:covenant|minimum|required|target|threshold)\b/i.test(l)
    ) {
      setField("allInDscr", rawNum);
      continue;
    }

    // 6. ABT / MADS Coverage Ratio (must match before MADS)
    if (
      /\b(?:(?:additional\s+bonds\s+test|abt)\s*(?:mads\s*)?(?:coverage|ratio|dscr)?|pro[\s-]?forma\s+mads\s+(?:coverage|dscr)|mads\s+coverage(?:\s+ratio)?)\b/i.test(l) &&
      !/\b(?:covenant|minimum|required|threshold|dollar|\$)\b/i.test(l)
    ) {
      setField("abtCoverageRatio", rawNum);
      continue;
    }

    // 7. Pro-Forma MADS (Maximum Annual Debt Service)
    if (
      /\b(?:(?:pro[\s-]?forma\s+)?(?:maximum\s+annual\s+debt\s+service|mads))\b/i.test(l) &&
      !/\b(?:coverage|dscr|ratio|%|dsrf|reserve)\b/i.test(l)
    ) {
      setField("proFormaMads", rawNum * effScale);
      continue;
    }

    // 8. Average Annual Debt Service (for IRS 125% 3-prong DSRF)
    if (
      /\b(?:average\s+annual\s+debt\s+service|avg\.?\s+annual\s+(?:debt\s+service|ds))\b/i.test(l) &&
      !/\b(?:coverage|dscr|ratio|%)\b/i.test(l)
    ) {
      setField("avgAnnualDebtService", rawNum * effScale);
      continue;
    }

    // 9. Senior Lien Annual Debt Service
    if (
      /\b(?:(?:annual\s+)?senior(?:\s+lien)?\s+(?:annual\s+)?(?:debt\s+service|ds)|first\s+lien\s+(?:annual\s+)?debt\s+service)\b/i.test(l) &&
      !/\b(?:coverage|dscr|ratio|%|reserve|dsrf|mads|par|principal\s+outstanding)\b/i.test(l)
    ) {
      setField("seniorDebtService", rawNum * effScale);
      continue;
    }

    // 10. Subordinate / Junior Lien Annual Debt Service
    if (
      /\b(?:(?:annual\s+)?(?:subordinate|subordinated|junior|second)(?:\s+lien)?\s+(?:annual\s+)?(?:debt\s+service|ds))\b/i.test(l) &&
      !/\b(?:coverage|dscr|ratio|%|reserve|dsrf|mads|par|principal\s+outstanding)\b/i.test(l)
    ) {
      setField("subordinateDebtService", rawNum * effScale);
      continue;
    }

    // 11. Total All-In Annual Debt Service
    if (
      /\b(?:total\s+(?:all[\s-]?in\s+)?(?:annual\s+)?debt\s+service|all[\s-]?in\s+(?:annual\s+)?debt\s+service|combined\s+(?:annual\s+)?debt\s+service)\b/i.test(l) &&
      !/\b(?:coverage|dscr|ratio|%|reserve|dsrf|mads|average|avg)\b/i.test(l)
    ) {
      setField("totalAllInDebtService", rawNum * effScale);
      continue;
    }

    // 12. Total Revenue Bonds Par / Principal Outstanding
    if (
      /\b(?:total\s+(?:revenue\s+)?bonds?\s+(?:par|principal)(?:\s+outstanding)?|total\s+outstanding\s+(?:revenue\s+)?bonds?\s*(?:par|principal)?|revenue\s+bonds?\s+principal\s+outstanding|total\s+bonded\s+debt(?:\s+par)?)\b/i.test(l) &&
      !/\b(?:ratio|%|plant|dsrf|reserve)\b/i.test(l)
    ) {
      setField("totalRevenueBondsPar", rawNum * effScale);
      continue;
    }

    // 13. DSRF Required (Debt Service Reserve Fund Requirement)
    if (
      /\b(?:(?:dsrf|debt\s+service\s+reserve(?:\s+fund)?)\s+(?:requirement|required|minimum|cap)|required\s+(?:dsrf|debt\s+service\s+reserve(?:\s+fund)?))\b/i.test(l) &&
      !/\b(?:ratio|%|funded|actual|balance|surplus|deficiency)\b/i.test(l)
    ) {
      setField("dsrfRequired", rawNum * effScale);
      continue;
    }

    // 14. DSRF Funded / Actual Balance
    if (
      /\b(?:(?:dsrf|debt\s+service\s+reserve(?:\s+fund)?)\s+(?:funded|actual|balance|cash(?:\s+&\s+investments)?)|funded\s+(?:dsrf|debt\s+service\s+reserve(?:\s+fund)?)|actual\s+(?:dsrf|debt\s+service\s+reserve(?:\s+fund)?))\b/i.test(l) &&
      !/\b(?:ratio|%|requirement|required)\b/i.test(l)
    ) {
      setField("dsrfFunded", rawNum * effScale);
      continue;
    }

    // 15. Unrestricted Cash & Investments
    if (
      /\b(?:unrestricted\s+cash(?:\s*(?:&|and)\s*(?:investments|liquid\s+investments|equivalents))?|operating\s+cash\s+reserves?)\b/i.test(l) &&
      !/\b(?:days|dcoh|ratio|%)\b/i.test(l)
    ) {
      setField("unrestrictedCash", rawNum * effScale);
      continue;
    }

    // 16. Days Cash on Hand (DCOH)
    if (
      /\b(?:days\s+cash\s+on\s+hand|\bdcoh\b)\b/i.test(l) &&
      !/\b(?:minimum|required|covenant|target)\b/i.test(l)
    ) {
      setField("daysCashOnHand", rawNum);
      continue;
    }

    // 17. Renewal & Replacement (R&R) Fund Deposit
    if (
      /\b(?:renewal\s*(?:&|and)\s*replacement(?:\s*\([^)]*\))?(?:\s+(?:fund|reserve))?\s+deposit|r\s*&\s*r\s+(?:fund\s+)?deposit|capital\s+maintenance\s+fund\s+deposit)\b/i.test(l) &&
      !/\b(?:ratio|%)\b/i.test(l)
    ) {
      setField("renewalReplacementDeposit", rawNum * effScale);
      continue;
    }

    // 18. Residual Surplus Cash Flow (Flow-of-Funds Surplus)
    if (
      /\b(?:residual\s+surplus(?:\s+cash\s+flow)?|net\s+surplus\s+(?:cash\s+flow|revenues?)|flow[\s-]?of[\s-]?funds\s+(?:residual|surplus)|general\s+fund\s+surplus\s+transfer)\b/i.test(l) &&
      !/\b(?:ratio|%)\b/i.test(l)
    ) {
      setField("residualSurplusCashFlow", rawNum * effScale);
      continue;
    }

    // 19. Net Utility / Infrastructure Plant in Service
    if (
      /\b(?:net\s+(?:utility|infrastructure|system|capital)?\s*plant(?:\s+in\s+service)?|net\s+fixed\s+capital\s+assets)\b/i.test(l) &&
      !/\b(?:ratio|%|debt[\s-]?to[\s-]?plant)\b/i.test(l)
    ) {
      setField("netPlantInService", rawNum * effScale);
      continue;
    }

    // 20. Debt-to-Net-Plant Ratio (%)
    if (
      /\b(?:debt[\s-]?to[\s-]?(?:net[\s-]?)?plant(?:\s+ratio)?|bonded\s+debt\s+to\s+net\s+plant)\b/i.test(l) &&
      !/\b(?:cap|limit|maximum|max)\b/i.test(l)
    ) {
      setField("debtToPlantPct", normalizePercentScalar(rawNum, valCell, rawText, 1.0));
      continue;
    }
  }
}

function extractBondSeriesFromSheet(
  sheet: XlsxSheetModel,
  sourceKind: "xlsx" | "pdf",
  outSeries: MuniBondSeriesRow[],
  tableIdxRef: { idx: number },
  scheduleWarnings: string[],
): void {
  const { scale: sheetScale } = detectSheetScale(sheet);
  const rowsMap = new Map<number, XlsxCellModel[]>();
  for (const cell of sheet.cells.values()) {
    let arr = rowsMap.get(cell.row);
    if (!arr) {
      arr = [];
      rowsMap.set(cell.row, arr);
    }
    arr.push(cell);
  }
  const sortedRows = Array.from(rowsMap.keys()).sort((a, b) => a - b);

  for (let i = 0; i < sortedRows.length; i++) {
    const r = sortedRows[i]!;
    const cells = rowsMap.get(r)!.sort((a, b) => a.col - b.col);
    let colSeries = -1;
    let colLien = -1;
    let colPar = -1;
    let colCoupon = -1;
    let colAnnualDs = -1;
    let colMads = -1;
    let colMat = -1;
    let parScale = sheetScale;
    let dsScale = sheetScale;
    let madsScale = sheetScale;

    for (const c of cells) {
      const t = getCellText(c).toLowerCase();
      if (colSeries < 0 && /\b(?:bond\s+series|series\s+name|series|issue\s+name|tranche)\b/i.test(t)) colSeries = c.col;
      else if (colLien < 0 && /\b(?:lien(?:\s+tier)?|priority|security|seniority)\b/i.test(t)) colLien = c.col;
      // RT161-11: Exclude %/share/weight from colPar, and exclude DSRF/DSCR/reserve/coverage/ratio/% from colAnnualDs!
      else if (
        colPar < 0 &&
        /\b(?:par(?:\s+outstanding)?|principal(?:\s+outstanding)?|amount\s+outstanding)\b/i.test(t) &&
        !/\b(?:%|pct|percent|ratio|share|weight)\b/i.test(t) &&
        !t.includes("%")
      ) {
        colPar = c.col;
        parScale = detectLabelScale(t) ?? sheetScale;
      } else if (colCoupon < 0 && /\b(?:coupon|interest\s+rate|tic|yield)\b/i.test(t)) colCoupon = c.col;
      else if (
        colAnnualDs < 0 &&
        /\b(?:annual\s+debt\s+service|annual\s+ds|fy\s+debt\s+service|debt\s+service)\b/i.test(t) &&
        !/\b(?:mads|maximum|reserve|dsrf|coverage|dscr|ratio|%|requirement|funded|balance)\b/i.test(t) &&
        !t.includes("%")
      ) {
        colAnnualDs = c.col;
        dsScale = detectLabelScale(t) ?? sheetScale;
      } else if (colMads < 0 && /\b(?:mads|max(?:imum)?\s+annual\s+(?:ds|debt\s+service))\b/i.test(t)) {
        colMads = c.col;
        madsScale = detectLabelScale(t) ?? sheetScale;
      } else if (colMat < 0 && /\b(?:final\s+maturity|maturity(?:\s+year)?)\b/i.test(t)) colMat = c.col;
    }

    if (colSeries < 0 || (colPar < 0 && colAnnualDs < 0)) continue;

    const currentTableIdx = tableIdxRef.idx++;
    const rawRows: Array<{
      seriesName: string;
      row: number;
      lienTier?: string;
      parCell?: XlsxCellModel;
      parRaw?: number;
      couponCell?: XlsxCellModel;
      couponRaw?: number;
      dsCell?: XlsxCellModel;
      dsRaw?: number;
      madsCell?: XlsxCellModel;
      madsRaw?: number;
      matCell?: XlsxCellModel;
      matRaw?: number;
    }> = [];

    let prevDataRow = r;
    for (let j = i + 1; j < sortedRows.length; j++) {
      const rr = sortedRows[j]!;
      if (rawRows.length > 0 && rr > prevDataRow + 1) break;
      const rCells = rowsMap.get(rr)!;
      const byCol = new Map<number, XlsxCellModel>();
      for (const c of rCells) byCol.set(c.col, c);

      const sName = getCellText(byCol.get(colSeries));
      if (!sName) {
        if (rawRows.length > 0) break;
        continue;
      }
      if (/^(?:total|grand\s+total|subtotal|all\s+series|combined\s+total)\b/i.test(sName)) {
        if (/^subtotal\b/i.test(sName)) {
          prevDataRow = rr;
          continue;
        }
        break;
      }
      if (rCells.length <= 2 && SUMMARY_METRIC_HINT_RE.test(sName)) {
        break;
      }

      const parCell = colPar >= 0 ? byCol.get(colPar) : undefined;
      const couponCell = colCoupon >= 0 ? byCol.get(colCoupon) : undefined;
      const dsCell = colAnnualDs >= 0 ? byCol.get(colAnnualDs) : undefined;
      const madsCell = colMads >= 0 ? byCol.get(colMads) : undefined;
      const matCell = colMat >= 0 ? byCol.get(colMat) : undefined;

      const parRaw = getCellNum(parCell);
      const couponRaw = getCellNum(couponCell);
      const dsRaw = getCellNum(dsCell);
      const madsRaw = getCellNum(madsCell);
      const matRaw = getCellNum(matCell);

      // Skip section subheaders (no numeric values across key numeric columns)
      if (parRaw === undefined && dsRaw === undefined && madsRaw === undefined && couponRaw === undefined) {
        prevDataRow = rr;
        continue;
      }

      prevDataRow = rr;
      rawRows.push({
        seriesName: sName,
        row: rr,
        lienTier: colLien >= 0 ? getCellText(byCol.get(colLien)) || undefined : undefined,
        parCell,
        parRaw,
        couponCell,
        couponRaw,
        dsCell,
        dsRaw,
        madsCell,
        madsRaw,
        matCell,
        matRaw,
      });
    }

    if (rawRows.length === 0) continue;

    // RT161-10: Normalize PDF isBpsFmt cells (bps -> %), guard VRDB <= 0.25% coupons, and warn on mixed decimal + pct-point columns!
    const couponNums = rawRows.filter((x) => x.couponRaw !== undefined && !x.couponCell?.isBpsFmt);
    const anyPercentFmt = couponNums.some((x) => x.couponCell?.isPercentFmt);
    const anyPercentSym = couponNums.some((x) => /%/.test(getCellText(x.couponCell)));
    const maxCouponAbs = couponNums.reduce((m, x) => Math.max(m, Math.abs(x.couponRaw!)), 0);
    const hasSmallDecimal = couponNums.some((x) => Math.abs(x.couponRaw!) > 0 && Math.abs(x.couponRaw!) <= 0.15 && !x.couponCell?.isPercentFmt);
    const hasPctPoint = couponNums.some((x) => Math.abs(x.couponRaw!) >= 1.0 && !x.couponCell?.isPercentFmt);
    if (!anyPercentFmt && !anyPercentSym && hasSmallDecimal && hasPctPoint) {
      scheduleWarnings.push(
        `Sheet "${sheet.name}" bond series coupon column mixes small decimal-like values (<= 0.15) with percentage points (>= 1.0); verify formatting consistency.`,
      );
    }
    // Only treat unformatted column as decimal fractions if <= 0.15 AND implied DS/Par is not ultra-low VRDB (< 3%)
    const impliedYieldSamples = rawRows
      .filter((x) => x.parRaw && x.parRaw > 0 && x.dsRaw && x.dsRaw > 0)
      .map((x) => (x.dsRaw! * effectiveMoneyScale(x.dsCell, dsScale)) / (x.parRaw! * effectiveMoneyScale(x.parCell, parScale)));
    const looksLikeVrdbColumn =
      !anyPercentFmt &&
      !anyPercentSym &&
      maxCouponAbs > 0.15 &&
      maxCouponAbs <= 0.5 ||
      (impliedYieldSamples.length > 0 && impliedYieldSamples.every((y) => y < 0.03) && maxCouponAbs <= 0.5);
    const couponIsDecimalFraction =
      !anyPercentSym &&
      !looksLikeVrdbColumn &&
      (anyPercentFmt || (maxCouponAbs > 0 && maxCouponAbs <= 0.15));

    for (const row of rawRows) {
      const mkRef = (cell: XlsxCellModel | undefined): MuniRevCellRef | undefined =>
        cell
          ? { sheet: sheet.name, address: `${colToLetter(cell.col)}${cell.row}`, label: row.seriesName, sourceKind }
          : undefined;

      let couponPct: number | undefined;
      if (row.couponRaw !== undefined) {
        if (row.couponCell?.isBpsFmt) {
          couponPct = row.couponRaw / 100;
        } else if (row.couponCell?.isPercentFmt || couponIsDecimalFraction) {
          couponPct = row.couponRaw * 100;
        } else {
          couponPct = row.couponRaw;
        }
      }

      // RT161-01: Honor inlineSuffixScaled & explicit K/M/B suffixes on every monetary series column!
      const effParScale = effectiveMoneyScale(row.parCell, parScale);
      const effDsScale = effectiveMoneyScale(row.dsCell, dsScale);
      const effMadsScale = effectiveMoneyScale(row.madsCell, madsScale);

      outSeries.push({
        seriesName: row.seriesName,
        row: row.row,
        tableIdx: currentTableIdx,
        lienTier: row.lienTier,
        parOutstanding: row.parRaw !== undefined ? row.parRaw * effParScale : undefined,
        couponPct,
        annualDebtService: row.dsRaw !== undefined ? row.dsRaw * effDsScale : undefined,
        madsContribution: row.madsRaw !== undefined ? row.madsRaw * effMadsScale : undefined,
        finalMaturityYear: row.matRaw !== undefined ? Math.trunc(row.matRaw) : undefined,
        refs: {
          parOutstanding: mkRef(row.parCell),
          couponPct: mkRef(row.couponCell),
          annualDebtService: mkRef(row.dsCell),
          madsContribution: mkRef(row.madsCell),
          finalMaturityYear: mkRef(row.matCell),
        },
      });
    }
  }
}

function pdfToSyntheticWorkbook(pdf: PdfExtractionResult): XlsxWorkbookModel {
  const sheets: XlsxSheetModel[] = [];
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
      const firstIsLabelHeader =
        /^(?:bond\s+series|series|issue|tranche|lien|metric|item|description|category|account)/i.test(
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
          cachedValue: "Bond Series",
          numFmtScale: 1n,
          isPercentFmt: false,
          staleCheckStatus: "N/A",
        });
      }
      if (tbl.headers.length + headerStartCol - 1 > maxCol) maxCol = tbl.headers.length + headerStartCol - 1;
      for (let hIdx = 0; hIdx < tbl.headers.length; hIdx++) {
        const cPos = hIdx + headerStartCol;
        const addr = `${colToLetter(cPos)}${rNum}`;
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
        const addr = `${colToLetter(cPos)}${rNum}`;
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

export function runMuniRevenueBondAudit(
  workbook: XlsxWorkbookModel,
  options: MuniRevenueBondOptions = {},
  sourceKind: "xlsx" | "pdf" = "xlsx",
): MuniRevenueBondReport {
  const clamp = (v: number | undefined, lo: number, hi: number, def: number): number =>
    v !== undefined && Number.isFinite(v) ? Math.min(hi, Math.max(lo, v)) : def;

  const minSeniorDscr = clamp(options.minSeniorDscr, 0.5, 10, 1.25);
  const minAllInDscr = clamp(options.minAllInDscr, 0.5, 10, 1.1);
  const minAbtCoverage = clamp(options.minAbtCoverage, 0.5, 10, 1.25);
  const minDaysCash = clamp(options.minDaysCash, 0, 2000, 180);
  const maxDebtToPlantPct = clamp(options.maxDebtToPlantPct, 10, 200, 80);
  const explicitMateriality =
    options.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0
      ? options.materiality
      : undefined;

  const evaluatedAtIso = new Date().toISOString();

  // Order sheets so muni/indenture sheets are scanned first
  const orderedSheets = [...workbook.sheets].sort((a, b) => {
    const aP = MUNI_SHEET_PRIORITY_RE.test(a.name) ? 0 : 1;
    const bP = MUNI_SHEET_PRIORITY_RE.test(b.name) ? 0 : 1;
    return aP - bP;
  });

  // Collect full workbook text for specificity & rejection checks
  let allText = workbook.fileName + " ";
  for (const s of orderedSheets) {
    allText += " " + s.name;
    for (const c of s.cells.values()) {
      const t = getCellText(c);
      if (t && /[A-Za-z]/.test(t)) allText += " " + t;
    }
  }

  const fields: Record<string, ExtractedField> = {};
  const detectedCcyRef: { currency?: string } = {
    currency: options.currency ? options.currency.toUpperCase() : undefined,
  };
  const series: MuniBondSeriesRow[] = [];
  const tableIdxRef = { idx: 0 };
  const scheduleWarnings: string[] = [];

  for (const sheet of orderedSheets) {
    extractSummaryFromSheet(sheet, sourceKind, fields, detectedCcyRef);
    extractBondSeriesFromSheet(sheet, sourceKind, series, tableIdxRef, scheduleWarnings);
  }

  const hasMuniAnchor = MUNI_REV_ANCHOR_RE.test(allText);
  const hasRejectDomain = REJECT_DOMAIN_RE.test(allText);
  const hasExplicitPledgedAnchor = /\b(?:net\s+pledged\s+revenues?|pledged\s+revenues?|master\s+bond\s+resolution|revenue\s+bond\s+indenture)\b/i.test(allText);

  const distinctPillars = [
    fields.netPledgedRevenues !== undefined || (fields.grossOperatingRevenues !== undefined && fields.omExpenses !== undefined),
    fields.seniorDebtService !== undefined || fields.seniorDscr !== undefined || fields.totalAllInDebtService !== undefined,
    fields.proFormaMads !== undefined || fields.abtCoverageRatio !== undefined,
    fields.dsrfRequired !== undefined || fields.dsrfFunded !== undefined,
    fields.daysCashOnHand !== undefined || fields.unrestrictedCash !== undefined,
    series.length > 0,
  ].filter(Boolean).length;

  // RT161-04: Reject unrelated domains unless explicit pledged revenue bond indenture + >= 5 distinct pillars!
  const isMuniRevenueBond =
    hasMuniAnchor && (!hasRejectDomain || (hasExplicitPledgedAnchor && distinctPillars >= 5)) && distinctPillars >= 2;

  const currency = detectedCcyRef.currency ?? "USD";

  if (!isMuniRevenueBond) {
    return {
      version: CROSSFOOT_VERSION,
      sourceName: workbook.fileName,
      sourceKind,
      evaluatedAtIso,
      overallStatus: "INCOMPLETE",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: {
        currency,
        seriesCount: 0,
        muniRevScore: 0,
        muniRevGrade: "N/A",
      },
      checks: [],
      series: [],
      warnings: [
        "No Municipal & Infrastructure Tax-Exempt Revenue Bond Indenture schedule detected (requires Net Pledged Revenues, Senior/All-In Debt Service, ABT MADS, DSRF, DCOH, or Bond Series schedule).",
      ],
    };
  }

  const warnings: string[] = [...scheduleWarnings];
  const checks: MuniRevCheck[] = [];

  const val = (k: string): number | undefined => fields[k]?.value;
  const refOf = (k: string): MuniRevCellRef | undefined => fields[k]?.ref;
  const sheetOf = (k: string): string => fields[k]?.sheetName ?? orderedSheets[0]?.name ?? "Indenture";

  const grossRev = val("grossOperatingRevenues");
  const omExp = val("omExpenses");
  const netPledgedRep = val("netPledgedRevenues");
  const seniorDs = val("seniorDebtService");
  const subDs = val("subordinateDebtService");
  const totalDsRep = val("totalAllInDebtService");
  const seniorDscrRep = val("seniorDscr");
  const allInDscrRep = val("allInDscr");
  const mads = val("proFormaMads");
  const abtRep = val("abtCoverageRatio");
  const totalPar = val("totalRevenueBondsPar");
  const avgAnnualDs = val("avgAnnualDebtService");
  const dsrfReqRep = val("dsrfRequired");
  const dsrfFunded = val("dsrfFunded");
  const unrestrictedCash = val("unrestrictedCash");
  const dcohRep = val("daysCashOnHand");
  const rrDeposit = val("renewalReplacementDeposit");
  const residualRep = val("residualSurplusCashFlow");
  const netPlant = val("netPlantInService");
  const debtToPlantRep = val("debtToPlantPct");

  const netPledgedEff =
    netPledgedRep ?? (grossRev !== undefined && omExp !== undefined ? grossRev - omExp : undefined);
  const totalDsEff =
    totalDsRep ?? (seniorDs !== undefined ? seniorDs + (subDs ?? 0) : undefined);

  const scaleAnchor = Math.max(
    Math.abs(grossRev ?? 0),
    Math.abs(netPledgedEff ?? 0),
    Math.abs(totalPar ?? 0),
    Math.abs(mads ?? 0),
    1,
  );
  const moneyTol = explicitMateriality !== undefined ? explicitMateriality : Math.max(10_000, scaleAnchor * 0.0025);
  const ratioTol = 0.02;
  const pctTol = 0.35;
  const daysTol = 1.5;

  const pushCheck = (c: Omit<MuniRevCheck, "severity">) => {
    const severity: "GREEN" | "AMBER" | "RED" = c.status === "PASS" ? "GREEN" : c.status === "WARN" ? "AMBER" : "RED";
    checks.push({ ...c, severity });
  };

  // RT161-02 & RT161-03: Strict non-negativity gate across O&M, Debt Service, Par, MADS, DSRF, Cash & R&R Deposit!
  const nonNegEntries: Array<[string, string, number | undefined]> = [
    ["omExpenses", "O&M Expenses", omExp],
    ["seniorDebtService", "Senior Debt Service", seniorDs],
    ["subordinateDebtService", "Subordinate Debt Service", subDs],
    ["totalAllInDebtService", "Total All-In Debt Service", totalDsRep],
    ["proFormaMads", "Pro-Forma MADS", mads],
    ["avgAnnualDebtService", "Average Annual Debt Service", avgAnnualDs],
    ["totalRevenueBondsPar", "Total Revenue Bonds Par", totalPar],
    ["dsrfRequired", "DSRF Required", dsrfReqRep],
    ["dsrfFunded", "DSRF Funded", dsrfFunded],
    ["unrestrictedCash", "Unrestricted Cash", unrestrictedCash],
    ["renewalReplacementDeposit", "R&R Deposit", rrDeposit],
  ];
  const negativeEntries = nonNegEntries.filter(([, , v]) => v !== undefined && v < 0);
  if (negativeEntries.length > 0) {
    pushCheck({
      id: "MUNI-NONNEGATIVE-BALANCE-PROOF",
      kind: "MUNI_REVENUE_PLEDGE",
      sheetName: sheetOf(negativeEntries[0]![0]),
      category: "Pledged Revenues & O&M Waterfall",
      title: "Non-Negative Indenture Balances & Debt Service Sign Integrity Gate",
      expectedValue: 0,
      actualValue: negativeEntries[0]![2],
      variance: negativeEntries[0]![2],
      unit: "MONEY",
      currency,
      status: "FAIL",
      detail: `Negative indenture balance/flow detected: ${negativeEntries.map(([, lbl, v]) => `${lbl} (${fmtMoney(v, currency)})`).join(", ")}.`,
      refs: negativeEntries.map(([k]) => refOf(k)).filter(Boolean) as MuniRevCellRef[],
    });
  }

  // 1. Net Pledged Revenues Proof (Gross Operating Revenues - O&M Expenses)
  if (grossRev !== undefined && omExp !== undefined && netPledgedRep !== undefined) {
    const expectedNet = grossRev - omExp;
    const variance = netPledgedRep - expectedNet;
    const ok = Math.abs(variance) <= moneyTol && grossRev > 0 && omExp >= 0;
    pushCheck({
      id: "MUNI-NET-REVENUE-PROOF",
      kind: "MUNI_REVENUE_PLEDGE",
      sheetName: sheetOf("netPledgedRevenues"),
      category: "Pledged Revenues & O&M Waterfall",
      title: "Net Pledged Revenues Bridge (Gross Revenues − O&M Expenses)",
      expectedValue: expectedNet,
      actualValue: netPledgedRep,
      variance,
      unit: "MONEY",
      currency,
      status: ok ? "PASS" : "FAIL",
      detail: `${fmtMoney(grossRev, currency)} − ${fmtMoney(omExp, currency)} = ${fmtMoney(expectedNet, currency)} vs Reported ${fmtMoney(netPledgedRep, currency)}.`,
      refs: [refOf("grossOperatingRevenues"), refOf("omExpenses"), refOf("netPledgedRevenues")].filter(Boolean) as MuniRevCellRef[],
    });
  }

  // 2. Total All-In Debt Service Proof (Senior + Subordinate)
  if (seniorDs !== undefined && subDs !== undefined && totalDsRep !== undefined) {
    const expectedTotalDs = seniorDs + subDs;
    const variance = totalDsRep - expectedTotalDs;
    const ok = Math.abs(variance) <= moneyTol && seniorDs >= 0 && subDs >= 0;
    pushCheck({
      id: "MUNI-TOTAL-DS-PROOF",
      kind: "MUNI_REVENUE_PLEDGE",
      sheetName: sheetOf("totalAllInDebtService"),
      category: "Pledged Revenues & O&M Waterfall",
      title: "Total All-In Debt Service Proof (Senior Lien + Subordinate Lien)",
      expectedValue: expectedTotalDs,
      actualValue: totalDsRep,
      variance,
      unit: "MONEY",
      currency,
      status: ok ? "PASS" : "FAIL",
      detail: `Senior ${fmtMoney(seniorDs, currency)} + Subordinate ${fmtMoney(subDs, currency)} = ${fmtMoney(expectedTotalDs, currency)} vs Reported ${fmtMoney(totalDsRep, currency)}.`,
      refs: [refOf("seniorDebtService"), refOf("subordinateDebtService"), refOf("totalAllInDebtService")].filter(Boolean) as MuniRevCellRef[],
    });
  }

  // 3. Senior Lien DSCR Computation & Rate Covenant Proof
  let computedSeniorDscr: number | undefined;
  if (netPledgedEff !== undefined && seniorDs !== undefined) {
    if (seniorDs <= 0) {
      pushCheck({
        id: "MUNI-SENIOR-DSCR-PROOF",
        kind: "MUNI_RATE_COVENANT",
        sheetName: sheetOf("seniorDebtService"),
        category: "Senior & All-In Rate Covenants",
        title: "Senior Lien DSCR Computation Proof",
        actualValue: seniorDs,
        unit: "MONEY",
        currency,
        status: "FAIL",
        detail: `Invalid non-positive Senior Debt Service denominator (${fmtMoney(seniorDs, currency)}).`,
        refs: [refOf("netPledgedRevenues"), refOf("seniorDebtService")].filter(Boolean) as MuniRevCellRef[],
      });
    } else {
      computedSeniorDscr = netPledgedEff / seniorDs;
      if (seniorDscrRep !== undefined) {
        const variance = seniorDscrRep - computedSeniorDscr;
        pushCheck({
          id: "MUNI-SENIOR-DSCR-PROOF",
          kind: "MUNI_RATE_COVENANT",
          sheetName: sheetOf("seniorDscr"),
          category: "Senior & All-In Rate Covenants",
          title: "Senior Lien DSCR Proof (Net Pledged Revenues / Senior Debt Service)",
          expectedValue: computedSeniorDscr,
          actualValue: seniorDscrRep,
          variance,
          unit: "MULTIPLE",
          status: Math.abs(variance) <= ratioTol ? "PASS" : "FAIL",
          detail: `Computed ${fmtMult(computedSeniorDscr)} vs Reported ${fmtMult(seniorDscrRep)}.`,
          refs: [refOf("netPledgedRevenues"), refOf("seniorDebtService"), refOf("seniorDscr")].filter(Boolean) as MuniRevCellRef[],
        });
      }
    }
  }
  const effSeniorDscr = computedSeniorDscr ?? seniorDscrRep;
  if (effSeniorDscr !== undefined) {
    const status: MuniRevCheckStatus =
      effSeniorDscr < minSeniorDscr ? "FAIL" : effSeniorDscr < minSeniorDscr + 0.1 ? "WARN" : "PASS";
    pushCheck({
      id: "MUNI-SENIOR-RATE-COVENANT",
      kind: "MUNI_RATE_COVENANT",
      sheetName: sheetOf("seniorDscr"),
      category: "Senior & All-In Rate Covenants",
      title: `Senior Lien Rate Covenant (>= ${minSeniorDscr.toFixed(2)}x)`,
      expectedValue: minSeniorDscr,
      actualValue: effSeniorDscr,
      variance: effSeniorDscr - minSeniorDscr,
      unit: "MULTIPLE",
      status,
      detail:
        effSeniorDscr < 1.0
          ? `CRITICAL RATE COVENANT & PAYMENT COVERAGE BREACH: Senior DSCR ${fmtMult(effSeniorDscr)} < 1.00x (insufficient pledged revenues!).`
          : effSeniorDscr < minSeniorDscr
            ? `Senior Rate Covenant BREACH: ${fmtMult(effSeniorDscr)} < ${fmtMult(minSeniorDscr)} (requires independent rate consultant / toll or tariff increase).`
            : `Senior Lien DSCR ${fmtMult(effSeniorDscr)} meets Rate Covenant (>= ${fmtMult(minSeniorDscr)}).`,
      refs: [refOf("seniorDscr"), refOf("netPledgedRevenues"), refOf("seniorDebtService")].filter(Boolean) as MuniRevCellRef[],
    });
  }

  // 4. All-In DSCR Computation & Covenant Proof
  let computedAllInDscr: number | undefined;
  if (netPledgedEff !== undefined && totalDsEff !== undefined) {
    if (totalDsEff <= 0) {
      pushCheck({
        id: "MUNI-ALLIN-DSCR-PROOF",
        kind: "MUNI_RATE_COVENANT",
        sheetName: sheetOf("totalAllInDebtService"),
        category: "Senior & All-In Rate Covenants",
        title: "All-In DSCR Computation Proof",
        actualValue: totalDsEff,
        unit: "MONEY",
        currency,
        status: "FAIL",
        detail: `Invalid non-positive Total All-In Debt Service denominator (${fmtMoney(totalDsEff, currency)}).`,
        refs: [refOf("netPledgedRevenues"), refOf("totalAllInDebtService")].filter(Boolean) as MuniRevCellRef[],
      });
    } else {
      computedAllInDscr = netPledgedEff / totalDsEff;
      if (allInDscrRep !== undefined) {
        const variance = allInDscrRep - computedAllInDscr;
        pushCheck({
          id: "MUNI-ALLIN-DSCR-PROOF",
          kind: "MUNI_RATE_COVENANT",
          sheetName: sheetOf("allInDscr"),
          category: "Senior & All-In Rate Covenants",
          title: "All-In DSCR Proof (Net Pledged Revenues / Total All-In Debt Service)",
          expectedValue: computedAllInDscr,
          actualValue: allInDscrRep,
          variance,
          unit: "MULTIPLE",
          status: Math.abs(variance) <= ratioTol ? "PASS" : "FAIL",
          detail: `Computed ${fmtMult(computedAllInDscr)} vs Reported ${fmtMult(allInDscrRep)}.`,
          refs: [refOf("netPledgedRevenues"), refOf("totalAllInDebtService"), refOf("allInDscr")].filter(Boolean) as MuniRevCellRef[],
        });
      }
    }
  }
  const effAllInDscr = computedAllInDscr ?? allInDscrRep;
  if (effAllInDscr !== undefined) {
    const status: MuniRevCheckStatus =
      effAllInDscr < minAllInDscr ? "FAIL" : effAllInDscr < minAllInDscr + 0.08 ? "WARN" : "PASS";
    pushCheck({
      id: "MUNI-ALLIN-RATE-COVENANT",
      kind: "MUNI_RATE_COVENANT",
      sheetName: sheetOf("allInDscr"),
      category: "Senior & All-In Rate Covenants",
      title: `All-In Debt Service Coverage Covenant (>= ${minAllInDscr.toFixed(2)}x)`,
      expectedValue: minAllInDscr,
      actualValue: effAllInDscr,
      variance: effAllInDscr - minAllInDscr,
      unit: "MULTIPLE",
      status,
      detail: `All-In DSCR ${fmtMult(effAllInDscr)} vs Minimum ${fmtMult(minAllInDscr)}.`,
      refs: [refOf("allInDscr"), refOf("netPledgedRevenues"), refOf("totalAllInDebtService")].filter(Boolean) as MuniRevCellRef[],
    });
  }

  // 5. Additional Bonds Test (ABT) MADS Coverage Proof & Covenant
  let computedAbt: number | undefined;
  if (netPledgedEff !== undefined && mads !== undefined) {
    if (mads <= 0) {
      pushCheck({
        id: "MUNI-ABT-PROOF",
        kind: "MUNI_ABT_DSRF",
        sheetName: sheetOf("proFormaMads"),
        category: "Additional Bonds Test (ABT) & IRS DSRF",
        title: "Additional Bonds Test (ABT) MADS Coverage Proof",
        actualValue: mads,
        unit: "MONEY",
        currency,
        status: "FAIL",
        detail: `Invalid non-positive Pro-Forma MADS denominator (${fmtMoney(mads, currency)}).`,
        refs: [refOf("netPledgedRevenues"), refOf("proFormaMads")].filter(Boolean) as MuniRevCellRef[],
      });
    } else {
      computedAbt = netPledgedEff / mads;
      if (abtRep !== undefined) {
        const variance = abtRep - computedAbt;
        pushCheck({
          id: "MUNI-ABT-PROOF",
          kind: "MUNI_ABT_DSRF",
          sheetName: sheetOf("abtCoverageRatio"),
          category: "Additional Bonds Test (ABT) & IRS DSRF",
          title: "ABT MADS Coverage Proof (Net Pledged Revenues / Pro-Forma MADS)",
          expectedValue: computedAbt,
          actualValue: abtRep,
          variance,
          unit: "MULTIPLE",
          status: Math.abs(variance) <= ratioTol ? "PASS" : "FAIL",
          detail: `Computed ${fmtMult(computedAbt)} vs Reported ${fmtMult(abtRep)}.`,
          refs: [refOf("netPledgedRevenues"), refOf("proFormaMads"), refOf("abtCoverageRatio")].filter(Boolean) as MuniRevCellRef[],
        });
      }
    }
  }
  const effAbt = computedAbt ?? abtRep;
  if (effAbt !== undefined) {
    const status: MuniRevCheckStatus = effAbt < minAbtCoverage ? "FAIL" : effAbt < minAbtCoverage + 0.1 ? "WARN" : "PASS";
    pushCheck({
      id: "MUNI-ABT-COVENANT",
      kind: "MUNI_ABT_DSRF",
      sheetName: sheetOf("abtCoverageRatio"),
      category: "Additional Bonds Test (ABT) & IRS DSRF",
      title: `Additional Bonds Test (ABT) Parity Issuance Gate (>= ${minAbtCoverage.toFixed(2)}x MADS)`,
      expectedValue: minAbtCoverage,
      actualValue: effAbt,
      variance: effAbt - minAbtCoverage,
      unit: "MULTIPLE",
      status,
      detail:
        effAbt < minAbtCoverage
          ? `ABT BREACH: Pro-Forma MADS Coverage ${fmtMult(effAbt)} < ${fmtMult(minAbtCoverage)} — additional parity debt issuance is BLOCKED under the Master Bond Resolution.`
          : `Pro-Forma MADS Coverage ${fmtMult(effAbt)} satisfies ABT (>= ${fmtMult(minAbtCoverage)}).`,
      refs: [refOf("abtCoverageRatio"), refOf("proFormaMads"), refOf("netPledgedRevenues")].filter(Boolean) as MuniRevCellRef[],
    });
  }

  // 6. IRS §148(d) Lesser-of-3-Prong DSRF Proof & Funding Check (RT161-06: require all 3/3 prongs for full PASS!)
  const prongDetails: Array<{ label: string; value: number }> = [];
  const missingProngs: string[] = [];
  if (totalPar !== undefined && totalPar > 0) prongDetails.push({ label: "10% Par", value: 0.1 * totalPar });
  else missingProngs.push("10% Par");
  if (mads !== undefined && mads > 0) prongDetails.push({ label: "100% MADS", value: 1.0 * mads });
  else missingProngs.push("100% MADS");
  if (avgAnnualDs !== undefined && avgAnnualDs > 0) prongDetails.push({ label: "125% Avg DS", value: 1.25 * avgAnnualDs });
  else missingProngs.push("125% Avg DS");
  const irs3ProngCap = prongDetails.length > 0 ? Math.min(...prongDetails.map((p) => p.value)) : undefined;

  if (irs3ProngCap !== undefined && dsrfReqRep !== undefined) {
    const variance = dsrfReqRep - irs3ProngCap;
    const withinTol = Math.abs(variance) <= moneyTol && dsrfReqRep >= 0;
    const status: MuniRevCheckStatus = !withinTol ? "FAIL" : prongDetails.length < 3 ? "WARN" : "PASS";
    const prongList = prongDetails.map((p) => p.label).join(", ");
    pushCheck({
      id: "MUNI-DSRF-3PRONG-PROOF",
      kind: "MUNI_ABT_DSRF",
      sheetName: sheetOf("dsrfRequired"),
      category: "Additional Bonds Test (ABT) & IRS DSRF",
      title: `IRS §148(d) 3-Prong DSRF Requirement Proof (${prongDetails.length}/3 prongs: min(${prongList}))`,
      expectedValue: irs3ProngCap,
      actualValue: dsrfReqRep,
      variance,
      unit: "MONEY",
      currency,
      status,
      detail:
        !withinTol
          ? `IRS ${prongDetails.length}-Prong Cap ${fmtMoney(irs3ProngCap, currency)} vs Reported Required DSRF ${fmtMoney(dsrfReqRep, currency)}.`
          : prongDetails.length < 3
            ? `Partial IRS §148(d) verification (${prongDetails.length}/3 prongs verified: ${fmtMoney(irs3ProngCap, currency)}); missing ${missingProngs.join(" & ")} — full tax-exempt arbitrage compliance requires all 3 prongs.`
            : `IRS 3-Prong Cap ${fmtMoney(irs3ProngCap, currency)} matches Reported Required DSRF ${fmtMoney(dsrfReqRep, currency)}.`,
      refs: [refOf("totalRevenueBondsPar"), refOf("proFormaMads"), refOf("avgAnnualDebtService"), refOf("dsrfRequired")].filter(Boolean) as MuniRevCellRef[],
    });
  }

  const effDsrfReq = dsrfReqRep ?? irs3ProngCap;
  if (effDsrfReq !== undefined && dsrfFunded !== undefined) {
    const shortfall = dsrfFunded - effDsrfReq;
    const overIrsCap = irs3ProngCap !== undefined && dsrfFunded > irs3ProngCap + Math.max(moneyTol, irs3ProngCap * 0.01);
    const negDsrf = effDsrfReq < 0 || dsrfFunded < 0;
    const status: MuniRevCheckStatus = negDsrf || shortfall < -moneyTol ? "FAIL" : overIrsCap ? "WARN" : "PASS";
    pushCheck({
      id: "MUNI-DSRF-FUNDING-PROOF",
      kind: "MUNI_ABT_DSRF",
      sheetName: sheetOf("dsrfFunded"),
      category: "Additional Bonds Test (ABT) & IRS DSRF",
      title: "DSRF Cash & Investments Funding Adequacy Proof",
      expectedValue: effDsrfReq,
      actualValue: dsrfFunded,
      variance: shortfall,
      unit: "MONEY",
      currency,
      status,
      detail:
        negDsrf
          ? `INVALID NEGATIVE DSRF: Funded ${fmtMoney(dsrfFunded, currency)} / Required ${fmtMoney(effDsrfReq, currency)}.`
          : shortfall < -moneyTol
            ? `DSRF DEFICIENCY: Funded ${fmtMoney(dsrfFunded, currency)} < Required ${fmtMoney(effDsrfReq, currency)} (shortfall ${fmtMoney(-shortfall, currency)}).`
            : overIrsCap
              ? `Funded DSRF (${fmtMoney(dsrfFunded, currency)}) exceeds IRS §148(d) reasonably required reserve cap (${fmtMoney(irs3ProngCap, currency)}) — arbitrage rebate / yield-restriction risk.`
              : `Funded DSRF ${fmtMoney(dsrfFunded, currency)} fully covers Required ${fmtMoney(effDsrfReq, currency)}.`,
      refs: [refOf("dsrfFunded"), refOf("dsrfRequired")].filter(Boolean) as MuniRevCellRef[],
    });
  }

  // 7. Days Cash on Hand (DCOH) Proof & Liquidity Floor
  let computedDcoh: number | undefined;
  if (unrestrictedCash !== undefined && omExp !== undefined) {
    if (omExp <= 0) {
      pushCheck({
        id: "MUNI-DCOH-PROOF",
        kind: "MUNI_LIQUIDITY_WATERFALL",
        sheetName: sheetOf("omExpenses"),
        category: "Liquidity (DCOH) & Flow-of-Funds",
        title: "Days Cash on Hand (DCOH) Computation Proof",
        actualValue: omExp,
        unit: "MONEY",
        currency,
        status: "FAIL",
        detail: `Invalid non-positive O&M Expense denominator (${fmtMoney(omExp, currency)}) for DCOH.`,
        refs: [refOf("unrestrictedCash"), refOf("omExpenses")].filter(Boolean) as MuniRevCellRef[],
      });
    } else {
      computedDcoh = unrestrictedCash / (omExp / 365);
      if (dcohRep !== undefined) {
        const variance = dcohRep - computedDcoh;
        pushCheck({
          id: "MUNI-DCOH-PROOF",
          kind: "MUNI_LIQUIDITY_WATERFALL",
          sheetName: sheetOf("daysCashOnHand"),
          category: "Liquidity (DCOH) & Flow-of-Funds",
          title: "Days Cash on Hand Proof (Unrestricted Cash / [O&M / 365])",
          expectedValue: computedDcoh,
          actualValue: dcohRep,
          variance,
          unit: "DAYS",
          status: Math.abs(variance) <= daysTol ? "PASS" : "FAIL",
          detail: `Computed ${fmtDays(computedDcoh)} vs Reported ${fmtDays(dcohRep)}.`,
          refs: [refOf("unrestrictedCash"), refOf("omExpenses"), refOf("daysCashOnHand")].filter(Boolean) as MuniRevCellRef[],
        });
      }
    }
  }
  const effDcoh = computedDcoh ?? dcohRep;
  if (effDcoh !== undefined) {
    const status: MuniRevCheckStatus = effDcoh < Math.min(90, minDaysCash) ? "FAIL" : effDcoh < minDaysCash ? "WARN" : "PASS";
    pushCheck({
      id: "MUNI-DCOH-LIQUIDITY",
      kind: "MUNI_LIQUIDITY_WATERFALL",
      sheetName: sheetOf("daysCashOnHand"),
      category: "Liquidity (DCOH) & Flow-of-Funds",
      title: `Unrestricted Liquidity Threshold (DCOH >= ${minDaysCash.toFixed(0)} days)`,
      expectedValue: minDaysCash,
      actualValue: effDcoh,
      variance: effDcoh - minDaysCash,
      unit: "DAYS",
      status,
      detail: `Days Cash on Hand ${fmtDays(effDcoh)} vs Target ${fmtDays(minDaysCash, 0)}.`,
      refs: [refOf("daysCashOnHand"), refOf("unrestrictedCash")].filter(Boolean) as MuniRevCellRef[],
    });
  }

  // 8. Flow-of-Funds Residual Surplus Waterfall Proof (Net Pledged - Total All-In DS - R&R Deposit)
  if (netPledgedEff !== undefined && totalDsEff !== undefined && (rrDeposit !== undefined || residualRep !== undefined)) {
    const expectedResidual = netPledgedEff - totalDsEff - (rrDeposit ?? 0);
    const invalidNegRr = rrDeposit !== undefined && rrDeposit < 0;
    if (residualRep !== undefined) {
      const variance = residualRep - expectedResidual;
      const ok = !invalidNegRr && Math.abs(variance) <= moneyTol && expectedResidual >= -moneyTol;
      pushCheck({
        id: "MUNI-FLOW-OF-FUNDS-PROOF",
        kind: "MUNI_LIQUIDITY_WATERFALL",
        sheetName: sheetOf("residualSurplusCashFlow"),
        category: "Liquidity (DCOH) & Flow-of-Funds",
        title: "Flow-of-Funds Residual Surplus Proof (Net Pledged − All-In DS − R&R Deposit)",
        expectedValue: expectedResidual,
        actualValue: residualRep,
        variance,
        unit: "MONEY",
        currency,
        status: ok ? "PASS" : "FAIL",
        detail: invalidNegRr
          ? `INVALID NEGATIVE R&R DEPOSIT (${fmtMoney(rrDeposit, currency)}) inflating residual surplus.`
          : expectedResidual < -moneyTol
            ? `WATERFALL DEFICIT: Net Pledged (${fmtMoney(netPledgedEff, currency)}) − All-In DS (${fmtMoney(totalDsEff, currency)}) − R&R (${fmtMoney(rrDeposit ?? 0, currency)}) = ${fmtMoney(expectedResidual, currency)} (negative residual!).`
            : `Computed Residual ${fmtMoney(expectedResidual, currency)} vs Reported ${fmtMoney(residualRep, currency)}.`,
        refs: [refOf("netPledgedRevenues"), refOf("totalAllInDebtService"), refOf("renewalReplacementDeposit"), refOf("residualSurplusCashFlow")].filter(Boolean) as MuniRevCellRef[],
      });
    } else if (expectedResidual < -moneyTol || invalidNegRr) {
      pushCheck({
        id: "MUNI-FLOW-OF-FUNDS-PROOF",
        kind: "MUNI_LIQUIDITY_WATERFALL",
        sheetName: sheetOf("renewalReplacementDeposit"),
        category: "Liquidity (DCOH) & Flow-of-Funds",
        title: "Flow-of-Funds Residual Surplus Proof (Net Pledged − All-In DS − R&R Deposit)",
        expectedValue: 0,
        actualValue: expectedResidual,
        variance: expectedResidual,
        unit: "MONEY",
        currency,
        status: "FAIL",
        detail: invalidNegRr
          ? `INVALID NEGATIVE R&R DEPOSIT (${fmtMoney(rrDeposit, currency)}).`
          : `WATERFALL DEFICIT: Residual surplus after All-In DS and R&R Deposit is ${fmtMoney(expectedResidual, currency)}.`,
        refs: [refOf("netPledgedRevenues"), refOf("totalAllInDebtService"), refOf("renewalReplacementDeposit")].filter(Boolean) as MuniRevCellRef[],
      });
    }
  }

  // 9. Debt-to-Net-Plant Leverage Proof & Cap
  let computedDebtToPlant: number | undefined;
  if (totalPar !== undefined && netPlant !== undefined) {
    if (netPlant <= 0 || totalPar < 0) {
      pushCheck({
        id: "MUNI-DEBT-TO-PLANT-PROOF",
        kind: "MUNI_LIQUIDITY_WATERFALL",
        sheetName: totalPar < 0 ? sheetOf("totalRevenueBondsPar") : sheetOf("netPlantInService"),
        category: "Liquidity (DCOH) & Flow-of-Funds",
        title: "Debt-to-Net-Plant Leverage Proof",
        actualValue: totalPar < 0 ? totalPar : netPlant,
        unit: "MONEY",
        currency,
        status: "FAIL",
        detail:
          totalPar < 0
            ? `Invalid negative Total Revenue Bonds Par (${fmtMoney(totalPar, currency)}) in Debt-to-Net-Plant ratio.`
            : `Invalid non-positive Net Plant in Service denominator (${fmtMoney(netPlant, currency)}).`,
        refs: [refOf("totalRevenueBondsPar"), refOf("netPlantInService")].filter(Boolean) as MuniRevCellRef[],
      });
    } else {
      computedDebtToPlant = (totalPar / netPlant) * 100;
      if (debtToPlantRep !== undefined) {
        const variance = debtToPlantRep - computedDebtToPlant;
        pushCheck({
          id: "MUNI-DEBT-TO-PLANT-PROOF",
          kind: "MUNI_LIQUIDITY_WATERFALL",
          sheetName: sheetOf("debtToPlantPct"),
          category: "Liquidity (DCOH) & Flow-of-Funds",
          title: "Debt-to-Net-Plant Proof (Total Bonds Par / Net Plant in Service)",
          expectedValue: computedDebtToPlant,
          actualValue: debtToPlantRep,
          variance,
          unit: "PCT",
          status: Math.abs(variance) <= pctTol ? "PASS" : "FAIL",
          detail: `Computed ${fmtPct(computedDebtToPlant)} vs Reported ${fmtPct(debtToPlantRep)}.`,
          refs: [refOf("totalRevenueBondsPar"), refOf("netPlantInService"), refOf("debtToPlantPct")].filter(Boolean) as MuniRevCellRef[],
        });
      }
    }
  }
  const effDebtToPlant = computedDebtToPlant ?? debtToPlantRep;
  if (effDebtToPlant !== undefined) {
    const status: MuniRevCheckStatus =
      effDebtToPlant < 0 || effDebtToPlant > maxDebtToPlantPct + 15 ? "FAIL" : effDebtToPlant > maxDebtToPlantPct ? "WARN" : "PASS";
    pushCheck({
      id: "MUNI-DEBT-TO-PLANT-CAP",
      kind: "MUNI_LIQUIDITY_WATERFALL",
      sheetName: sheetOf("debtToPlantPct"),
      category: "Liquidity (DCOH) & Flow-of-Funds",
      title: `Capital Leverage Cap (Debt-to-Net-Plant <= ${maxDebtToPlantPct.toFixed(0)}%)`,
      expectedValue: maxDebtToPlantPct,
      actualValue: effDebtToPlant,
      variance: effDebtToPlant - maxDebtToPlantPct,
      unit: "PCT",
      status,
      detail:
        effDebtToPlant < 0
          ? `INVALID NEGATIVE Debt-to-Net-Plant Ratio (${fmtPct(effDebtToPlant)}).`
          : `Debt-to-Net-Plant ${fmtPct(effDebtToPlant)} vs Threshold ${fmtPct(maxDebtToPlantPct, 0)}.`,
      refs: [refOf("debtToPlantPct"), refOf("totalRevenueBondsPar"), refOf("netPlantInService")].filter(Boolean) as MuniRevCellRef[],
    });
  }

  // 10. Multi-Series Bond Debt Schedule Tie-Out (RT161-05 & RT161-09: All tables aggregated, Senior/Sub exclusive lien, MADS tie-out & schedule sanity!)
  let scheduleTotalPar: number | undefined;
  let scheduleTotalAnnualDs: number | undefined;
  let scheduleSeniorAnnualDs: number | undefined;
  let scheduleSubAnnualDs: number | undefined;

  if (series.length > 0) {
    const distinctTables = new Set(series.map((s) => s.tableIdx));
    if (distinctTables.size > 1) {
      warnings.push(
        `Detected ${distinctTables.size} separate Bond Series Schedule tables (${series.length} total series); aggregating all series across schedules for reconciliation.`,
      );
    }

    // RT161-09: Schedule sanity check (negative Par/DS/MADS, duplicate series names within same table, invalid coupons & maturities)
    const sanityErrors: string[] = [];
    const sanityWarnings: string[] = [];
    const sanityRefs: MuniRevCellRef[] = [];
    const seenKeys = new Set<string>();
    for (const s of series) {
      const normKey = `${s.tableIdx}::${s.seriesName.trim().toLowerCase().replace(/\s+/g, " ")}`;
      if (seenKeys.has(normKey)) {
        sanityErrors.push(`Duplicate bond series "${s.seriesName}"`);
        if (s.refs.parOutstanding) sanityRefs.push(s.refs.parOutstanding);
      }
      seenKeys.add(normKey);

      if (s.parOutstanding !== undefined && s.parOutstanding < 0) {
        sanityErrors.push(`Negative Par on "${s.seriesName}" (${fmtMoney(s.parOutstanding, currency)})`);
        if (s.refs.parOutstanding) sanityRefs.push(s.refs.parOutstanding);
      }
      if (s.annualDebtService !== undefined && s.annualDebtService < 0) {
        sanityErrors.push(`Negative Annual DS on "${s.seriesName}" (${fmtMoney(s.annualDebtService, currency)})`);
        if (s.refs.annualDebtService) sanityRefs.push(s.refs.annualDebtService);
      }
      if (s.madsContribution !== undefined && s.madsContribution < 0) {
        sanityErrors.push(`Negative MADS on "${s.seriesName}" (${fmtMoney(s.madsContribution, currency)})`);
        if (s.refs.madsContribution) sanityRefs.push(s.refs.madsContribution);
      }
      if (s.couponPct !== undefined && (s.couponPct < 0 || s.couponPct > 25)) {
        sanityErrors.push(`Invalid coupon ${fmtPct(s.couponPct)} on "${s.seriesName}"`);
        if (s.refs.couponPct) sanityRefs.push(s.refs.couponPct);
      } else if (s.couponPct !== undefined && s.couponPct > 15) {
        sanityWarnings.push(`Elevated tax-exempt coupon ${fmtPct(s.couponPct)} on "${s.seriesName}"`);
        if (s.refs.couponPct) sanityRefs.push(s.refs.couponPct);
      }
      if (s.finalMaturityYear !== undefined && (s.finalMaturityYear < 1980 || s.finalMaturityYear > 2100)) {
        sanityErrors.push(`Implausible maturity year ${s.finalMaturityYear} on "${s.seriesName}"`);
        if (s.refs.finalMaturityYear) sanityRefs.push(s.refs.finalMaturityYear);
      }
    }
    if (sanityErrors.length > 0 || sanityWarnings.length > 0) {
      pushCheck({
        id: "MUNI-SCHEDULE-SANITY-PROOF",
        kind: "MUNI_BOND_SCHEDULE",
        sheetName: sanityRefs[0]?.sheet ?? series[0]!.refs.parOutstanding?.sheet ?? orderedSheets[0]?.name ?? "Schedule",
        category: "Multi-Series Revenue Bond Schedule",
        title: "Bond Series Schedule Integrity (No Duplicates, Negative Balances, Invalid Coupons or Maturities)",
        expectedValue: 0,
        actualValue: sanityErrors.length + sanityWarnings.length,
        variance: sanityErrors.length + sanityWarnings.length,
        unit: "COUNT",
        status: sanityErrors.length > 0 ? "FAIL" : "WARN",
        detail: [...sanityErrors, ...sanityWarnings].slice(0, 6).join("; "),
        refs: sanityRefs.slice(0, 10),
      });
    }

    const parRows = series.filter((s) => s.parOutstanding !== undefined);
    const dsRows = series.filter((s) => s.annualDebtService !== undefined);
    const madsRows = series.filter((s) => s.madsContribution !== undefined);

    if (parRows.length > 0) {
      scheduleTotalPar = parRows.reduce((acc, s) => acc + s.parOutstanding!, 0);
      if (totalPar !== undefined) {
        const variance = scheduleTotalPar - totalPar;
        pushCheck({
          id: "MUNI-SCHEDULE-PAR-PROOF",
          kind: "MUNI_BOND_SCHEDULE",
          sheetName: parRows[0]!.refs.parOutstanding?.sheet ?? sheetOf("totalRevenueBondsPar"),
          category: "Multi-Series Revenue Bond Schedule",
          title: "Bond Series Schedule Par Tie-Out vs Summary Total Par",
          expectedValue: totalPar,
          actualValue: scheduleTotalPar,
          variance,
          unit: "MONEY",
          currency,
          status: Math.abs(variance) <= moneyTol ? "PASS" : "FAIL",
          detail: `Sum of ${parRows.length} bond series (${fmtMoney(scheduleTotalPar, currency)}) vs Summary Total Par (${fmtMoney(totalPar, currency)}).`,
          refs: [refOf("totalRevenueBondsPar"), ...parRows.map((s) => s.refs.parOutstanding)].filter(Boolean) as MuniRevCellRef[],
        });
      }
    }

    if (dsRows.length > 0) {
      scheduleTotalAnnualDs = dsRows.reduce((acc, s) => acc + s.annualDebtService!, 0);
      // RT161-05: Classify subordinate/junior/second FIRST so "Senior-Subordinate" never double-counts in both seniorRows and subRows!
      const isSubLien = (tier: string | undefined): boolean =>
        Boolean(tier && /\b(?:sub|subordinate|subordinated|junior|second|2nd|mezz(?:anine)?)\b/i.test(tier));
      const isSeniorLien = (tier: string | undefined): boolean =>
        Boolean(tier && !isSubLien(tier) && /\b(?:senior|first|1st|parity)\b/i.test(tier));

      const subRows = dsRows.filter((s) => isSubLien(s.lienTier));
      const seniorRows = dsRows.filter((s) => isSeniorLien(s.lienTier));
      if (seniorRows.length > 0) scheduleSeniorAnnualDs = seniorRows.reduce((acc, s) => acc + s.annualDebtService!, 0);
      if (subRows.length > 0) scheduleSubAnnualDs = subRows.reduce((acc, s) => acc + s.annualDebtService!, 0);

      if (totalDsEff !== undefined) {
        const variance = scheduleTotalAnnualDs - totalDsEff;
        pushCheck({
          id: "MUNI-SCHEDULE-DS-PROOF",
          kind: "MUNI_BOND_SCHEDULE",
          sheetName: dsRows[0]!.refs.annualDebtService?.sheet ?? sheetOf("totalAllInDebtService"),
          category: "Multi-Series Revenue Bond Schedule",
          title: "Bond Series Schedule Annual Debt Service Tie-Out vs Summary All-In DS",
          expectedValue: totalDsEff,
          actualValue: scheduleTotalAnnualDs,
          variance,
          unit: "MONEY",
          currency,
          status: Math.abs(variance) <= moneyTol ? "PASS" : "FAIL",
          detail: `Sum of ${dsRows.length} series Annual DS (${fmtMoney(scheduleTotalAnnualDs, currency)}) vs Summary All-In DS (${fmtMoney(totalDsEff, currency)}).`,
          refs: [refOf("totalAllInDebtService"), ...dsRows.map((s) => s.refs.annualDebtService)].filter(Boolean) as MuniRevCellRef[],
        });
      }

      if (scheduleSeniorAnnualDs !== undefined && seniorDs !== undefined) {
        const variance = scheduleSeniorAnnualDs - seniorDs;
        pushCheck({
          id: "MUNI-SCHEDULE-SENIOR-LIEN-PROOF",
          kind: "MUNI_BOND_SCHEDULE",
          sheetName: seniorRows[0]!.refs.annualDebtService?.sheet ?? sheetOf("seniorDebtService"),
          category: "Multi-Series Revenue Bond Schedule",
          title: "Senior Lien Series Annual DS Tie-Out vs Summary Senior Debt Service",
          expectedValue: seniorDs,
          actualValue: scheduleSeniorAnnualDs,
          variance,
          unit: "MONEY",
          currency,
          status: Math.abs(variance) <= moneyTol ? "PASS" : "FAIL",
          detail: `Senior-lien series sum (${fmtMoney(scheduleSeniorAnnualDs, currency)}) vs Summary Senior DS (${fmtMoney(seniorDs, currency)}).`,
          refs: [refOf("seniorDebtService"), ...seniorRows.map((s) => s.refs.annualDebtService)].filter(Boolean) as MuniRevCellRef[],
        });
      }

      // RT161-05: Subordinate Lien Annual DS tie-out vs Summary Subordinate Debt Service!
      if (scheduleSubAnnualDs !== undefined && subDs !== undefined) {
        const variance = scheduleSubAnnualDs - subDs;
        pushCheck({
          id: "MUNI-SCHEDULE-SUB-LIEN-PROOF",
          kind: "MUNI_BOND_SCHEDULE",
          sheetName: subRows[0]!.refs.annualDebtService?.sheet ?? sheetOf("subordinateDebtService"),
          category: "Multi-Series Revenue Bond Schedule",
          title: "Subordinate Lien Series Annual DS Tie-Out vs Summary Subordinate Debt Service",
          expectedValue: subDs,
          actualValue: scheduleSubAnnualDs,
          variance,
          unit: "MONEY",
          currency,
          status: Math.abs(variance) <= moneyTol ? "PASS" : "FAIL",
          detail: `Subordinate-lien series sum (${fmtMoney(scheduleSubAnnualDs, currency)}) vs Summary Subordinate DS (${fmtMoney(subDs, currency)}).`,
          refs: [refOf("subordinateDebtService"), ...subRows.map((s) => s.refs.annualDebtService)].filter(Boolean) as MuniRevCellRef[],
        });
      }
    }

    // RT161-05: Series MADS Contribution sum tie-out vs Summary Pro-Forma MADS!
    if (madsRows.length > 0 && mads !== undefined) {
      const scheduleTotalMads = madsRows.reduce((acc, s) => acc + s.madsContribution!, 0);
      const variance = scheduleTotalMads - mads;
      pushCheck({
        id: "MUNI-SCHEDULE-MADS-PROOF",
        kind: "MUNI_BOND_SCHEDULE",
        sheetName: madsRows[0]!.refs.madsContribution?.sheet ?? sheetOf("proFormaMads"),
        category: "Multi-Series Revenue Bond Schedule",
        title: "Bond Series Schedule MADS Tie-Out vs Summary Pro-Forma MADS",
        expectedValue: mads,
        actualValue: scheduleTotalMads,
        variance,
        unit: "MONEY",
        currency,
        status: Math.abs(variance) <= moneyTol ? "PASS" : "FAIL",
        detail: `Sum of ${madsRows.length} series MADS (${fmtMoney(scheduleTotalMads, currency)}) vs Summary Pro-Forma MADS (${fmtMoney(mads, currency)}).`,
        refs: [refOf("proFormaMads"), ...madsRows.map((s) => s.refs.madsContribution)].filter(Boolean) as MuniRevCellRef[],
      });
    }
  }

  // 11. Formula Integrity Gate across touched indenture sheets
  const touchedSheets = new Set<string>();
  for (const f of Object.values(fields)) touchedSheets.add(f.sheetName);
  for (const s of series) {
    const sh = s.refs.parOutstanding?.sheet ?? s.refs.annualDebtService?.sheet;
    if (sh) touchedSheets.add(sh);
  }
  const errorRefs: MuniRevCellRef[] = [];
  for (const sheet of orderedSheets) {
    if (!touchedSheets.has(sheet.name) && !MUNI_SHEET_PRIORITY_RE.test(sheet.name)) continue;
    for (const c of sheet.cells.values()) {
      if (isErrorCell(c)) {
        errorRefs.push({
          sheet: sheet.name,
          address: c.address,
          label: `Formula Error (${getCellText(c) || "ERROR"})`,
          sourceKind,
        });
      }
    }
  }
  pushCheck({
    id: "MUNI-FORMULA-INTEGRITY",
    kind: "MUNI_FORMULA_INTEGRITY",
    sheetName: Array.from(touchedSheets)[0] ?? orderedSheets[0]?.name ?? "Indenture",
    category: "Workbook Formula Integrity",
    title: "Zero Spreadsheet Formula Errors Across Revenue Bond Indenture",
    expectedValue: 0,
    actualValue: errorRefs.length,
    variance: errorRefs.length,
    unit: "COUNT",
    status: errorRefs.length === 0 ? "PASS" : "FAIL",
    detail:
      errorRefs.length === 0
        ? "Zero spreadsheet formula errors (#REF!, #DIV/0!, #VALUE!, #NAME?, #N/A, #NUM!) detected."
        : `${errorRefs.length} formula error cell(s) detected: ${errorRefs.slice(0, 5).map((r) => `${r.sheet}!${r.address}`).join(", ")}.`,
    refs: errorRefs.slice(0, 10),
  });

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARN").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const overallStatus: "PASS" | "WARN" | "FAIL" = failCount > 0 ? "FAIL" : warningCount > 0 ? "WARN" : "PASS";

  let score = Math.max(0, Math.min(100, 100 - failCount * 16 - warningCount * 6));
  if (effSeniorDscr !== undefined && effSeniorDscr < 1.0) score = Math.min(score, 35);
  if (failCount > 0 && score >= 85) score = 84;
  const grade: MuniRevenueBondMetrics["muniRevGrade"] =
    score >= 95 ? "A+" : score >= 88 ? "A" : score >= 78 ? "B" : score >= 68 ? "C" : score >= 55 ? "D" : "F";

  return {
    version: CROSSFOOT_VERSION,
    sourceName: workbook.fileName,
    sourceKind,
    evaluatedAtIso,
    overallStatus,
    passCount,
    warningCount,
    failCount,
    metrics: {
      currency,
      grossOperatingRevenues: grossRev,
      omExpenses: omExp,
      netPledgedRevenues: netPledgedEff,
      seniorDebtService: seniorDs,
      subordinateDebtService: subDs,
      totalAllInDebtService: totalDsEff,
      seniorDscr: effSeniorDscr,
      allInDscr: effAllInDscr,
      proFormaMads: mads,
      abtCoverageRatio: effAbt,
      totalRevenueBondsPar: totalPar,
      avgAnnualDebtService: avgAnnualDs,
      dsrfRequired: effDsrfReq,
      dsrfIrs3ProngCap: irs3ProngCap,
      dsrfFunded,
      unrestrictedCash,
      daysCashOnHand: effDcoh,
      renewalReplacementDeposit: rrDeposit,
      residualSurplusCashFlow: residualRep,
      netPlantInService: netPlant,
      debtToPlantPct: effDebtToPlant,
      seriesCount: series.length,
      scheduleTotalPar,
      scheduleTotalAnnualDs,
      scheduleSeniorAnnualDs,
      scheduleSubAnnualDs,
      muniRevScore: score,
      muniRevGrade: grade,
    },
    checks,
    series,
    warnings,
  };
}

export function runMuniRevenueBondAuditFromPdf(
  pdf: PdfExtractionResult,
  options: MuniRevenueBondOptions = {},
): MuniRevenueBondReport {
  const wb = pdfToSyntheticWorkbook(pdf);
  return runMuniRevenueBondAudit(wb, options, "pdf");
}

function escapeMd(s: string): string {
  return s
    .replace(/[\u202A-\u202E\u2066-\u2069\u200B-\u200F\uFEFF]/g, "")
    .replace(/\\/g, "\\\\")
    .replace(/([|`*_[\]()<>])/g, "\\$1")
    .replace(/\r?\n/g, " ");
}

export function renderMuniRevenueBondMarkdown(
  report: MuniRevenueBondReport,
  engagement?: EngagementMetadata,
): string {
  const m = report.metrics;
  const ccy = m.currency || "USD";
  const lines: string[] = [
    "# Crossfoot Institutional Municipal & Infrastructure Revenue Bond Indenture Audit Memo",
    "",
    `- **Engine Version:** v${escapeMd(report.version)}`,
    `- **Source:** ${escapeMd(report.sourceName)} (${report.sourceKind.toUpperCase()})`,
    ...(engagement?.clientName ? [`- **Issuer / Obligor:** ${escapeMd(engagement.clientName)}`] : []),
    ...(engagement?.engagementPeriod ? [`- **Fiscal Period:** ${escapeMd(engagement.engagementPeriod)}`] : []),
    `- **Overall Verdict:** **${report.overallStatus}** — Revenue Bond Indenture Score **${m.muniRevScore}/100 (${m.muniRevGrade})** (${report.passCount} Pass / ${report.warningCount} Watch / ${report.failCount} Fail)`,
    "",
    `## Key Pledged Revenue, Rate Covenant, ABT & DSRF Metrics (${escapeMd(ccy)})`,
    "",
    "| Metric | Value |",
    "| --- | --- |",
    `| Gross Operating Revenues / O&M Expenses | ${fmtMoney(m.grossOperatingRevenues, ccy)} / ${fmtMoney(m.omExpenses, ccy)} |`,
    `| Net Pledged Revenues Available for DS | ${fmtMoney(m.netPledgedRevenues, ccy)} |`,
    `| Senior / Subordinate / All-In Debt Service | ${fmtMoney(m.seniorDebtService, ccy)} / ${fmtMoney(m.subordinateDebtService, ccy)} / ${fmtMoney(m.totalAllInDebtService, ccy)} |`,
    `| Senior Lien DSCR / All-In DSCR | ${fmtMult(m.seniorDscr)} / ${fmtMult(m.allInDscr)} |`,
    `| Pro-Forma MADS / ABT Coverage Ratio | ${fmtMoney(m.proFormaMads, ccy)} / ${fmtMult(m.abtCoverageRatio)} |`,
    `| Total Revenue Bonds Par / IRS 3-Prong DSRF Cap | ${fmtMoney(m.totalRevenueBondsPar, ccy)} / ${fmtMoney(m.dsrfIrs3ProngCap, ccy)} |`,
    `| DSRF Required / Funded | ${fmtMoney(m.dsrfRequired, ccy)} / ${fmtMoney(m.dsrfFunded, ccy)} |`,
    `| Unrestricted Cash / Days Cash on Hand (DCOH) | ${fmtMoney(m.unrestrictedCash, ccy)} / ${fmtDays(m.daysCashOnHand)} |`,
    `| R&R Deposit / Residual Surplus Cash Flow | ${fmtMoney(m.renewalReplacementDeposit, ccy)} / ${fmtMoney(m.residualSurplusCashFlow, ccy)} |`,
    `| Net Plant in Service / Debt-to-Plant (%) | ${fmtMoney(m.netPlantInService, ccy)} / ${fmtPct(m.debtToPlantPct)} |`,
    `| Bond Series Count / Schedule Total Par | ${m.seriesCount} / ${fmtMoney(m.scheduleTotalPar, ccy)} |`,
    "",
    `## Deterministic Indenture Proofs (${report.checks.length} Checks)`,
    "",
    "| ID | Category | Proof | Expected | Actual | Status | Cells |",
    "| --- | --- | --- | --- | --- | --- | --- |",
  ];

  const fmtVal = (v: number | undefined, unit: MuniRevCheck["unit"], uCcy?: string): string => {
    if (v === undefined) return "—";
    if (unit === "MONEY") return fmtMoney(v, uCcy ?? ccy);
    if (unit === "PCT") return fmtPct(v);
    if (unit === "MULTIPLE") return fmtMult(v);
    if (unit === "DAYS") return fmtDays(v);
    return String(v);
  };

  for (const c of report.checks) {
    const refsStr =
      c.refs.length > 0
        ? c.refs
            .slice(0, 4)
            .map((r) => `${escapeMd(r.sheet)}!${escapeMd(r.address)}`)
            .join(", ")
        : "—";
    lines.push(
      `| ${escapeMd(c.id)} | ${escapeMd(c.category)} | ${escapeMd(c.title)} | ${escapeMd(fmtVal(c.expectedValue, c.unit, c.currency))} | ${escapeMd(fmtVal(c.actualValue, c.unit, c.currency))} | **${c.status}** | ${refsStr} |`,
    );
  }

  if (report.series.length > 0) {
    lines.push(
      "",
      `## Multi-Series Tax-Exempt Revenue Bond Schedule (${report.series.length} Series)`,
      "",
      "| Bond Series | Lien Tier | Par Outstanding | Coupon (%) | Annual DS | MADS | Final Maturity |",
      "| --- | --- | --- | --- | --- | --- | --- |",
    );
    for (const s of report.series) {
      lines.push(
        `| ${escapeMd(s.seriesName)} | ${escapeMd(s.lienTier ?? "—")} | ${fmtMoney(s.parOutstanding, ccy)} | ${fmtPct(s.couponPct)} | ${fmtMoney(s.annualDebtService, ccy)} | ${fmtMoney(s.madsContribution, ccy)} | ${s.finalMaturityYear ?? "—"} |`,
      );
    }
  }

  if (report.warnings.length > 0) {
    lines.push("", "## Scope Notes & Warnings", "");
    for (const w of report.warnings) lines.push(`- ${escapeMd(w)}`);
  }

  return lines.join("\n") + "\n";
}
