/**
 * Crossfoot v7.1.0 — Commercial Engine #49:
 * Institutional Automotive, EV & Mobility OEM Economics Audit Engine
 * (ASC 606 / ASC 460 / ASC 330 / SEC OEM Deliveries, Auto Gross Margin ex-ZEV Credits & EV Battery Pack Economics).
 *
 * Audits real-world 10-K / investor / deal-room schedules (Tesla, BYD, Toyota, Ford, GM, Rivian, Ferrari,
 * Mercedes-Benz, BMW, Volkswagen, Stellantis, CATL):
 *  1. Vehicle Inventory Rollforward Proof: Beginning Inventory + Vehicles Produced − Vehicles Delivered = Ending Inventory
 *  2. Vehicle Inventory Carryforward Proof: Prior Ending Inventory = Current Beginning Inventory (per-granularity)
 *  3. Assembly Plant Utilization Proof: Vehicles Produced / Installed Plant Capacity = Plant Utilization %
 *  4. Automotive Sales Revenue & Vehicle ASP Proof: Vehicles Delivered × Vehicle ASP = Automotive Sales Revenue
 *  5. Total Automotive Revenue Bridge Proof: Automotive Sales + Regulatory/ZEV Credits + Automotive Leasing = Total Automotive Revenue
 *  6. Automotive Gross Margin (Total) Proof: (Total Automotive Revenue − Automotive COGS) / Total Automotive Revenue
 *  7. Automotive Gross Margin ex-ZEV / Regulatory Credits Proof: ((Total Auto Rev − ZEV Credits) − Auto COGS) / (Total Auto Rev − ZEV Credits)
 *  8. EV Battery Pack Cost Proof: Battery Pack Size (kWh) × Battery Cost ($/kWh) = Battery Pack Cost per Vehicle
 *  9. Total EV Battery Capacity Deployed Proof: (EV Deliveries × Battery Pack Size kWh) / 1,000,000 = Battery Deployed (GWh)
 * 10. Vehicle Days Supply Proof: (Ending Vehicle Inventory / (Vehicles Delivered × AnnFactor)) × CalendarDays (365/366)
 * 11. Warranty Accrual per Vehicle Proof: Warranty Provision / Vehicles Delivered = Warranty Cost per Vehicle
 * 12. BEV / EV Mix Proof: BEV Deliveries / Total Vehicle Deliveries = BEV Mix %
 * 13. Captive Auto Finance Penetration Proof: Financed/Leased Vehicles / Total Vehicle Deliveries = Finance Penetration %
 * 14. 5 Independent AMBER Automotive & EV Risk Watches:
 *     - AUTO_DAYS_SUPPLY_WATCH (Vehicle Days Supply > 60 days — dealer/finished-vehicle inventory glut)
 *     - AUTO_CREDIT_DEPENDENCY_WATCH (Regulatory / ZEV Credits > 25% of Automotive Gross Profit)
 *     - AUTO_GM_EX_CREDITS_WATCH (Auto Gross Margin ex-ZEV Credits < 12% — EV price war / margin compression)
 *     - AUTO_PLANT_UTIL_WATCH (Assembly Plant Utilization < 70% — fixed-overhead under-absorption drag)
 *     - AUTO_WARRANTY_SPIKE_WATCH (Warranty Cost per Vehicle > 5% of Vehicle ASP OR > $2,500 USD-equiv — ASC 460 recall watch)
 */

import {
  CROSSFOOT_VERSION,
  type EngagementMetadata,
  type PdfExtractionResult,
  type XlsxCellModel,
  type XlsxWorkbookModel,
} from "./types.ts";

export interface AutoCellRef {
  sheet: string;
  address: string;
  label?: string;
}

export interface AutoAuditCheck {
  id: string;
  sheet: string;
  period: string;
  priorPeriod?: string;
  periodColIdx?: number;
  currency: string;
  accountKey: string;
  label: string;
  expected: number | string;
  actual: number | string;
  variance: number;
  unit: "CURRENCY" | "PERCENT" | "UNITS" | "DAYS" | "GWH" | "PRICE_VEH" | "PRICE_KWH" | "TEXT";
  status: "PASS" | "WARNING" | "FAIL";
  detail: string;
  refs: AutoCellRef[];
}

export interface AutoPeriodSchedule {
  sheet: string;
  period: string;
  periodColIdx: number;
  currency: string;
  granularity: "ANNUAL" | "QUARTERLY" | "HALF" | "NINE_M";
  annualizationFactor: number;
  calendarDays: number;
  moneyTol: number;
  begVehicleInv?: number;
  vehiclesProduced?: number;
  vehiclesDelivered?: number;
  endVehicleInv?: number;
  plantCapacity?: number;
  plantUtilizationPct?: number;
  vehicleAsp?: number;
  autoSalesRev?: number;
  zevCreditsRev?: number;
  autoLeasingRev?: number;
  totalAutoRev?: number;
  autoCogs?: number;
  autoGrossMarginPct?: number;
  autoGrossMarginExCreditsPct?: number;
  batteryPackKwh?: number;
  batteryCostPerKwh?: number;
  batteryPackCostPerVeh?: number;
  batteryDeployedGwh?: number;
  daysSupply?: number;
  warrantyProvision?: number;
  warrantyPerVehicle?: number;
  bevDeliveries?: number;
  bevMixPct?: number;
  financedVehicles?: number;
  financePenetrationPct?: number;
}

export interface AutoAuditMetrics {
  standardLabel: string;
  periodCount: number;
  latestPeriod?: string;
  latestVehiclesDelivered?: number;
  latestVehicleAsp?: number;
  latestVehicleAspCurrency?: string;
  latestTotalAutoRev?: number;
  latestTotalAutoRevCurrency?: string;
  latestAutoGrossMarginPct?: number;
  latestAutoGrossMarginExCreditsPct?: number;
  latestPlantUtilizationPct?: number;
  latestDaysSupply?: number;
  latestBatteryCostPerKwh?: number;
  latestBatteryCostCurrency?: string;
  latestBevMixPct?: number;
}

export interface AutoAuditReport {
  sourceName: string;
  evaluatedAtIso: string;
  overallStatus: "PASS" | "WARNING" | "FAIL" | "INCOMPLETE";
  currency: string;
  passCount: number;
  warningCount: number;
  failCount: number;
  metrics: AutoAuditMetrics;
  schedule: AutoPeriodSchedule[];
  checks: AutoAuditCheck[];
  warnings: string[];
}

export interface AutoAuditOptions {
  materiality?: number;
  currency?: string;
}

const EXCEL_ERR_RE = /^#(?:REF!|DIV\/0!|VALUE!|NAME\?|N\/A|NUM!|NULL!|CALC!|SPILL!|GETTING_DATA)$/;

export function formatAutoMoney(v: number, ccy = "USD"): string {
  const code = ccy.toUpperCase();
  const sym =
    code === "USD"
      ? "$"
      : code === "EUR"
        ? "€"
        : code === "GBP"
          ? "£"
          : code === "JPY"
            ? "¥"
            : code === "KRW"
              ? "₩"
              : code === "CNY" || code === "RMB"
                ? "CN¥"
                : code === "INR"
                  ? "₹"
                  : code === "CAD"
                    ? "C$"
                    : code === "AUD"
                      ? "A$"
                      : code === "BRL"
                        ? "R$"
                        : `${code} `;
  const sign = v < 0 ? "-" : "";
  const abs = Math.abs(v);
  const isZeroDec = code === "JPY" || code === "KRW";
  if (abs < (isZeroDec ? 0.5 : 0.005)) return isZeroDec ? `${sym}0` : `${sym}0.00`;
  if (abs >= 1e12) return `${sign}${sym}${(abs / 1e12).toFixed(2)}T`;
  if (abs >= 1e9) return `${sign}${sym}${(abs / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${sign}${sym}${(abs / 1e6).toFixed(2)}M`;
  if (abs >= 1e3) return `${sign}${sym}${(abs / 1e3).toFixed(1)}K`;
  return `${sign}${sym}${abs.toFixed(isZeroDec ? 0 : 2)}`;
}

function fmtPct(v: number): string {
  return `${(v * 100).toFixed(2)}%`;
}

function cellEffectiveValue(cell: XlsxCellModel | undefined): string | number | boolean | null | undefined {
  if (!cell) return undefined;
  if (cell.evaluatedValue !== undefined) return cell.evaluatedValue;
  return cell.cachedValue;
}

function cellErrorCode(cell: XlsxCellModel | undefined): string | null {
  if (!cell) return null;
  const eff = cellEffectiveValue(cell);
  if (typeof eff === "string") {
    const t = eff.trim().toUpperCase();
    if (EXCEL_ERR_RE.test(t)) return t;
  }
  if (cell.rawType === "error" || cell.staleCheckStatus === "EVAL_ERROR") {
    return typeof eff === "string" && eff.trim() ? eff.trim().toUpperCase() : "#VALUE!";
  }
  return null;
}

function inferCurrencyFromText(text: string): string | undefined {
  if (/\bCNY\b|\bRMB\b|CN¥/i.test(text)) return "CNY";
  if (/\bJPY\b|¥/.test(text)) return "JPY";
  if (/\bKRW\b|₩/.test(text)) return "KRW";
  if (/\bEUR\b|€/.test(text)) return "EUR";
  if (/\bGBP\b|£/.test(text)) return "GBP";
  if (/\bCHF\b/i.test(text)) return "CHF";
  if (/\bSEK\b/i.test(text)) return "SEK";
  if (/\bNOK\b/i.test(text)) return "NOK";
  if (/\bDKK\b/i.test(text)) return "DKK";
  if (/\bNZD\b|NZ\$/i.test(text)) return "NZD";
  if (/\bMXN\b|MX\$/i.test(text)) return "MXN";
  if (/\bCAD\b|(?<![A-Za-z])C\$/i.test(text)) return "CAD";
  if (/\bAUD\b|(?<![A-Za-z])A\$/i.test(text)) return "AUD";
  if (/\bBRL\b|(?<![A-Za-z])R\$/i.test(text)) return "BRL";
  if (/\bINR\b|₹/.test(text)) return "INR";
  if (/\bUSD\b|US\$|\$/i.test(text)) return "USD";
  return undefined;
}

const CCY_TOK = "(?:(?:US|HK|NZ|MX|C|A|R|S)\\$|[$€£¥₹₩]|USD|EUR|GBP|CHF|JPY|KRW|CNY|RMB|SEK|NOK|DKK|CAD|AUD|BRL|INR|NZD|MXN)";

function inferMoneyScaleFromText(text: string): number | undefined {
  const perUnitOpt = "(?:\\s*\\/\\s*[A-Za-z0-9_-]+)?";
  if (
    new RegExp(`\\(\\s*(?:${CCY_TOK}\\s*)?(?:in\\s+)?(?:actual|exact|unscaled|ones)${perUnitOpt}\\s*\\)`, "i").test(text) ||
    new RegExp(`(?:^|[\\s,(])${CCY_TOK}\\s+in\\s+(?:actual|exact|unscaled|ones)\\b`, "i").test(text)
  ) {
    return 1;
  }
  if (
    /\bin\s+billions?\b/i.test(text) ||
    new RegExp(`(?:^|[\\s,(])${CCY_TOK}\\s*(?:in\\s+)?billions?\\b`, "i").test(text) ||
    new RegExp(`\\(\\s*(?:${CCY_TOK}\\s*)?(?:billions?|B)${perUnitOpt}\\s*\\)`, "i").test(text) ||
    new RegExp(`(?:^|[\\s,(])${CCY_TOK}\\s*B\\s*\\/`, "i").test(text) ||
    new RegExp(`\\b(?:USD|EUR|GBP|CHF|JPY|KRW|CNY|RMB|CAD|AUD|BRL|INR)\\s+B\\b`, "i").test(text)
  ) {
    return 1e9;
  }
  if (
    /\bin\s+millions?\b/i.test(text) ||
    new RegExp(`(?:^|[\\s,(])${CCY_TOK}\\s*(?:in\\s+)?millions?\\b`, "i").test(text) ||
    new RegExp(`\\(\\s*(?:${CCY_TOK}\\s*)?(?:millions?|M|MM)${perUnitOpt}\\s*\\)`, "i").test(text) ||
    new RegExp(`(?:^|[\\s,(])${CCY_TOK}\\s*M\\s*\\/`, "i").test(text) ||
    new RegExp(`\\b(?:USD|EUR|GBP|CHF|JPY|KRW|CNY|RMB|CAD|AUD|BRL|INR)\\s+M\\b`, "i").test(text)
  ) {
    return 1e6;
  }
  if (
    /\bin\s+thousands?\b|\b000s?\b/i.test(text) ||
    new RegExp(`(?:^|[\\s,(])${CCY_TOK}\\s*(?:in\\s+)?thousands?\\b`, "i").test(text) ||
    new RegExp(`\\(\\s*(?:${CCY_TOK}\\s*)?(?:thousands?|K)${perUnitOpt}\\s*\\)`, "i").test(text) ||
    new RegExp(`(?:^|[\\s,(])${CCY_TOK}\\s*K\\s*\\/`, "i").test(text) ||
    new RegExp(`\\b(?:USD|EUR|GBP|CHF|JPY|KRW|CNY|RMB|CAD|AUD|BRL|INR)\\s+K\\b`, "i").test(text)
  ) {
    return 1e3;
  }
  return undefined;
}

function inferVehicleUnitScale(text: string, opts?: { sectionMode?: boolean }): number | undefined {
  // Explicit vehicle/unit-qualified phrases ALWAYS take precedence even on banners that also list "$ in millions"
  if (/\b(?:vehicles?|units?|cars?|deliveries|production)\s+in\s+millions?\b/i.test(text)) return 1e6;
  if (/\b(?:vehicles?|units?|cars?|deliveries|production)\s+in\s+thousands?\b/i.test(text)) return 1e3;
  if (/\b(?:vehicles?|units?|cars?|deliveries|production)\s+(?:in\s+)?(?:actual|exact|ones|unscaled)\b/i.test(text)) return 1;
  if (/\(\s*(?:[^)]*?,\s*)?(?:in\s+)?(?:millions?|m)\s+(?:vehicles?|units?|cars?)\s*\)/i.test(text)) return 1e6;
  if (/\(\s*(?:[^)]*?,\s*)?(?:in\s+)?(?:thousands?|k|000s?)\s+(?:vehicles?|units?|cars?)\s*\)/i.test(text)) return 1e3;

  if (opts?.sectionMode) {
    const hasVehCue = /\b(?:vehicles?|units?|cars?|deliveries|production|inventory|capacity|fleet|volume|ev|bev)\b/i.test(text);
    const hasMoneyCue =
      /\b(?:revenues?|sales|margin|profit|cogs|cost|warranty|credits?|leasing|financials?|income|earnings)\b/i.test(text) ||
      new RegExp(CCY_TOK, "i").test(text);
    if (!hasVehCue || hasMoneyCue) return undefined;
  }
  if (/\(\s*(?:[^)]*?,\s*)?(?:in\s+)?(?:millions?|m)\s*(?:vehicles?|units?|cars?)?\s*\)/i.test(text)) {
    return 1e6;
  }
  if (/\(\s*(?:[^)]*?,\s*)?(?:in\s+)?(?:thousands?|k|000s?)\s*(?:vehicles?|units?|cars?)?\s*\)/i.test(text)) {
    return 1e3;
  }
  if (/\(\s*(?:[^)]*?,\s*)?(?:in\s+)?(?:vehicles?|units?|cars?|actual|exact|ones|unscaled)\s*\)/i.test(text)) {
    return 1;
  }
  return undefined;
}

function stripNumFmtLiterals(nf: string): string {
  return nf.replace(/"[^"]*"/g, "").replace(/\\./g, "");
}

function cellHasRealPercentFmt(cell: XlsxCellModel | undefined): boolean {
  if (!cell) return false;
  if (cell.numFmt) {
    return stripNumFmtLiterals(cell.numFmt).includes("%");
  }
  return Boolean(cell.isPercentFmt);
}

function parseNumericWithCurrency(
  cell: XlsxCellModel | undefined,
  opts: { isPercent?: boolean } = {},
): {
  value: number | undefined;
  explicitCcy?: string;
  hadPercentSign?: boolean;
  hasInlineSuffix?: boolean;
} {
  if (!cell) return { value: undefined };
  if (cellErrorCode(cell) !== null) return { value: undefined };
  const eff = cellEffectiveValue(cell);
  if (typeof eff === "number" && Number.isFinite(eff)) return { value: eff };
  if (typeof eff === "string") {
    let s = eff.trim();
    if (!s || /^[-–—\u2212]+$/.test(s) || /^(?:n\/?a|nm|n\/?m|nil|none)$/i.test(s)) return { value: undefined };
    const explicitCcy = inferCurrencyFromText(s);
    const hadPercentSign = s.includes("%");
    s = s
      .replace(/^[\u2212\u2013]/, "-")
      .replace(/\b(?:USD|EUR|GBP|CHF|JPY|KRW|CNY|RMB|SEK|NOK|DKK|CAD|AUD|BRL|INR|NZD|MXN)\b/gi, "")
      .replace(/CN(?=¥)/gi, "")
      .replace(/(?:US|HK|NZ|MX|C|A|R|S)\$/gi, "")
      .replace(/[$€£¥₹₩%]/g, "")
      .replace(/^[\u2212\u2013]/, "-")
      .replace(/\/\s*(?:veh(?:icle)?|unit|car|kwh)\b/gi, "")
      .replace(/(?:\s|(?<=\d))(?:kwh|mwh|gwh|days?|d|units?|vehicles?|x)\b/gi, "")
      .trim();

    let neg = false;
    if (/^\(.*\)$/.test(s)) {
      neg = true;
      s = s.slice(1, -1).trim();
    }
    s = s.replace(/^[\u2212\u2013]/, "-").replace(/,/g, "").trim();
    let mult = 1;
    let hasInlineSuffix = false;
    const sufM = s.match(/^([+-]?\d+(?:\.\d+)?)\s*([BMK])$/i);
    if (sufM) {
      s = sufM[1]!;
      const u = sufM[2]!.toUpperCase();
      mult = u === "B" ? 1e9 : u === "M" ? 1e6 : 1e3;
      hasInlineSuffix = true;
    }
    if (!/^[+-]?\d+(?:\.\d+)?$/.test(s)) return { value: undefined };
    let v = Number(s) * mult;
    if (!Number.isFinite(v)) return { value: undefined };
    if (neg) v = -Math.abs(v);
    if (hadPercentSign && opts.isPercent) v = v / 100;
    return { value: v, explicitCcy, hadPercentSign, hasInlineSuffix };
  }
  return { value: undefined };
}

function normalizeRateValue(
  raw: number,
  cell: XlsxCellModel | undefined,
  hadPercentSign?: boolean,
  minDecimal = -1,
  maxDecimal = 1,
  colUsesWholePct = false,
  colHasDecimalVotes = false,
): number {
  if (hadPercentSign) return raw;
  if (cellHasRealPercentFmt(cell)) return raw;
  const maxWholePct = Math.max(100, Math.max(Math.abs(minDecimal), Math.abs(maxDecimal)) * 100);
  if (!colUsesWholePct && colHasDecimalVotes && Math.abs(raw) > 1.0 && raw >= minDecimal && raw <= maxDecimal) {
    if (maxDecimal > 1.0 || (raw < 0 && minDecimal < -1.0)) {
      return raw;
    }
  }
  if (Math.abs(raw) > 1.0 && Math.abs(raw) <= maxWholePct) return raw / 100;
  if (colUsesWholePct && Math.abs(raw) > 0 && Math.abs(raw) <= 1.0) return raw / 100;
  return raw;
}

function isPeriodHeaderCell(s: string): boolean {
  const t = s.trim();
  if (!t || t.length > 60) return false;
  if (/^(?:FY\s*)?(?:19|20)\d{2}(?:\s*[AEPF])?$/i.test(t)) return true;
  if (/^FY\s*['’]?\d{2}(?:\s*[AEPF])?$/i.test(t)) return true;
  if (/^(?:Q[1-4]|[1-4]Q)\s*['’]?(?:19|20)?\d{2}(?:\s*(?:YTD|[AEPF]))?$/i.test(t)) return true;
  if (/^(?:FY\s*)?(?:19|20)?\d{2}\s*(?:Q[1-4]|[1-4]Q|H[12]|[12]H|YTD(?:\s*Q[1-4])?)$/i.test(t)) return true;
  if (/^(?:H[12]|[12]H|3M|6M|9M|12M|LTM|TTM)\s*['’]?(?:19|20)?\d{2}(?:\s*[AEPF])?$/i.test(t)) return true;
  if (/^(?:Three|Six|Nine|Twelve)\s+Months?\s+Ended\b/i.test(t)) return true;
  if (/^(?:Year|Quarter)\s+Ended\b/i.test(t)) return true;
  return false;
}

function inferPeriodMeta(period: string): {
  granularity: "ANNUAL" | "QUARTERLY" | "HALF" | "NINE_M";
  annualizationFactor: number;
  calendarDays: number;
  ordinal?: number;
  ambiguousYtd?: boolean;
} {
  const p = period.trim();
  const yrM = p.match(/(?:19|20)\d{2}/);
  let yr = yrM ? Number(yrM[0]) : 0;
  if (!yr) {
    const sm = p.match(/(?:FY|Q[1-4]|[1-4]Q|H[12]|[12]H|3M|6M|9M)\s*['’]?(\d{2})(?!\d)/i);
    if (sm) yr = 2000 + Number(sm[1]);
  }
  const calYr = yr || 2025;
  const calDays = (calYr % 4 === 0 && calYr % 100 !== 0) || calYr % 400 === 0 ? 366 : 365;
  if (/(?:Nine\s+Months?\s+Ended|\b9M(?:\b|\s*['’]?\d{2,4})|\bYTD\s*Q3\b|\bQ3\s*(?:20)?\d{2}\s*YTD\b)/i.test(p)) {
    return { granularity: "NINE_M", annualizationFactor: 12 / 9, calendarDays: calDays, ordinal: undefined };
  }
  if (/(?:Six\s+Months?\s+Ended|\b6M(?:\b|\s*['’]?\d{2,4})|\b(?:H[12]|[12]H)(?:\b|\s*['’]?\d{2,4})|(?:FY\s*)?(?:19|20)?\d{2}\s*(?:H[12]|[12]H)\b|\bYTD\s*Q2\b|\bQ2\s*(?:20)?\d{2}\s*YTD\b)/i.test(p)) {
    let halfNum: number | undefined;
    if (/\b(?:H1|1H|6M|YTD\s*Q2|Q2\s*(?:20)?\d{2}\s*YTD|Six\s+Months?\s+Ended)\b/i.test(p)) halfNum = 1;
    else if (/\b(?:H2|2H)\b/i.test(p)) halfNum = 2;
    return {
      granularity: "HALF",
      annualizationFactor: 2,
      calendarDays: calDays,
      ordinal: yr && halfNum ? yr * 2 + (halfNum - 1) : undefined,
    };
  }
  if (
    /\bYTD\s*Q1\b|\bQ1\s*(?:20)?\d{2}\s*YTD\b/i.test(p) ||
    (!(/\bYTD\b/i.test(p)) &&
      /(?:Three\s+Months?\s+Ended|\b3M(?:\b|\s*['’]?\d{2,4})|\b(?:Q[1-4]|[1-4]Q)(?:\b|\s*['’]?\d{2,4})|(?:FY\s*)?(?:19|20)?\d{2}\s*(?:Q[1-4]|[1-4]Q)\b)/i.test(
        p,
      ))
  ) {
    const qM = p.match(/(?:Q([1-4])|([1-4])Q)/i);
    const qNum = qM ? Number(qM[1] ?? qM[2]) : undefined;
    return {
      granularity: "QUARTERLY",
      annualizationFactor: 4,
      calendarDays: calDays,
      ordinal: yr && qNum ? yr * 4 + (qNum - 1) : undefined,
    };
  }
  const ambiguousYtd = /\bYTD\b/i.test(p) && !/\b(?:Q4|4Q|12M|FY)\b/i.test(p);
  return {
    granularity: "ANNUAL",
    annualizationFactor: 1,
    calendarDays: calDays,
    ordinal: yr && !ambiguousYtd ? yr : undefined,
    ambiguousYtd,
  };
}

function periodSortKey(period: string, idx: number): number {
  const yrM = period.match(/(?:19|20)\d{2}/);
  let yr = yrM ? Number(yrM[0]) : 0;
  if (!yr) {
    const shortM = period.match(/(?:FY|Q[1-4]|[1-4]Q|H[12]|[12]H|3M|6M|9M)\s*['’]?(\d{2})(?!\d)/i);
    if (shortM) yr = 2000 + Number(shortM[1]);
  }
  let sub = 12;
  if (/(?:(?:^|[^0-9A-Za-z])(?:Q1|1Q)(?:$|[^0-9A-Za-z]|\d{2}(?:$|\D)|\d{4}(?:$|\D))|(?:FY\s*)?(?:19|20)?\d{2}\s*(?:Q1|1Q)\b|\b3M\s*Mar|\bMarch\b)/i.test(period)) {
    sub = 3;
  } else if (
    /(?:(?:^|[^0-9A-Za-z])(?:Q2|2Q|H1|1H)(?:$|[^0-9A-Za-z]|\d{2}(?:$|\D)|\d{4}(?:$|\D))|(?:FY\s*)?(?:19|20)?\d{2}\s*(?:Q2|2Q|H1|1H)\b|\b6M(?:\b|\d{2,4})|\bJune\b)/i.test(
      period,
    )
  ) {
    sub = 6;
  } else if (
    /(?:(?:^|[^0-9A-Za-z])(?:Q3|3Q|9M)(?:$|[^0-9A-Za-z]|\d{2}(?:$|\D)|\d{4}(?:$|\D))|(?:FY\s*)?(?:19|20)?\d{2}\s*(?:Q3|3Q)\b|\bSeptember\b)/i.test(
      period,
    )
  ) {
    sub = 9;
  } else if (
    /(?:(?:^|[^0-9A-Za-z])(?:Q4|4Q)(?:$|[^0-9A-Za-z]|\d{2}(?:$|\D)|\d{4}(?:$|\D))|(?:FY\s*)?(?:19|20)?\d{2}\s*(?:Q4|4Q)\b)/i.test(
      period,
    )
  ) {
    sub = 11.2;
  } else if (
    /(?:(?:^|[^0-9A-Za-z])(?:H2|2H)(?:$|[^0-9A-Za-z]|\d{2}(?:$|\D)|\d{4}(?:$|\D))|(?:FY\s*)?(?:19|20)?\d{2}\s*(?:H2|2H)\b)/i.test(
      period,
    )
  ) {
    sub = 11.5;
  }
  return yr * 100 + sub + idx * 0.001;
}

type AutoKey =
  | "BEG_VEH_INV"
  | "VEHICLES_PRODUCED"
  | "VEHICLES_DELIVERED"
  | "END_VEH_INV"
  | "PLANT_CAPACITY"
  | "PLANT_UTILIZATION"
  | "VEHICLE_ASP"
  | "AUTO_SALES_REV"
  | "ZEV_CREDITS_REV"
  | "AUTO_LEASING_REV"
  | "TOTAL_AUTO_REV"
  | "AUTO_COGS"
  | "AUTO_GM_TOTAL"
  | "AUTO_GM_EX_CREDITS"
  | "BATTERY_PACK_KWH"
  | "BATTERY_COST_KWH"
  | "BATTERY_PACK_COST_VEH"
  | "BATTERY_DEPLOYED_GWH"
  | "DAYS_SUPPLY"
  | "WARRANTY_PROVISION"
  | "WARRANTY_PER_VEH"
  | "BEV_DELIVERIES"
  | "BEV_MIX"
  | "FINANCED_VEHICLES"
  | "FINANCE_PENETRATION";

interface ClassifiedAutoRow {
  key: AutoKey;
  priority: number;
  capacityIsAnnual?: boolean;
  isGenericUnitsProduced?: boolean;
  isEvDeliveriesLabel?: boolean;
  batteryUnitDivisor?: number;
}

function classifyAutoRow(labelRaw: string): ClassifiedAutoRow | null {
  const l = labelRaw.trim().replace(/[\u2018\u2019]/g, "'").replace(/\s+/g, " ");
  if (!l || l.length > 140) return null;
  const lClean = l
    .replace(
      /\(\s*(?:(?:(?:US|HK|NZ|MX|C|A|R|S)\$|[$€£¥₹₩]|USD|EUR|GBP|CHF|JPY|KRW|CNY|RMB|CAD|AUD|BRL|INR)\s*(?:in\s+(?:billions?|millions?|thousands?|actual)|[BMK])?(?:\s*\/\s*[A-Za-z0-9_-]+)?|in\s+(?:billions?|millions?|thousands?|actual)|000s?|actual|exact|unscaled|%|x|days?|units?|vehicles?|kwh|mwh|gwh|annual|per\s+year)\s*\)/gi,
      " ",
    )
    .replace(/\s+/g, " ")
    .trim();

  if (/\b(?:guidance|consensus|budget|forecast\s+range|benchmark|target\s+range|note\s+\d|yoy\s+change|bps|basis\s+points?|variance|delta\s+vs)\b/i.test(l)) {
    return null;
  }

  const isTotal = /\b(?:total|consolidated|combined|global|worldwide|blended|fleet-?wide)\b/i.test(l);
  const isSegment = /\b(?:north\s+america\s+only|china\s+only|europe\s+only|model\s+[3ysx]\s+only|commercial\s+only)\b/i.test(l);
  const prio = isTotal && !isSegment ? 3 : isSegment ? 1 : 2;
  const hasMoneyMarker = new RegExp(`${CCY_TOK}|\\bin\\s+(?:millions?|billions?)\\b`, "i").test(l);

  // 1. Vehicle Inventory Rollforward, Production, Deliveries & Plant Capacity
  if (
    /\b(?:beginning|opening)\s+(?:finished\s+)?(?:vehicle|dealer|auto(?:motive)?)\s+inventor(?:y|ies)\b/i.test(lClean) &&
    !/\b(?:days?|supply|turnover)\b/i.test(l) &&
    !hasMoneyMarker
  ) {
    return { key: "BEG_VEH_INV", priority: prio };
  }
  if (
    /\b(?:ending|closing)\s+(?:finished\s+)?(?:vehicle|dealer|auto(?:motive)?)\s+inventor(?:y|ies)\b/i.test(lClean) &&
    !/\b(?:days?|supply|turnover)\b/i.test(l) &&
    !hasMoneyMarker
  ) {
    return { key: "END_VEH_INV", priority: prio };
  }
  if (/\b(?:plant|factory|assembly|manufacturing|gigafactory)\s+utilization(?:\s+rate)?\b/i.test(lClean)) {
    return { key: "PLANT_UTILIZATION", priority: prio };
  }
  if (/\b(?:installed\s+(?:annual\s+)?(?:plant|factory|assembly|vehicle)\s+capacity|(?:annual\s+)?(?:plant|factory|assembly|production)\s+capacity)\b/i.test(lClean) && !/\b(?:utilization|%|rate|battery|gwh|mwh|kwh)\b/i.test(l)) {
    return {
      key: "PLANT_CAPACITY",
      priority: prio,
      capacityIsAnnual: /\b(?:annual(?:ized)?|per\s+year|p\.?\s*a\.?)\b|\/\s*(?:yr|year)\b/i.test(l),
    };
  }
  if (/\b(?:bev|battery\s+electric(?:\s+vehicle)?|ev|electrified)\s+(?:mix|share|%\s+of\s+deliveries|penetration)\b/i.test(lClean)) {
    return { key: "BEV_MIX", priority: prio };
  }
  if (/\b(?:bev|battery\s+electric(?:\s+vehicle)?|all-?electric)\s+(?:deliveries|units?\s+delivered|sales\s+volume)\b/i.test(lClean) && !/\b(?:%|mix|share|revenue|asp|price)\b/i.test(l)) {
    return { key: "BEV_DELIVERIES", priority: prio };
  }
  if (/\b(?:captive\s+)?(?:auto\s+)?(?:finance|financing|lease)\s+penetration(?:\s+rate)?\b/i.test(lClean)) {
    return { key: "FINANCE_PENETRATION", priority: prio };
  }
  if (/\b(?:financed|leased|captive[- ]financed)\s+(?:vehicles?|units?)\b/i.test(lClean) && !/\b(?:%|penetration|rate|revenue)\b/i.test(l)) {
    return { key: "FINANCED_VEHICLES", priority: prio };
  }
  if (/\b(?:vehicles?\s+produced|total\s+(?:vehicle\s+)?production|auto(?:motive)?\s+production|units?\s+produced)\b/i.test(lClean) && !/\b(?:capacity|utilization|%|cost|revenue)\b/i.test(l)) {
    const isGeneric = !/\b(?:vehicle|auto(?:motive)?|car|ev|bev|oem)\b/i.test(l);
    return { key: "VEHICLES_PRODUCED", priority: prio, isGenericUnitsProduced: isGeneric };
  }
  if (/\b(?:vehicles?\s+delivered|total\s+(?:vehicle\s+)?deliveries|auto(?:motive)?\s+deliveries|wholesale\s+deliveries|retail\s+deliveries|ev\s+deliveries)\b/i.test(lClean) && !/\b(?:%|mix|revenue|asp|price|warranty|days|bev|battery\s+electric)\b/i.test(l)) {
    return { key: "VEHICLES_DELIVERED", priority: prio, isEvDeliveriesLabel: /\bev\s+deliveries\b/i.test(lClean) };
  }

  // 2. Vehicle ASP, Auto Revenue Bridge & Gross Margin (Total vs Ex-ZEV Credits)
  if (/\b(?:vehicle\s+asp|average\s+selling\s+price\s+per\s+vehicle|auto(?:motive)?\s+asp|blended\s+vehicle\s+price|revenue\s+per\s+vehicle)\b/i.test(lClean)) {
    return { key: "VEHICLE_ASP", priority: prio };
  }
  if (/\b(?:regulatory\s+credits?|zev\s+credits?|automotive\s+regulatory\s+credits?|emissions?\s+credits?)\b/i.test(lClean) && !/\b(?:ex[- ]|excluding|margin|%|dependency)\b/i.test(l)) {
    return { key: "ZEV_CREDITS_REV", priority: prio };
  }
  if (/\b(?:auto(?:motive)?\s+leasing\s+revenues?|vehicle\s+leasing\s+revenues?)\b/i.test(lClean) && !/\b(?:%|margin|cost)\b/i.test(l)) {
    return { key: "AUTO_LEASING_REV", priority: prio };
  }
  const lNoExCredits = l.replace(/\b(?:ex[- ]|excluding\s+)(?:(?:zev|reg(?:ulatory)?)\s+)*credits?\b/gi, "");
  if (
    /\b(?:auto(?:motive)?\s+sales(?:\s+revenues?)?(?:\s+ex[- ]credits?)?|vehicle\s+sales\s+revenues?)\b/i.test(lClean) &&
    !/\b(?:%|margin|cost|total\s+auto(?:motive)?\b|credits?|leasing|per\s+vehicle)\b/i.test(lNoExCredits)
  ) {
    return { key: "AUTO_SALES_REV", priority: prio };
  }
  if (
    /\b(?:total\s+auto(?:motive)?\s+(?:sales\s+)?revenues?|consolidated\s+auto(?:motive)?\s+(?:sales\s+)?revenues?)\b/i.test(lClean) &&
    !/\b(?:%|margin|cost|per\s+vehicle)\b/i.test(l)
  ) {
    return { key: "TOTAL_AUTO_REV", priority: prio };
  }
  if (
    /\b(?:auto(?:motive)?\s+(?:cost\s+of\s+(?:revenues?|sales)|cogs)|cost\s+of\s+auto(?:motive)?\s+(?:revenues?|sales))\b/i.test(lClean) &&
    !/\b(?:%|margin|leasing|credits?|regulatory|warranty\s+only|parts\s+only|services?)\b/i.test(l)
  ) {
    return { key: "AUTO_COGS", priority: prio };
  }
  if (
    /\b(?:auto(?:motive)?\s+gross\s+margin|gross\s+margin)\b/i.test(lClean) &&
    /\b(?:ex[- ]|excluding\s+)(?:(?:zev\s+|reg(?:ulatory)?\s+)*credits?|zev\b)/i.test(l) &&
    !new RegExp(`\\(\\s*${CCY_TOK}|\\bin\\s+(?:millions?|billions?|thousands?)\\b`, "i").test(l)
  ) {
    return { key: "AUTO_GM_EX_CREDITS", priority: prio };
  }
  if (
    /\b(?:total\s+)?auto(?:motive)?\s+gross\s+margin\b/i.test(lClean) &&
    !/\b(?:ex[- ]|excluding)\b/i.test(l) &&
    !new RegExp(`\\(\\s*${CCY_TOK}|\\bin\\s+(?:millions?|billions?|thousands?)\\b`, "i").test(l)
  ) {
    return { key: "AUTO_GM_TOTAL", priority: prio };
  }

  // 3. EV Battery Pack Economics & GWh Deployed
  if (
    /\b(?:battery\s+(?:pack\s+)?cost\s+per\s+kwh|cell\s+cost\s+per\s+kwh|pack\s+cost\s+per\s+kwh)\b/i.test(l) ||
    (/\b(?:battery|cell|pack)\b/i.test(l) && /(?:^|[\s(])\$\s*\/\s*kwh/i.test(l))
  ) {
    return { key: "BATTERY_COST_KWH", priority: prio };
  }
  if (
    /\b(?:battery\s+pack\s+cost(?:\s+per\s+vehicle)?|pack\s+cost\s+per\s+vehicle)\b/i.test(lClean) &&
    !/\bkwh\b/i.test(l) &&
    (/\bper\s+(?:veh(?:icle)?|unit|car)\b|\/\s*(?:veh(?:icle)?|unit|car)\b/i.test(l) ||
      (!/\btotal\b/i.test(l) && !/\bin\s+(?:millions?|billions?|thousands?)\b/i.test(l)))
  ) {
    return { key: "BATTERY_PACK_COST_VEH", priority: prio };
  }
  if (
    /\b(?:(?:average\s+)?battery\s+pack\s+size|kwh\s+per\s+vehicle|pack\s+capacity(?:\s+per\s+vehicle)?)\b/i.test(lClean) &&
    !/\b(?:gwh|mwh|installed|deployed|factory|plant)\b/i.test(l)
  ) {
    return { key: "BATTERY_PACK_KWH", priority: prio };
  }
  if (
    /\b(?:(?:total\s+)?battery\s+(?:capacity\s+)?deployed|gwh\s+deployed|ev\s+battery\s+gwh|total\s+gwh\s+deployed)\b/i.test(lClean) &&
    !/\bkwh\b/i.test(l)
  ) {
    return {
      key: "BATTERY_DEPLOYED_GWH",
      priority: prio,
      batteryUnitDivisor: /\bmwh\b/i.test(l) ? 1e3 : 1,
    };
  }

  // 4. Days Supply & ASC 460 Warranty Cost per Vehicle
  if (/\b(?:(?:vehicle|dealer|global|finished[- ]vehicle)\s+)?days?\s+(?:of\s+)?supply\b/i.test(lClean)) {
    return { key: "DAYS_SUPPLY", priority: prio };
  }
  if (/\b(?:warranty\s+(?:cost|accrual|provision|expense)\s+per\s+vehicle|warranty\s+per\s+vehicle)\b/i.test(lClean)) {
    return { key: "WARRANTY_PER_VEH", priority: prio };
  }
  if (/\b(?:warranty\s+(?:provision|accrual|expense|additions?)|new\s+vehicle\s+warranty\s+provision)\b/i.test(lClean) && !/\b(?:per\s+vehicle|%|rate)\b/i.test(l)) {
    return { key: "WARRANTY_PROVISION", priority: prio };
  }

  return null;
}

const STRONG_AUTO_ANCHOR_KEYS = new Set<AutoKey>([
  "BEG_VEH_INV",
  "END_VEH_INV",
  "VEHICLES_PRODUCED",
  "VEHICLES_DELIVERED",
  "VEHICLE_ASP",
  "ZEV_CREDITS_REV",
  "AUTO_GM_EX_CREDITS",
  "AUTO_GM_TOTAL",
  "BATTERY_PACK_KWH",
  "BATTERY_COST_KWH",
  "BATTERY_PACK_COST_VEH",
  "BATTERY_DEPLOYED_GWH",
  "WARRANTY_PER_VEH",
  "BEV_DELIVERIES",
  "BEV_MIX",
]);

function dedupRefs(refs: AutoCellRef[]): AutoCellRef[] {
  const seen = new Set<string>();
  const out: AutoCellRef[] = [];
  for (const r of refs) {
    const k = `${r.sheet}!${r.address}`;
    if (!seen.has(k)) {
      seen.add(k);
      out.push(r);
    }
  }
  return out;
}

export function runAutoEvOemAudit(
  input: { pdfModel?: PdfExtractionResult; xlsxModel?: XlsxWorkbookModel },
  options?: AutoAuditOptions,
): AutoAuditReport {
  const evaluatedAtIso = new Date().toISOString();
  const wb = input.xlsxModel;
  const sourceName = wb?.fileName ?? input.pdfModel?.fileName ?? "Workbook";
  const warnings: string[] = [];
  const checks: AutoAuditCheck[] = [];
  const schedule: AutoPeriodSchedule[] = [];

  const emptyMetrics: AutoAuditMetrics = {
    standardLabel: "SEC / ASC 606 / ASC 460 Automotive, EV & Mobility OEM Economics",
    periodCount: 0,
  };

  if (!wb || wb.sheets.length === 0) {
    return {
      sourceName,
      evaluatedAtIso,
      overallStatus: "INCOMPLETE",
      currency: options?.currency?.toUpperCase() ?? "USD",
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: emptyMetrics,
      schedule,
      checks,
      warnings,
    };
  }

  let checkIdx = 1;
  const nextId = () => `AUTO-${checkIdx++}`;
  const detectedCurrencies = new Set<string>();
  let hasEvSignals = false;

  for (const sheet of wb.sheets) {
    const byRow = new Map<number, XlsxCellModel[]>();
    let maxRow = 0;
    for (const cell of sheet.cells.values()) {
      const r = cell.row;
      if (r > maxRow) maxRow = r;
      let arr = byRow.get(r);
      if (!arr) {
        arr = [];
        byRow.set(r, arr);
      }
      arr.push(cell);
    }

    let headerRowIdx = -1;
    let labelColIdx = 1;
    let periodCols: Array<{ colIdx: number; period: string }> = [];
    for (let r = 1; r <= Math.min(9, maxRow); r++) {
      const rowCells = byRow.get(r);
      if (!rowCells) continue;
      const found: Array<{ colIdx: number; period: string }> = [];
      for (const c of rowCells) {
        if (c.col <= 1) continue;
        const eff = cellEffectiveValue(c);
        const s =
          typeof eff === "string"
            ? eff.trim()
            : typeof eff === "number" && eff >= 1990 && eff <= 2099 && Number.isInteger(eff)
              ? `FY ${eff}`
              : "";
        if (s && isPeriodHeaderCell(s)) found.push({ colIdx: c.col, period: s });
      }
      if (found.length > periodCols.length) {
        found.sort((a, b) => a.colIdx - b.colIdx);
        headerRowIdx = r;
        periodCols = found;
        const firstPeriodCol = found[0]!.colIdx;
        const candidateLbl = rowCells.find((c) => c.col < firstPeriodCol && typeof cellEffectiveValue(c) === "string");
        labelColIdx = candidateLbl ? candidateLbl.col : 1;
      }
    }
    if (headerRowIdx < 1 || periodCols.length === 0) continue;

    const bannerParts: string[] = [sheet.name];
    for (let r = 1; r <= Math.min(headerRowIdx, maxRow); r++) {
      const rowCells = byRow.get(r);
      if (!rowCells) continue;
      for (const c of rowCells) {
        const eff = cellEffectiveValue(c);
        if (typeof eff === "string" && eff.trim()) bannerParts.push(eff.trim());
      }
    }
    const bannerText = bannerParts.join(" | ");

    const isNonAutoBanner =
      /\b(?:reit|nareit|epra|same-?store\s+noi|basel\s+iii|cet1|airline|aviation|rasm|casm|telecom|arpu|revpar|usali|gmv|same-?store\s+sales|proved\s+reserves|smog|ferc|asc\s*980|rate\s+base|asc\s+944|ifrs\s+17|pharma(?:ceutical)?|biotech|rnpv|gross[- ]to[- ]net|semiconductor|foundry|wafer|\bpue\b|ai\s+data\s+center|saas|software|manufacturing|industrial|appliances?|consumer\s+electronics|hardware|solar|grid\s+storage|energy\s+storage|aerospace|defense|cpg|fmcg)\b/i.test(
        bannerText,
      );
    const hasAutoBannerAnchor =
      /\b(?:auto(?:motive)?|electric\s+vehicle|\bev\b|\bbev\b|\boem\b|gigafactory|vehicle\s+deliveries|zev\s+credits?|tesla|byd|toyota|rivian|ferrari|ford\s+motor|general\s+motors|stellantis|mercedes|volkswagen|mobility)\b/i.test(
        bannerText,
      );
    const hasPureEvBannerAnchor =
      /\b(?:electric\s+vehicle|pure[- ]?(?:ev|bev)|all[- ]?electric|\bbev\b|\bev\s+(?:corp|motors|oem|inc|company|auto)\b|gigafactory|tesla|rivian|lucid|polestar|nio\b|xpeng|li\s+auto)\b/i.test(
        bannerText,
      ) &&
      !/\b(?:toyota|ford\s+motor|general\s+motors|\bgm\b|stellantis|volkswagen|\bvw\b|honda|nissan|hyundai|kia|bmw|mercedes|ferrari|hybrid|phev|\bice\b|internal\s+combustion)\b/i.test(
        bannerText,
      );

    const sheetCcy = options?.currency?.toUpperCase() ?? inferCurrencyFromText(bannerText) ?? "USD";
    const sheetMoneyScale = inferMoneyScaleFromText(bannerText) ?? 1;
    const sheetVehScale = inferVehicleUnitScale(bannerText, { sectionMode: true }) ?? 1;

    interface MappedRow {
      rowIdx: number;
      label: string;
      key: AutoKey;
      priority: number;
      capacityIsAnnual?: boolean;
      isGenericUnitsProduced?: boolean;
      isEvDeliveriesLabel?: boolean;
      batteryUnitDivisor?: number;
      sectionMoneyScale?: number;
      sectionVehScale?: number;
    }

    const mappedRows: MappedRow[] = [];
    const distinctKeys = new Set<AutoKey>();
    const strongAnchorsFound = new Set<AutoKey>();
    let activeSectionMoneyScale: number | undefined;
    let activeSectionVehScale: number | undefined;

    for (let r = headerRowIdx + 1; r <= maxRow; r++) {
      const rowCells = byRow.get(r);
      if (!rowCells || rowCells.length === 0) continue;
      const labelCell =
        rowCells.find((c) => c.col === labelColIdx) ??
        rowCells.find((c) => c.col < periodCols[0]!.colIdx) ??
        rowCells[0];
      const lblVal = cellEffectiveValue(labelCell);
      const label = typeof lblVal === "string" ? lblVal.trim() : "";
      if (!label) continue;

      const hasNumericData = periodCols.some((pc) => {
        const c = rowCells.find((rc) => rc.col === pc.colIdx);
        if (!c) return false;
        if (cellErrorCode(c) !== null || c.formula !== undefined) return true;
        const ev = cellEffectiveValue(c);
        return ev !== undefined && ev !== null && ev !== "";
      });

      if (!hasNumericData) {
        const sv = inferVehicleUnitScale(label, { sectionMode: true });
        const sm = inferMoneyScaleFromText(label);
        activeSectionVehScale = sv;
        if (sm !== undefined) {
          activeSectionMoneyScale = sm;
        } else if (sv !== undefined || /\b(?:operational|volume|unit|production|deliveries|fleet|battery|kpi)\b/i.test(label)) {
          activeSectionMoneyScale = undefined;
        }
        continue;
      }

      const cls = classifyAutoRow(label);
      if (!cls) continue;
      distinctKeys.add(cls.key);
      if (STRONG_AUTO_ANCHOR_KEYS.has(cls.key) && !(cls.isGenericUnitsProduced && !hasAutoBannerAnchor)) {
        strongAnchorsFound.add(cls.key);
      }
      mappedRows.push({
        rowIdx: r,
        label,
        key: cls.key,
        priority: cls.priority,
        capacityIsAnnual: cls.capacityIsAnnual,
        isGenericUnitsProduced: cls.isGenericUnitsProduced,
        isEvDeliveriesLabel: cls.isEvDeliveriesLabel,
        batteryUnitDivisor: cls.batteryUnitDivisor,
        sectionMoneyScale: activeSectionMoneyScale,
        sectionVehScale: activeSectionVehScale,
      });
    }

    // RT61-08: If a sheet has BOTH a total vehicle deliveries row AND a separate "EV Deliveries" row, reclassify "EV Deliveries" -> BEV_DELIVERIES!
    const hasNonEvTotalDeliv = mappedRows.some((m) => m.key === "VEHICLES_DELIVERED" && !m.isEvDeliveriesLabel);
    if (hasNonEvTotalDeliv) {
      for (const m of mappedRows) {
        if (m.key === "VEHICLES_DELIVERED" && m.isEvDeliveriesLabel) {
          m.key = "BEV_DELIVERIES";
          distinctKeys.add("BEV_DELIVERIES");
          strongAnchorsFound.add("BEV_DELIVERIES");
        }
      }
    }

    if (distinctKeys.size < 2) continue;
    if (strongAnchorsFound.size === 0 && !hasAutoBannerAnchor) continue;
    if (isNonAutoBanner && !hasAutoBannerAnchor) continue;

    detectedCurrencies.add(sheetCcy);

    const bestRowByKey = new Map<AutoKey, MappedRow>();
    for (const mr of mappedRows) {
      const prev = bestRowByKey.get(mr.key);
      if (!prev || mr.priority > prev.priority) bestRowByKey.set(mr.key, mr);
    }

    const RATE_KEYS = new Set<AutoKey>([
      "PLANT_UTILIZATION",
      "AUTO_GM_TOTAL",
      "AUTO_GM_EX_CREDITS",
      "BEV_MIX",
      "FINANCE_PENETRATION",
    ]);

    const prevEndInvByGran = new Map<string, { period: string; ordinal?: number; value: number; ref: AutoCellRef }>();

    // RT61-01: Process periods in chronological order (standard SEC 10-K reverse-chronological columns won't break carryforward!)
    const chronoPeriodCols = [...periodCols].sort((a, b) => periodSortKey(a.period, a.colIdx) - periodSortKey(b.period, b.colIdx));

    // RT61-10: Sheet-level whole-pct detection (if any rate column on the sheet uses whole-pct >5, e.g. 18.5, apply whole-pct consistently across periods so sub-1% like 0.5 -> 0.5% and -1.5 -> -1.5%!)
    let sheetWholePctVotes = 0;
    for (const pcProbe of chronoPeriodCols) {
      for (const rk of RATE_KEYS) {
        const mr = bestRowByKey.get(rk);
        if (!mr) continue;
        const c = (byRow.get(mr.rowIdx) ?? []).find((x) => x.col === pcProbe.colIdx);
        if (!c || cellHasRealPercentFmt(c)) continue;
        const ev = cellEffectiveValue(c);
        if (typeof ev === "number" && Number.isFinite(ev) && Math.abs(ev) > 5 && Math.abs(ev) <= 200) {
          sheetWholePctVotes++;
        }
      }
    }

    for (const pc of chronoPeriodCols) {
      const period = pc.period;
      const pMeta = inferPeriodMeta(period);
      if (pMeta.ambiguousYtd) {
        const msg = `${sheet.name} period "${period}" uses ambiguous bare YTD without quarter/month cutoff; assuming annualization factor 1.0.`;
        if (!warnings.includes(msg)) warnings.push(msg);
      }
      const annFactor = pMeta.annualizationFactor;
      const calDays = pMeta.calendarDays;

      let wholePctVotes = 0;
      let decimalPctVotes = 0;
      for (const rk of RATE_KEYS) {
        const mr = bestRowByKey.get(rk);
        if (!mr) continue;
        const c = (byRow.get(mr.rowIdx) ?? []).find((x) => x.col === pc.colIdx);
        if (!c || cellHasRealPercentFmt(c)) continue;
        const ev = cellEffectiveValue(c);
        if (typeof ev === "number" && Number.isFinite(ev) && ev !== 0) {
          if (Math.abs(ev) > 5 && Math.abs(ev) <= 200) wholePctVotes++;
          else if (Math.abs(ev) > 0 && Math.abs(ev) < 1) decimalPctVotes++;
        }
      }
      const colUsesWholePct = wholePctVotes > 0 || sheetWholePctVotes > 0;

      interface ReadSlot {
        value?: number;
        ref?: AutoCellRef;
        err?: string;
        localScale: number;
      }

      const slots = new Map<AutoKey, ReadSlot>();

      const readKey = (
        key: AutoKey,
        kind: "MONEY" | "UNIT_PRICE" | "RATE" | "VEHICLES" | "SCALAR",
        opts?: { allowNeg?: boolean; minVal?: number; maxVal?: number },
      ): ReadSlot => {
        const mr = bestRowByKey.get(key);
        if (!mr) return { localScale: sheetMoneyScale };
        const rowCells = byRow.get(mr.rowIdx) ?? [];
        const cell = rowCells.find((c) => c.col === pc.colIdx);
        if (!cell) return { localScale: sheetMoneyScale };
        const ref: AutoCellRef = { sheet: sheet.name, address: cell.address, label: mr.label };
        const err = cellErrorCode(cell);
        if (err) {
          checks.push({
            id: nextId(),
            sheet: sheet.name,
            period,
            periodColIdx: pc.colIdx,
            currency: sheetCcy,
            accountKey: `${key}_ERR`,
            label: `${mr.label} Formula Error (${period})`,
            expected: "Valid Numeric Value",
            actual: err,
            variance: 0,
            unit: "TEXT",
            status: "FAIL",
            detail: `Cell ${sheet.name}!${cell.address} evaluates to Excel error ${err}; dependent Automotive/EV proofs halted.`,
            refs: [ref],
          });
          return { ref, err, localScale: sheetMoneyScale };
        }

        const parsed = parseNumericWithCurrency(cell, { isPercent: kind === "RATE" });
        if (parsed.explicitCcy && parsed.explicitCcy !== sheetCcy) {
          const msg = `${sheet.name}!${cell.address} (${period}) uses explicit currency ${parsed.explicitCcy} vs sheet currency ${sheetCcy}.`;
          if (!warnings.includes(msg)) warnings.push(msg);
        }
        if (parsed.value === undefined) return { ref, localScale: sheetMoneyScale };

        if (kind === "MONEY") {
          const rowScale = inferMoneyScaleFromText(mr.label);
          const localScale = rowScale ?? mr.sectionMoneyScale ?? sheetMoneyScale;
          const scaled = parsed.hasInlineSuffix ? parsed.value : parsed.value * localScale;
          if (opts?.allowNeg === false && scaled < 0) {
            checks.push({
              id: nextId(),
              sheet: sheet.name,
              period,
              periodColIdx: pc.colIdx,
              currency: sheetCcy,
              accountKey: `${key}_ERR`,
              label: `${mr.label} Domain Violation (${period})`,
              expected: ">= 0",
              actual: scaled,
              variance: scaled,
              unit: "CURRENCY",
              status: "FAIL",
              detail: `${mr.label} (${formatAutoMoney(scaled, sheetCcy)}) cannot be negative.`,
              refs: [ref],
            });
            return { ref, err: "DOMAIN_NEG", localScale };
          }
          return { value: scaled, ref, localScale };
        }

        if (kind === "UNIT_PRICE") {
          const rowCcy = inferCurrencyFromText(mr.label);
          if (rowCcy && rowCcy !== sheetCcy) {
            const msg = `${sheet.name}!${cell.address} (${mr.label}) specifies currency ${rowCcy} vs sheet currency ${sheetCcy}.`;
            if (!warnings.includes(msg)) warnings.push(msg);
          }
          const rowScale = inferMoneyScaleFromText(mr.label) ?? 1;
          const scaled = parsed.hasInlineSuffix ? parsed.value : parsed.value * rowScale;
          if (scaled < 0) {
            checks.push({
              id: nextId(),
              sheet: sheet.name,
              period,
              periodColIdx: pc.colIdx,
              currency: sheetCcy,
              accountKey: `${key}_ERR`,
              label: `${mr.label} Domain Violation (${period})`,
              expected: ">= 0",
              actual: scaled,
              variance: scaled,
              unit: "CURRENCY",
              status: "FAIL",
              detail: `${mr.label} (${formatAutoMoney(scaled, sheetCcy)}) cannot be negative.`,
              refs: [ref],
            });
            return { ref, err: "DOMAIN_NEG", localScale: rowScale };
          }
          return { value: scaled, ref, localScale: rowScale };
        }

        if (kind === "RATE") {
          const minV = opts?.minVal ?? -1;
          const maxV = opts?.maxVal ?? 1.3;
          const rate = normalizeRateValue(
            parsed.value,
            cell,
            parsed.hadPercentSign,
            minV,
            maxV,
            colUsesWholePct,
            decimalPctVotes > 0,
          );
          if (rate < minV || rate > maxV) {
            checks.push({
              id: nextId(),
              sheet: sheet.name,
              period,
              periodColIdx: pc.colIdx,
              currency: sheetCcy,
              accountKey: `${key}_ERR`,
              label: `${mr.label} Domain Violation (${period})`,
              expected: `${fmtPct(minV)}..${fmtPct(maxV)}`,
              actual: rate,
              variance: rate,
              unit: "PERCENT",
              status: "FAIL",
              detail: `${mr.label} (${fmtPct(rate)}) falls outside valid range [${fmtPct(minV)}, ${fmtPct(maxV)}].`,
              refs: [ref],
            });
            return { ref, err: "DOMAIN_RANGE", localScale: 1 };
          }
          return { value: rate, ref, localScale: 1 };
        }

        if (kind === "VEHICLES") {
          const rowScale = inferVehicleUnitScale(mr.label);
          const localScale = rowScale ?? mr.sectionVehScale ?? sheetVehScale;
          let units = parsed.hasInlineSuffix ? parsed.value : parsed.value * localScale;
          if (key === "PLANT_CAPACITY" && mr.capacityIsAnnual) units /= annFactor;
          if (units < 0) {
            checks.push({
              id: nextId(),
              sheet: sheet.name,
              period,
              periodColIdx: pc.colIdx,
              currency: sheetCcy,
              accountKey: `${key}_ERR`,
              label: `${mr.label} Domain Violation (${period})`,
              expected: ">= 0 units",
              actual: units,
              variance: units,
              unit: "UNITS",
              status: "FAIL",
              detail: `${mr.label} cannot be negative.`,
              refs: [ref],
            });
            return { ref, err: "DOMAIN_NEG", localScale };
          }
          return { value: units, ref, localScale };
        }

        // SCALAR (kWh, GWh, days)
        const minV = opts?.minVal ?? 0;
        const maxV = opts?.maxVal ?? 1e6;
        const scalarVal =
          key === "BATTERY_DEPLOYED_GWH" && mr.batteryUnitDivisor && mr.batteryUnitDivisor !== 1
            ? parsed.value / mr.batteryUnitDivisor
            : parsed.value;
        if (scalarVal < minV || scalarVal > maxV) {
          checks.push({
            id: nextId(),
            sheet: sheet.name,
            period,
            periodColIdx: pc.colIdx,
            currency: sheetCcy,
            accountKey: `${key}_ERR`,
            label: `${mr.label} Domain Violation (${period})`,
            expected: `${minV}..${maxV}`,
            actual: scalarVal,
            variance: scalarVal,
            unit: "UNITS",
            status: "FAIL",
            detail: `${mr.label} (${scalarVal}) falls outside valid range [${minV}, ${maxV}].`,
            refs: [ref],
          });
          return { ref, err: "DOMAIN_RANGE", localScale: 1 };
        }
        return { value: scalarVal, ref, localScale: 1 };
      };

      // Read all keys
      slots.set("BEG_VEH_INV", readKey("BEG_VEH_INV", "VEHICLES"));
      slots.set("VEHICLES_PRODUCED", readKey("VEHICLES_PRODUCED", "VEHICLES"));
      slots.set("VEHICLES_DELIVERED", readKey("VEHICLES_DELIVERED", "VEHICLES"));
      slots.set("END_VEH_INV", readKey("END_VEH_INV", "VEHICLES"));
      slots.set("PLANT_CAPACITY", readKey("PLANT_CAPACITY", "VEHICLES"));
      slots.set("PLANT_UTILIZATION", readKey("PLANT_UTILIZATION", "RATE", { minVal: 0, maxVal: 1.3 }));
      slots.set("VEHICLE_ASP", readKey("VEHICLE_ASP", "UNIT_PRICE"));
      slots.set("AUTO_SALES_REV", readKey("AUTO_SALES_REV", "MONEY", { allowNeg: false }));
      slots.set("ZEV_CREDITS_REV", readKey("ZEV_CREDITS_REV", "MONEY", { allowNeg: true }));
      slots.set("AUTO_LEASING_REV", readKey("AUTO_LEASING_REV", "MONEY", { allowNeg: false }));
      slots.set("TOTAL_AUTO_REV", readKey("TOTAL_AUTO_REV", "MONEY", { allowNeg: false }));
      slots.set("AUTO_COGS", readKey("AUTO_COGS", "MONEY", { allowNeg: true }));
      slots.set("AUTO_GM_TOTAL", readKey("AUTO_GM_TOTAL", "RATE", { minVal: -2.0, maxVal: 1.0 }));
      slots.set("AUTO_GM_EX_CREDITS", readKey("AUTO_GM_EX_CREDITS", "RATE", { minVal: -2.0, maxVal: 1.0 }));
      slots.set("BATTERY_PACK_KWH", readKey("BATTERY_PACK_KWH", "SCALAR", { minVal: 0, maxVal: 2000 }));
      slots.set("BATTERY_COST_KWH", readKey("BATTERY_COST_KWH", "UNIT_PRICE"));
      slots.set("BATTERY_PACK_COST_VEH", readKey("BATTERY_PACK_COST_VEH", "UNIT_PRICE"));
      slots.set("BATTERY_DEPLOYED_GWH", readKey("BATTERY_DEPLOYED_GWH", "SCALAR", { minVal: 0, maxVal: 50000 }));
      slots.set("DAYS_SUPPLY", readKey("DAYS_SUPPLY", "SCALAR", { minVal: 0, maxVal: 1000 }));
      slots.set("WARRANTY_PROVISION", readKey("WARRANTY_PROVISION", "MONEY", { allowNeg: true }));
      slots.set("WARRANTY_PER_VEH", readKey("WARRANTY_PER_VEH", "UNIT_PRICE"));
      slots.set("BEV_DELIVERIES", readKey("BEV_DELIVERIES", "VEHICLES"));
      slots.set("BEV_MIX", readKey("BEV_MIX", "RATE", { minVal: 0, maxVal: 1.0 }));
      slots.set("FINANCED_VEHICLES", readKey("FINANCED_VEHICLES", "VEHICLES"));
      slots.set("FINANCE_PENETRATION", readKey("FINANCE_PENETRATION", "RATE", { minVal: 0, maxVal: 1.0 }));

      const get = (k: AutoKey) => slots.get(k)!;
      const moneyTol = (base: number, localScale: number): number => {
        if (options?.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0) {
          return Math.max(options.materiality, 1e-6 * Math.max(1, Math.abs(base)));
        }
        return Math.max(0.015 * localScale, 0.005 * Math.abs(base));
      };
      const pctTol = (expected: number): number => Math.max(0.0025, 0.005 * Math.abs(expected));

      const begInv = get("BEG_VEH_INV");
      const prod = get("VEHICLES_PRODUCED");
      const deliv = get("VEHICLES_DELIVERED");
      const endInv = get("END_VEH_INV");
      const isZeroDecCcy = sheetCcy === "JPY" || sheetCcy === "KRW";
      const unitPriceTol = (exp: number): number => {
        if (options?.materiality !== undefined && Number.isFinite(options.materiality) && options.materiality >= 0) {
          return Math.max(options.materiality, 1e-6 * Math.max(1, Math.abs(exp)));
        }
        return Math.max(isZeroDecCcy ? 500 : 1, 0.01 * Math.abs(exp));
      };

      // 1. Vehicle Inventory Rollforward Proof: Beg + Produced - Delivered = End
      if (begInv.value !== undefined && prod.value !== undefined && deliv.value !== undefined && endInv.value !== undefined && !begInv.err && !prod.err && !deliv.err && !endInv.err) {
        const expEnd = begInv.value + prod.value - deliv.value;
        const variance = endInv.value - expEnd;
        const tol = Math.max(1, 0.005 * endInv.localScale, 0.005 * Math.max(1, Math.abs(expEnd)));
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "AUTO_INV_ROLL_PROOF",
          label: `Vehicle Inventory Rollforward (${period})`,
          expected: expEnd,
          actual: endInv.value,
          variance,
          unit: "UNITS",
          status: Math.abs(variance) <= tol ? "PASS" : "FAIL",
          detail: `Beg Inv (${begInv.value.toLocaleString("en-US")}) + Produced (${prod.value.toLocaleString("en-US")}) − Delivered (${deliv.value.toLocaleString("en-US")}) = ${expEnd.toLocaleString("en-US")} vs Ending Inv ${endInv.value.toLocaleString("en-US")}.`,
          refs: dedupRefs([begInv.ref!, prod.ref!, deliv.ref!, endInv.ref!]),
        });
      }

      // 2. Per-Granularity Contiguous Inventory Carryforward Proof (RT61-01 & RT61-02)
      const prevEnd = prevEndInvByGran.get(pMeta.granularity);
      const isContiguousCarry =
        prevEnd !== undefined &&
        prevEnd.ordinal !== undefined &&
        pMeta.ordinal !== undefined &&
        pMeta.ordinal === prevEnd.ordinal + 1;
      if (isContiguousCarry && begInv.value !== undefined && !begInv.err) {
        const variance = begInv.value - prevEnd.value;
        const tol = Math.max(1, 0.005 * begInv.localScale, 0.005 * Math.max(1, Math.abs(prevEnd.value)));
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          priorPeriod: prevEnd.period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "AUTO_INV_CARRY_PROOF",
          label: `Vehicle Inventory Carryforward (${prevEnd.period} → ${period})`,
          expected: prevEnd.value,
          actual: begInv.value,
          variance,
          unit: "UNITS",
          status: Math.abs(variance) <= tol ? "PASS" : "FAIL",
          detail: `Prior Ending Inv (${prevEnd.period}: ${prevEnd.value.toLocaleString("en-US")}) vs Beginning Inv (${period}: ${begInv.value.toLocaleString("en-US")}).`,
          refs: dedupRefs([prevEnd.ref, begInv.ref!]),
        });
      }
      if (endInv.value !== undefined && !endInv.err && endInv.ref && pMeta.ordinal !== undefined) {
        prevEndInvByGran.set(pMeta.granularity, { period, ordinal: pMeta.ordinal, value: endInv.value, ref: endInv.ref });
      } else {
        prevEndInvByGran.delete(pMeta.granularity);
      }

      // 3. Assembly Plant Utilization Proof: Produced / Plant Capacity
      const cap = get("PLANT_CAPACITY");
      const util = get("PLANT_UTILIZATION");
      let plantUtilProofFailed = false;
      if (prod.value !== undefined && cap.value !== undefined && cap.value > 0 && util.value !== undefined && !prod.err && !cap.err && !util.err) {
        const expUtil = prod.value / cap.value;
        const variance = util.value - expUtil;
        const tol = pctTol(expUtil);
        const passed = Math.abs(variance) <= tol;
        if (!passed) plantUtilProofFailed = true;
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "AUTO_PLANT_UTIL_PROOF",
          label: `Assembly Plant Utilization Proof (${period})`,
          expected: expUtil,
          actual: util.value,
          variance,
          unit: "PERCENT",
          status: passed ? "PASS" : "FAIL",
          detail: `Produced (${prod.value.toLocaleString("en-US")}) / Plant Capacity (${cap.value.toLocaleString("en-US")}) = ${fmtPct(expUtil)} vs reported ${fmtPct(util.value)}.`,
          refs: dedupRefs([prod.ref!, cap.ref!, util.ref!]),
        });
      }

      // 4. Automotive Sales Revenue & Vehicle ASP Proof: Vehicles Delivered * ASP = Auto Sales Revenue
      const asp = get("VEHICLE_ASP");
      const autoSales = get("AUTO_SALES_REV");
      const zev = get("ZEV_CREDITS_REV");
      const leasing = get("AUTO_LEASING_REV");
      const totAutoRev = get("TOTAL_AUTO_REV");
      if (zev.value !== undefined && zev.value < 0 && !zev.err) {
        const msg = `${sheet.name}!${zev.ref?.address ?? "?"} (${period}) reports negative regulatory credits (${formatAutoMoney(zev.value, sheetCcy)}) — net emissions credit purchase / compliance cost.`;
        if (!warnings.includes(msg)) warnings.push(msg);
      }
      if (deliv.value !== undefined && asp.value !== undefined && autoSales.value !== undefined && !deliv.err && !asp.err && !autoSales.err) {
        const expSales = deliv.value * asp.value;
        const variance = autoSales.value - expSales;
        const tol = moneyTol(expSales, autoSales.localScale);
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "AUTO_VEHICLE_REV_PROOF",
          label: `Vehicle Deliveries × ASP Revenue Proof (${period})`,
          expected: expSales,
          actual: autoSales.value,
          variance,
          unit: "CURRENCY",
          status: Math.abs(variance) <= tol ? "PASS" : "FAIL",
          detail: `Delivered (${deliv.value.toLocaleString("en-US")}) × Vehicle ASP (${formatAutoMoney(asp.value, sheetCcy)}) = ${formatAutoMoney(expSales, sheetCcy)} vs Automotive Sales ${formatAutoMoney(autoSales.value, sheetCcy)}.`,
          refs: dedupRefs([deliv.ref!, asp.ref!, autoSales.ref!]),
        });
      }

      // 5. Total Automotive Revenue Bridge Proof: Auto Sales + ZEV Credits + Auto Leasing = Total Auto Revenue
      if (
        totAutoRev.value !== undefined &&
        autoSales.value !== undefined &&
        (zev.value !== undefined || leasing.value !== undefined) &&
        !totAutoRev.err &&
        !autoSales.err &&
        !zev.err &&
        !leasing.err
      ) {
        if (zev.value !== undefined) hasEvSignals = true;
        const expTot = autoSales.value + (zev.value ?? 0) + (leasing.value ?? 0);
        const variance = totAutoRev.value - expTot;
        const tol = moneyTol(totAutoRev.value, totAutoRev.localScale);
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "AUTO_TOTAL_REV_PROOF",
          label: `Total Automotive Revenue Bridge (${period})`,
          expected: expTot,
          actual: totAutoRev.value,
          variance,
          unit: "CURRENCY",
          status: Math.abs(variance) <= tol ? "PASS" : "FAIL",
          detail: `Auto Sales (${formatAutoMoney(autoSales.value, sheetCcy)})${zev.value !== undefined ? ` + ZEV Credits (${formatAutoMoney(zev.value, sheetCcy)})` : ""}${leasing.value !== undefined ? ` + Leasing (${formatAutoMoney(leasing.value, sheetCcy)})` : ""} = ${formatAutoMoney(expTot, sheetCcy)} vs Total Auto Rev ${formatAutoMoney(totAutoRev.value, sheetCcy)}.`,
          refs: dedupRefs([autoSales.ref!, zev.ref!, leasing.ref!, totAutoRev.ref!].filter(Boolean)),
        });
      }

      // 6. Total Automotive Gross Margin Proof (RT61-07: synthesize Auto Sales + ZEV + Leasing when TOTAL_AUTO_REV is omitted)
      const cogs = get("AUTO_COGS");
      const gmTot = get("AUTO_GM_TOTAL");
      const gmEx = get("AUTO_GM_EX_CREDITS");
      const effTotRevBlocked =
        totAutoRev.err !== undefined ||
        (totAutoRev.value === undefined && (autoSales.err !== undefined || zev.err !== undefined || leasing.err !== undefined));
      const effTotRevVal =
        totAutoRev.value !== undefined
          ? totAutoRev.value
          : autoSales.value !== undefined
            ? autoSales.value + (zev.value ?? 0) + (leasing.value ?? 0)
            : undefined;
      const effTotRevRefs =
        totAutoRev.value !== undefined
          ? [totAutoRev.ref!].filter(Boolean)
          : [autoSales.ref, zev.ref, leasing.ref].filter((r): r is AutoCellRef => Boolean(r));
      // RT61-09: Cross-row domain guard: ZEV Credits > Total Auto Revenue
      if (
        zev.value !== undefined &&
        effTotRevVal !== undefined &&
        effTotRevVal > 0 &&
        !zev.err &&
        !effTotRevBlocked &&
        zev.value > effTotRevVal * 1.005
      ) {
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "ZEV_CREDITS_REV_ERR",
          label: `ZEV Regulatory Credits Exceed Total Auto Revenue (${period})`,
          expected: `<= ${formatAutoMoney(effTotRevVal, sheetCcy)}`,
          actual: zev.value,
          variance: zev.value - effTotRevVal,
          unit: "CURRENCY",
          status: "FAIL",
          detail: `ZEV Regulatory Credits (${formatAutoMoney(zev.value, sheetCcy)}) exceed Total Automotive Revenue (${formatAutoMoney(effTotRevVal, sheetCcy)}).`,
          refs: dedupRefs([zev.ref!, ...effTotRevRefs]),
        });
      }
      let gmTotProofFailed = false;
      if (gmTot.value !== undefined && cogs.value !== undefined && effTotRevVal !== undefined && effTotRevVal > 0 && !gmTot.err && !cogs.err && !effTotRevBlocked) {
        const cogsMag = Math.abs(cogs.value);
        const expGm = (effTotRevVal - cogsMag) / effTotRevVal;
        const variance = gmTot.value - expGm;
        const tol = pctTol(expGm);
        const passed = Math.abs(variance) <= tol;
        if (!passed) gmTotProofFailed = true;
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "AUTO_GM_TOTAL_PROOF",
          label: `Automotive Gross Margin Proof (${period})`,
          expected: expGm,
          actual: gmTot.value,
          variance,
          unit: "PERCENT",
          status: passed ? "PASS" : "FAIL",
          detail: `(${formatAutoMoney(effTotRevVal, sheetCcy)} − COGS ${formatAutoMoney(cogsMag, sheetCcy)}) / ${formatAutoMoney(effTotRevVal, sheetCcy)} = ${fmtPct(expGm)} vs reported ${fmtPct(gmTot.value)}.`,
          refs: dedupRefs([...effTotRevRefs, cogs.ref!, gmTot.ref!]),
        });
      }

      // 7. Automotive Gross Margin ex-ZEV / Regulatory Credits Proof (Wall Street Tesla/EV metric!)
      const revExCredits =
        !effTotRevBlocked && !zev.err && effTotRevVal !== undefined && zev.value !== undefined
          ? effTotRevVal - zev.value
          : undefined;
      let gmExProofFailed = false;
      if (gmEx.value !== undefined && cogs.value !== undefined && revExCredits !== undefined && revExCredits > 0 && !gmEx.err && !cogs.err) {
        hasEvSignals = true;
        const cogsMag = Math.abs(cogs.value);
        const expGmEx = (revExCredits - cogsMag) / revExCredits;
        const variance = gmEx.value - expGmEx;
        const tol = pctTol(expGmEx);
        const passed = Math.abs(variance) <= tol;
        if (!passed) gmExProofFailed = true;
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "AUTO_GM_EX_CREDITS_PROOF",
          label: `Auto Gross Margin ex-ZEV Credits Proof (${period})`,
          expected: expGmEx,
          actual: gmEx.value,
          variance,
          unit: "PERCENT",
          status: passed ? "PASS" : "FAIL",
          detail: `(Auto Rev ex-Credits ${formatAutoMoney(revExCredits, sheetCcy)} − COGS ${formatAutoMoney(cogsMag, sheetCcy)}) / ${formatAutoMoney(revExCredits, sheetCcy)} = ${fmtPct(expGmEx)} vs reported ${fmtPct(gmEx.value)}.`,
          refs: dedupRefs([...effTotRevRefs, zev.ref!, cogs.ref!, gmEx.ref!]),
        });
      }

      // 8. EV Battery Pack Cost Proof: Pack kWh * $/kWh = Battery Pack Cost per Vehicle
      const packKwh = get("BATTERY_PACK_KWH");
      const costKwh = get("BATTERY_COST_KWH");
      const packCost = get("BATTERY_PACK_COST_VEH");
      if (packKwh.value !== undefined && costKwh.value !== undefined && packCost.value !== undefined && !packKwh.err && !costKwh.err && !packCost.err) {
        hasEvSignals = true;
        const expPack = packKwh.value * costKwh.value;
        const variance = packCost.value - expPack;
        const tol = unitPriceTol(expPack);
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "AUTO_BATTERY_PACK_PROOF",
          label: `EV Battery Pack Cost per Vehicle Proof (${period})`,
          expected: expPack,
          actual: packCost.value,
          variance,
          unit: "PRICE_VEH",
          status: Math.abs(variance) <= tol ? "PASS" : "FAIL",
          detail: `${packKwh.value.toFixed(1)} kWh × ${formatAutoMoney(costKwh.value, sheetCcy)}/kWh = ${formatAutoMoney(expPack, sheetCcy)}/veh vs reported ${formatAutoMoney(packCost.value, sheetCcy)}/veh.`,
          refs: dedupRefs([packKwh.ref!, costKwh.ref!, packCost.ref!]),
        });
      }

      // 9. Total EV Battery Capacity Deployed (GWh): (EV Deliveries * Pack kWh) / 1,000,000 (RT61-08: don't assume 100% BEV on ICE/hybrid OEMs!)
      const gwh = get("BATTERY_DEPLOYED_GWH");
      const bevDeliv = get("BEV_DELIVERIES");
      const bevMix = get("BEV_MIX");
      const isPureBevSheet =
        (bevMix.value !== undefined && Math.abs(bevMix.value - 1) <= 0.01) ||
        (hasPureEvBannerAnchor && bevDeliv.value === undefined);
      const evDelivBlocked =
        bevDeliv.err !== undefined || (bevDeliv.value === undefined && isPureBevSheet && deliv.err !== undefined);
      const evDelivSlot = bevDeliv.value !== undefined ? bevDeliv : isPureBevSheet ? deliv : { localScale: 1 };
      if (gwh.value !== undefined && packKwh.value !== undefined && evDelivSlot.value !== undefined && !gwh.err && !packKwh.err && !evDelivBlocked) {
        hasEvSignals = true;
        const expGwh = (evDelivSlot.value * packKwh.value) / 1e6;
        const variance = gwh.value - expGwh;
        const tol = Math.max(0.05, 0.01 * expGwh);
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "AUTO_GWH_DEPLOYED_PROOF",
          label: `EV Battery Capacity Deployed (GWh) Proof (${period})`,
          expected: expGwh,
          actual: gwh.value,
          variance,
          unit: "GWH",
          status: Math.abs(variance) <= tol ? "PASS" : "FAIL",
          detail: `${evDelivSlot.value.toLocaleString("en-US")} EVs × ${packKwh.value.toFixed(1)} kWh / 1e6 = ${expGwh.toFixed(2)} GWh vs reported ${gwh.value.toFixed(2)} GWh.`,
          refs: dedupRefs([evDelivSlot.ref!, packKwh.ref!, gwh.ref!]),
        });
      }

      // 10. Vehicle Days Supply Proof: (Ending Vehicle Inv / (Deliveries * AnnFactor)) * CalendarDays
      const daysSup = get("DAYS_SUPPLY");
      let daysSupplyProofFailed = false;
      if (daysSup.value !== undefined && endInv.value !== undefined && deliv.value !== undefined && deliv.value > 0 && !daysSup.err && !endInv.err && !deliv.err) {
        const expDays = (endInv.value / (deliv.value * annFactor)) * calDays;
        const variance = daysSup.value - expDays;
        const tol = Math.max(1.0, 0.015 * expDays);
        const passed = Math.abs(variance) <= tol;
        if (!passed) daysSupplyProofFailed = true;
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "AUTO_DAYS_SUPPLY_PROOF",
          label: `Vehicle Days Supply Proof (${period})`,
          expected: expDays,
          actual: daysSup.value,
          variance,
          unit: "DAYS",
          status: passed ? "PASS" : "FAIL",
          detail: `Ending Inv (${endInv.value.toLocaleString("en-US")}) / Annualized Deliveries (${(deliv.value * annFactor).toLocaleString("en-US")}) × ${calDays}d = ${expDays.toFixed(1)} days vs reported ${daysSup.value.toFixed(1)} days.`,
          refs: dedupRefs([endInv.ref!, deliv.ref!, daysSup.ref!]),
        });
      }

      // 11. Warranty Accrual per Vehicle Proof (RT61-11: preserve net ASC 460 warranty release unless sheet uses negative-expense convention!)
      const warProv = get("WARRANTY_PROVISION");
      const warPerVeh = get("WARRANTY_PER_VEH");
      const negExpenseConvention = cogs.value !== undefined && cogs.value < 0;
      const signedWarProv =
        warProv.value !== undefined ? (negExpenseConvention && warProv.value < 0 ? Math.abs(warProv.value) : warProv.value) : undefined;
      let warPerVehProofFailed = false;
      if (signedWarProv !== undefined && deliv.value !== undefined && deliv.value > 0 && warPerVeh.value !== undefined && !warProv.err && !deliv.err && !warPerVeh.err) {
        const expWar = signedWarProv / deliv.value;
        const variance = warPerVeh.value - expWar;
        const tol = unitPriceTol(expWar);
        const passed = Math.abs(variance) <= tol;
        if (!passed) warPerVehProofFailed = true;
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "AUTO_WARRANTY_PER_VEH_PROOF",
          label: `ASC 460 Warranty Cost per Vehicle Proof (${period})`,
          expected: expWar,
          actual: warPerVeh.value,
          variance,
          unit: "PRICE_VEH",
          status: passed ? "PASS" : "FAIL",
          detail: `Warranty Provision (${formatAutoMoney(signedWarProv, sheetCcy)}) / Delivered (${deliv.value.toLocaleString("en-US")}) = ${formatAutoMoney(expWar, sheetCcy)}/veh vs reported ${formatAutoMoney(warPerVeh.value, sheetCcy)}/veh.`,
          refs: dedupRefs([warProv.ref!, deliv.ref!, warPerVeh.ref!]),
        });
      }

      // 12. BEV / EV Mix Proof & Cross-Row Domain Guard (RT61-09)
      if (bevDeliv.value !== undefined && deliv.value !== undefined && deliv.value > 0 && !bevDeliv.err && !deliv.err && bevDeliv.value > deliv.value * 1.005) {
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "BEV_DELIVERIES_ERR",
          label: `BEV Deliveries Exceed Total Vehicle Deliveries (${period})`,
          expected: `<= ${deliv.value.toLocaleString("en-US")} units`,
          actual: bevDeliv.value,
          variance: bevDeliv.value - deliv.value,
          unit: "UNITS",
          status: "FAIL",
          detail: `BEV Deliveries (${bevDeliv.value.toLocaleString("en-US")}) exceed Total Vehicle Deliveries (${deliv.value.toLocaleString("en-US")}).`,
          refs: dedupRefs([bevDeliv.ref!, deliv.ref!]),
        });
      }
      if (bevDeliv.value !== undefined && deliv.value !== undefined && deliv.value > 0 && bevMix.value !== undefined && !bevDeliv.err && !deliv.err && !bevMix.err) {
        hasEvSignals = true;
        const expMix = bevDeliv.value / deliv.value;
        const variance = bevMix.value - expMix;
        const tol = pctTol(expMix);
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "AUTO_BEV_MIX_PROOF",
          label: `BEV / Electrified Mix Proof (${period})`,
          expected: expMix,
          actual: bevMix.value,
          variance,
          unit: "PERCENT",
          status: Math.abs(variance) <= tol ? "PASS" : "FAIL",
          detail: `BEV Deliveries (${bevDeliv.value.toLocaleString("en-US")}) / Total Deliveries (${deliv.value.toLocaleString("en-US")}) = ${fmtPct(expMix)} vs reported ${fmtPct(bevMix.value)}.`,
          refs: dedupRefs([bevDeliv.ref!, deliv.ref!, bevMix.ref!]),
        });
      }

      // 13. Captive Auto Finance Penetration Proof & Cross-Row Domain Guard (RT61-09)
      const finVeh = get("FINANCED_VEHICLES");
      const finPen = get("FINANCE_PENETRATION");
      if (finVeh.value !== undefined && deliv.value !== undefined && deliv.value > 0 && !finVeh.err && !deliv.err && finVeh.value > deliv.value * 1.005) {
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "FINANCED_VEHICLES_ERR",
          label: `Financed Vehicles Exceed Total Vehicle Deliveries (${period})`,
          expected: `<= ${deliv.value.toLocaleString("en-US")} units`,
          actual: finVeh.value,
          variance: finVeh.value - deliv.value,
          unit: "UNITS",
          status: "FAIL",
          detail: `Financed/Leased Vehicles (${finVeh.value.toLocaleString("en-US")}) exceed Total Vehicle Deliveries (${deliv.value.toLocaleString("en-US")}).`,
          refs: dedupRefs([finVeh.ref!, deliv.ref!]),
        });
      }
      if (finVeh.value !== undefined && deliv.value !== undefined && deliv.value > 0 && finPen.value !== undefined && !finVeh.err && !deliv.err && !finPen.err) {
        const expPen = finVeh.value / deliv.value;
        const variance = finPen.value - expPen;
        const tol = pctTol(expPen);
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "AUTO_FIN_PEN_PROOF",
          label: `Captive Auto Finance Penetration Proof (${period})`,
          expected: expPen,
          actual: finPen.value,
          variance,
          unit: "PERCENT",
          status: Math.abs(variance) <= tol ? "PASS" : "FAIL",
          detail: `Financed/Leased Vehicles (${finVeh.value.toLocaleString("en-US")}) / Total Deliveries (${deliv.value.toLocaleString("en-US")}) = ${fmtPct(expPen)} vs reported ${fmtPct(finPen.value)}.`,
          refs: dedupRefs([finVeh.ref!, deliv.ref!, finPen.ref!]),
        });
      }

      // Implied values for 5 Independent AMBER Watches (RT61-18: prefer computed over unverified reported when proof failed!)
      const computedDaysSupply =
        endInv.value !== undefined && deliv.value !== undefined && deliv.value > 0 && !endInv.err && !deliv.err
          ? (endInv.value / (deliv.value * annFactor)) * calDays
          : undefined;
      const impliedDaysSupply = daysSupplyProofFailed
        ? computedDaysSupply
        : daysSup.value !== undefined
          ? daysSup.value
          : computedDaysSupply;
      const impliedAutoGp =
        effTotRevVal !== undefined && cogs.value !== undefined && !effTotRevBlocked && !cogs.err
          ? effTotRevVal - Math.abs(cogs.value)
          : undefined;
      const computedGmTot =
        effTotRevVal !== undefined && effTotRevVal > 0 && cogs.value !== undefined && !effTotRevBlocked && !cogs.err
          ? (effTotRevVal - Math.abs(cogs.value)) / effTotRevVal
          : undefined;
      const impliedGmTot = gmTotProofFailed
        ? computedGmTot
        : gmTot.value !== undefined
          ? gmTot.value
          : computedGmTot;
      const computedGmEx =
        revExCredits !== undefined && revExCredits > 0 && cogs.value !== undefined && !cogs.err
          ? (revExCredits - Math.abs(cogs.value)) / revExCredits
          : undefined;
      const impliedGmExCredits = gmExProofFailed
        ? computedGmEx
        : gmEx.value !== undefined
          ? gmEx.value
          : computedGmEx;
      const computedPlantUtil =
        prod.value !== undefined && cap.value !== undefined && cap.value > 0 && !prod.err && !cap.err
          ? prod.value / cap.value
          : undefined;
      const impliedPlantUtil = plantUtilProofFailed
        ? computedPlantUtil
        : util.value !== undefined
          ? util.value
          : computedPlantUtil;
      const computedWarPerVeh =
        signedWarProv !== undefined && deliv.value !== undefined && deliv.value > 0 && !warProv.err && !deliv.err
          ? signedWarProv / deliv.value
          : undefined;
      const impliedWarPerVeh = warPerVehProofFailed
        ? computedWarPerVeh
        : warPerVeh.value !== undefined
          ? warPerVeh.value
          : computedWarPerVeh;

      if (impliedDaysSupply !== undefined && impliedDaysSupply > 60) {
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "AUTO_DAYS_SUPPLY_WATCH",
          label: `Vehicle Inventory Days Supply Glut Watch (${period})`,
          expected: "<= 60.0 days",
          actual: impliedDaysSupply,
          variance: impliedDaysSupply - 60,
          unit: "DAYS",
          status: "WARNING",
          detail: `Finished-vehicle Days Supply reached ${impliedDaysSupply.toFixed(1)} days (> 60 days OEM threshold) — dealer lot buildup & incentive discounting risk.`,
          refs: dedupRefs([endInv.ref, deliv.ref, daysSup.ref].filter((r): r is AutoCellRef => Boolean(r))),
        });
      }
      if (
        zev.value !== undefined &&
        zev.value > 0 &&
        impliedAutoGp !== undefined &&
        (impliedAutoGp <= 0 || zev.value / impliedAutoGp > 0.25) &&
        !zev.err
      ) {
        hasEvSignals = true;
        const share = impliedAutoGp > 0 ? zev.value / impliedAutoGp : 1.0;
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "AUTO_CREDIT_DEPENDENCY_WATCH",
          label: `Regulatory / ZEV Credit Margin Dependency Watch (${period})`,
          expected: "<= 25.00% of Auto GP",
          actual: share,
          variance: share - 0.25,
          unit: "PERCENT",
          status: "WARNING",
          detail:
            impliedAutoGp <= 0
              ? `Zero-emission regulatory credits (${formatAutoMoney(zev.value, sheetCcy)}) mask negative Automotive Gross Profit (${formatAutoMoney(impliedAutoGp, sheetCcy)}; ex-credit GP ${formatAutoMoney(impliedAutoGp - zev.value, sheetCcy)}) — critical margin dependency.`
              : `Zero-emission regulatory credits (${formatAutoMoney(zev.value, sheetCcy)}) account for ${fmtPct(share)} of Automotive Gross Profit (> 25% sustainability watch).`,
          refs: dedupRefs([zev.ref, ...effTotRevRefs, cogs.ref].filter((r): r is AutoCellRef => Boolean(r))),
        });
      }
      if (impliedGmExCredits !== undefined && impliedGmExCredits < 0.12) {
        hasEvSignals = true;
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "AUTO_GM_EX_CREDITS_WATCH",
          label: `Auto Gross Margin ex-ZEV Compression Watch (${period})`,
          expected: ">= 12.00%",
          actual: impliedGmExCredits,
          variance: impliedGmExCredits - 0.12,
          unit: "PERCENT",
          status: "WARNING",
          detail: `Automotive Gross Margin ex-Regulatory Credits is ${fmtPct(impliedGmExCredits)} (< 12% institutional OEM threshold) — EV price war / battery cost margin compression.`,
          refs: dedupRefs([...effTotRevRefs, zev.ref, cogs.ref, gmEx.ref].filter((r): r is AutoCellRef => Boolean(r))),
        });
      }
      if (impliedPlantUtil !== undefined && impliedPlantUtil < 0.7) {
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "AUTO_PLANT_UTIL_WATCH",
          label: `Assembly Plant Under-Utilization Watch (${period})`,
          expected: ">= 70.00%",
          actual: impliedPlantUtil,
          variance: impliedPlantUtil - 0.7,
          unit: "PERCENT",
          status: "WARNING",
          detail: `Assembly plant utilization is ${fmtPct(impliedPlantUtil)} (< 70% threshold) — high fixed tooling & factory depreciation drag.`,
          refs: dedupRefs([prod.ref, cap.ref, util.ref].filter((r): r is AutoCellRef => Boolean(r))),
        });
      }
      const warrantySpikeByAsp =
        impliedWarPerVeh !== undefined &&
        impliedWarPerVeh > 0 &&
        asp.value !== undefined &&
        asp.value > 0 &&
        !asp.err &&
        impliedWarPerVeh / asp.value > 0.05;
      const warrantySpikeUsd =
        impliedWarPerVeh !== undefined &&
        impliedWarPerVeh > 0 &&
        asp.value === undefined &&
        !asp.err &&
        sheetCcy === "USD" &&
        impliedWarPerVeh > 2500;
      if (warrantySpikeByAsp || warrantySpikeUsd) {
        const capVal = asp.value ? asp.value * 0.05 : 2500;
        checks.push({
          id: nextId(),
          sheet: sheet.name,
          period,
          periodColIdx: pc.colIdx,
          currency: sheetCcy,
          accountKey: "AUTO_WARRANTY_SPIKE_WATCH",
          label: `ASC 460 Warranty / Recall Cost Spike Watch (${period})`,
          expected: asp.value
            ? `<= ${formatAutoMoney(capVal, sheetCcy)}/veh (5.00% of ASP)`
            : "<= $2,500/veh",
          actual: impliedWarPerVeh!,
          variance: impliedWarPerVeh! - capVal,
          unit: "PRICE_VEH",
          status: "WARNING",
          detail: `Warranty accrual reached ${formatAutoMoney(impliedWarPerVeh!, sheetCcy)}/vehicle${asp.value ? ` (${fmtPct(impliedWarPerVeh! / asp.value)} of ASP)` : ""} — review ASC 460 recall reserves and quality trends.`,
          refs: dedupRefs([warProv.ref, deliv.ref, warPerVeh.ref, asp.ref].filter((r): r is AutoCellRef => Boolean(r))),
        });
      }

      const periodMoneyTol = moneyTol(
        Math.max(effTotRevVal ?? 0, autoSales.value ?? 0, cogs.value ? Math.abs(cogs.value) : 0, 1),
        sheetMoneyScale,
      );

      schedule.push({
        sheet: sheet.name,
        period,
        periodColIdx: pc.colIdx,
        currency: sheetCcy,
        granularity: pMeta.granularity,
        annualizationFactor: annFactor,
        calendarDays: calDays,
        moneyTol: periodMoneyTol,
        begVehicleInv: begInv.value,
        vehiclesProduced: prod.value,
        vehiclesDelivered: deliv.value,
        endVehicleInv: endInv.value,
        plantCapacity: cap.value,
        plantUtilizationPct: impliedPlantUtil,
        vehicleAsp: asp.value,
        autoSalesRev: autoSales.value,
        zevCreditsRev: zev.value,
        autoLeasingRev: leasing.value,
        totalAutoRev: effTotRevVal,
        autoCogs: cogs.value !== undefined ? Math.abs(cogs.value) : undefined,
        autoGrossMarginPct: impliedGmTot,
        autoGrossMarginExCreditsPct: impliedGmExCredits,
        batteryPackKwh: packKwh.value,
        batteryCostPerKwh: costKwh.value,
        batteryPackCostPerVeh: packCost.value,
        batteryDeployedGwh: gwh.value,
        daysSupply: impliedDaysSupply,
        warrantyProvision: signedWarProv,
        warrantyPerVehicle: impliedWarPerVeh,
        bevDeliveries: bevDeliv.value,
        bevMixPct: bevMix.value,
        financedVehicles: finVeh.value,
        financePenetrationPct: finPen.value,
      });
    }
  }

  const passCount = checks.filter((c) => c.status === "PASS").length;
  const warningCount = checks.filter((c) => c.status === "WARNING").length;
  const failCount = checks.filter((c) => c.status === "FAIL").length;
  const currency = options?.currency?.toUpperCase() ?? [...detectedCurrencies][0] ?? "USD";
  if (detectedCurrencies.size > 1) {
    warnings.push(`Multiple sheet currencies detected (${[...detectedCurrencies].join(", ")}); each check and summary metric retains its source currency.`);
  }

  if (checks.length === 0) {
    return {
      sourceName,
      evaluatedAtIso,
      overallStatus: "INCOMPLETE",
      currency,
      passCount: 0,
      warningCount: 0,
      failCount: 0,
      metrics: emptyMetrics,
      schedule,
      checks,
      warnings,
    };
  }

  const orderedSched = [...schedule].sort((a, b) => periodSortKey(a.period, a.periodColIdx) - periodSortKey(b.period, b.periodColIdx));
  const latestWithCcy = <T>(getter: (s: AutoPeriodSchedule) => T | undefined): { value?: T; currency?: string } => {
    for (let i = orderedSched.length - 1; i >= 0; i--) {
      const s = orderedSched[i]!;
      const v = getter(s);
      if (v !== undefined) return { value: v, currency: s.currency };
    }
    return {};
  };

  const standardLabel = hasEvSignals
    ? "SEC / ASC 606 / ASC 460 EV & Automotive OEM Economics"
    : "SEC / ASC 606 / ASC 460 Automotive & Mobility OEM Economics";

  const latestAsp = latestWithCcy((s) => s.vehicleAsp);
  const latestRev = latestWithCcy((s) => s.totalAutoRev ?? s.autoSalesRev);
  const latestBat = latestWithCcy((s) => s.batteryCostPerKwh);

  const metrics: AutoAuditMetrics = {
    standardLabel,
    periodCount: schedule.length,
    latestPeriod: orderedSched[orderedSched.length - 1]?.period,
    latestVehiclesDelivered: latestWithCcy((s) => s.vehiclesDelivered).value,
    latestVehicleAsp: latestAsp.value,
    latestVehicleAspCurrency: latestAsp.currency,
    latestTotalAutoRev: latestRev.value,
    latestTotalAutoRevCurrency: latestRev.currency,
    latestAutoGrossMarginPct: latestWithCcy((s) => s.autoGrossMarginPct).value,
    latestAutoGrossMarginExCreditsPct: latestWithCcy((s) => s.autoGrossMarginExCreditsPct).value,
    latestPlantUtilizationPct: latestWithCcy((s) => s.plantUtilizationPct).value,
    latestDaysSupply: latestWithCcy((s) => s.daysSupply).value,
    latestBatteryCostPerKwh: latestBat.value,
    latestBatteryCostCurrency: latestBat.currency,
    latestBevMixPct: latestWithCcy((s) => s.bevMixPct).value,
  };

  const overallStatus = failCount > 0 ? "FAIL" : warningCount > 0 ? "WARNING" : "PASS";

  return {
    sourceName,
    evaluatedAtIso,
    overallStatus,
    currency,
    passCount,
    warningCount,
    failCount,
    metrics,
    schedule,
    checks,
    warnings,
  };
}

function mdCell(s: string): string {
  return s
    .replace(/[\r\n]+/g, " ")
    .replace(/\\/g, "\\\\")
    .replace(/\|/g, "\\|")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/`/g, "\\`");
}

export function buildAutoEvOemAuditMemoMarkdown(
  report: AutoAuditReport,
  engagement?: EngagementMetadata,
): string {
  const lines: string[] = [];
  lines.push("# Crossfoot Automotive, EV & Mobility OEM Economics Audit Memo");
  lines.push("");
  if (engagement?.clientName) lines.push(`- **Client / OEM:** ${mdCell(engagement.clientName)}`);
  if (engagement?.engagementPeriod) lines.push(`- **Engagement Period:** ${mdCell(engagement.engagementPeriod)}`);
  if (engagement?.preparedBy) lines.push(`- **Prepared By:** ${mdCell(engagement.preparedBy)}`);
  if (engagement?.reviewer) lines.push(`- **Reviewer:** ${mdCell(engagement.reviewer)}`);
  lines.push(`- **Source:** \`${mdCell(report.sourceName)}\``);
  lines.push(`- **Standard:** ${mdCell(report.metrics.standardLabel)}`);
  lines.push(
    `- **Overall Status:** **${report.overallStatus}** (${report.passCount} Pass · ${report.warningCount} Warn · ${report.failCount} Fail)`,
  );
  lines.push(`- **Currency:** ${report.currency} · **Periods Audited:** ${report.metrics.periodCount}${report.metrics.latestPeriod ? ` · **Latest Period:** ${mdCell(report.metrics.latestPeriod)}` : ""}`);
  if (report.metrics.latestVehiclesDelivered !== undefined) {
    lines.push(
      `- **Latest Vehicles Delivered:** ${report.metrics.latestVehiclesDelivered.toLocaleString("en-US")}${report.metrics.latestPeriod ? ` (${mdCell(report.metrics.latestPeriod)})` : ""}`,
    );
  }
  if (report.metrics.latestTotalAutoRev !== undefined) {
    lines.push(
      `- **Total Auto Revenue:** ${formatAutoMoney(report.metrics.latestTotalAutoRev, report.metrics.latestTotalAutoRevCurrency ?? report.currency)}`,
    );
  }
  if (report.metrics.latestVehicleAsp !== undefined) {
    lines.push(`- **Vehicle ASP:** ${formatAutoMoney(report.metrics.latestVehicleAsp, report.metrics.latestVehicleAspCurrency ?? report.currency)}/veh`);
  }
  if (report.metrics.latestAutoGrossMarginExCreditsPct !== undefined) {
    lines.push(`- **Auto Gross Margin ex-ZEV Credits:** ${fmtPct(report.metrics.latestAutoGrossMarginExCreditsPct)}`);
  }
  if (report.metrics.latestPlantUtilizationPct !== undefined) {
    lines.push(`- **Assembly Plant Utilization:** ${fmtPct(report.metrics.latestPlantUtilizationPct)}`);
  }
  if (report.metrics.latestDaysSupply !== undefined) {
    lines.push(`- **Vehicle Days Supply:** ${report.metrics.latestDaysSupply.toFixed(1)} days`);
  }
  if (report.metrics.latestBatteryCostPerKwh !== undefined) {
    lines.push(`- **EV Battery Cost:** ${formatAutoMoney(report.metrics.latestBatteryCostPerKwh, report.metrics.latestBatteryCostCurrency ?? report.currency)}/kWh`);
  }
  if (report.metrics.latestBevMixPct !== undefined) {
    lines.push(`- **BEV / EV Mix:** ${fmtPct(report.metrics.latestBevMixPct)}`);
  }
  lines.push("");

  if (report.warnings.length > 0) {
    lines.push("## Warnings");
    for (const w of report.warnings) lines.push(`- ${mdCell(w)}`);
    lines.push("");
  }

  lines.push("## Audit Checks");
  lines.push("| ID | Period | Check | Expected | Actual | Cells | Status | Detail |");
  lines.push("| --- | --- | --- | --- | --- | --- | --- | --- |");
  const fmtVal = (v: number | string, u: AutoAuditCheck["unit"], ccy: string): string => {
    if (typeof v === "string") return mdCell(v);
    if (u === "CURRENCY") return formatAutoMoney(v, ccy);
    if (u === "PERCENT") return fmtPct(v);
    if (u === "UNITS") return v.toLocaleString("en-US", { maximumFractionDigits: 0 });
    if (u === "DAYS") return `${v.toFixed(1)}d`;
    if (u === "GWH") return `${v.toFixed(2)} GWh`;
    if (u === "PRICE_VEH") return `${formatAutoMoney(v, ccy)}/veh`;
    if (u === "PRICE_KWH") return `${formatAutoMoney(v, ccy)}/kWh`;
    return String(v);
  };
  for (const c of report.checks) {
    const cellsStr = c.refs.map((r) => `${r.sheet}!${r.address}`).join(", ") || "—";
    lines.push(
      `| ${mdCell(c.id)} | ${mdCell(c.period)} | ${mdCell(c.label)} | ${fmtVal(c.expected, c.unit, c.currency)} | ${fmtVal(c.actual, c.unit, c.currency)} | ${mdCell(cellsStr)} | ${c.status} | ${mdCell(c.detail)} |`,
    );
  }
  lines.push("");
  lines.push(`_Generated locally by Crossfoot v${CROSSFOOT_VERSION} (zero-upload deterministic audit)._`);
  return lines.join("\n");
}
