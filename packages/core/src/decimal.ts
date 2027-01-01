/**
 * Exact-Decimal BigInt Financial Parser & Sound Rounding-Interval Arithmetic Engine.
 *
 * Hardened against RT-09, RT-13, RT-14:
 *  - RT-09: Checks `/mm$/i` BEFORE `/[kmbt]$/i` (`$4.2MM` works!); passes `excelIsPercentFmt` into
 *           `classifyPdfVsExcel` (`600%` works & literal `5` isn't multiplied to `500%`!); `>6` decimal
 *           places return closed point interval `[v, v]` (never empty `[v, v)`!).
 *  - RT-13: `detectScaleBanner` supports `$MM`, `€k`, `€m`, `£k`, `£m` while rejecting prose sentences;
 *           `detectRowScaleOverride` never misfires on "Gross Margin Dollars", "Margin Loans", "Interest Rate Swap",
 *           "Growth Initiatives Expense", or "Churn Reserve".
 *  - RT-14: Non-degenerate interval proof formatting (never prints `[$2.36M, $2.36M)` or `[24.5%, 24.6%)`!);
 *           safe BigInt `deltaBps` clamping; sensible magnitude floor on `UNIT_SCALE_FLIP`.
 */

import {
  DECIMAL_SCALE,
  DECIMAL_SCALE_DIGITS,
  type NumberLocale,
  type ParsedFinancialNumber,
  type RoundingInterval,
  type RoundingMode,
  type TieOutClassification,
} from "./types.ts";

const SUPERSCRIPT_RE = /[¹²³⁴⁵⁶⁷⁸⁹⁰†‡§¶*]+$/;
const CURRENCY_TOKENS: Array<[RegExp, string]> = [
  [/USD/i, "USD"],
  [/EUR/i, "EUR"],
  [/GBP/i, "GBP"],
  [/CHF/i, "CHF"],
  [/CAD/i, "CAD"],
  [/AUD/i, "AUD"],
  [/\$/, "USD"],
  [/€/, "EUR"],
  [/£/, "GBP"],
  [/¥/, "JPY"],
];

export function pow10BigInt(exp: number): bigint {
  if (exp <= 0) return 1n;
  let r = 1n;
  for (let i = 0; i < exp; i++) r *= 10n;
  return r;
}

export function absBigInt(v: bigint): bigint {
  return v < 0n ? -v : v;
}

export function numberToMicro(val: number): bigint {
  if (!Number.isFinite(val)) return 0n;
  // Guard scientific notation emitted by Number.prototype.toFixed() when |val| >= 1e21!
  if (Math.abs(val) >= 1e20) {
    const neg = val < 0;
    const expStr = Math.abs(val).toExponential(15);
    const [mant = "0", expPart = "0"] = expStr.split("e");
    const [iPart = "0", fPart = ""] = mant.split(".");
    const digits = BigInt(iPart + fPart);
    const shift = Number.parseInt(expPart, 10) - fPart.length + DECIMAL_SCALE_DIGITS;
    const mag = shift >= 0 ? digits * pow10BigInt(shift) : digits / pow10BigInt(-shift);
    return neg ? -mag : mag;
  }
  const fixed = val.toFixed(DECIMAL_SCALE_DIGITS);
  const neg = fixed.startsWith("-");
  const clean = neg ? fixed.slice(1) : fixed;
  const [intPart, fracPart = ""] = clean.split(".");
  const padded = (fracPart + "000000").slice(0, DECIMAL_SCALE_DIGITS);
  const combined = BigInt(intPart || "0") * DECIMAL_SCALE + BigInt(padded);
  return neg ? -combined : combined;
}

export function formatMicroMoney(
  micro: bigint,
  opts?: { currencySymbol?: string; decimals?: number; compact?: boolean; isPercent?: boolean },
): string {
  const neg = micro < 0n;
  const abs = neg ? -micro : micro;

  if (opts?.isPercent) {
    const dec = opts.decimals ?? 1;
    const scaled = roundMicroToDecimals(abs, dec);
    return `${neg ? "-" : ""}${formatFixedBigInt(scaled, dec)}%`;
  }

  const sym = opts?.currencySymbol ?? "$";
  if (opts?.compact) {
    const dec = opts.decimals ?? 2;
    if (abs >= 1_000_000_000n * DECIMAL_SCALE) {
      const scaled = roundMicroToDecimals(abs / 1_000_000_000n, dec);
      return `${neg ? "-" : ""}${sym}${formatFixedBigInt(scaled, dec)}B`;
    }
    if (abs >= 1_000_000n * DECIMAL_SCALE) {
      const scaled = roundMicroToDecimals(abs / 1_000_000n, dec);
      return `${neg ? "-" : ""}${sym}${formatFixedBigInt(scaled, dec)}M`;
    }
    if (abs >= 10_000n * DECIMAL_SCALE) {
      const kDec = opts.decimals ?? 1;
      const scaled = roundMicroToDecimals(abs / 1_000n, kDec);
      return `${neg ? "-" : ""}${sym}${formatFixedBigInt(scaled, kDec)}K`;
    }
  }

  const dec = opts?.decimals ?? (abs % DECIMAL_SCALE === 0n ? 0 : 2);
  const scaled = roundMicroToDecimals(abs, dec);
  const str = formatFixedBigInt(scaled, dec);
  return neg ? `(${sym}${str})` : `${sym}${str}`;
}

function roundMicroToDecimals(absMicro: bigint, decimals: number): bigint {
  const drop = Math.max(0, DECIMAL_SCALE_DIGITS - decimals);
  if (drop === 0) return absMicro;
  const div = pow10BigInt(drop);
  return (absMicro + div / 2n) / div;
}

function formatFixedBigInt(scaledInt: bigint, decimals: number): string {
  if (decimals <= 0) {
    return addCommas(scaledInt.toString());
  }
  const s = scaledInt.toString().padStart(decimals + 1, "0");
  const intPart = addCommas(s.slice(0, -decimals));
  const fracPart = s.slice(-decimals);
  return `${intPart}.${fracPart}`;
}

function addCommas(digits: string): string {
  let out = "";
  let count = 0;
  for (let i = digits.length - 1; i >= 0; i--) {
    if (count > 0 && count % 3 === 0) out = "," + out;
    out = digits[i]! + out;
    count++;
  }
  return out;
}

/**
 * Sound Rounding-Interval Constructor (RT-09 hardened: `unitStepMicro <= 1n` -> closed point `[v, v]`, never empty!).
 */
export function intervalForDisplayedValue(
  valueMicro: bigint,
  unitStepMicro: bigint,
  mode: RoundingMode = "half-away-from-zero",
): RoundingInterval {
  if (unitStepMicro <= 1n) {
    return { lo: valueMicro, hi: valueMicro, loInclusive: true, hiInclusive: true };
  }
  const half = unitStepMicro / 2n;

  switch (mode) {
    case "half-away-from-zero": {
      if (valueMicro > 0n) {
        return { lo: valueMicro - half, hi: valueMicro + half, loInclusive: true, hiInclusive: false };
      }
      if (valueMicro < 0n) {
        return { lo: valueMicro - half, hi: valueMicro + half, loInclusive: false, hiInclusive: true };
      }
      return { lo: -half, hi: half, loInclusive: false, hiInclusive: false };
    }
    case "half-up": {
      return { lo: valueMicro - half, hi: valueMicro + half, loInclusive: true, hiInclusive: false };
    }
    case "half-to-even": {
      const units = valueMicro / unitStepMicro;
      const isEven = units % 2n === 0n;
      return {
        lo: valueMicro - half,
        hi: valueMicro + half,
        loInclusive: isEven,
        hiInclusive: isEven,
      };
    }
    case "truncate": {
      if (valueMicro > 0n) {
        return { lo: valueMicro, hi: valueMicro + unitStepMicro, loInclusive: true, hiInclusive: false };
      }
      if (valueMicro < 0n) {
        return { lo: valueMicro - unitStepMicro, hi: valueMicro, loInclusive: false, hiInclusive: true };
      }
      return { lo: -unitStepMicro, hi: unitStepMicro, loInclusive: false, hiInclusive: false };
    }
  }
}

export function roundMicroWithMode(
  exactMicro: bigint,
  unitStepMicro: bigint,
  mode: RoundingMode,
): bigint {
  if (unitStepMicro <= 0n) return exactMicro;
  const q = exactMicro / unitStepMicro;
  const r = exactMicro % unitStepMicro;
  if (r === 0n) return exactMicro;

  const half = unitStepMicro / 2n;
  const absR = r < 0n ? -r : r;

  switch (mode) {
    case "truncate":
      return q * unitStepMicro;
    case "half-away-from-zero":
      if (absR >= half) {
        return (exactMicro > 0n ? q + 1n : q - 1n) * unitStepMicro;
      }
      return q * unitStepMicro;
    case "half-up":
      if (exactMicro >= 0n) {
        return (absR >= half ? q + 1n : q) * unitStepMicro;
      }
      return (absR > half ? q - 1n : q) * unitStepMicro;
    case "half-to-even":
      if (absR > half) {
        return (exactMicro > 0n ? q + 1n : q - 1n) * unitStepMicro;
      }
      if (absR < half) {
        return q * unitStepMicro;
      }
      if (q % 2n === 0n) return q * unitStepMicro;
      return (exactMicro > 0n ? q + 1n : q - 1n) * unitStepMicro;
  }
}

export function addIntervals(a: RoundingInterval, b: RoundingInterval): RoundingInterval {
  return {
    lo: a.lo + b.lo,
    hi: a.hi + b.hi,
    loInclusive: a.loInclusive && b.loInclusive,
    hiInclusive: a.hiInclusive && b.hiInclusive,
  };
}

export function subIntervals(a: RoundingInterval, b: RoundingInterval): RoundingInterval {
  return {
    lo: a.lo - b.hi,
    hi: a.hi - b.lo,
    loInclusive: a.loInclusive && b.hiInclusive,
    hiInclusive: a.hiInclusive && b.loInclusive,
  };
}

export function negateInterval(a: RoundingInterval): RoundingInterval {
  return {
    lo: -a.hi,
    hi: -a.lo,
    loInclusive: a.hiInclusive,
    hiInclusive: a.loInclusive,
  };
}

export function scaleInterval(a: RoundingInterval, factor: bigint): RoundingInterval {
  if (factor >= 0n) {
    return {
      lo: a.lo * factor,
      hi: a.hi * factor,
      loInclusive: a.loInclusive,
      hiInclusive: a.hiInclusive,
    };
  }
  return {
    lo: a.hi * factor,
    hi: a.lo * factor,
    loInclusive: a.hiInclusive,
    hiInclusive: a.loInclusive,
  };
}

export function intervalContains(iv: RoundingInterval, x: bigint): boolean {
  const geLo = iv.loInclusive ? x >= iv.lo : x > iv.lo;
  const leHi = iv.hiInclusive ? x <= iv.hi : x < iv.hi;
  return geLo && leHi;
}

export function intervalsIntersect(a: RoundingInterval, b: RoundingInterval): boolean {
  let maxLo: bigint;
  let maxLoInc: boolean;
  if (a.lo > b.lo) {
    maxLo = a.lo;
    maxLoInc = a.loInclusive;
  } else if (b.lo > a.lo) {
    maxLo = b.lo;
    maxLoInc = b.loInclusive;
  } else {
    maxLo = a.lo;
    maxLoInc = a.loInclusive && b.loInclusive;
  }

  let minHi: bigint;
  let minHiInc: boolean;
  if (a.hi < b.hi) {
    minHi = a.hi;
    minHiInc = a.hiInclusive;
  } else if (b.hi < a.hi) {
    minHi = b.hi;
    minHiInc = b.hiInclusive;
  } else {
    minHi = a.hi;
    minHiInc = a.hiInclusive && b.hiInclusive;
  }

  if (maxLo < minHi) return true;
  if (maxLo === minHi) return maxLoInc && minHiInc;
  return false;
}

export function intervalGap(a: RoundingInterval, b: RoundingInterval): bigint {
  if (intervalsIntersect(a, b)) return 0n;
  if (a.hi <= b.lo) return b.lo - a.hi;
  if (b.hi <= a.lo) return a.lo - b.hi;
  return 0n;
}

export function pointDistanceToInterval(iv: RoundingInterval, x: bigint): bigint {
  if (intervalContains(iv, x)) return 0n;
  if (x <= iv.lo) return iv.lo - x;
  return x - iv.hi;
}

export function detectTokenLocale(numStr: string, preferred: NumberLocale = "AUTO"): "US" | "EU" {
  if (preferred === "US" || preferred === "EU") return preferred;
  const hasComma = numStr.includes(",");
  const hasDot = numStr.includes(".");
  if (hasComma && hasDot) {
    return numStr.lastIndexOf(",") > numStr.lastIndexOf(".") ? "EU" : "US";
  }
  if (hasComma && !hasDot) {
    const parts = numStr.split(",");
    if (parts.length === 2 && parts[1]!.length !== 3) return "EU";
    return "US";
  }
  if (hasDot && !hasComma) {
    const parts = numStr.split(".");
    if (parts.length > 2) return "EU";
    return "US";
  }
  return "US";
}

/**
 * Detect table-level scale banner from heading text (RT-13 hardened!).
 * Supports `$ in MM`, `in €k`, `in €m`, `in £k`, `in thousands`, `in millions`, `in billions`,
 * while rejecting long prose sentences like "Customer retention in millions of API calls".
 */
export function detectScaleBanner(text: string): bigint {
  const trimmed = text.trim();
  if (!trimmed || trimmed.length > 96) return 1n;
  const lower = trimmed.toLowerCase();
  // Reject non-monetary prose counts ("millions of API calls", "thousands of users")
  if (/\b(?:thousands?|millions?|billions?)\s+of\b/.test(lower)) return 1n;

  if (/\(\s*(?:(?:us|ca|au|hk|s|c|a)?[$€£¥₹]|usd|eur|gbp|cad|aud|chf|cny|inr|sgd|hkd)?\s*(?:in\s+)?billions?\s*\)|\b(?:(?:us|ca|au|hk|s|c|a)?[$€£¥₹]|usd|eur|gbp|cad|aud|chf|cny|inr|sgd|hkd)?\s*in\s+billions?\b|\(\s*(?:(?:us|ca|au|hk|s|c|a)?[$€£¥₹]|usd|eur|gbp|cad|aud|chf|cny|inr|sgd|hkd)\s*bn?\s*\)|\bin\s+(?:[$€£¥₹]|usd|eur|gbp|cad|aud|chf)\s*bn?\b/i.test(lower)) {
    return 1_000_000_000n;
  }
  if (/\(\s*(?:(?:us|ca|au|hk|s|c|a)?[$€£¥₹]|usd|eur|gbp|cad|aud|chf|cny|inr|sgd|hkd)?\s*(?:in\s+)?(?:millions?|mm)\s*\)|\b(?:(?:us|ca|au|hk|s|c|a)?[$€£¥₹]|usd|eur|gbp|cad|aud|chf|cny|inr|sgd|hkd)?\s*in\s+(?:millions?|mm)\b|\(\s*(?:in\s+)?(?:(?:us|ca|au|hk|s|c|a)?[$€£¥₹]|usd|eur|gbp|cad|aud|chf|cny|inr|sgd|hkd)\s*mm?\s*\)|\bin\s+(?:[$€£¥₹]|usd|eur|gbp|cad|aud|chf)\s*mm?\b/i.test(lower)) {
    return 1_000_000n;
  }
  if (/\(\s*(?:(?:us|ca|au|hk|s|c|a)?[$€£¥₹]|usd|eur|gbp|cad|aud|chf|cny|inr|sgd|hkd)?\s*(?:in\s+)?(?:thousands?|'?000'?s?)\s*\)|\b(?:(?:us|ca|au|hk|s|c|a)?[$€£¥₹]|usd|eur|gbp|cad|aud|chf|cny|inr|sgd|hkd)?\s*in\s+(?:thousands?|'?000'?s?)\b|\(\s*(?:in\s+)?(?:(?:us|ca|au|hk|s|c|a)?[$€£¥₹]|usd|eur|gbp|cad|aud|chf|cny|inr|sgd|hkd)\s*(?:k|'?000'?s?)\s*\)|\bin\s+(?:[$€£¥₹]|usd|eur|gbp|cad|aud|chf)\s*(?:k|'?000'?s?)\b|(?:[$€£¥₹]|usd|eur|gbp|cad|aud|chf)\s*'000\b/i.test(lower)) {
    return 1_000n;
  }
  return 1n;
}

/**
 * Detect mid-table row-level unit override (RT-13 & RT2-14 hardened!).
 * Checks explicit ratio/margin/retention/per-share metrics BEFORE dollar-noun exclusions
 * (so "Net Revenue Retention" & "Operating Income Margin" stay unscaled at 1n!) while
 * never stripping banner scale from dollar lines ("Gross Margin Dollars", "Margin Loans", etc.).
 */
export function detectRowScaleOverride(rowLabel: string): bigint | undefined {
  const lower = rowLabel.toLowerCase().trim();
  // RT168-15: Per-loan unit costs (e.g. "Cost-to-Service per Loan ($)", "Direct Servicing Cost ($/loan)") stay unscaled at 1n under $M banners!
  if (
    (/(?:per\s+loan\b|\/\s*loan\b)/i.test(lower)) &&
    !/\b(?:in\s+(?:millions?|thousands?|billions?)|total\s+(?:cost|expense|revenue)|reimbursement|subsidy|amortization|overhead|margin)\b|\(\s*(?:(?:us|ca|au|hk|s|c|a)?[$€£¥₹]|usd|eur|gbp|cad|aud|chf|jpy)\s*(?:mm?|bn?|k|millions?|thousands?|billions?)\s*\)/i.test(lower)
  ) {
    return 1n;
  }
  // RT178-06: WSPM rows explicitly denominated in thousands ("Wafer Capacity (k WSPM)", "Wafer Starts per Month (000s)") scale by 1,000n under $M banners!
  if (/^(?:(?:total\s+|installed\s+|design\s+|nameplate\s+)?wafer(?:[\s-]+start)?\s+capacity|wafer\s+starts?\s+per\s+month|(?:total\s+|installed\s+)?wspm)\s*\(\s*(?:k|000s?|thousands?)(?:\s+wspm)?\s*\)$/i.test(lower)) {
    return 1_000n;
  }
  // RT188-01: FTTH passings/subscribers/additions/disconnects explicitly denominated in thousands scale by 1,000n (not $M banner 1,000,000n)!
  if (/^(?:(?:(?:beginning|opening|prior|new|added|ending|total|active|securitized)\s+){0,2}(?:fib(?:er|re)\s+)?(?:passings?|homes?\s+passed|premises?\s+passed)|(?:(?:beginning|opening|prior|ending|total|active|securitized)\s+){0,2}(?:(?:fib(?:er|re)|broadband)\s+)?subscribers?|gross\s+(?:(?:fib(?:er|re)|broadband)\s+)?(?:subscriber\s+)?add(?:ition)?s?|churn\s+disconnects?)\s*\(\s*(?:k|000s?|thousands?)\s*\)$/i.test(lower)) {
    return 1_000n;
  }
  // RT172-04 + RT173-04 + v18.7.0: Anchored Life-Settlement, ECA & Sports-Stadium dimensionless ratios, durations & bps
  if (
    /^(?:(?:weighted[\s-]+(?:average|avg\.?)|wa|average)\s+)?(?:life\s+expectancy|le)(?:\s*\(\s*(?:years?|yrs?|months?|mos?)\s*\))?$|^(?:(?:weighted[\s-]+(?:average|avg\.?)|wa|average)\s+)?insured\s+age(?:\s*\(\s*(?:years?|yrs?)\s*\))?$|^a\/e\s*(?:mortality\s+)?ratio(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%))?$|^actual[\s-]+to[\s-]+expected(?:\s+mortality)?(?:\s+ratio)?(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%))?$|^(?:fv\s*(?:\/|to)\s*face|fair\s+value\s*(?:\/|to)\s*face)(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%))?$|^(?:premium\s*(?:\/|to)\s*face|coi\s+(?:ratio|rate|drag))(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%))?$|^(?:premium\s+reserve\s+|liquidity\s+|reserve\s+)?runway(?:\s*\(\s*(?:months?|mos?|years?|yrs?)\s*\))?$|^(?:facility|credit\s+facility|portfolio|fund|stadium|arena|franchise)\s+ltv(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%))?$|^(?:eca|oecd)\s+cover(?:age)?(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%|ratio))?$|^(?:buyer\s+|cash\s+)?down\s+payment\s*(?:\(\s*(?:%|pct|percent)\s*\)|%|ratio)$|^(?:cirr(?:\s+base)?|oecd\s+cirr)\s+rate(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%))?$|^(?:commercial|lender)\s+margin(?:\s*(?:\(\s*(?:%|pct|percent|bps)\s*\)|%|bps))?$|^annualized\s+eca\s+(?:guarantee\s+|exposure\s+)?(?:premium|fee)(?:\s+rate)?(?:\s*(?:\(\s*(?:%|pct|percent|bps)\s*\)|%|bps))?$|^eca\s+(?:guarantee\s+|exposure\s+)?(?:premium|fee)(?:\s+rate(?:\s*(?:\(\s*(?:%|pct|percent|bps)\s*\)|%|bps))?|\s*(?:\(\s*(?:%|pct|percent|bps)\s*\)|%|bps))$|^all[\s-]+in\s+(?:funding\s+|interest\s+|debt\s+)?(?:rate(?:\s*(?:\(\s*(?:%|pct|percent|bps)\s*\)|%|bps))?|cost\s*(?:\(\s*(?:%|pct|percent|bps)\s*\)|%|bps))$|^(?:adscr|llcr|(?:stadium(?:\s+bond)?|arena(?:\s+bond)?|franchise)\s+dscr)(?:\s*\(\s*x\s*\)|\s*x)?$|^(?:(?:stadium|arena|franchise)\s+)?debt\s*(?:\/|to)\s*ebitda(?:\s*(?:\(\s*x\s*\)|x))?$|^dsra\s+(?:coverage|runway|months?)(?:\s*\(\s*(?:months?|mos?)\s*\))?$|^debt\s+service\s+reserve\s+(?:coverage|months?)(?:\s*\(\s*(?:months?|mos?)\s*\))?$|^political[\s-]+risk\s+cover(?:age)?(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%))?$|^(?:sovereign|guarantor)\s+(?:5y\s+)?cds(?:\s*\(\s*bps\s*\))?$|^(?:(?:oecd\s+)?repayment|door[\s-]+to[\s-]+door|facility)\s+tenor(?:\s*\(\s*(?:years?|yrs?|months?|mos?)\s*\))?$|^(?:broadcast(?:ing)?(?:\s+rights?)?|media[\s-]+rights?)\s+(?:revenue\s+)?(?:share|mix)(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%))?$|^(?:player\s+)?payroll(?:[\s-]+(?:to|\/)[\s-]+|\s*(?:%|pct|percent)\s+of\s+)(?:total\s+)?rev(?:enue)?(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%|ratio))?$|^(?:(?:stadium|arena)\s+)?(?:attendance(?:\s*\/\s*suite\s+occupancy)?|suite\s+occupancy)(?:\s+(?:rate|ratio))?(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%))?$|^(?:(?:remaining\s+|wa\s+|weighted[\s-]+avg\.?\s+)?(?:broadcast|media)[\s-]+(?:rights?\s+)?(?:(?:remaining\s+)?(?:contract\s+)?|contract\s+remaining\s+)(?:term|tenor))(?:\s*\(\s*(?:years?|yrs?|months?|mos?)\s*\))?$|^(?:power\s+usage\s+effectiveness(?:\s*\(\s*pue\s*\))?|campus\s+pue|design\s+pue|average\s+pue|pue)(?:\s*(?:ratio|\(\s*x\s*\)|x))?$|^(?:power\s+density|rack\s+density|average\s+kw\s*\/\s*rack)(?:\s*\(\s*kw\s*\/\s*rack\s*\))?$|^(?:contracted\s+(?:it\s+)?(?:power|capacity|load|mw)|critical\s+it\s+(?:load|capacity)|leased\s+(?:it\s+)?(?:capacity|mw)|nuclear\s+ppa\s+capacity)(?:\s*\(\s*mw\s*\))?$|^(?:ppa\s+strike(?:\s+price)?|nuclear\s+ppa\s+(?:strike|price|rate)|contracted\s+power\s+price|wholesale\s+(?:power\s+)?lmp|market\s+lmp|grid\s+lmp|hub\s+lmp|forward\s+lmp|ppa\s+(?:hedge\s+)?spread)(?:\s*\(\s*[$€£¥]?\s*\/\s*mwh\s*\))?$|^take[\s-]+or[\s-]+pay(?:\s+(?:floor|commitment|minimum|share|ratio))?(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%))?$|^(?:(?:abs|data[\s-]+center|campus|lease[\s-]+abs)\s+dscr)(?:\s*\(\s*x\s*\)|\s*x)?$|^(?:(?:abs(?:\s+(?:notes?|bonds?))?|data[\s-]+center|campus|securitization|lease[\s-]+abs)\s+)?ltv(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%|pct|percent))?$|^(?:(?:weighted[\s-]+(?:average|avg\.?)|wa|average)\s+(?:remaining\s+)?(?:lease|ppa|colocation|power\s+ppa)\s+(?:term|tenor)|(?:lease|ppa)\s+remaining\s+(?:term|tenor)|walt)(?:\s*\(\s*(?:years?|yrs?|months?|mos?)\s*\))?$|^(?:investment[\s-]+grade|ig)\s+(?:hyperscaler|tenant|lessee|credit|counterparty)(?:\s+(?:share|mix|concentration|exposure|revenue\s+share))?(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%))?$|^(?:(?:cv\s+)?purchase\s+discount(?:\s+to\s+nav)?|discount\s+to\s+(?:reference\s+)?nav)(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%))?$|^gp\s+(?:carry\s+)?rollover\s*(?:\(\s*(?:%|pct|percent)\s*\)|%|pct|percent|ratio|share)$|^(?:lp\s+liquidity\s+election|selling\s+lp\s+(?:share|election)|(?:lp\s+)?status[\s-]+quo\s+roll(?:over)?\s*(?:\(\s*(?:%|pct|percent)\s*\)|%|share|election|ratio))(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%))?$|^(?:nav[\s-]+(?:loan|facility)|cv)\s+ltv(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%))?$|^(?:nav[\s-]+(?:loan|facility)\s+(?:interest\s+|cash[\s-]+flow\s+)?coverage|nav\s+icr)(?:\s*(?:\(\s*x\s*\)|x|ratio))?$|^(?:preferred\s+return\s+hurdle|lp\s+hurdle(?:\s+rate)?|cv\s+carry(?:\s+rate(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%))?|\s*(?:\(\s*(?:%|pct|percent)\s*\)|%))|carried\s+interest\s+rate)(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%))?$|^(?:(?:pfmi\s+)?cover[\s-]*2\s+(?:stress\s+)?(?:coverage|ratio|adequacy)|(?:qlr|liquidity)\s+cover[\s-]*2(?:\s+(?:coverage|ratio))?|qualifying\s+liquid\s+resources?\s+cover(?:age)?(?:\s+ratio)?)(?:\s*(?:\(\s*(?:%|pct|percent|bps)\s*\)|%|bps))?$|^(?:sitg|skin[\s-]+in[\s-]+the[\s-]+game)(?:\s*\(\s*sitg\s*\))?\s*(?:(?:to|\/)\s*(?:min(?:imum)?\s+)?(?:reg(?:ulatory)?\s+)?capital|ratio|\(\s*(?:%|pct|percent|bps)\s*\)|%|pct|percent|bps)$|^(?:(?:initial\s+margin|im)\s+(?:confidence(?:\s+level)?|backtest(?:ing)?(?:\s+coverage)?|coverage\s+rate)|margin\s+backtest\s+coverage)(?:\s*(?:\(\s*(?:%|pct|percent|bps)\s*\)|%|bps))?$|^(?:(?:anti[\s-]+procyclicality|apc)\s+(?:margin\s+)?buffer|procyclicality\s+buffer)(?:\s*(?:\(\s*(?:%|pct|percent|bps)\s*\)|%|bps))?$|^(?:(?:public\s+|chips\s+)?subsidy\s+(?:ratio|share|(?:coverage|support|stack)\s*(?:\(\s*(?:%|pct|percent|bps)\s*\)|%|bps|ratio|share))|incentive\s+stack\s*(?:ratio|share|\(\s*(?:%|pct|percent|bps)\s*\)|%))(?:\s*(?:\(\s*(?:%|pct|percent|bps)\s*\)|%|bps))?$|^(?:(?:euv|tool|equipment)\s+(?:capex\s+)?(?:share|intensity|mix|ratio)|lithography\s+capex\s+share)(?:\s*(?:\(\s*(?:%|pct|percent|bps)\s*\)|%|bps))?$|^(?:(?:wafer[\s-]+)?fab\s+utilization|foundry\s+utilization)(?:\s+rate)?(?:\s*(?:\(\s*(?:%|pct|percent|bps)\s*\)|%|bps))?$|^(?:(?:leading[\s-]+edge\s+)?(?:die|wafer)\s+yield|fab\s+yield|mature\s+yield)(?:\s+rate)?(?:\s*(?:\(\s*(?:%|pct|percent|bps)\s*\)|%|bps))?$|^(?:(?:customer\s+|wafer\s+)?(?:take[\s-]+or[\s-]+pay\s+)?offtake\s+(?:coverage|share|ratio))(?:\s*(?:\(\s*(?:%|pct|percent|bps)\s*\)|%|bps))?$|^(?:(?:fab|foundry)\s+dscr)(?:\s*(?:\(\s*x\s*\)|x|ratio))?$|^(?:(?:total\s+|installed\s+|design\s+|nameplate\s+)?wafer(?:[\s-]+start)?\s+capacity|wafer\s+starts?\s+per\s+month|(?:total\s+|installed\s+)?wspm)(?:\s*\(\s*wspm\s*\))?$|^(?:round[\s-]+trip\s+efficiency|bess\s+rte|\brte\b)(?:\s*(?:\(\s*(?:%|pct|percent|bps)\s*\)|%|bps))?$|^(?:(?:annual\s+)?(?:cell|battery)\s+degradation|degradation\s+rate)(?:\s*(?:\(\s*(?:%|pct|percent|bps)(?:\s*\/\s*yr)?\s*\)|%(?:\s*\/\s*yr)?|bps))?$|^(?:(?:battery\s+)?augmentation\s+reserve\s+(?:coverage|ratio|funded\s*(?:\(\s*(?:%|pct|percent|bps)\s*\)|%|ratio))|augmentation\s+coverage)(?:\s*(?:\(\s*(?:%|pct|percent|bps)\s*\)|%|bps))?$|^(?:contracted\s+(?:tolling|capacity|revenue)\s+(?:share|mix|ratio|coverage)|tolling\s+(?:revenue\s+)?(?:share|mix|ratio))(?:\s*(?:\(\s*(?:%|pct|percent|bps)\s*\)|%|bps))?$|^(?:(?:§?\s*48e\s+|standalone\s+)?itc\s+(?:rate|share|ratio)|itc\s*(?:\(\s*%\s*\)|%))(?:\s*(?:\(\s*(?:%|pct|percent|bps)\s*\)|%|bps))?$|^(?:(?:bess\s+)?installed\s+(?:bess\s+)?cost|bess\s+capex\s+per\s+kwh|capex\s*\/\s*kwh|cost\s*\/\s*kwh)(?:\s*\(\s*(?:[$€£¥]|usd|eur|gbp)?\s*\/\s*kwh\s*\))?$|^(?:storage\s+duration|battery\s+duration|discharge\s+duration|bess\s+duration)(?:\s*\(\s*(?:hours?|hrs?)\s*\))?$|^(?:(?:total\s+|installed\s+|nameplate\s+)?(?:energy|storage|battery)\s+capacity|total\s+mwh|bess\s+mwh)(?:\s*\(\s*mwh\s*\))?$|^(?:(?:total\s+|installed\s+|nameplate\s+)?power\s+capacity|inverter\s+capacity|bess\s+power|total\s+mw)(?:\s*\(\s*mw\s*\))?$|^(?:(?:bess|storage|battery|contracted)\s+dscr)(?:\s*(?:\(\s*x\s*\)|x|ratio))?$|^(?:tenancy\s+ratio|colocation\s+ratio|tenants?\s+per\s+(?:tower|site)|leases?\s+per\s+(?:tower|site))(?:\s*(?:\(\s*x\s*\)|x))?$|^(?:total\s+)?(?:(?:macro\s+)?tower\s+sites?|telecom\s+towers?|tower\s+count|site\s+count|tenant\s+leases?|active\s+leases?|owned\s*(?:&|and)\s*easement\s+sites?|fee[\s-]*owned\s+sites?)$|^(?:tcf\s+margin|tower\s+cash\s+flow\s+margin)(?:\s*(?:\(\s*(?:%|pct|percent|bps)\s*\)|%|bps))?$|^(?:(?:anchor[\s-]*carrier\s+)?mla\s+(?:walt|remaining\s+(?:term|tenor)))(?:\s*\(\s*(?:years?|yrs?|months?|mos?)\s*\))?$|^(?:(?:contractual|annual)\s+)?(?:rent\s+|lease\s+)?escalator(?:\s+rate)?(?:\s*(?:\(\s*(?:%|pct|percent|bps)(?:\s*\/\s*yr)?\s*\)|%(?:\s*\/\s*yr)?|bps))?$|^(?:ground[\s-]*(?:lease\s+)?control|fee[\s-]*owned(?:\s*(?:&|and|\+|\/)\s*easement)?\s*(?:land\s*)?(?:share|control)|land\s+control\s*(?:share|ratio))(?:\s*(?:\(\s*(?:%|pct|percent|bps)\s*\)|%|bps))?$|^(?:maintenance|sustaining)\s+capex\s*(?:intensity|ratio)(?:\s*(?:\(\s*(?:%|pct|percent|bps)\s*\)|%|bps))?$|^(?:(?:tower|digital[\s-]*infra|securitization|wbs)?\s*abs\s+dscr|tower\s+dscr|tcf\s+dscr)(?:\s*(?:\(\s*x\s*\)|x|ratio))?$|^(?:(?:tower|digital[\s-]*infra|securitization|wbs)?\s*abs\s+ltv|tower\s+ltv)(?:\s*(?:\(\s*(?:%|pct|percent|bps)\s*\)|%|bps))?$|^(?:electrolyzer\s+(?:nameplate\s+|installed\s+)?capacity|electrolysis\s+capacity)(?:\s*\(\s*(?:mw|gw|kw)\s*\))?$|^(?:(?:electrolyzer|plant)\s+)?capacity\s+factor(?:\s*(?:\(\s*(?:%|pct|percent|bps)\s*\)|%|bps))?$|^(?:specific\s+energy(?:\s+consumption)?|electrolyzer\s+sec)(?:\s*\(\s*kwh\s*\/\s*kg(?:\s+h2)?\s*\))?$|^(?:annual\s+)?(?:(?:green\s+|blue\s+|clean\s+)?(?:hydrogen|h2)\s+(?:production|output)|(?:co2|carbon)\s+(?:captured|sequestered))(?:\s*\(\s*(?:mt(?:\/yr)?|kt(?:\/yr|pa)?|mtpa|mmt|kg(?:\/yr)?)\s*\))?$|^(?:lifecycle\s+)?(?:carbon|ghg)\s+intensity(?:\s*\(\s*kg\s+co2e?\s*\/\s*kg(?:\s+h2)?\s*\))?$|^(?:§?\s*45v\s+(?:ptc\s+)?(?:credit\s+)?rate|lcoh|levelized\s+cost\s+of\s+hydrogen|(?:realized\s+|contracted\s+|blended\s+)?(?:h2|hydrogen)\s+offtake\s+price)(?:\s*\(\s*(?:[$€£¥]|usd|eur|gbp|cad|aud|chf|jpy|sgd|nzd)?\s*\/\s*kg\s*\))?$|^(?:§?\s*45q\s+(?:credit\s+)?rate)(?:\s*\(\s*(?:[$€£¥]|usd|eur|gbp|cad|aud|chf|jpy|sgd|nzd)?\s*\/\s*(?:mt|t|tonne?s?)\s*\))?$|^(?:contracted\s+(?:take[\s-]*or[\s-]*pay\s+)?offtake\s+(?:share|coverage)|offtake\s+(?:contract\s+)?walt)(?:\s*(?:\(\s*(?:%|pct|percent|years?|yrs?|months?|mos?)\s*\)|%))?$|^(?:(?:h2|hydrogen|ammonia|ccs|project)\s+dscr)(?:\s*(?:\(\s*x\s*\)|x|ratio))?$|^(?:total\s+)?(?:(?:jet\s+)?engines?|engine\s+count|pool\s+(?:asset\s+count|engines?|units?)|number\s+of\s+pool\s+assets|p2f\s+freighters?|fleet\s+count)$|^(?:(?:weighted[\s-]+(?:average|avg\.?)|wa|average)\s+)?(?:engine|fleet|pool|freighter)\s+age(?:\s*\(\s*(?:years?|yrs?|months?|mos?)\s*\))?$|^(?:(?:monthly\s+|weighted[\s-]+(?:average|avg\.?)\s+)?lease\s+rate\s+factor|\blrf\b)(?:\s*(?:\(\s*(?:%|pct|percent|bps)(?:\s*\/\s*mo)?\s*\)|%(?:\s*\/\s*mo)?|bps))?$|^(?:(?:physical\s+|engine\s+|fleet\s+|pool\s+)?utilization(?:\s+rate)?|on[\s-]*lease\s+(?:rate|utilization|share))(?:\s*(?:\(\s*(?:%|pct|percent|bps)\s*\)|%|bps))?$|^(?:green[\s-]*time(?:\s+remaining)?|llp\s+(?:life\s+)?remaining|remaining\s+(?:green[\s-]*time|llp\s+life))(?:\s*(?:\(\s*(?:%|pct|percent|bps)\s*\)|%|bps))?$|^(?:(?:engine\s+|aviation\s+|pool\s+)?abs\s+(?:dscr|ltv)|pool\s+dscr)(?:\s*(?:\(\s*(?:x|%|pct|percent|bps)\s*\)|x|%|bps))?$|^(?:(?:mill\s+|ore\s+|average\s+|feed\s+)?head\s+grade|(?:lithium|li2o|copper|cu|nickel|ni|cobalt|co|treo|ndpr)\s+(?:head\s+)?grade|ore\s+grade)(?:\s*(?:\(\s*(?:%|pct|percent|bps)\s*\)|%|bps))?$|^(?:(?:metallurgical|mill|plant|hydromet|lithium|copper|metal|concentrator|extraction)\s+recovery(?:\s+rate)?|recovery\s+rate)(?:\s*(?:\(\s*(?:%|pct|percent|bps)\s*\)|%|bps))?$|^(?:all[\s-]*in\s+sustaining\s+cost(?:\s*\(\s*aisc\s*\))?|\baisc\b)(?:\s*\(\s*(?:[$€£¥]|usd|eur|gbp|cad|aud)?\s*\/\s*(?:t|mt|tonne|ton|lce|lb|kg|oz)\s*\))?$|^(?:(?:realized|contracted|blended)\s+(?:offtake\s+|lithium\s+|lce\s+|copper\s+)?price|(?:net\s+)?unit\s+margin)(?:\s*\(\s*(?:[$€£¥]|usd|eur|gbp|cad|aud)?\s*\/\s*(?:t|mt|tonne|ton|lce|lb|kg|oz)\s*\))?$|^(?:(?:stream(?:ing)?\s*(?:&|and|\+|\/)\s*royalty|royalty\s*(?:&|and|\+|\/)\s*stream(?:ing)?|nsr\s+royalty)\s+(?:burden|encumbrance|share|rate)|(?:metal\s+)?stream(?:ing)?\s+share)(?:\s*(?:\(\s*(?:%|pct|percent|bps)\s*\)|%|bps))?$|^(?:(?:proven\s*(?:&|and)\s*probable\s+)?reserve\s+life(?:\s*\(\s*lom\s*\))?|life[\s-]*of[\s-]*mine|\blom\b|mine\s+life)(?:\s*\(\s*(?:years?|yrs?|months?|mos?)\s*\))?$|^(?:(?:project|minerals?|mining|refinery|lng|terminal)\s+(?:dscr|llcr)|loan[\s-]*life\s+coverage(?:\s+ratio)?)(?:\s*(?:\(\s*x\s*\)|x))?$|^(?:(?:liquefaction\s+)?trains?|train\s+count|number\s+of\s+trains?)$|^(?:(?:nameplate|installed|design|base)\s+(?:liquefaction|lng|regasification|terminal)\s+capacity|(?:annual\s+)?lng\s+(?:export|production|output)(?:\s+volume)?|contracted\s+(?:long[\s-]*term\s+)?spa\s+(?:volume|capacity|mtpa))(?:\s*\(\s*(?:mtpa|ktpa|tpa|bcfd|bcf\/d)\s*\))?$|^(?:(?:plant|train|liquefaction|terminal|fsru)\s+(?:availability|utilization)(?:\s+rate)?|availability\s+factor)(?:\s*(?:\(\s*(?:%|pct|percent|bps)\s*\)|%|bps))?$|^(?:unit\s+(?:liquefaction\s+)?capex|capex\s*(?:per|\/)\s*tpa)(?:\s*\(\s*(?:[$€£¥₹₩]|usd|eur|gbp|cad|aud|nzd|chf|jpy|krw|cny|inr|sgd|hkd|brl|mxn|sek|nok|dkk|zar|twd|pln|aed|sar)?\s*\/\s*tpa\s*\))?$|^(?:fixed\s+liquefaction\s+(?:fee|toll)|liquefaction\s+(?:tolling\s+)?fee|spa\s+fixed\s+fee|regas(?:ification)?\s+tariff)(?:\s*\(\s*(?:[$€£¥₹₩]|usd|eur|gbp|cad|aud|nzd|chf|jpy|krw|cny|inr|sgd|hkd|brl|mxn|sek|nok|dkk|zar|twd|pln|aed|sar)?\s*\/\s*mmbtu\s*\))?$|^(?:contracted\s+(?:long[\s-]*term\s+)?spa\s+(?:share|coverage)|(?:investment[\s-]*grade|\big\b)\s+(?:spa\s+)?(?:offtaker|buyer|counterparty)\s+(?:share|mix))(?:\s*(?:\(\s*(?:%|pct|percent|bps)\s*\)|%|bps))?$|^(?:spa\s+(?:contract\s+)?walt|(?:weighted[\s-]+(?:average|avg\.?)|wa)\s+(?:remaining\s+)?spa\s+(?:term|tenor))(?:\s*\(\s*(?:years?|yrs?|months?|mos?)\s*\))?$|^(?:(?:number\s+of\s+|total\s+)?(?:offshore\s+)?(?:wind\s+)?(?:turbines?|(?:wtg|turbine)\s+count))$|^(?:(?:unit\s+|per[\s-]+)?(?:wind\s+)?turbine\s+(?:rating|capacity)|wtg\s+(?:unit\s+)?(?:rating|capacity)|(?:total\s+|installed\s+|gross\s+)?(?:offshore\s+wind\s+)?(?:nameplate|installed)\s+capacity|(?:total\s+)?offshore\s+wind\s+capacity)(?:\s*\(\s*(?:gw|mw|kw)\s*\))?$|^(?:p50|p90)?\s*(?:net\s+)?(?:capacity\s+factor|ncf)(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%))?$|^(?:(?:annual\s+)?(?:p50|p90)\s+(?:net\s+)?(?:energy\s+)?(?:generation|production|output|yield|aep)|(?:annual\s+)?(?:net\s+)?(?:energy\s+(?:generation|production|output|yield)|aep)|(?:annual\s+)?(?:p50|p90)?\s*(?:net\s+)?(?:energy\s+)?(?:generation|production|output|yield|aep)\s*\(\s*(?:twh|gwh|mwh|kwh)\s*\))(?:\s*\(\s*(?:twh|gwh|mwh|kwh)\s*\))?$|^(?:unit\s+(?:offshore\s+)?capex|(?:offshore\s+)?capex\s*(?:per|\/)\s*(?:kw|mw)|unit\s+(?:o&m|opex)|(?:annual\s+)?(?:o&m|opex)\s*(?:per|\/)\s*(?:kw|mw)(?:[\s-]*yr)?)(?:\s*\(\s*(?:(?:us|ca|au|nz|hk|s|c|a|r|mx|nt)?[$€£¥₹₩]|usd|eur|gbp|cad|aud|nzd|chf|jpy|krw|cny|inr|sgd|hkd|brl|mxn|sek|nok|dkk|zar|twd|pln|aed|sar)?\s*[mk]?\s*\/\s*(?:kw|mw)(?:[\s-]*yr)?\s*\))?$|^(?:cfd|orec|offshore\s+ppa)\s+strike(?:\s+price)?(?:\s*\(\s*(?:(?:us|ca|au|nz|hk|s|c|a|r|mx|nt)?[$€£¥₹₩¢]|usd|eur|gbp|cad|aud|nzd|chf|jpy|krw|cny|inr|sgd|hkd|brl|mxn|sek|nok|dkk|zar|twd|pln|aed|sar|cents?|pence|[cp])?\s*\/\s*(?:mwh|kwh)\s*\))?$|^(?:cfd\s+(?:contracted\s+)?(?:share|coverage)|regulated\s+revenue\s+share)(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%))?$|^(?:(?:cfd|orec|ofto|seabed|crown\s+estate|boem)\s+(?:lease\s+|contract\s+)?(?:remaining\s+)?(?:term|tenor|life))(?:\s*\(\s*(?:years?|yrs?|months?|mos?)\s*\))?$|^(?:p50|p90)\s+(?:project\s+)?dscr(?:\s*\(\s*x\s*\)|\s*x)?$|^(?:(?:number\s+of\s+|total\s+)?(?:smr\s+|nuclear\s+)?(?:reactors?|reactor\s+modules?|reactor\s+units?)|(?:smr\s+module|reactor)\s+count)$|^(?:(?:total\s+|net\s+|gross\s+|baseload\s+|reactor\s+|nuclear\s+)?(?:thermal|electric)\s+(?:capacity|output|power|rating)|unit\s+electric\s+(?:capacity|rating))(?:\s*\(\s*(?:gwth|mwth|kwth|gwe|mwe|kwe|gw|mw|kw)\s*\))?$|^(?:thermal[\s-]+to[\s-]+electric\s+efficiency|(?:net\s+)?thermal\s+efficiency|baseload\s+(?:nuclear\s+)?capacity\s+factor|(?:nuclear\s+)?decommissioning\s+trust\s+fund\s+(?:funded\s+)?ratio|ndtf\s+(?:funded\s+)?(?:ratio|coverage))(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%))?$|^(?:annual\s+)?(?:net\s+)?(?:nuclear|zero[\s-]+carbon|baseload)\s+(?:energy\s+)?(?:generation|output|production)\s*\(\s*(?:twh|gwh|mwh|kwh)\s*\)$|^(?:unit\s+(?:overnight\s+|nuclear\s+)?capex|(?:overnight\s+|nuclear\s+)?capex\s*(?:per|\/)\s*(?:kw|mwe|mw))(?:\s*\(\s*(?:(?:us|ca|au|nz|hk|s|c|a|r|mx|nt)?[$€£¥₹₩]|usd|eur|gbp|cad|aud|nzd|chf|jpy|krw|cny|inr|sgd|hkd|brl|mxn|sek|nok|dkk|zar|twd|pln|aed|sar)?\s*[mk]?\s*\/\s*(?:kw|mwe|mw)\s*\))?$|^(?:(?:ira\s+)?(?:section\s+|§\s*)?(?:45u|45y)\s+(?:nuclear\s+|clean\s+electricity\s+)?(?:ptc|tax\s+credit|credit)|zero[\s-]+emission\s+nuclear\s+(?:ptc|credit)|(?:24\/7\s+)?(?:cfe\s+|nuclear\s+)?ppa\s+strike(?:\s+price)?|(?:nuclear\s+|uranium\s+|haleu\s+)?fuel(?:\s+cycle)?\s+cost)\s*\(\s*(?:(?:us|ca|au|nz|hk|s|c|a|r|mx|nt)?[$€£¥₹₩¢]|usd|eur|gbp|cad|aud|nzd|chf|jpy|krw|cny|inr|sgd|hkd|brl|mxn|sek|nok|dkk|zar|twd|pln|aed|sar|cents?|pence|[cp])?\s*\/\s*(?:mwh|kwh)\s*\)$|^(?:(?:nrc\s+(?:operating\s+)?license|operating\s+license|reactor\s+license)\s+(?:remaining\s+)?(?:term|tenor|life))(?:\s*\(\s*(?:years?|yrs?|months?|mos?)\s*\))?$|^(?:(?:wa|weighted[\s-]+(?:average|avg\.?)|pool\s+avg\.?|average)?\s*fico(?:\s+score)?)$|^(?:(?:average|avg\.?|wa|weighted[\s-]+average)\s+(?:warehouse\s+)?dwell(?:\s+(?:time|days|period))?|warehouse\s+dwell\s+days)(?:\s*\(\s*(?:days?|d)\s*\))?$|^(?:(?:net\s+(?:interest\s+)?carry\s+spread|warehouse\s+carry\s+spread|wac[\s-]+to[\s-]+repo\s+spread)|(?:implied\s+|rmbs\s+)?gain[\s-]+on[\s-]+sale)\s*\(\s*(?:bps|bp)\s*\)$|^(?:(?:target\s+)?(?:rmbs\s+)?securitization\s+(?:takeout\s+|exit\s+)?(?:execution\s+)?price|rmbs\s+execution\s+price|takeout\s+execution\s+price)(?:\s*\(\s*(?:pts?|points?|%\s*(?:of\s+)?par)\s*\))?$|^(?:(?:total\s+)?debt\s*(?:\/|to)\s*(?:adjusted\s+)?tnw|seller\s*\/\s*servicer\s+leverage|tnw\s+leverage\s+ratio)(?:\s*\(\s*x\s*\)|\s*x)?$|^(?:(?:wa|weighted[\s-]+(?:average|avg\.?)|investor|pool)\s+dscr)(?:\s*\(\s*x\s*\)|\s*x)?$|^(?:(?:wa|weighted[\s-]+(?:average|avg\.?)|pool)\s+(?:c?ltv|dti|coupon|wac))(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%))?$|^(?:(?:wet[\s-]+fund(?:ed|ing)|aged(?:\s+loans?)?)\s+(?:share|mix|ratio)|non[\s-]+qm\s+(?:pool\s+)?(?:mix|share)|30\+?\s*d(?:ay)?s?\s+(?:delinquency|dq)|(?:mtm|mark[\s-]+to[\s-]+market)\s+haircut)(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%))?$|^(?:(?:fib(?:er|re)|ftth|fttp|broadband|subscriber)\s+penetration|ftth\s+subscriber\s+penetration|monthly\s+(?:subscriber\s+|broadband\s+|fib(?:er|re)\s+)?churn|overbuilder\s+overlap)(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%))?$|^(?:(?:beginning|opening|prior|new|added|ending|total|active|securitized)\s+){0,2}(?:fib(?:er|re)\s+)?(?:passings?|homes?\s+passed|premises?\s+passed)(?:\s*\(\s*(?:exact|count|homes?|premises?|passings?)\s*\))?$|^(?:(?:beginning|opening|prior|ending|total|active|securitized)\s+){0,2}(?:(?:fib(?:er|re)|broadband)\s+)?subscribers?(?:\s*\(\s*(?:exact|count|subs(?:cribers?)?)\s*\))?$|^(?:gross\s+(?:(?:fib(?:er|re)|broadband)\s+)?(?:subscriber\s+)?add(?:ition)?s?|churn\s+disconnects?)$|^(?:monthly\s+(?:blended\s+|residential\s+|fib(?:er|re)\s+|broadband\s+)?arpu)(?:\s*\(\s*(?:[$€£¥₹₩]|usd|eur|gbp|cad|aud|chf|jpy)(?:\s*\/\s*mo(?:nth)?)?\s*\))?$|^(?:(?:build\s+)?cost\s+per\s+(?:(?:fib(?:er|re)\s+)?passing|home\s+passed)|(?:drop|install(?:ation)?)\s+cost\s+per\s+(?:drop|sub(?:scriber)?|premise|install|connected\s+premise)|(?:abs\s+)?debt\s+per\s+(?:(?:fib(?:er|re)\s+)?passing|sub(?:scriber)?))(?:\s*\(\s*(?:[$€£¥₹₩]|usd|eur|gbp|cad|aud|chf|jpy)(?:\s*\/\s*(?:passing|home|drop|sub|install|premise))?\s*\))?$|^(?:interest\s+reserve\s+(?:runway|months?)|(?:remaining\s+)?ard\s+(?:term|runway|years?)|unlevered\s+payback)(?:\s*\(\s*(?:months?|mos?|years?|yrs?)\s*\))?$|^(?:(?:(?:installed|interconnection|total|nameplate|solar|pv)\s+)*(?:dc|ac|solar|pv|nameplate|inverter)\s+(?:nameplate\s+)?capacity(?:\s*\(\s*(?:mw(?:dc|ac)?|gw(?:dc|ac)?|kw(?:dc|ac)?)\s*\))?|(?:dc|ac)\s*\/\s*(?:ac|dc)\s*(?:inverter\s+loading\s+)?ratio(?:\s*\(\s*x\s*\)|\s*x)?|inverter\s+loading\s+ratio(?:\s*\(\s*(?:ilr|x)\s*\)|\s*x)?|annual\s+(?:p50\s+)?(?:net\s+)?solar\s+(?:energy\s+)?(?:generation|output|yield)(?:\s*\(\s*(?:twh|gwh|mwh|kwh)\s*\))?)$|^(?:annual\s+(?:pv|solar|panel)\s+degradation(?:\s+rate)?|(?:base|effective|total|combined)\s+(?:§?\s*48e\s+)?itc\s+rate|(?:energy\s+community|domestic\s+content)\s+(?:bonus\s+)?adder(?:\s+rate)?|(?:irs\s+)?fmv\s+step[\s-]+up(?:\s+percentage|\s+rate)?|(?:§?\s*6418\s+)?(?:transfer\s+)?(?:broker\s*(?:&|and|\+|\/)\s*insurance|insurance\s*(?:&|and|\+|\/)\s*broker|transaction)\s+fee\s+rate|(?:tax[\s-]+credit\s+)?bridge(?:\s+loan)?\s+advance\s+rate|(?:(?:5[\s-]*year|irc\s*§?\s*50)\s+)?recapture\s+insurance\s+coverage(?:\s+ratio)?|(?:ig|investment[\s-]+grade)\s+(?:corporate\s+)?(?:tax[\s-]+credit\s+)?buyer\s+(?:share|mix))(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%))?$|^(?:epc\s+(?:unit\s+)?(?:capex|cost)\s*(?:per|\/)\s*k?wdc|(?:unit\s+epc|epc\s+unit)\s+(?:capex|cost))(?:\s*\(\s*(?:(?:us|ca|au|nz|hk|s|c|a|r|mx|nt|cn)?[$€£¥₹₩¢]|usd|eur|gbp|cad|aud|nzd|chf|jpy|krw|cny|inr|sgd|hkd|brl|mxn|sek|nok|dkk|zar|twd|pln|aed|sar)?\s*\/\s*k?wdc\s*\))?$|^(?:(?:§?\s*6418\s+)?(?:tax[\s-]+credit\s+)?transfer(?:\s+purchase)?\s+price|(?:net\s+)?credit\s+sale\s+price)(?:\s*\(\s*(?:¢\s*\/\s*\$1?(?:\.00)?|cents?\s*(?:per|\/)\s*\$?1?(?:\.00)?|\$\s*\/\s*\$1?(?:\.00)?|%|pct|percent)\s*\))?$|^(?:solar\s+)?ppa\s+strike(?:\s+price)?(?:\s*\(\s*(?:(?:us|ca|au|nz|hk|s|c|a|r|mx|nt|cn)?[$€£¥₹₩¢]|usd|eur|gbp|cad|aud|nzd|chf|jpy|krw|cny|inr|sgd|hkd|brl|mxn|sek|nok|dkk|zar|twd|pln|aed|sar|cents?|pence|[cp])?\s*\/\s*(?:mwh|kwh)\s*\))?$|^(?:(?:c[\s-]*)?pace\s+(?:ltv|assessment[\s-]+to[\s-]+value)|assessment[\s-]+to[\s-]+value(?:\s+ratio)?|combined\s+(?:ltv|loan[\s-]+to[\s-]+value)|\bcltv\b|(?:senior\s+)?(?:mortgage\s+)?lender\s+consent(?:\s+(?:coverage|rate|share|ratio))?|(?:municipal\s+|property\s+)?(?:tax|assessment)\s+(?:collection\s+rate|delinquenc(?:y|ies)(?:\s+rate)?)|(?:initial\s+|closing\s+|pool\s+)?(?:overcollateralization\s+(?:ratio|pct|%|percent)|overcollateralization\s*\(\s*(?:%|pct|percent)\s*\)|initial\s+oc(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%))?)|pool\s+wac|(?:wa|weighted[\s-]+(?:average|avg\.?))\s+(?:abs\s+|bond\s+)?note\s+coupon|(?:liquidity|debt\s+service)\s+reserve\s+(?:account\s+)?(?:%|pct|percent|ratio|coverage))(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%))?$|^(?:savings[\s-]+to[\s-]+investment(?:\s+ratio)?|\bsir\b|combined\s+(?:property\s+)?dscr|(?:abs|bond|securitization)\s+dscr)(?:\s*(?:\(\s*x\s*\)|x))?$|^(?:(?:weighted[\s-]+(?:average|avg\.?)|wa|expected)\s+(?:equipment\s+|measure\s+)?useful\s+life|\bwul\b|\beul\b|(?:(?:c[\s-]*)?pace\s+|wa\s+|weighted[\s-]+(?:average|avg\.?)\s+)?assessment\s+(?:term|tenor|maturity)|(?:capitalized|cap[\s-]*i)\s+(?:interest\s+)?(?:reserve\s+)?(?:runway|months?))(?:\s*\(\s*(?:years?|yrs?|months?|mos?)\s*\))?$|^(?:(?:annual\s+|master\s+)?(?:servicing|administration)\s+(?:(?:&|and|\+)\s*(?:admin(?:istration)?|servicing)\s+)?fee\s+(?:rate(?:\s*(?:\(\s*(?:bps|bp|%|pct|percent)\s*\)|bps|%))?|(?:\(\s*(?:bps|bp|%|pct|percent)\s*\)|bps|%))|(?:net\s+|initial\s+|annualized\s+)?excess\s+spread\s*(?:\(\s*(?:bps|bp|%|pct|percent)\s*\)|bps|%|rate))$|^(?:(?:gross|net|installed|nameplate|baseload|geothermal|egs)\s+(?:electric\s+|power\s+|turbine\s+)?(?:capacity|output)\s*\(\s*(?:gw[e]?|mw[e]?|kw[e]?)\s*\)|p90\s+(?:proven\s+|confirmed\s+)?(?:geothermal\s+|reservoir\s+)?(?:resource|capacity)(?:\s*\(\s*(?:gw[e]?|mw[e]?|kw[e]?)\s*\))?|(?:annual\s+)?(?:net\s+)?(?:geothermal|egs|baseload)\s+(?:energy\s+|electric\s+)?(?:generation|output|yield)\s*\(\s*(?:twh|gwh|mwh|kwh)\s*\))$|^(?:(?:parasitic(?:\s+auxiliary)?|auxiliary|station\s+service)\s+load|(?:reservoir\s+)?(?:annual\s+)?(?:thermal|enthalpy)\s+decline(?:\s+rate)?|(?:well(?:field)?\s+)?drilling\s+success\s+rate|(?:senior\s+|project\s+)?(?:leverage\s+)?ltc|(?:project\s+|geothermal\s+)?(?:24\/7\s+)?(?:baseload\s+)?capacity\s+factor|(?:ig|investment[\s-]+grade)\s+(?:24\/7\s+cfe\s+)?(?:ppa\s+)?offtaker\s+(?:share|mix))(?:\s*(?:\(\s*(?:%|pct|percent)(?:\s*\/\s*yr)?\s*\)|%(?:\s*\/\s*yr)?))?$|^(?:(?:unit|installed|geothermal|egs|project)(?:\s+(?:unit|installed|geothermal|egs|project))?\s+capex\s*(?:\(\s*(?:(?:us|ca|au|nz|hk|s|c|a|r|mx|nt|cn)?[$€£¥₹₩]|usd|eur|gbp|cad|aud|nzd|chf|jpy|krw|cny|inr|sgd|hkd|brl|mxn|sek|nok|dkk|zar|twd|pln|aed|sar)?\s*\/\s*[km]we?\s*\)|(?:per|\/)\s*[km]we?)|capex\s*(?:per|\/)\s*[km]we?)$|^(?:(?:24\/7\s+)?(?:cfe\s+|geothermal\s+|baseload\s+)?ppa\s+strike(?:\s+price)?|(?:ira\s+)?(?:section\s+|§\s*)?45y\s+(?:clean\s+electricity\s+)?(?:ptc|tax\s+credit)(?:\s+rate)?)\s*\(\s*(?:(?:us|ca|au|nz|hk|s|c|a|r|mx|nt|cn)?[$€£¥₹₩¢]|usd|eur|gbp|cad|aud|nzd|chf|jpy|krw|cny|inr|sgd|hkd|brl|mxn|sek|nok|dkk|zar|twd|pln|aed|sar|cents?|pence|[cp])?\s*\/\s*(?:mwh|kwh)\s*\)$|^(?:(?:production|injection|re[\s-]*injection)\s+well(?:s|\s+count)|number\s+of\s+(?:production|injection)\s+wells?|injection[\s-]+(?:to|\/)[\s-]+production\s+(?:well\s+)?ratio(?:\s*\(\s*x\s*\)|\s*x)?)$|^(?:(?:geothermal|egs|baseload|project)\s+(?:dscr|llcr)|loan[\s-]+life\s+coverage(?:\s+ratio)?(?:\s*\(\s*llcr\s*\))?|(?:ppa|offtake)\s+(?:remaining\s+)?(?:walt|term|tenor)|(?:senior\s+|project\s+)?debt\s+(?:remaining\s+)?tenor|dsra\s+(?:runway|months?))(?:\s*(?:\(\s*(?:x|years?|yrs?|months?|mos?)\s*\)|x))?$|^(?:(?:nameplate|installed|design)\s+(?:saf\s+|biorefinery\s+)?capacity|biorefinery\s+nameplate(?:\s+capacity)?|annual\s+(?:saf\s+)?(?:output|production|volume)|saf\s+(?:annual\s+)?(?:output|production|volume))\s*\(\s*(?:mmgy|mgy|ktpa|mtpa|mml|kbd|bpd|kgy|gal(?:lons?)?\/yr)\s*\)$|^(?:(?:lifecycle\s+|greet\s+|corsia\s+)?carbon\s+intensity(?:\s+score)?|\bci\s+score\b)(?:\s*\(\s*(?:kg\s*co2e?\s*\/\s*mmbtu|g\s*co2e?\s*\/\s*mj)\s*\))?$|^(?:(?:biorefinery|plant|facility|saf)\s+utilization(?:\s+rate)?|saf\s+(?:product\s+|slate\s+)?yield|(?:contracted\s+)?feedstock\s+(?:supply\s+)?coverage|(?:contracted\s+)?(?:airline\s+)?take[\s-]+or[\s-]+pay\s+(?:offtake\s+)?(?:coverage|share))(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%))?$|^(?:(?:unit|installed|biorefinery|saf|project)(?:\s+(?:unit|installed|biorefinery|saf|project))?\s+capex\s*(?:\(\s*[^)]*\/\s*(?:gal(?:lon)?(?:-yr|\/yr)?|l(?:iter|itre)?(?:-yr|\/yr)?)\s*\)|(?:per|\/)\s*(?:annual\s+)?(?:gal(?:lon)?(?:-yr|\/yr)?|l(?:iter|itre)?(?:-yr|\/yr)?)))$|^(?:(?:(?:base|benchmark|conventional)\s+)?jet[\s-]+a\s+(?:benchmark\s+)?price|(?:saf\s+)?green\s+premium|(?:ira\s+)?(?:§\s*45z|section\s+45z|45z)\s+(?:clean\s+fuel\s+)?(?:ptc|tax\s+credit|credit)(?:\s+rate)?|(?:lcfs\s*(?:&|and|\+|\/)\s*rins?|environmental\s+credits?)|(?:blended|all[\s-]+in|realized)\s+(?:saf\s+)?price)\s*\(\s*(?:(?:us|ca|au|nz|hk|s|c|a|r|mx|nt|cn)?[$€£¥₹₩¢]|usd|eur|gbp|cad|aud|nzd|chf|jpy|krw|cny|inr|sgd|hkd|brl|mxn|cents?|pence|[cp])?\s*\/\s*(?:gal(?:lon)?(?:-yr|\/yr)?|l(?:iter|itre)?(?:-yr|\/yr)?|mt|bbl)\s*\)$/.test(lower)
  ) {
    return 1n;
  }
  // RT162-01 + RT163-03 + RT164-10 + RT165-08 + RT166-03 + RT166-04 + RT167-08 + RT168-14 + RT169-04 + v18.3.0: Exempt WBS/CCABS/SLABS/ILS/TIMO/ELN/MSR/LitFin/ELABS ratios, bps, multiples, durations, loan counts & per-loan unit costs from $M PDF banners
  // while NEVER stripping $M/$MM/$K/$B banners from monetary lines like "Principal Notional ($M)", "MSR Fair Value ($M)", "Servicing Multiple Premium", "Loan Count Penalty", "Total Cost-to-Service", "Tangible Net Worth Ratio Surplus", "Hedge Ratio Collateral", "MSR Advance Rate Cushion", "Gross Servicing Fee (bps) Reimbursement", "Realized Losses ($M)", "Unfunded Commitments ($M)", "Realized ROIC Bonus", "DPI Bonus", "MOIC Bonus", "Discounted Residual Value ($M)", or "Markup Multiple Bonus"!
  if (
    (/(?:[$€£¥]|usd|eur|gbp|cad|aud|chf)\s*\/\s*(?:acre|ac|ton|cord|mbf|loan)\b/.test(lower) ||
      /\b(?:(?:total\s+(?:system\s+)?|franchised\s+)(?:units?|stores?|restaurants?|locations?)\b|system\s+(?:unit|store)\s+count\b|(?:senior\s+)?wbs\s+leverage\b|debt\s*\/\s*sncf\b|(?:remaining\s+)?years?\s+to\s+(?:nearest\s+)?ard\b|ard\s+remaining\s+(?:term|years?)\b|monthly\s+payment\s+rate\b|\bmpr\b|portfolio\s+yield\b|(?:master\s+trust\s+|series\s+)?base\s+rate\b(?!\s+(?:loans?|interest|facility|facilities|debt|borrowings?|expense|swap|notes?|credit|line|revolver))|(?:gross|net)\s+charge[\s-]*off\s*(?:\(\s*%\s*\)|%|\b(?:rate|pct|percent)\b)|(?:30\+|60\+|90\+)\s*(?:day(?:s)?\s+)?delinquenc(?:y|ies)\s*(?:\(\s*%\s*\)|%|\b(?:rate|pct|percent)\b)|dilution\s*(?:\(\s*%\s*\)|%|\b(?:rate|pct|percent)\b)|(?:seller'?s?|transferor'?s?)\s+interest\s*(?:\(\s*%\s*\)|%|\b(?:pct|percent|ratio|share)\b)|(?:total|senior|class\s*a)\s+parity(?:\s+ratio)?\b|(?:in[\s-]*)?(?:forbearance|deferment)\b(?:\s*(?:\(\s*%\s*\)|%|\b(?:rate|pct|percent|share|status)\b))?|in[\s-]*school\s*(?:\(\s*%\s*\)|%|\b(?:share|status|pct|percent|rate)\b)|grace(?:\s+period)?\s*(?:\(\s*%\s*\)|%|\b(?:share|status|pct|percent|rate)\b)|repayment\s*(?:\(\s*%\s*\)|%|\b(?:share|status|pct|percent|rate)\b)|(?:sap|special\s+allowance\s+payment)\s+(?:spread|rate)\b|floor\s+income\s+rebate\b|(?:ffelp\s+)?(?:federal|doe|government)\s+guarantee\b|collateral\s+(?:trust\s+)?coverage\b|spv\s+collateralization\b|(?:attachment|exhaustion)\s+prob(?:ability)?\b|(?:annualized\s+|modeled\s+)?expected\s+loss\b|risk\s+multiple\b|trapped\s+collateral\s*(?:\(\s*%\s*\)|%|\b(?:pct|percent|ratio|share)\b)|extension\s+spread\b|aggregate\s+(?:retention\s+)?erosion\b|(?:value|appraisal|appraised\s+value|price)\s*(?:per|\/)\s*(?:acre|ac)\b|(?:realized\s+)?stumpage(?:\s+price)?(?:\s*(?:per|\/)\s*(?:ton|cord|mbf)|\s+price)\b|harvest[\s-]+to[\s-]+growth\b|biological\s+growth\s*(?:\(\s*%\s*\)|%|\b(?:rate|pct|percent)\b)|(?:ncreif\s+)?(?:income|appreciation|total)\s+return\b|certified\s+(?:forest|acreage|timberland)\s*(?:\(\s*%\s*\)|%|\b(?:pct|percent|share|ratio)\b)|(?:total\s+|productive\s+|conservation\s+|hbu\s+)?(?:managed\s+|timberland\s+|farmland\s+|buffer\s+|real\s+estate\s+)?acres?\b|(?:beginning|opening|ending|closing)\s+(?:standing\s+)?(?:timber\s+)?(?:volume|inventory)\b|(?:annual\s+)?(?:biological\s+growth|harvest(?:ed)?\s+volume|casualty\s+loss)\s*\(\s*(?:tons?|cords?|mbf)\s*\)|(?:annual\s+)?(?:net\s+)?carbon\s+sequestration\b|(?:implied\s+)?cap(?:italization)?\s+rate\b|issue\s+price(?=\s*(?:\(\s*%\s*\)|%|\b(?:of\s+par|pct|percent)\b|$))|(?:zcb|zero[\s-]+coupon)\s+bond\s+floor\b|embedded\s+option(?:\s+value)?\s*(?:\(\s*%\s*\)|%|\b(?:pct|percent)\b)|estimated\s+initial\s+value\s*(?:\(\s*%\s*\)|%|\b(?:pct|percent)\b|%\s*of\s*par)|(?:current\s+)?(?:dirty|clean|secondary)\s+price(?=\s*(?:\(\s*%\s*\)|%|\b(?:of\s+par|pct|percent)\b|$))|(?:autocall|call|coupon|knock[\s-]+in|ki|put)\s+(?:barrier|trigger|level)(?=\s*(?:\(\s*%\s*\)|%|\b(?:pct|percent|of\s+initial)\b|$))|downside\s+buffer(?=\s*(?:\(\s*%\s*\)|%|\b(?:pct|percent)\b|$))|principal\s+protection(?=\s*(?:\(\s*%\s*\)|%|\b(?:pct|percent|level|rate)\b|$))|(?:worst[\s-]+of|wof)\s+(?:performance|return|level)(?=\s*(?:\(\s*%\s*\)|%|\b(?:pct|percent)\b|$))|implied\s+redemption(?=\s*(?:\(\s*%\s*\)|%|\b(?:pct|percent|payoff|rate)\b|$))|issuer\s+5y\s+cds\b|5y\s+cds\s+spread\b|(?:note\s+)?(?:tenor|maturity|non[\s-]*call\s+period)\s*\(\s*months?\s*\)|(?:implied|at[\s-]*the[\s-]*money|atm)\s+vol(?:atility)?\b|(?:note|net|equity)\s+delta\b|(?:periodic|annualized|contingent)\s+coupon(?:\s+rate)?(?=\s*(?:\(\s*%\s*\)|%|\b(?:pct|percent|p\.?a\.?)\b|$))|observation\s+freq(?:uency)?\b|risk[\s-]+free\s+rate\b|(?:upfront|structuring|distribution|placement)\s+(?:fee|commission)\s*(?:\(\s*%\s*\)|%|\b(?:pct|percent)\b)|hedging\s+cost\s*(?:\(\s*%\s*\)|%|\b(?:pct|percent)\b)|(?:msr\s+(?:valuation\s+)?multiple|servicing\s+multiple)(?=\s*(?:\(\s*x\s*\)|x|$))|msr\s+(?:market\s+)?price(?=\s*(?:\(\s*%|\s*%|\b(?:pct|percent|of\s+upb)\b|$))|(?:gross|net|weighted[\s-]+average)\s+servicing\s+fee(?=\s*(?:\(\s*(?:bps|%)\s*\)|bps|%|\b(?:rate|pct|percent)\b)\s*$)|(?:g[\s-]+fee|guarantee\s+fee|excess\s+(?:servicing\s+)?strip)(?=\s*(?:\(\s*(?:bps|%)\s*\)|bps|%|\b(?:rate|pct|percent)\b)\s*$)|^(?:total\s+)?(?:serviced\s+)?loan\s+count$|^(?:escrow\s+)?earnings\s+credit\s+rate(?:\s*\(\s*%\s*\))?$|^(?:msr\s+(?:financing\s+)?)?advance\s+rate(?:\s*\(\s*%\s*\))?$|^(?:tangible\s+)?net\s+worth\s*(?:\(\s*%\s*\)|%|ratio)$|^(?:primary\s+mortgage|pmms)\s+rate(?:\s*\(\s*%\s*\))?$|^(?:constant\s+prepayment\s+rate|cpr)(?:\s*\(\s*%\s*\))?$|^(?:msr\s+)?(?:interest[\s-]+rate\s+)?hedge\s+ratio(?:\s*\(\s*%\s*\))?$|^(?:(?:fair[\s-]+value|unrealized)\s+)?markup\s+(?:multiple|ratio)(?:\s*\(\s*x\s*\)|\s*x)?$|^fv\s*\/\s*cost\s+multiple(?:\s*\(\s*x\s*\)|\s*x)?$|^(?:total\s+value|distributions?|residual\s+value)\s+to\s+paid[\s-]+in(?:\s*\(\s*x\s*\)|\s*x)?$|^(?:net\s+)?realized\s+(?:roic|irr)(?:\s*\(\s*%\s*\)|\s*%)?$|^portfolio\s+irr(?:\s*\(\s*%\s*\)|\s*%)?$|^return\s+on\s+invested\s+capital(?:\s*\(\s*%\s*\)|\s*%)?$|^(?:(?:weighted[\s-]+(?:average|avg\.?)|avg\.?|average)\s+)?(?:case\s+|matter\s+)?duration(?:\s*\(\s*(?:years?|yrs?|months?|mos?)\s*\))?$|^(?:realized\s+)?loss\s+rate(?:\s*\(\s*%\s*\)|\s*%)?$|^unfunded\s+(?:case\s+)?(?:commitment\s+)?(?:liquidity\s+)?coverage(?:\s*\(\s*%\s*\)|\s*%)?$|^win\s+prob(?:ability)?(?:\s*\(\s*%\s*\)|\s*%)?$|^residual\s+(?:value\s+)?(?:share|concentration)(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%))?$|^residual\s+realization(?:\s+(?:ratio|rate))?(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%))?$|^(?:fleet|equipment|physical)\s+utilization(?:\s+(?:rate|ratio))?(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%))?$|^(?:weighted[\s-]+(?:average|avg\.?)\s+lease\s+(?:yield|rate|discount\s+rate)|wa\s+lease\s+(?:yield|rate|discount\s+rate)|securitization\s+discount\s+rate|pool\s+discount\s+rate)(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%))?$|^(?:weighted[\s-]+(?:average|avg\.?)\s+(?:abs\s+)?note\s+(?:coupon|rate)|wa\s+note\s+coupon)(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%))?$|^(?:cash\s+)?reserve\s+account(?:\s+(?:coverage|ratio))?(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%))$|^(?:cash\s+)?reserve\s+(?:account\s+)?(?:coverage|ratio)$|^(?:net\s+|annualized\s+)?excess\s+spread(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%))?$|^60\+\s*(?:day(?:s)?\s+)?delinquency(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%|\s+rate))?$|^(?:(?:catalog\s+|valuation\s+)?nps\s+multiple|catalog\s+valuation\s+multiple|fv\s*\/\s*nps(?:\s+multiple)?)(?:\s*\(\s*x\s*\)|\s*x)?$|^(?:royalty|catalog)\s+dscr(?:\s*\(\s*x\s*\)|\s*x)?$|^streaming\s+(?:mix|share)(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%))?$|^(?:implied\s+)?catalog\s+(?:cash\s+)?yield(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%))?$|^(?:dcf|catalog|valuation)\s+discount\s+rate(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%))?$|^(?:terminal|perpetual)\s+growth\s+rate(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%))?$|^(?:(?:weighted[\s-]+(?:average|avg\.?)|average)\s+)?catalog\s+age(?:\s*\(\s*(?:years?|yrs?)\s*\))?$|^(?:annual\s+(?:catalog\s+)?|catalog\s+|royalty\s+)decay\s+rate(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%))?$|^(?:catalog|securitization)\s+ltv(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%))?$|^(?:(?:weighted[\s-]+(?:average|avg\.?)|wa|average)\s+)?(?:life\s+expectancy|le)(?:\s*\(\s*(?:years?|yrs?|months?|mos?)\s*\))?$|^(?:(?:weighted[\s-]+(?:average|avg\.?)|wa|average)\s+)?insured\s+age(?:\s*\(\s*(?:years?|yrs?)\s*\))?$|^a\/e\s*(?:mortality\s+)?ratio(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%))?$|^actual[\s-]+to[\s-]+expected(?:\s+mortality)?(?:\s+ratio)?(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%))?$|^(?:fv\s*(?:\/|to)\s*face|fair\s+value\s*(?:\/|to)\s*face)(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%))?$|^(?:premium\s*(?:\/|to)\s*face|coi\s+(?:ratio|rate|drag))(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%))?$|^(?:premium\s+reserve\s+|liquidity\s+)?runway(?:\s*\(\s*(?:months?|mos?|years?|yrs?)\s*\))?$|^(?:facility|credit\s+facility|portfolio|fund)\s+ltv(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%))?$)/.test(lower)) &&
    !/\b(?:in\s+(?:millions?|thousands?|billions?)|dollars?|amount|balance|revenue|sales?|interest\s+expense|facility|facilities|debt(?!\s*\/\s*sncf)|borrowings?|expense|cost(?!\s*(?:[\s-]+to[\s-]+service|\s+per\s+loan|\s+multiple(?:\s*\(\s*x\s*\)|\s*x)?$|\s*(?:\(\s*%\s*\)|%|\b(?:pct|percent)\b)))|shortfall|deficit|reserve(?!\s+(?:account(?:\s+(?:coverage|ratio))?(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%))?|(?:coverage|ratio))$)|cash(?!\s+reserve\s+(?:account(?:\s+(?:coverage|ratio))?(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%))?|(?:coverage|ratio))$)|payment(?!\s+rate)|payments|paid(?!\s*[\s-]+in(?:\s*\(\s*x\s*\)|\s*x)?$)|accrued|discount(?!\s+rate(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%))?$)|trust(?!\s+(?:base\s+rate|coverage))|notes?(?!\s+(?:delta|tenor|(?:coupon|rate)(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%))?$))|fund|(?<!floor\s+income\s+)rebate|clawback|fee(?!\s*(?:\(\s*(?:bps|%)\s*\)|bps|%|\b(?:rate|pct|percent)\b))|fees|haircut|adjustment|proceeds|deposit|charge(?!\s*[\s-]*off)|provision|write[\s-]*down|swap|notional|mtm|p&l|pnl|fair[\s-]+value(?!\s+markup\s+(?:multiple|ratio)(?:\s*\(\s*x\s*\)|\s*x)?$)|value(?!\s*(?:per\s+acre|\/\s*ac|\(\s*(?:[$€£¥]|usd|eur|gbp|cad|aud|chf)\s*\/\s*(?:acre|ac)\s*\)|\s*(?:\(\s*%\s*\)|%|\b(?:pct|percent)\b)|\s+markup\s+(?:multiple|ratio)(?:\s*\(\s*x\s*\)|\s*x)?$|\s+to\s+paid[\s-]+in(?:\s*\(\s*x\s*\)|\s*x)?$|\s+(?:share|concentration)(?:\s*(?:\(\s*(?:%|pct|percent)\s*\)|%))?$))|distribution(?!\s+(?:fee|commission)\s*(?:\(\s*%\s*\)|%|\b(?:pct|percent)\b))|liability|gain|hedge(?!\s+ratio\s*(?:\(\s*%\s*\))?$)|payout|settlement|exposure|receivable|payable|option(?!\s+value\s*(?:\(\s*%\s*\)|%|\b(?:pct|percent)\b))|future|forward|contract|derivative|impact|new\s+equity|advances?|premium|penalty|reimbursement|amortization|subsidy|overhead|surplus|cushion|bonus)\b|\(\s*(?:(?:us|ca|au|hk|s|c|a)?[$€£¥₹]|usd|eur|gbp|cad|aud|chf|jpy|cny|inr|sgd|hkd)?\s*(?:mm?|bn?|k|000s?|millions?|thousands?|billions?)\s*\)|\(\s*(?:[$€£¥₹]|usd|eur|gbp|cad|aud|chf|jpy)\s*\)/i.test(lower) &&
    !(/\bloans?\b/.test(lower) && !/%|\b(?:rate|pct|percent|share|ratio|parity|guarantee|spread|rebate|status|count|per\s+loan)\b/.test(lower))
  ) {
    return 1n;
  }
  if (/\b(?:average\s+unit\s+volume|\bauv\b)\b/.test(lower)) {
    if (/\(\s*(?:[$€£¥₹]|usd|eur|gbp|cad|aud|chf)?\s*(?:k|000s?|thousands?)\s*\)/i.test(lower)) return 1_000n;
    if (/\(\s*(?:[$€£¥₹]|usd|eur|gbp|cad|aud|chf)\s*\)/i.test(lower)) return 1n;
  }
  // RT123-01 + RT124-02 + RT130-02 + RT132-02 + RT133-02 + RT133-11: Exempt per-share prices, multiples, free float, YoC/LTC & CLO OC/IC/WAS/WARF/WAL ratios BEFORE dollar-noun guard,
  // while keeping monetary total/cost/adjustment/haircut/shortfall lines ("Bond Floor Adjustment ($M)", "CCC Excess Haircut", "WAS Adjustment ($M)", "OC Test Shortfall") scaled!
  if (
    /\b(?:offer(?:ing)?\s*price|price\s*range(?:\s*(?:low|high|bottom|top))?|ev\s*\/\s*(?:ltm|ntm|fwd|forward)|free\s*float|share\s*price|stock\s*price|repurchase\s*price|dividend\s*per\s*share|dps)\b|\/\s*sh(?:are)?\b/.test(lower) ||
    (/\b(?:yield[\s-]*on[\s-]*cost|loan[\s-]*to[\s-]*cost)\b/.test(lower) &&
      !/\b(?:dollars?|amount|value|debt|facility|commitment|balance|sizing|borrowing|drawn|cap|in\s+(?:millions?|thousands?|billions?))\b|\(\s*(?:[$€£¥]|usd|eur|gbp)/i.test(lower)) ||
    (/\b(?:overcollateralization\s*ratio|oc\s*ratio|ic\s*ratio|interest\s*coverage\s*ratio|weighted\s*average\s*(?:spread|rating\s*factor|life))\b/.test(lower) &&
      !/\b(?:dollars?|amount|haircut|shortfall|deficit|cure|fees?|adjustment|par|balance|income|in\s+(?:millions?|thousands?|billions?))\b|\(\s*(?:[$€£¥]|usd|eur|gbp|mm|bn|k)/i.test(lower)) ||
    (/\bsecondary\s*discount(?:\s*to\s*nav)?\b/.test(lower) &&
      !/\b(?:dollars?|amount|value|in\s+(?:millions?|thousands?|billions?))\b|\(\s*(?:[$€£¥]|usd|eur|gbp|mm|bn|k)/i.test(lower)) ||
    (/(?:(?:us|ca|au|nz|hk|c|a|s|r)?[$€£¥]|usd|eur|gbp|cad|aud|chf)\s*\/\s*(?:bbl|boe|mmbtu|mcf|mwh|kwh|mt|oz|lb|gal|bu|ton|gj|dth|therm|t)\b/.test(lower) &&
      !/\b(?:dollars?|amount|total|notional|mtm|p&l|pnl|value|cost|expense|loss|gain|revenue|income|reserve|adjustment|premium|impact|charge|impairment|liability|asset|fee|in\s+(?:millions?|thousands?|billions?))\b|\(\s*(?:(?:us|ca|au|c|a)?[$€£¥]|usd|eur|gbp|cad|aud|chf|mm|bn|k)(?!\s*\/)/i.test(lower)) ||
    (/\b(?:spot\s*price|benchmark\s*(?:index\s*)?price|realized\s*(?:spot\s*)?price|net\s*realized\s*price|forward\s*(?:curve\s*)?price|swap\s*(?:fixed\s*)?price|collar\s*(?:floor|ceiling|sub[\s-]*floor)|basis\s*differential|hedge\s*settlement\s*(?:per\s*unit|\/)|hedge\s*effectiveness(?:\s*ratio)?)\b/.test(lower) &&
      !/\b(?:dollars?|amount|total|notional|mtm|p&l|pnl|value|cost|expense|loss|gain|revenue|income|reserve|adjustment|premium|impact|charge|impairment|liability|asset|fee|in\s+(?:millions?|thousands?|billions?))\b|\(\s*(?:(?:us|ca|au|c|a)?[$€£¥]|usd|eur|gbp|cad|aud|chf|mm|bn|k)(?!\s*\/)/i.test(lower)) ||
    (/\b(?:debt[\s-]*to[\s-]*gdp|debt[\s-]*to[\s-]*revenue|mads\s*coverage(?:\s*ratio)?|pension\s*funded\s*ratio|funded\s*ratio|fixed\s*cost\s*burden\s*(?:\(\s*%|%|ratio|rate)|interest\s*burden\s*(?:\(\s*%|%|of\s*revenues?)|debt[\s-]*stabilizing\s*primary\s*balance\s*(?:\(\s*%|%\s*of\s*gdp)|gfn\s*(?:\(\s*%|\s*%\s*of\s*gdp)|unassigned\s*(?:general\s*)?fund\s*balance\s*(?:\(\s*%|\s*%\s*of))\b/.test(lower) &&
      !/\b(?:dollars?|amount|total|value|liability|asset|balance\s*\(\s*(?:[$€£¥₹₩]|usd|eur|gbp|cad|aud|chf|jpy)|in\s+(?:trillions?|billions?|millions?|thousands?))\b|\(\s*(?:(?:us|ca|au|c|a)?[$€£¥₹₩]|usd|eur|gbp|cad|aud|chf|jpy|cny|hkd|sgd|inr|krw|brl|mxn|twd|sek|nok|dkk|zar|pln|aed|sar|nzd|tn|t|mm|bn|k)(?!\s*\/)/i.test(lower)) ||
    (/\b(?:sharpe\s*ratio|sortino\s*ratio|information\s*ratio|treynor\s*ratio|calmar\s*ratio|tracking\s*error|active\s*share|portfolio\s*beta|jensen'?s?\s*alpha|brinson\s*(?:allocation|selection|interaction)|(?:allocation|selection|interaction)\s*effect|max(?:imum)?\s*drawdown|downside\s*deviation|annualized\s*volatility)\b/.test(lower) &&
      !/\b(?:dollars?|amount|aum|nav|p&l|pnl|facility|balance|deficit|shortfall|haircut|cost|expense|loss|gain|proceeds|exposure|cap|debt|loan|revolver|credit|draw\b(?!down)|(?:market|fair|book|net\s+asset|dollar|portfolio|total|notional|carrying)\s+value|in\s+(?:trillions?|billions?|millions?|thousands?|tn|bn|mm|m|k))\b|\(\s*(?:(?:in\s+)?(?:(?:us|ca|au|c|a)?[$€£¥₹₩]|usd|eur|gbp|cad|aud|chf|jpy|cny|hkd|sgd|inr|krw|brl|mxn|twd|sek|nok|dkk|zar|pln|aed|sar|nzd|tn|t|mm|bn|m|k))(?!\s*\/)/i.test(lower)) ||
    (/\b(?:modified\s*duration|macaulay\s*duration|effective\s*duration|portfolio\s*duration|debt\s*duration|swap\s*duration|key\s*rate\s*duration(?!\s*(?:dv01|pv01|bp|impact|exposure|dollar))|bond\s*convexity|effective\s*convexity|portfolio\s*convexity|post[\s-]*swap\s*fixed\s*(?:debt\s*)?(?:share|ratio|%|pct|percent)|pre[\s-]*swap\s*floating\s*(?:debt\s*)?(?:share|ratio|%|pct|percent)|trapped\s*cash\s*(?:share|ratio|%|pct|percent)|liquidity\s*coverage(?:\s*(?:ratio|\(\s*x\s*\)|x))?|swap\s*fixed\s*rate(?!\s*(?:payment|gain|loss|expense|cost|settlement|carry))|wacd|weighted[\s-]*average\s*cost\s*of\s*debt)\b/.test(lower) &&
      !/\b(?:dollars?|amount|total|notional|par|principal|balance|mtm|fair\s*value|market\s*value|dv01|pv01|collateral|csa|interest|payment|expense|cost(?!\s+of\s+debt)|fee|gain|loss|p&l|pnl|exposure|adjustment|charge|reserve|facility|proceeds|impact|sensitivity|in\s+(?:trillions?|billions?|millions?|thousands?|tn|bn|mm|m|k))\b|\(\s*(?:(?:in\s+)?(?:(?:us|ca|au|c|a)?[$€£¥₹₩]|usd|eur|gbp|cad|aud|chf|jpy|cny|hkd|sgd|inr|krw|brl|mxn|twd|sek|nok|dkk|zar|pln|aed|sar|nzd|tn|t|mm|bn|m|k))(?!\s*\/)/i.test(lower)) ||
    (/\b(?:combined\s*ratio|(?:net\s*|gross\s*|attritional\s*|cat(?:astrophe)?\s*|pyd\s*|prior[\s-]*year\s*dev(?:elopment)?\s*)?loss\s*ratio|(?:net\s*|underwriting\s*|acquisition\s*)?expense\s*ratio|(?:premium\s*)?retention\s*(?:ratio|rate)|cession\s*(?:ratio|rate)|ceding\s*commission\s*rate|rate[\s-]*on[\s-]*line|\brol\b(?:\s*(?:\(|%|pct|percent))|payback\s*period|(?:solvency\s*ii\s*)?scr\s*(?:coverage\s*)?ratio|(?:naic\s*)?rbc\s*ratio|premium[\s-]*to[\s-]*surplus(?:\s*(?:ratio|leverage|\(\s*x\s*\)|x))?|reserve(?:s)?[\s-]*to[\s-]*surplus(?:\s*(?:ratio|leverage|\(\s*x\s*\)|x))?|ibnr\s*(?:reserve\s*)?(?:share|ratio|%|pct|percent)|(?:net\s*)?pml\s*(?:%|pct|percent|\(\s*%\s*\)|as\s*%\s*of\s*surplus|to\s*surplus)|placement\s*(?:%|pct|percent|share|ratio))\b/.test(lower) &&
      !/\b(?:dollars?|amount|adjustment|shortfall|deficit|impact|benefit|charge|credit|debit|premium(?!\s*(?:[\s-]*to[\s-]*surplus|retention\s*(?:ratio|rate)))|surplus(?!(?:\s*(?:ratio|leverage|\(\s*x\s*\)|x)|\s*(?:$|[,;:/()\-–])))|limit|attachment|exhaustion|recovery|recoveries|reserve(?!\s*(?:s?[\s-]*to[\s-]*surplus|share|ratio|%|pct|percent))|commission(?!\s*rate)|own\s*funds|capital\s*requirement|adjusted\s*capital|incurred\s*loss|underwriting\s*income|expense(?!\s*ratio)|loss(?!\s*ratio)|in\s+(?:trillions?|billions?|millions?|thousands?|tn|bn|mm|m|k))\b|\(\s*(?:(?:in\s+)?(?:(?:us|ca|au|c|a)?[$€£¥₹₩]|usd|eur|gbp|cad|aud|chf|jpy|cny|hkd|sgd|inr|krw|brl|mxn|twd|sek|nok|dkk|zar|pln|aed|sar|nzd|tn|t|mm|bn|m|k))\b(?!\s*\/)/i.test(lower)) ||
    (/\b(?:cpr|smm|psa(?:\s*speed)?|cdr|mdr|loss\s*severity|\blgd\b|recovery\s*rate|cumulative\s*(?:net\s*)?loss\s*(?:rate|%|pct|percent|\(\s*%\s*\))|delinquency\s*rate|special\s*servicing\s*rate|(?:gross\s*|net\s*)?wac\b|\bwala\b|\bwam\b|excess\s*spread|servicing\s*fee\s*rate|trustee\s*fee\s*rate|debt\s*yield|pool\s*factor|(?:tranche\s*)?subordination(?:\s*(?:%|pct|percent|\(\s*%\s*\)))?|(?:total\s*|senior\s*)?credit\s*enhancement(?:\s*(?:%|pct|percent|\(\s*%\s*\)))?|breakeven\s*(?:cum(?:ulative)?\s*)?default|weighted[\s-]*average\s*(?:ltv|dscr|coupon|life))\b/.test(lower) &&
      !/\b(?:dollars?|amount|balance|principal|notional|noi|income|cash(?:\s*flow)?|deposit|distribution|proceeds|release|trap|sweep|coverage|provision|haircut|funding|letter\s*of\s*credit|facility|exposure|payment|surplus|bonus|gain|penalty|cushion|loss(?:es)?(?!\s*(?:severity|rate|%|pct|percent|\(\s*%\s*\)))|prepayment(?!\s*(?:rate|speed|%|pct|percent))|(?<!breakeven\s+(?:cum(?:ulative)?\s+)?)default(?!\s*(?:rate|%|pct|percent))|reserve(?!\s*(?:%|pct|percent|\(\s*%\s*\)))|adjustment|shortfall|deficit|impact|benefit|charge|fee(?!\s*rate)|write[\s-]*down|in\s+(?:trillions?|billions?|millions?|thousands?|tn|bn|mm|m|k))\b|\(\s*(?:(?:in\s+)?(?:(?:us|ca|au|c|a)?[$€£¥₹₩]|usd|eur|gbp|cad|aud|chf|jpy|cny|hkd|sgd|inr|krw|brl|mxn|twd|sek|nok|dkk|zar|pln|aed|sar|nzd|tn|t|mm|bn|m|k))\b(?!\s*\/)/i.test(lower))
  ) {
    return 1n;
  }
  // Explicit dollar/currency lines ("Gross Margin Dollars", "Total Initial Margin", "First-Out Leverage ($M)", "CCC Excess Haircut", "Equity Cushion (MM)", "IC Test Shortfall", "Tangible Net Worth Ratio Surplus", "Hedge Ratio Collateral", "MSR Advance Rate Cushion", "Gross Servicing Fee (bps) Reimbursement", "Residual Realization (%) Bonus", "Reserve Account (%) Adjustment") keep the table's monetary scale!
  if (/\b(?:dollars?|loans?|swap|reserve|liability|expense|cost|asset|amount|value|adjustment|impact|benefit|charge|discount|haircut|shortfall|deficit|par(?:\s*(?:balance|amount|build|burn))?|balance|subordinated\s*notes?|total\s+bond\s*price|aggregate|(?:spread|coupon)\s+income|payments?|fees?|proceeds|cash\s+equivalent|in\s+(?:millions?|thousands?|billions?)|reimbursement|bonus|clawback|penalty|(?<!leverage\s+(?:covenant\s+)?|oc\s+|ic\s+|equity\s+|was\s+)cushion(?!\s*(?:\(\s*%|%|\b(?:bps|pct|percent|ratio)\b))|surplus|collateral|ratio\s+(?:surplus|collateral|cushion)|advance\s+rate\s+(?:collateral|cushion|cap)|(?:initial|variation|maintenance|posted|held|excess|required)\s+margin(?!\s*(?:\(\s*(?:%|pct|percent|bps)\s*\)|%|bps|\b(?:ratio|coverage|confidence|backtest|buffer|rate|pct|percent)\b)))\b|\b(?:sofr\s*rate\s*cap|interest\s*rate\s*cap)\b|\(\s*(?:(?:us|c|a|nz|mx|nt|hk|s|r)?[$€£¥₹₩]|usd|eur|gbp|cad|aud|nzd|chf|jpy|inr|krw)\s*(?:mm|bn|m|k|b)?\s*\)|\(\s*(?:mm|bn|k)\s*\)/.test(lower)) {
    // RT170-06: Do NOT override monetary suffixes like Bonus / Adjustment / Reserve / Balance / Amount / Proceeds / Gain / Deficit / Shortfall even when "(%)" precedes them!
    if (
      /%|\b(?:per\s+share|eps|bps|pct|percent)\b/.test(lower) &&
      !/\b(?:reimbursement|bonus|clawback|adjustment|shortfall|deficit|surplus|cushion|penalty|proceeds|balance|amount|revenue|gain)\b|\(\s*(?:%|pct|percent)\s*\)\s+reserve\b/.test(lower)
    ) {
      return 1n;
    }
    return undefined;
  }
  if (/\b(?:per\s+share|eps|earnings\s+per|diluted\s+eps|basic\s+eps|conversion\s*price|bond\s*price|bond\s*floor|soft[\s-]*call\s*(?:trigger\s*)?price|capped\s*call\s*cap\s*price)\b/.test(lower)) {
    return 1n;
  }
  if (/\bshares?\s*\(\s*in\s+thousands?\s*\)/.test(lower)) return 1_000n;
  if (/\bshares?\s*\(\s*in\s+millions?\s*\)/.test(lower)) return 1_000_000n;
  if (/%|\b(?:bps|basis\s+points?|margin|net\s+dollar\s+retention|net\s+revenue\s+retention|retention\s+rate|nrr|ndr|dbner|ratio|debt[\s-]+to[\s-]+equity|liabilities[\s-]+to[\s-]+equity|dso|dio|dpo|dsi|days\s+(?:sales|inventory|payables)|cash\s+conversion\s+cycle|ccc(?!\s*(?:excess|bucket|par|haircut|balance|loans?|assets?|concentration|limit|exposure))|yield|(?<!performance\s+|barrier\s+|redemption\s+|note\s+|coupon\s+)payout|tsr|total\s*shareholder\s*return|roic|wacc|ev\s*\/\s*(?:reorg(?:anization)?\s*)?ebitda|exit\s*(?:ev\s*\/\s*ebitda\s*)?multiple|reorg(?:anization)?\s*(?:ev\s*\/\s*ebitda\s*)?multiple|plan\s*valuation\s*multiple|recovery\s*rate|blended\s*recovery|(?:exit|pro\s*forma|pf|emergence|pre[\s-]*recap|remainco|spinco|parent|first[\s-]*out|fo|last[\s-]*out|lo|unitranche|total|net|max(?:imum)?)\s*(?:consolidated\s*|opco\s*|pro\s*forma\s*|pf\s*|standalone\s*|pre[\s-]*spin\s*|unitranche\s*|total\s*)?(?:debt\s*\/\s*ebitda|(?:gross\s*|net\s*|total\s*)?leverage(?:\s*covenant)?|detachment(?:\s*leverage)?|(?:target\s*|standalone\s*)?(?:ev\s*\/\s*ebitda\s*)?multiple)|(?:distributed|retained)\s*(?:spinco\s*)?(?:ownership|stake)|(?:spin[\s-]*off\s*)?distribution\s*ratio|(?:cash|total)\s*interest\s*coverage|\bdscr\b|\bllcr\b|\bplcr\b|\bfccr\b|\bgearing\b|target\s*(?:flip\s*)?irr|(?:realized|sponsor)\s*dpi|cash[\s-]*out\s*(?:moic|multiple)|pik\s*(?:toggle\s*)?(?:coupon|interest\s*)?rate|pik\s*(?:toggle\s*)?coupon|(?:holdco\s*)?pik\s*(?:tenor|maturity|term)|(?:term\s*)?sofr(?:\s*(?:rate|floor))?|effective\s*base\s*rate|(?:unitranche|blended|first[\s-]*out|fo|last[\s-]*out|lo|enhanced)\s*(?:all[\s-]*in\s*)?(?:spread|coupon)|aal\s*(?:fee\s*)?skim|ticking\s*fee\s*rate|call\s*(?:protection\s*)?price|leverage\s*(?:covenant\s*)?cushion|takeout\s*(?:term|years?)|oid\s*amort(?:ization)?\s*(?:term|years?)|advance\s*(?:rate|factor)|eligibility\s*rate|appraised\s*nolv\s*(?:%|pct|percent|rate|ratio)|nolv\s*(?:rate|factor|multiplier)|dilution\s*rate|facility\s*utilization\s*rate|\byoc\b|exit\s*cap\s*rate|\bltc\b(?!\s*(?:debt|facility|commitment|balance|sizing|borrowing|drawn|cap))|(?:lp|gp|project)\s*(?:equity\s*multiple|em|irr)|preferred\s*return\s*(?:rate|hurdle)|overcollateralization|oc\s*(?:ratio|test|trigger|cushion|covenant)|ic\s*(?:ratio|test|trigger|cushion|covenant)|(?:reinvestment|interest\s*diversion)\s*(?:oc\s*)?(?:ratio|test|trigger)|weighted\s*average\s*(?:spread|rating\s*factor|life|coupon)|w\.a\.s\.|(?<=^)\bwas\b(?=$)|\bwas\b(?=\s*(?:\(bps\)|bps|%|test|covenant|cushion|actual))|\bwarf\b|\bwal\b|diversity\s*score|ccc\s*(?:bucket|concentration|limit)(?!\s*(?:par|haircut|excess\s*haircut|balance|amount|dollars?|exposure\s*\())|equity\s*(?:cash[\s-]*on[\s-]*cash|cushion(?!\s*\()|irr|distribution\s*(?:rate|yield))|coupon\s*spread|\btvpi\b|\bdpi\b|\brvpi\b|\bmoic\b|(?:ks[\s-]*)?pme\b|direct\s*alpha|over[\s-]*commitment\s*ratio|liquidity\s*coverage\s*ratio|called\s*(?:\(?\s*(?:%|pct|percent|ratio)\s*\)?)|(?:%|pct|percent)\s*of\s*nav|secondary\s*discount(?:\s*to\s*nav)?(?!\s*(?:\(|dollars?|amount))|day[\s-]*1\s*(?:implied\s*)?uplift\s*(?:\(?\s*(?:%|pct|percent|rate)\s*\)?)|(?:gross|net)\s*irr|fee\s*drag)\b/.test(lower)) {
    return 1n;
  }
  return undefined;
}

export function parseFinancialNumber(
  rawInput: string,
  opts?: {
    locale?: NumberLocale;
    bannerScale?: bigint;
    roundingMode?: RoundingMode;
    rejectBareFootnote?: boolean;
    allowYearLikeNumber?: boolean;
  },
): ParsedFinancialNumber | null {
  const mode = opts?.roundingMode ?? "half-away-from-zero";
  const bannerScale = opts?.bannerScale ?? 1n;

  let s = rawInput.replace(/[\u00A0\u2009\u202F\u200B\uFEFF]/g, " ").trim();
  if (!s) return null;

  if (!opts?.allowYearLikeNumber && /^(?:FY|Q[1-4]\s*)?(?:19|20)\d{2}$/i.test(s)) return null;
  if (/^\d{1,2}\/\d{1,2}\/\d{2,4}$/.test(s)) return null;

  let strippedSuperscript: string | undefined;
  const supMatch = SUPERSCRIPT_RE.exec(s);
  if (supMatch) {
    strippedSuperscript = supMatch[0];
    s = s.slice(0, -strippedSuperscript.length).trim();
  }

  const strippedCurrencyForDash = s.replace(/[$€£¥]/g, "").trim();
  if (/^[—–-]$/.test(strippedCurrencyForDash)) {
    const unitStep = bannerScale * DECIMAL_SCALE;
    return {
      raw: rawInput,
      valueMicro: 0n,
      displayedValueMicro: 0n,
      unitStepMicro: unitStep,
      scaleMultiplier: bannerScale,
      displayedDecimals: 0,
      isPercent: false,
      isBps: false,
      isZeroDash: true,
      isNegativeParen: false,
      localeUsed: opts?.locale === "EU" ? "EU" : "US",
      strippedSuperscript,
      interval: intervalForDisplayedValue(0n, unitStep, mode),
    };
  }

  if (opts?.rejectBareFootnote && /^\(\d{1,2}\)$/.test(s)) {
    return null;
  }

  let currency: string | undefined;
  for (const [re, code] of CURRENCY_TOKENS) {
    if (re.test(s)) {
      currency = code;
      s = s.replace(re, "").trim();
      break;
    }
  }

  s = s.replace(/\u2212/g, "-");

  let negative = false;
  let isNegativeParen = false;
  if (s.startsWith("(") && s.endsWith(")")) {
    negative = true;
    isNegativeParen = true;
    s = s.slice(1, -1).trim();
    if (!currency) {
      for (const [re, code] of CURRENCY_TOKENS) {
        if (re.test(s)) {
          currency = code;
          s = s.replace(re, "").trim();
          break;
        }
      }
    }
  }

  if (s.startsWith("-")) {
    negative = !negative;
    s = s.slice(1).trim();
  } else if (s.startsWith("+")) {
    s = s.slice(1).trim();
  } else if (s.endsWith("-") && /\d/.test(s)) {
    negative = !negative;
    s = s.slice(0, -1).trim();
  }

  // RT-09: Check `MM` BEFORE single-letter `[KMBT]` so `$4.2MM` parses as 4,200,000!
  let isPercent = false;
  let isBps = false;
  let suffixScale: bigint | null = null;
  if (s.endsWith("%")) {
    isPercent = true;
    s = s.slice(0, -1).trim();
  } else if (/bps$/i.test(s)) {
    isBps = true;
    s = s.slice(0, -3).trim();
  } else if (/mm$/i.test(s)) {
    suffixScale = 1_000_000n;
    s = s.slice(0, -2).trim();
  } else if (/[kmbt]$/i.test(s)) {
    const ch = s[s.length - 1]!.toUpperCase();
    if (ch === "K") suffixScale = 1_000n;
    else if (ch === "M") suffixScale = 1_000_000n;
    else if (ch === "B") suffixScale = 1_000_000_000n;
    else if (ch === "T") suffixScale = 1_000_000_000_000n;
    s = s.slice(0, -1).trim();
  }

  s = s.replace(/\s+/g, "");
  if (!/^\d[\d.,]*$/.test(s)) return null;

  const localeUsed = detectTokenLocale(s, opts?.locale ?? "AUTO");
  const normalized =
    localeUsed === "EU" ? s.replace(/\./g, "").replace(",", ".") : s.replace(/,/g, "");

  const dotParts = normalized.split(".");
  if (dotParts.length > 2) return null;

  const intPartStr = dotParts[0] || "0";
  const fracPartStr = dotParts[1] ?? "";
  if (!/^\d+$/.test(intPartStr) || (fracPartStr && !/^\d+$/.test(fracPartStr))) return null;

  const displayedDecimals = fracPartStr.length;
  const clampedFrac = (fracPartStr + "000000").slice(0, DECIMAL_SCALE_DIGITS);
  let displayedAbsMicro = BigInt(intPartStr) * DECIMAL_SCALE + BigInt(clampedFrac);
  // RT2-21: Match `numberToMicro` half-away-from-zero rounding when >6 fractional digits are present!
  if (fracPartStr.length > DECIMAL_SCALE_DIGITS && Number(fracPartStr[DECIMAL_SCALE_DIGITS]!) >= 5) {
    displayedAbsMicro += 1n;
  }
  const displayedValueMicro = negative ? -displayedAbsMicro : displayedAbsMicro;

  const scaleMultiplier = isPercent || isBps ? 1n : (suffixScale ?? bannerScale);
  const valueMicro = displayedValueMicro * scaleMultiplier;

  // RT-09: If displayedDecimals >= DECIMAL_SCALE_DIGITS, quantum is 0n (closed point [v, v], never empty [v, v)!)
  const baseQuantumMicro =
    displayedDecimals < DECIMAL_SCALE_DIGITS
      ? pow10BigInt(DECIMAL_SCALE_DIGITS - displayedDecimals)
      : 0n;
  const unitStepMicro = baseQuantumMicro * scaleMultiplier;

  const interval = intervalForDisplayedValue(valueMicro, unitStepMicro, mode);

  return {
    raw: rawInput,
    valueMicro,
    displayedValueMicro,
    unitStepMicro,
    scaleMultiplier,
    displayedDecimals,
    isPercent,
    isBps,
    isZeroDash: false,
    isNegativeParen,
    currency,
    localeUsed,
    strippedSuperscript,
    interval,
  };
}

export function safeDeltaBps(deltaMicro: bigint, denom: bigint): number {
  if (denom <= 0n) return deltaMicro === 0n ? 0 : 10_000;
  // RT2-21: Proper half-away-from-zero rounding in basis points (not truncated toward zero!)
  const sign = deltaMicro < 0n ? -1n : 1n;
  const absNum = absBigInt(deltaMicro) * 10_000n;
  const rounded = ((absNum + denom / 2n) / denom) * sign;
  const maxBps = 10_000_000n;
  if (rounded > maxBps) return Number(maxBps);
  if (rounded < -maxBps) return -Number(maxBps);
  return Number(rounded);
}

/**
 * Classify a PDF financial number against an Excel model number (RT-09, RT-14, RT2-05, RT2-21 hardened!).
 */
export function classifyPdfVsExcel(opts: {
  pdf: ParsedFinancialNumber;
  excelMicro: bigint;
  excelIsPercentFmt?: boolean;
  materialityMicro?: bigint;
  materialityBps?: number;
}): {
  classification: TieOutClassification;
  severity: "RED" | "AMBER" | "GREEN";
  deltaMicro: bigint;
  outsideRoundingMicro: bigint;
  deltaBps: number;
  proofSummary: string;
  explanation: string;
} {
  const { pdf, excelMicro } = opts;
  const matMicro = opts.materialityMicro ?? 0n;
  const matBps = opts.materialityBps ?? 0;

  // RT-09 & RT2-21: Normalize Excel decimal representations for % (x100) AND bps (x10000)!
  let normExcel = excelMicro;
  if (pdf.isPercent) {
    if (opts.excelIsPercentFmt === true) {
      normExcel = excelMicro * 100n;
    } else if (opts.excelIsPercentFmt === undefined && absBigInt(excelMicro) <= 2n * DECIMAL_SCALE) {
      normExcel = excelMicro * 100n;
    }
  } else if (pdf.isBps) {
    if (opts.excelIsPercentFmt === true || absBigInt(excelMicro) < DECIMAL_SCALE) {
      normExcel = excelMicro * 10_000n;
    }
  }

  const deltaMicro = pdf.valueMicro - normExcel;
  const outsideRoundingMicro = pointDistanceToInterval(pdf.interval, normExcel);

  const denom = absBigInt(normExcel) > 0n ? absBigInt(normExcel) : absBigInt(pdf.valueMicro);
  const deltaBps = safeDeltaBps(deltaMicro, denom);

  // RT-14: Non-degenerate precision for proof strings (never displays `[$2.36M, $2.36M)` or `[24.5%, 24.6%)`!)
  const fmtBound = (m: bigint) => {
    if (pdf.isPercent) {
      return formatMicroMoney(m, { isPercent: true, decimals: Math.min(4, pdf.displayedDecimals + 1) });
    }
    // Use full dollar precision whenever interval width < $100,000 so lo & hi are ALWAYS visually distinct!
    const width = pdf.interval.hi - pdf.interval.lo;
    if (width < 100_000n * DECIMAL_SCALE) {
      return formatMicroMoney(m, { decimals: absBigInt(m) % DECIMAL_SCALE === 0n ? 0 : 2 });
    }
    return formatMicroMoney(m, { compact: true, decimals: 2 });
  };

  const loStr = fmtBound(pdf.interval.lo);
  const hiStr = fmtBound(pdf.interval.hi);
  const xlStr = fmtBound(normExcel);
  const loBr = pdf.interval.loInclusive ? "[" : "(";
  const hiBr = pdf.interval.hiInclusive ? "]" : ")";

  if (deltaMicro === 0n) {
    return {
      classification: "EXACT_MATCH",
      severity: "GREEN",
      deltaMicro: 0n,
      outsideRoundingMicro: 0n,
      deltaBps: 0,
      proofSummary: `EXACT: ${pdf.raw} === ${xlStr}`,
      explanation: `PDF figure matches Excel model to the exact micro-unit.`,
    };
  }

  if (intervalContains(pdf.interval, normExcel)) {
    return {
      classification: "ROUNDING_PLAUSIBLE",
      severity: "GREEN",
      deltaMicro,
      outsideRoundingMicro: 0n,
      deltaBps,
      proofSummary: `ROUNDING OK: ${loBr}${loStr}, ${hiStr}${hiBr} ∋ ${xlStr} ✓`,
      explanation: `Displayed PDF value ${pdf.raw} is mathematically consistent with Excel value ${xlStr} under the active rounding interval.`,
    };
  }

  // RT2-05: Exact open half-way tie-break boundary (`outsideRoundingMicro === 0n` while excluded by open bracket!)
  if (outsideRoundingMicro === 0n) {
    return {
      classification: "ROUNDING_TIEBREAK_BOUNDARY",
      severity: "AMBER",
      deltaMicro,
      outsideRoundingMicro: 0n,
      deltaBps,
      proofSummary: `TIE-BREAK BOUNDARY: Excel ${xlStr} hits exact open bound of ${loBr}${loStr}, ${hiStr}${hiBr} (> $0; check rounding mode)`,
      explanation: `Excel value ${xlStr} sits on the exact half-way tie-break boundary excluded by the active rounding mode (e.g. Half-Away vs Banker's Half-to-Even). Confirm the deck's rounding convention.`,
    };
  }

  if (normExcel !== 0n && intervalContains(negateInterval(pdf.interval), normExcel)) {
    return {
      classification: "SIGN_FLIP",
      severity: "AMBER",
      deltaMicro,
      outsideRoundingMicro,
      deltaBps,
      proofSummary: `SIGN FLIP: PDF ${pdf.raw} vs Excel ${xlStr}`,
      explanation: `Magnitude matches within rounding, but sign is inverted (common when outflows are presented positive in tables vs negative in Excel).`,
    };
  }

  // RT-14 & RT2-21: Magnitude floor (>= $10,000 on the larger side) prevents tiny incidental numbers from false scale-flip alerts!
  const maxMag = absBigInt(pdf.valueMicro) > absBigInt(normExcel) ? absBigInt(pdf.valueMicro) : absBigInt(normExcel);
  if (!pdf.isPercent && normExcel !== 0n && maxMag >= 10_000n * DECIMAL_SCALE) {
    for (const factor of [1_000n, 1_000_000n]) {
      if (
        intervalContains(scaleInterval(pdf.interval, factor), normExcel) ||
        intervalContains(pdf.interval, normExcel * factor) ||
        intervalContains(negateInterval(scaleInterval(pdf.interval, factor)), normExcel)
      ) {
        const multLabel = factor === 1_000n ? "1,000× ($K vs $M)" : "1,000,000× ($1 vs $M)";
        return {
          classification: "UNIT_SCALE_FLIP",
          severity: "RED",
          deltaMicro,
          outsideRoundingMicro,
          deltaBps,
          proofSummary: `UNIT FLIP (${multLabel}): PDF ${pdf.raw} vs Excel ${xlStr}`,
          explanation: `Values differ by an exact ${multLabel} scale factor — likely a wrong table header banner ("in thousands" vs "in millions") or Excel numFmt scaling error.`,
        };
      }
    }
  }

  const absOutside = absBigInt(outsideRoundingMicro);
  const absBps = Math.abs(deltaBps);
  const belowAbsMat = matMicro > 0n && absOutside < matMicro;
  const belowBpsMat = matBps > 0 && absBps < matBps;
  if (belowAbsMat || belowBpsMat) {
    return {
      classification: "IMMATERIAL_VARIANCE",
      severity: "AMBER",
      deltaMicro,
      outsideRoundingMicro,
      deltaBps,
      proofSummary: `IMMATERIAL: Δ ${fmtBound(deltaMicro)} (${fmtBound(outsideRoundingMicro)} outside rounding, below materiality)`,
      explanation: `Outside rounding interval ${loBr}${loStr}, ${hiStr}${hiBr}, but within configured materiality tolerance.`,
    };
  }

  const unitDelta = pdf.unitStepMicro > 0n ? absBigInt(deltaMicro) / pdf.unitStepMicro : 0n;
  const pdfDigits = absBigInt(pdf.valueMicro / (pdf.unitStepMicro || 1n)).toString().split("").sort().join("");
  const xlDigits = absBigInt(normExcel / (pdf.unitStepMicro || 1n)).toString().split("").sort().join("");
  const isMod9 =
    !pdf.isPercent &&
    pdf.unitStepMicro > 0n &&
    absBigInt(deltaMicro) % pdf.unitStepMicro === 0n &&
    unitDelta >= 9n &&
    unitDelta % 9n === 0n &&
    pdfDigits.length >= 2 &&
    pdfDigits === xlDigits;

  if (isMod9) {
    return {
      classification: "TRANSPOSITION_MOD9",
      severity: "RED",
      deltaMicro,
      outsideRoundingMicro,
      deltaBps,
      proofSummary: `BREAK (MOD-9 TRANSPOSITION): Δ ${fmtBound(deltaMicro)} (${(deltaBps / 100).toFixed(2)}%) outside ${loBr}${loStr}, ${hiStr}${hiBr}`,
      explanation: `Material break whose exact variance is divisible by 9 with permuted digits — classic signature of a manual digit transposition.`,
    };
  }

  return {
    classification: "MATERIAL_BREAK",
    severity: "RED",
    deltaMicro,
    outsideRoundingMicro,
    deltaBps,
    proofSummary: `MATERIAL BREAK: PDF ${pdf.raw} vs Excel ${xlStr} (≥${fmtBound(outsideRoundingMicro)} outside ${loBr}${loStr}, ${hiStr}${hiBr})`,
    explanation: `Excel value ${xlStr} falls outside PDF rounding interval ${loBr}${loStr}, ${hiStr}${hiBr} by at least ${fmtBound(outsideRoundingMicro)} (${(deltaBps / 100).toFixed(2)}%).`,
  };
}
