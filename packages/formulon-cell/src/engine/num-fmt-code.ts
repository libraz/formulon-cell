import type { NegativeStyle, NumFmt } from '../store/store.js';

const currencyToken = (symbol: string): string => {
  // Excel stores the yen as a quoted literal rather than a locale tag.
  if (symbol === '¥') return '"¥"';
  const lcid = symbol === '¥' ? '411' : symbol === '€' ? '407' : symbol === '£' ? '809' : '409';
  return `[$${symbol}-${lcid}]`;
};

/** Built-in number-format codes as the workbook's locale renders them. */
export interface NumFmtCodeSource {
  getNumFmtCode(numFmtId: number): string | null;
}

/** Built-in accounting ids: 0 and 2 decimals, without and with the currency symbol. */
const ACCOUNTING_NO_SYMBOL_ID = 43;
const ACCOUNTING_SYMBOL_ID = 44;
/** en-US rendering of id 44, used when no workbook supplies its locale's template. */
const DEFAULT_ACCOUNTING_TEMPLATE = '_("$"* #,##0.00_);_("$"* \\(#,##0.00\\);_("$"* "-"??_);_(@_)';

/** Build an accounting code from the locale's 2-decimal template (id 43 or 44),
 *  substituting the decimal places and the currency symbol. */
export function accountingFormatCode(
  decimals: number,
  symbol: string,
  templates?: NumFmtCodeSource | null,
): string {
  const template =
    templates?.getNumFmtCode(symbol ? ACCOUNTING_SYMBOL_ID : ACCOUNTING_NO_SYMBOL_ID) ||
    (symbol ? DEFAULT_ACCOUNTING_TEMPLATE : DEFAULT_ACCOUNTING_TEMPLATE.replaceAll('"$"', ''));
  const code = withDecimalPlaces(template, decimals);
  // The template's own currency is its only quoted literal besides the zero dash.
  const templateSymbol = [...code.matchAll(/"([^"]*)"/g)].find((m) => m[1] !== '-')?.[0];
  return templateSymbol ? code.replaceAll(templateSymbol, `"${symbol.replaceAll('"', '')}"`) : code;
}

/** Rewrite every amount (and an accounting zero dash) of a code to `decimals` places. */
function withDecimalPlaces(code: string, decimals: number): string {
  const dec = '0'.repeat(decimals);
  return code
    .replace(/#,##0(?:\.0+)?/g, dec ? `#,##0.${dec}` : '#,##0')
    .replace(/"-"\?*/g, `"-"${'?'.repeat(decimals)}`);
}

/** The currency or accounting format `fmt` with `decimals` places, keeping its code's layout. */
export function numFmtWithDecimals<T extends Extract<NumFmt, { kind: 'currency' | 'accounting' }>>(
  fmt: T,
  decimals: number,
): T {
  return {
    ...fmt,
    decimals,
    ...(fmt.pattern === undefined ? {} : { pattern: withDecimalPlaces(fmt.pattern, decimals) }),
  };
}

/** Translate a UI NumFmt to the format-code string spreadsheets persist. Returns
 *  null when the format is "general" — caller should use built-in numFmtId 0.
 *  `templates` supplies the workbook's locale codes for accounting formats. */
export function numFmtToFormatCode(
  fmt: NumFmt | undefined,
  templates?: NumFmtCodeSource | null,
): string | null {
  if (!fmt || fmt.kind === 'general') return null;
  switch (fmt.kind) {
    case 'fixed': {
      const dec = '0'.repeat(fmt.decimals);
      const body = dec ? `0.${dec}` : '0';
      const positive = fmt.thousands ? `#,##${body}` : body;
      if (fmt.trailingPad && (fmt.negativeStyle === undefined || fmt.negativeStyle === 'minus')) {
        return `${positive}_ `;
      }
      if (fmt.trailingPad && fmt.negativeStyle === 'red') {
        return joinFormatSections(`${positive}_ `, `[Red]\\-${positive}\\ `);
      }
      return withNegativeSection(positive, fmt.negativeStyle);
    }
    case 'currency': {
      if (fmt.pattern !== undefined) return fmt.pattern;
      const dec = '0'.repeat(fmt.decimals);
      const body = dec ? `0.${dec}` : '0';
      const sym = fmt.symbol ?? '$';
      return withNegativeSection(
        `${currencyToken(sym)}#,##${body}`,
        fmt.negativeStyle,
        `${currencyToken(sym)}\\-#,##${body}`,
      );
    }
    case 'percent': {
      const dec = '0'.repeat(fmt.decimals);
      return dec ? `0.${dec}%` : '0%';
    }
    case 'scientific': {
      const dec = '0'.repeat(fmt.decimals);
      return dec ? `0.${dec}E+00` : '0E+00';
    }
    case 'accounting':
      return fmt.pattern ?? accountingFormatCode(fmt.decimals, fmt.symbol ?? '$', templates);
    case 'date':
    case 'time':
    case 'datetime':
    case 'special':
    case 'custom':
      return fmt.pattern;
    case 'text':
      return '@';
    default:
      return null;
  }
}

/** Translate the OOXML format-code string back into a UI NumFmt. Conservative:
 *  unknown patterns surface as `custom`. */
export function formatCodeToNumFmt(code: string): NumFmt | null {
  if (!code || code === 'General') return null;
  // Kinds that carry a pattern keep the code verbatim so quoted literals,
  // locale tags and padding survive a load/save round trip.
  const original = code.trim();
  const rawSections = splitFormatSections(code);
  const negativeStyle = negativeStyleFromSections(rawSections);
  const normalized = normalizeFormatCode(code);
  if (!normalized || normalized === 'General') return null;
  code = normalized;
  const probe = firstFormatSection(code);
  if (code === '@') return { kind: 'text' };
  // Percent
  const pctMatch = probe.match(/^0(?:\.(0+))?%$/);
  if (pctMatch) {
    return { kind: 'percent', decimals: pctMatch[1] ? pctMatch[1].length : 0 };
  }
  // Scientific
  const sciMatch = probe.match(/^0(?:\.(0+))?E\+0+$/);
  if (sciMatch) {
    return { kind: 'scientific', decimals: sciMatch[1] ? sciMatch[1].length : 0 };
  }
  // Accounting formats generated by desktop spreadsheets commonly use `_` spacing and `*`
  // fill directives. After normalization they collapse to a currency-like
  // first section, while the original semicolon sections identify accounting.
  // The symbol leads in most locales and trails in de/fr; no symbol is Comma style.
  const accountingMatch = probe.match(
    /^(?:"([^"]+)"|([^#0?,.]+))?#,##0(?:\.(0+))?(?:\s*(?:"([^"]+)"|([^#0?,.\s]+)))?$/,
  );
  if (accountingMatch && code.includes(';') && /"-"|-\?\?|;@/.test(code)) {
    const symbol = (
      accountingMatch[1] ??
      accountingMatch[2] ??
      accountingMatch[4] ??
      accountingMatch[5] ??
      ''
    ).trim();
    return {
      kind: 'accounting',
      decimals: accountingMatch[3] ? accountingMatch[3].length : 0,
      symbol,
      pattern: original,
    };
  }
  // Currency: "$#,##0.00", "¥#,##0", or OOXML locale-tagged [$¥-411]#,##0.
  const curMatch = probe.match(/^(?:"([^"]+)"|([^#0?,.]+))#,##0(?:\.(0+))?$/);
  if (curMatch) {
    const symbol = (curMatch[1] ?? curMatch[2] ?? '$').trim();
    return {
      kind: 'currency',
      decimals: curMatch[3] ? curMatch[3].length : 0,
      symbol,
      ...(negativeStyle === 'minus' ? {} : { negativeStyle }),
      pattern: original,
    };
  }
  // Fixed with thousands
  const trailingPad =
    (negativeStyle === 'minus' || negativeStyle === 'red') && /_ $/.test(rawSections[0] ?? '');
  const tFixMatch = probe.match(/^#,##0(?:\.(0+))?$/);
  if (tFixMatch) {
    return {
      kind: 'fixed',
      decimals: tFixMatch[1] ? tFixMatch[1].length : 0,
      thousands: true,
      ...(negativeStyle === 'minus' ? {} : { negativeStyle }),
      ...(trailingPad ? { trailingPad } : {}),
    };
  }
  // Plain fixed
  const fixMatch = probe.match(/^0(?:\.(0+))?$/);
  if (fixMatch) {
    return {
      kind: 'fixed',
      decimals: fixMatch[1] ? fixMatch[1].length : 0,
      ...(negativeStyle === 'minus' ? {} : { negativeStyle }),
      ...(trailingPad ? { trailingPad } : {}),
    };
  }
  if (isSpecialFormatCode(code)) return { kind: 'special', pattern: original };
  const tokens = dateTimeTokens(firstFormatSection(original));
  const hasTime = /[hs]/i.test(tokens);
  // `m` is minutes next to hours or seconds, and a month otherwise.
  const hasDate = /[yd]|g{1,3}e/i.test(tokens) || (/m/i.test(tokens) && !hasTime);
  if (hasDate && hasTime) return { kind: 'datetime', pattern: original };
  if (hasTime) return { kind: 'time', pattern: original };
  if (hasDate) return { kind: 'date', pattern: original };
  return { kind: 'custom', pattern: original };
}

/** The date/time tokens of one format section, without literals and tags. */
function dateTimeTokens(section: string): string {
  return section
    .replace(/"[^"]*"/g, '')
    .replace(/\\./g, '')
    .replace(/\[([hms])+\]/gi, '$1')
    .replace(/\[[^\]]*\]/g, '')
    .replace(/[_*]./g, '')
    .replace(/AM\/PM|A\/P/gi, '')
    .replace(/B[12]/g, '');
}

function isSpecialFormatCode(code: string): boolean {
  const sections = splitFormatSections(code).map((section) =>
    normalizeFormatCode(section.replace(/^\s*\[(?:>=|<=|<>|=|>|<)\s*-?\d+(?:\.\d+)?\s*\]/, '')),
  );
  return sections.some((section) => {
    if (/\[DBNum[123]\]/i.test(section)) return true;
    if (/^0{2,}$/.test(section)) return true;
    return /^(?:[() +△▲-]*[0#?]+[() +△▲0#?-]*)+$/.test(section) && /[-()]/.test(section);
  });
}

function splitFormatSections(s: string): string[] {
  const out: string[] = [];
  let buf = '';
  let inQuote = false;
  let inBracket = false;
  for (let i = 0; i < s.length; i += 1) {
    const ch = s[i];
    if (ch === '\\' && i + 1 < s.length) {
      buf += ch + s[i + 1];
      i += 1;
      continue;
    }
    if (!inBracket && ch === '"') {
      inQuote = !inQuote;
      buf += ch;
      continue;
    }
    if (!inQuote && ch === '[') {
      inBracket = true;
      buf += ch;
      continue;
    }
    if (inBracket && ch === ']') {
      inBracket = false;
      buf += ch;
      continue;
    }
    if (!inQuote && !inBracket && ch === ';') {
      out.push(buf);
      buf = '';
      continue;
    }
    buf += ch;
  }
  out.push(buf);
  return out;
}

function withNegativeSection(
  positive: string,
  style: NegativeStyle | undefined,
  /** The positive code with its minus after the currency symbol. */
  symbolMinus = `-${positive}`,
): string {
  switch (style) {
    // `_)` pads positives by a paren's width so they align with parenthesized negatives.
    case 'parens':
      return joinFormatSections(`${positive}_)`, `\\(${positive}\\)`);
    case 'red':
      return joinFormatSections(positive, `[Red]-${positive}`);
    case 'red-parens':
      return joinFormatSections(`${positive}_)`, `[Red]\\(${positive}\\)`);
    case 'red-plain':
      return joinFormatSections(positive, `[Red]${positive}`);
    case 'symbol-minus':
      return joinFormatSections(positive, symbolMinus);
    case 'red-symbol-minus':
      return joinFormatSections(positive, `[Red]${symbolMinus}`);
    case 'triangle':
      return joinFormatSections(positive, `"△ "${positive}`);
    case 'triangle-filled':
      return joinFormatSections(positive, `"▲ "${positive}`);
    default:
      return positive;
  }
}

function joinFormatSections(...sections: string[]): string {
  return sections.join(';');
}

function negativeStyleFromSections(sections: string[]): NegativeStyle {
  const negative = sections[1];
  if (!negative) return 'minus';
  const red = /\[(?:Red|Color3)\]/i.test(negative);
  const normalized = normalizeFormatCode(negative).trim();
  const parens = normalized.startsWith('(') && normalized.endsWith(')');
  if (red && parens) return 'red-parens';
  const unsigned = normalized.replace(/\[(?:Red|Color3)\]/gi, '').trim();
  if (unsigned.startsWith('△')) return 'triangle';
  if (unsigned.startsWith('▲')) return 'triangle-filled';
  const symbolFirst = /^[^0#?-]+-/.test(unsigned);
  if (red) {
    if (unsigned.startsWith('-')) return 'red';
    return symbolFirst ? 'red-symbol-minus' : /^[^0#?]*-/.test(unsigned) ? 'red' : 'red-plain';
  }
  if (parens) return 'parens';
  return symbolFirst ? 'symbol-minus' : 'minus';
}

function firstFormatSection(code: string): string {
  let out = '';
  let inQuote = false;
  let inBracket = false;
  for (let i = 0; i < code.length; i += 1) {
    const ch = code[i];
    if (ch === '\\' && i + 1 < code.length) {
      out += ch + code[i + 1];
      i += 1;
      continue;
    }
    if (!inBracket && ch === '"') {
      inQuote = !inQuote;
      out += ch;
      continue;
    }
    if (!inQuote && ch === '[') {
      inBracket = true;
      out += ch;
      continue;
    }
    if (inBracket && ch === ']') {
      inBracket = false;
      out += ch;
      continue;
    }
    if (!inQuote && !inBracket && ch === ';') return out;
    out += ch;
  }
  return out;
}

function normalizeFormatCode(code: string): string {
  return code
    .replace(/\[\$([^\]-]+)(?:-[^\]]+)?\]/g, '$1')
    .replace(/\[\$-[^\]]+\]/g, '')
    .replace(/\[(?:Red|Green|Blue|Black|White|Yellow|Magenta|Cyan|Color\d+)\]/gi, '')
    .replace(/"([^"]*)"/g, '$1')
    .replace(/_.|\\ /g, '')
    .replace(/\*./g, '')
    .replace(/\\(.)/g, '$1')
    .trim();
}

/* ---------- Color helpers ---------- */
