import { afterEach, describe, expect, it, vi } from 'vitest';
import { formatNumber, numberFormatPaint } from '../../../src/format/number-format.js';

describe('formatNumber', () => {
  it('returns the input as a string for non-finite numbers', () => {
    expect(formatNumber(Number.NaN, undefined)).toBe('NaN');
    expect(formatNumber(Number.POSITIVE_INFINITY, undefined)).toBe('Infinity');
  });

  it('uses general formatting when no format is supplied', () => {
    expect(formatNumber(1234.5, undefined)).toBe('1234.5');
  });

  it.each(['en-US', 'ja-JP', 'de-DE', 'fr-FR', 'zh-CN', 'ko-KR', 'th-TH'])(
    'keeps explicit General consistent with implicit General for %s',
    (locale) => {
      for (const value of [0, 0.125, 1e-20, 1e-9, 1e11, -1e11]) {
        expect(formatNumber(value, { kind: 'general' }, locale)).toBe(
          formatNumber(value, undefined, locale),
        );
      }
    },
  );

  it('applies fixed decimals', () => {
    expect(formatNumber(1.5, { kind: 'fixed', decimals: 3 })).toBe('1.500');
    expect(formatNumber(1.2345, { kind: 'fixed', decimals: 2 })).toBe('1.23');
    expect(formatNumber(1234.5, { kind: 'fixed', decimals: 2, thousands: true })).toBe('1,234.50');
  });

  it('solves fraction formats instead of printing ?/? verbatim (H-3)', () => {
    expect(formatNumber(1.5, { kind: 'custom', pattern: '# ?/?' })).toBe('1 1/2');
    expect(formatNumber(0.5, { kind: 'custom', pattern: '# ?/?' })).toBe('1/2');
    expect(formatNumber(2.25, { kind: 'custom', pattern: '# ??/??' })).toBe('2 1/4');
    // Fixed denominator: 0.625 in eighths → 5/8.
    expect(formatNumber(0.625, { kind: 'custom', pattern: '# ?/8' })).toBe('5/8');
    // Whole number → no fraction shown.
    expect(formatNumber(3, { kind: 'custom', pattern: '# ?/?' })).toBe('3');
    // Negative keeps its sign.
    expect(formatNumber(-1.5, { kind: 'custom', pattern: '# ?/?' })).toBe('-1 1/2');
  });

  it('zero-pads the scientific exponent to two digits (H-4)', () => {
    expect(formatNumber(12345, { kind: 'scientific', decimals: 2 })).toBe('1.23E+04');
    expect(formatNumber(0.00012, { kind: 'scientific', decimals: 2 })).toBe('1.20E-04');
    // Already ≥ 2 exponent digits stays unchanged.
    expect(formatNumber(1.23e15, { kind: 'scientific', decimals: 2 })).toBe('1.23E+15');
  });

  it.each([
    ['en-US', '.'],
    ['ja-JP', '.'],
    ['de-DE', ','],
    ['fr-FR', ','],
    ['zh-CN', '.'],
    ['ko-KR', '.'],
    ['th-TH', '.'],
  ] as const)('localizes built-in Scientific mantissas for %s', (locale, decimal) => {
    const fmt = { kind: 'scientific' as const, decimals: 2 };
    expect(formatNumber(-12345.678, fmt, locale)).toBe(`-1${decimal}23E+04`);
    expect(formatNumber(-0.00012, fmt, locale)).toBe(`-1${decimal}20E-04`);
    expect(formatNumber(1234567890123, fmt, locale)).toBe(`1${decimal}23E+12`);
  });

  it('renders elapsed-time formats without wrapping at 24h/60 (H-5)', () => {
    // 1.5 days = 36 hours. [h] must show 36, not 12.
    expect(formatNumber(1.5, { kind: 'custom', pattern: '[h]:mm:ss' })).toBe('36:00:00');
    // 90 minutes = 0.0625 days → [m] = 90, [mm]:ss stays within its unit.
    expect(formatNumber(90 / 1440, { kind: 'custom', pattern: '[m]:ss' })).toBe('90:00');
    // 1h30m45s → total seconds for [s].
    const serial = (1 * 3600 + 30 * 60 + 45) / 86400;
    expect(formatNumber(serial, { kind: 'custom', pattern: '[s]' })).toBe('5445');
    // [hh] zero-pads to at least two digits.
    expect(formatNumber(5 / 24, { kind: 'custom', pattern: '[hh]:mm' })).toBe('05:00');
  });

  it('renders five-m month tokens as a single month initial', () => {
    expect(formatNumber(45651, { kind: 'custom', pattern: 'mmmm' }, 'en-US')).toBe('December');
    expect(formatNumber(45651, { kind: 'custom', pattern: 'mmmmm' }, 'en-US')).toBe('D');
  });

  it('matches Excel 1900 date serials before the leap-year bug boundary', () => {
    expect(formatNumber(1, { kind: 'custom', pattern: 'yyyy-mm-dd' })).toBe('1900-01-01');
    expect(formatNumber(59, { kind: 'custom', pattern: 'yyyy-mm-dd' })).toBe('1900-02-28');
    expect(formatNumber(60, { kind: 'custom', pattern: 'yyyy-mm-dd' })).toBe('1900-02-29');
    expect(formatNumber(61, { kind: 'custom', pattern: 'yyyy-mm-dd' })).toBe('1900-03-01');
  });

  it.each(['en-US', 'ja-JP', 'de-DE', 'fr-FR', 'zh-CN', 'ko-KR', 'th-TH'])(
    'recognizes uppercase time tokens without changing literal case for %s',
    (locale) => {
      expect(formatNumber(0.5, { kind: 'custom', pattern: 'HH:MM:SS' }, locale)).toBe('12:00:00');
      expect(formatNumber(0.5, { kind: 'custom', pattern: 'hh:mm AM/PM' }, locale)).toBe(
        '12:00 PM',
      );
      expect(formatNumber(0.5, { kind: 'custom', pattern: 'HH" MM" \\M' }, locale)).toBe('12 MM M');
    },
  );

  it('renders scientific and engineering notation instead of E+0 verbatim (H-6)', () => {
    // Engineering: 3 integer placeholders → exponent stepped in multiples of 3.
    expect(formatNumber(12345, { kind: 'custom', pattern: '##0.0E+0' })).toBe('12.3E+3');
    expect(formatNumber(0.00012345, { kind: 'custom', pattern: '##0.0E+0' })).toBe('123.5E-6');
    // Plain scientific custom pattern.
    expect(formatNumber(12345, { kind: 'custom', pattern: '0.00E+00' })).toBe('1.23E+04');
    // Negative keeps its sign; exponent sign spec `E-` omits the plus.
    expect(formatNumber(-12345, { kind: 'custom', pattern: '0.0E-0' })).toBe('-1.2E4');
  });

  it('localizes custom scientific mantissas without changing section syntax', () => {
    expect(formatNumber(12345, { kind: 'custom', pattern: '0.00E+00' }, 'de-DE')).toBe('1,23E+04');
    expect(formatNumber(-12345, { kind: 'custom', pattern: '0.0E-0' }, 'fr-FR')).toBe('-1,2E4');
  });

  it('distributes digits across multi-run integer patterns (M-1)', () => {
    // Phone number: digits spread right-to-left across the placeholder runs.
    expect(formatNumber(1234567890, { kind: 'custom', pattern: '000-000-0000' })).toBe(
      '123-456-7890',
    );
    // SSN-style grouping.
    expect(formatNumber(123456789, { kind: 'custom', pattern: '000-00-0000' })).toBe('123-45-6789');
    // A plain grouped pattern is NOT treated as multi-run.
    expect(formatNumber(1234567, { kind: 'custom', pattern: '#,##0' })).toBe('1,234,567');
  });

  it('renders currency with prefix symbol and respects negatives', () => {
    expect(formatNumber(99, { kind: 'currency', decimals: 2, symbol: '$' })).toBe('$99.00');
    expect(formatNumber(-99, { kind: 'currency', decimals: 0, symbol: '€' })).toBe('-€99');
  });

  it('renders Excel-style negative number variants', () => {
    expect(formatNumber(-99, { kind: 'fixed', decimals: 0, negativeStyle: 'parens' })).toBe('(99)');
    expect(formatNumber(-99, { kind: 'fixed', decimals: 0, negativeStyle: 'red' })).toBe('-99');
    expect(
      formatNumber(-99, {
        kind: 'currency',
        decimals: 0,
        symbol: '$',
        negativeStyle: 'red-parens',
      }),
    ).toBe('($99)');
  });

  it('renders the red-plain and triangle negative styles', () => {
    expect(formatNumber(-1234, { kind: 'fixed', decimals: 0, negativeStyle: 'red-plain' })).toBe(
      '1234',
    );
    expect(formatNumber(-1234, { kind: 'fixed', decimals: 0, negativeStyle: 'triangle' })).toBe(
      '△ 1234',
    );
    expect(
      formatNumber(-1234, { kind: 'fixed', decimals: 0, negativeStyle: 'triangle-filled' }),
    ).toBe('▲ 1234');
    expect(
      formatNumber(-1234, {
        kind: 'currency',
        decimals: 0,
        symbol: '¥',
        negativeStyle: 'triangle',
      }),
    ).toBe('△ ¥1,234');
  });

  it('puts the minus after the currency symbol for the symbol-minus styles', () => {
    for (const negativeStyle of ['symbol-minus', 'red-symbol-minus'] as const) {
      expect(
        formatNumber(-1234, { kind: 'currency', decimals: 0, symbol: '¥', negativeStyle }, 'ja-JP'),
      ).toBe('¥-1,234');
    }
    expect(formatNumber(-1234, { kind: 'currency', decimals: 0, symbol: '¥' }, 'ja-JP')).toBe(
      '-¥1,234',
    );
  });

  it('falls back to "$" when currency symbol is missing', () => {
    expect(formatNumber(7.5, { kind: 'currency', decimals: 1 })).toBe('$7.5');
  });

  it('renders percent values', () => {
    expect(formatNumber(0.25, { kind: 'percent', decimals: 0 })).toBe('25%');
    expect(formatNumber(0.1234, { kind: 'percent', decimals: 2 })).toBe('12.34%');
  });

  it('does not scale for percent signs inside quoted custom literals', () => {
    expect(formatNumber(0.25, { kind: 'custom', pattern: '0%' })).toBe('25%');
    expect(formatNumber(0.25, { kind: 'custom', pattern: '0"%"' })).toBe('0%');
  });

  it('renders spreadsheet locale-tagged currency custom formats', () => {
    const fmt = { kind: 'custom' as const, pattern: '[$¥-411]#,##0;[Red]-[$¥-411]#,##0' };
    expect(formatNumber(1234, fmt, 'ja-JP')).toBe('¥1,234');
    expect(formatNumber(-1234, fmt, 'ja-JP')).toBe('-¥1,234');
  });

  it('renders Special category masks without losing the category semantics', () => {
    expect(formatNumber(12345, { kind: 'special', pattern: '00000' })).toBe('12345');
    expect(formatNumber(123456789, { kind: 'special', pattern: '00000-0000' })).toBe('12345-6789');
    expect(formatNumber(123456789, { kind: 'special', pattern: '000-00-0000' })).toBe(
      '123-45-6789',
    );
  });

  it('hides spreadsheet accounting spacing and fill directives in custom output', () => {
    const fmt = {
      kind: 'custom' as const,
      pattern: '_-"$"* #,##0.00_-;-"$"* #,##0.00_-;_-"$"* "-"??_-;_-@_-',
    };
    expect(formatNumber(1234, fmt)).toBe('$1,234.00');
    expect(formatNumber(-1234, fmt)).toBe('-$1,234.00');
  });
});

describe('numberFormatPaint', () => {
  const accounting = '_ "¥"* #,##0_ ;_ "¥"* \\-#,##0_ ;_ "¥"* "-"_ ;_ @_ ';

  it('reads the colour tag of the section that renders the value', () => {
    expect(numberFormatPaint('#,##0;[Red]-#,##0', -1).color).toBe('#ff0000');
    expect(numberFormatPaint('#,##0;[Red]-#,##0', 1).color).toBeUndefined();
    expect(numberFormatPaint('[Blue]0;[Red]-0;[Green]0', 0).color).toBe('#00ff00');
    expect(numberFormatPaint('[Color10]0', 3).color).toBe('#008000');
    expect(numberFormatPaint('[>100][Magenta]0;[Cyan]0', 150).color).toBe('#ff00ff');
    expect(numberFormatPaint('[>100][Magenta]0;[Cyan]0', 50).color).toBe('#00ffff');
  });

  it('ignores locale and condition tags that are not colours', () => {
    expect(numberFormatPaint('[$-411]ge.m.d', 45000).color).toBeUndefined();
  });

  it('splits an accounting fill after its leading literal', () => {
    expect(numberFormatPaint(accounting, 1234).fill).toEqual({ char: ' ', lead: ' ¥' });
    expect(numberFormatPaint(accounting, -1234).fill).toEqual({ char: ' ', lead: ' ¥' });
    expect(numberFormatPaint('_ * #,##0_ ;_ * \\-#,##0_ ', 1).fill).toEqual({
      char: ' ',
      lead: ' ',
    });
  });

  it('splits a fill before its trailing literal when the lead holds placeholders', () => {
    expect(numberFormatPaint('0**', 12).fill).toEqual({ char: '*', trail: '' });
    expect(numberFormatPaint('0*-"kg"', 12).fill).toEqual({ char: '-', trail: 'kg' });
  });

  it('reports no fill when neither side is literal or no fill exists', () => {
    expect(numberFormatPaint('0* 0', 1).fill).toBeUndefined();
    expect(numberFormatPaint('#,##0', 1).fill).toBeUndefined();
    expect(numberFormatPaint('"a*b"0', 1).fill).toBeUndefined();
  });
});

describe('formatNumber date systems', () => {
  const ymd = { kind: 'date', pattern: 'yyyy-mm-dd' } as const;

  it('renders the same serial as different dates in each system', () => {
    expect(formatNumber(45292, ymd)).toBe('2024-01-01');
    expect(formatNumber(43830, ymd, 'en-US', true)).toBe('2024-01-01');
    expect(formatNumber(0, ymd, 'en-US', true)).toBe('1904-01-01');
  });

  it('threads the date system through custom date patterns', () => {
    const custom = { kind: 'custom', pattern: 'yyyy/mm/dd h:mm' } as const;
    expect(formatNumber(43830.5, custom, 'en-US', true)).toBe('2024/01/01 12:00');
  });

  it('renders nothing for a negative serial in the 1904 system', () => {
    expect(formatNumber(-1, ymd, 'en-US', true)).toBe('');
  });
});

describe('date name formatting', () => {
  afterEach(() => {
    vi.restoreAllMocks();
  });

  function spyOnDateTimeFormatGetter() {
    // Intl exposes format as a native getter, while TypeScript types it as a method.
    const prototype = Intl.DateTimeFormat.prototype as unknown as { readonly format: unknown };
    return vi.spyOn(prototype, 'format', 'get');
  }

  async function loadFreshFormatNumber() {
    vi.resetModules();
    return import('../../../src/format/number-format.js');
  }

  it('does not construct or invoke date-name formatters for numeric-only date and time patterns', async () => {
    const dateTimeConstructor = vi.spyOn(Intl, 'DateTimeFormat');
    const formatGetter = spyOnDateTimeFormatGetter();
    const { formatNumber: formatFresh } = await loadFreshFormatNumber();

    expect(formatFresh(45292, { kind: 'date', pattern: 'yyyy-mm-dd' }, 'en-US')).toBe('2024-01-01');
    expect(formatFresh(0.5, { kind: 'time', pattern: 'hh:mm' }, 'en-US')).toBe('12:00');
    expect(dateTimeConstructor).not.toHaveBeenCalled();
    expect(formatGetter).not.toHaveBeenCalled();
  });

  it('builds only requested name tables, then reuses them by locale and width', async () => {
    const dateTimeConstructor = vi.spyOn(Intl, 'DateTimeFormat');
    const formatGetter = spyOnDateTimeFormatGetter();
    const { formatNumber: formatFresh } = await loadFreshFormatNumber();
    const longNames = { kind: 'custom', pattern: 'dddd mmmm' } as const;
    const shortNames = { kind: 'custom', pattern: 'ddd mmm' } as const;

    expect(formatFresh(45651, longNames, 'en-US')).toBe('Wednesday December');
    expect(dateTimeConstructor).toHaveBeenCalledTimes(2);
    expect(formatGetter).toHaveBeenCalledTimes(19);

    expect(formatFresh(45652, longNames, 'en-US')).toBe('Thursday December');
    expect(formatGetter).toHaveBeenCalledTimes(19);

    expect(formatFresh(45651, shortNames, 'en-US')).toBe('Wed Dec');
    expect(dateTimeConstructor).toHaveBeenCalledTimes(4);
    expect(formatGetter).toHaveBeenCalledTimes(38);

    const germanDate = formatFresh(45651, longNames, 'de-DE');
    expect(germanDate).toBe('Mittwoch Dezember');
    expect(dateTimeConstructor).toHaveBeenCalledTimes(6);
    expect(formatGetter).toHaveBeenCalledTimes(57);

    expect(formatFresh(45651, longNames, 'not a locale')).toBe('Wednesday December');
    expect(formatGetter).toHaveBeenCalledTimes(57);
  });

  it('evicts old locale name tables after the bounded LRU fills', async () => {
    const formatGetter = spyOnDateTimeFormatGetter();
    const { formatNumber: formatFresh } = await loadFreshFormatNumber();
    const weekday = { kind: 'custom', pattern: 'dddd' } as const;

    expect(formatFresh(45651, weekday, 'en-US')).toBe('Wednesday');
    const locales = Array.from({ length: 128 }, (_, index) => `en-US-u-ca-gregory-x-v${index}`);
    for (const locale of locales) formatFresh(45651, weekday, locale);
    expect(formatGetter).toHaveBeenCalledTimes(7 * 129);

    expect(formatFresh(45652, weekday, 'en-US')).toBe('Thursday');
    expect(formatGetter).toHaveBeenCalledTimes(7 * 130);
  });
});

describe('formatNumber date names under ja', () => {
  const serial = 46329; // 2026-11-03, Tuesday
  const f = (pattern: string, locale = 'ja-JP') =>
    formatNumber(serial, { kind: 'custom', pattern } as const, locale);

  it('renders unlabelled month and day names in English', () => {
    expect(f('mmm')).toBe('Nov');
    expect(f('mmmm')).toBe('November');
    expect(f('mmmmm')).toBe('N');
    expect(f('ddd')).toBe('Tue');
    expect(f('dddd')).toBe('Tuesday');
    expect(f('d-mmm')).toBe('3-Nov');
  });

  it('keeps aaa/aaaa Japanese and honours locale tags', () => {
    expect(f('aaa')).toBe('火');
    expect(f('aaaa')).toBe('火曜日');
    expect(f('[$-411]mmm')).toBe('11月');
    expect(f('[$-ja-JP]dddd')).toBe('火曜日');
    expect(f('[$-en-US]mmm', 'ja-JP')).toBe('Nov');
  });

  it('leaves other locales on their own names', () => {
    expect(f('mmmm', 'de-DE')).toBe('November');
    expect(f('dddd', 'de-DE')).toBe('Dienstag');
  });
});

describe('formatNumber against measured desktop output', () => {
  it('puts the minus of an unsigned custom section before its literals', () => {
    const fmt = { kind: 'custom', pattern: '"No."000' } as const;
    expect(formatNumber(-15, fmt, 'ja-JP')).toBe('-No.015');
    expect(formatNumber(15, fmt, 'ja-JP')).toBe('No.015');
  });

  it('shows the built-in short date as the year-first short date in ja', () => {
    const fmt = { kind: 'date', pattern: 'm/d/yy' } as const;
    expect(formatNumber(45292, fmt, 'ja-JP')).toBe('2024/1/1');
    expect(formatNumber(45292, fmt, 'en-US')).toBe('1/1/24');
  });
});

describe('formatNumber Japanese eras and locale tags', () => {
  const date = { kind: 'date', pattern: 'ggge"年"m"月"d"日"' } as const;
  it('names the era from the serial and counts its years', () => {
    expect(formatNumber(43585, date, 'ja-JP')).toBe('平成31年4月30日');
    expect(formatNumber(43586, date, 'ja-JP')).toBe('令和1年5月1日');
    expect(formatNumber(32516, date, 'ja-JP')).toBe('平成1年1月8日');
    expect(formatNumber(32515, date, 'ja-JP')).toBe('昭和64年1月7日');
  });
  it('prints one-letter eras and the first year as 元 only under the gannen tag', () => {
    expect(formatNumber(43586, { kind: 'date', pattern: 'gge.m.d' }, 'ja-JP')).toBe('令1.5.1');
    expect(formatNumber(43586, { kind: 'date', pattern: 'ge.m.d' }, 'ja-JP')).toBe('R1.5.1');
    const gannen = { kind: 'date', pattern: '[$-ja-JP-x-gannen]ggge"年"' } as const;
    expect(formatNumber(43586, gannen, 'ja-JP')).toBe('令和元年');
    expect(formatNumber(43832, gannen, 'ja-JP')).toBe('令和2年');
  });
  it('keeps the Gregorian year under zh-TW and Thai tags', () => {
    expect(formatNumber(43586, { kind: 'date', pattern: '[$-404]e/m/d' }, 'ja-JP')).toBe(
      '2019/5/1',
    );
    expect(formatNumber(43586, { kind: 'date', pattern: '[$-41E]d/m/bbbb' }, 'ja-JP')).toBe(
      '1/5/2019',
    );
  });
  it('names months and weekdays in the tagged language', () => {
    const de = { kind: 'date', pattern: '[$-407]dddd, d. mmmm yyyy' } as const;
    expect(formatNumber(45322, de, 'ja-JP')).toBe('Mittwoch, 31. Januar 2024');
    const fr = { kind: 'date', pattern: '[$-40C]d mmmm yyyy' } as const;
    expect(formatNumber(45322, fr, 'ja-JP')).toBe('31 janvier 2024');
  });
});

describe('formatNumber accounting', () => {
  it('defaults the symbol to $ and pads positives, brackets negatives', () => {
    const fmt = { kind: 'accounting', decimals: 2 } as const;
    expect(formatNumber(1234.5, fmt)).toBe('$1,234.50 ');
    expect(formatNumber(-1234.5, { ...fmt, symbol: '¥' })).toBe('(¥1,234.50)');
  });

  it('renders zero as a dash next to the symbol, on the locale side', () => {
    expect(formatNumber(0, { kind: 'accounting', decimals: 2 })).toBe('$ -');
    expect(formatNumber(0, { kind: 'accounting', decimals: 0, symbol: '€' }, 'de-DE')).toBe(
      '-\u00a0€',
    );
  });
});
