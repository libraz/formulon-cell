import { describe, expect, it } from 'vitest';
import {
  borderRecordFromFormat,
  borderRecordToFormat,
  buildXfRecord,
  cellRotationToTextRotation,
  cssColorToArgb,
  fillRecordFromFormat,
  fillRecordToFormat,
  fontRecordFromFormat,
  fontRecordToFormat,
  formatCodeToNumFmt,
  numFmtToFormatCode,
  readingOrderToTextDirection,
  textDirectionToReadingOrder,
  textRotationToCellRotation,
} from '../../../src/engine/format-writeback.js';
import { cssColorFromArgb } from '../../../src/engine/theme-color.js';
import type { FillRecord } from '../../../src/engine/types.js';

const rgb = (argb: number) => ({ kind: 1 as const, argb, theme: 0, tint: 0, indexed: 0 });
const NONE = { kind: 0 as const, argb: 0, theme: 0, tint: 0, indexed: 0 };

describe('cssColorToArgb / cssColorFromArgb', () => {
  it('parses #rrggbb', () => {
    expect(cssColorToArgb('#FF0000')).toBe(0xffff0000);
    expect(cssColorToArgb('#00ff00')).toBe(0xff00ff00);
  });

  it('parses #rgb shorthand', () => {
    expect(cssColorToArgb('#f00')).toBe(0xffff0000);
    expect(cssColorToArgb('#0f0')).toBe(0xff00ff00);
  });

  it('parses #rrggbbaa', () => {
    expect(cssColorToArgb('#ff000080')).toBe(0x80ff0000);
  });

  it('parses rgb()/rgba()', () => {
    expect(cssColorToArgb('rgb(255, 0, 0)')).toBe(0xffff0000);
    expect(cssColorToArgb('rgba(0, 255, 0, 0.5)')).toBe(0x8000ff00);
  });

  it('parses named colors', () => {
    expect(cssColorToArgb('red')).toBe(0xffff0000);
    expect(cssColorToArgb('white')).toBe(0xffffffff);
    expect(cssColorToArgb('black')).toBe(0xff000000);
  });

  it('returns null for unknown input', () => {
    expect(cssColorToArgb('not-a-color')).toBeNull();
    expect(cssColorToArgb('')).toBeNull();
  });

  it('round-trips opaque colors as #rrggbb', () => {
    expect(cssColorFromArgb(0xffff0000)).toBe('#ff0000');
    expect(cssColorFromArgb(0xff00ff00)).toBe('#00ff00');
    expect(cssColorFromArgb(0xff000000)).toBe('#000000');
  });

  it('ignores the alpha byte like the spreadsheet does', () => {
    expect(cssColorFromArgb(0x80ff0000)).toBe('#ff0000');
    expect(cssColorFromArgb(0x00ff0000)).toBe('#ff0000');
  });
});

describe('fontRecordFromFormat / fontRecordToFormat', () => {
  it('emits defaults when CellFormat is empty', () => {
    const rec = fontRecordFromFormat({});
    expect(rec.name).toBe('Calibri');
    expect(rec.sizePt).toBe(11);
    // An unstated toggle is an absent element (the former `hasBold: false`).
    expect(rec.bold).toBeNull();
    expect(rec.italic).toBeNull();
    expect(rec.underline).toBe(0);
    expect(rec.vertAlign).toBe(0);
    expect(rec.color?.argb).toBe(0xff000000);
  });

  it('uses a supplied workbook default for unspecified family and size', () => {
    const rec = fontRecordFromFormat({}, { name: '游ゴシック', size: 11 });
    expect(rec.name).toBe('游ゴシック');
    expect(rec.sizePt).toBe(11);
  });

  it('keeps the default font’s theme link while the cell stays on that font', () => {
    const wbDefault = { name: '游ゴシック', size: 11, scheme: 2 as const };
    // Bolding or resizing does not change the typeface, so the link holds.
    expect(fontRecordFromFormat({}, wbDefault).scheme).toBe(2);
    expect(fontRecordFromFormat({ bold: true, fontSize: 18 }, wbDefault).scheme).toBe(2);
    expect(fontRecordFromFormat({ fontFamily: '游ゴシック' }, wbDefault).scheme).toBe(2);
  });

  it('unlinks the theme when a family is named explicitly', () => {
    const rec = fontRecordFromFormat(
      { fontFamily: 'Arial' },
      { name: '游ゴシック', size: 11, scheme: 2 as const },
    );
    expect(rec.scheme).toBeUndefined();
  });

  it('encodes bold/italic/underline/strike + custom font', () => {
    const rec = fontRecordFromFormat({
      bold: true,
      italic: true,
      underline: true,
      strike: true,
      fontFamily: 'Arial',
      fontSize: 14,
      color: '#ff0000',
    });
    expect(rec.bold).toBe(true);
    expect(rec.italic).toBe(true);
    expect(rec.underline).toBe(1);
    expect(rec.strike).toBe(true);
    expect(rec.name).toBe('Arial');
    expect(rec.sizePt).toBe(10.5);
    expect(rec.color?.argb).toBe(0xffff0000);
  });

  it.each([
    ['single', 1],
    ['double', 2],
    ['singleAccounting', 3],
    ['doubleAccounting', 4],
  ] as const)('round-trips the %s OOXML underline ordinal', (underline, ordinal) => {
    expect(fontRecordFromFormat({ underline }).underline).toBe(ordinal);
    expect(
      fontRecordToFormat({
        name: 'Calibri',
        sizePt: 11,
        bold: false,
        italic: false,
        strike: false,
        underline: ordinal,
        color: rgb(0xff000000),
      }).underline,
    ).toBe(underline);
  });

  it('round-trips font fields back to CellFormat', () => {
    const rec = fontRecordFromFormat({ bold: true, fontSize: 16, color: '#0000ff' });
    const fmt = fontRecordToFormat(rec);
    expect(fmt.bold).toBe(true);
    expect(fmt.fontSize).toBe(16);
    expect(fmt.color).toBe('#0000ff');
  });

  it('converts CSS pixels to native points and compares defaults before conversion', () => {
    expect(fontRecordFromFormat({ fontSize: 16 }).sizePt).toBe(12);
    expect(
      fontRecordToFormat(
        {
          name: 'Aptos',
          sizePt: 12,
          bold: false,
          italic: false,
          strike: false,
          underline: 0,
          color: rgb(0xff000000),
        },
        { name: 'Aptos', size: 12 },
      ).fontSize,
    ).toBeUndefined();
    expect(
      fontRecordToFormat({
        name: 'Aptos',
        sizePt: 10.5,
        bold: false,
        italic: false,
        strike: false,
        underline: 0,
        color: rgb(0xff000000),
      }).fontSize,
    ).toBeCloseTo(14, 10);
  });

  it('preserves a fractional CSS size through ten real boundary cycles', () => {
    let cssPixels = 14;
    for (let cycle = 0; cycle < 10; cycle += 1) {
      const record = fontRecordFromFormat({ fontSize: cssPixels });
      cssPixels = fontRecordToFormat(record).fontSize as number;
    }
    expect(cssPixels).toBeCloseTo(14, 10);
  });

  it.each([
    ['superscript', 1],
    ['subscript', 2],
  ] as const)('round-trips %s vertical alignment', (fontVertAlign, ordinal) => {
    expect(fontRecordFromFormat({ fontVertAlign }).vertAlign).toBe(ordinal);
    expect(
      fontRecordToFormat({
        name: 'Calibri',
        sizePt: 11,
        bold: false,
        italic: false,
        strike: false,
        underline: 0,
        vertAlign: ordinal,
        color: rgb(0xff000000),
      }).fontVertAlign,
    ).toBe(fontVertAlign);
  });

  it('hydrate strips workbook-default font name+size', () => {
    const fmt = fontRecordToFormat({
      name: 'Calibri',
      sizePt: 11,
      bold: false,
      italic: false,
      strike: false,
      underline: 0,
      color: rgb(0xff000000),
    });
    expect(fmt.fontFamily).toBeUndefined();
    expect(fmt.fontSize).toBeUndefined();
  });

  it('uses the workbook default font rather than assuming Calibri', () => {
    const fmt = fontRecordToFormat(
      {
        name: '游ゴシック',
        sizePt: 11,
        bold: false,
        italic: false,
        strike: false,
        underline: 0,
        color: rgb(0xff000000),
      },
      { name: '游ゴシック', size: 11 },
    );
    expect(fmt.fontFamily).toBeUndefined();
    expect(fmt.fontSize).toBeUndefined();
  });
});

describe('fillRecordFromFormat / fillRecordToFormat', () => {
  it('uses pattern=0 when no fill', () => {
    expect(fillRecordFromFormat({}).pattern).toBe(0);
  });

  it('uses pattern=1 (solid) when fill present', () => {
    const rec = fillRecordFromFormat({ fill: '#ffff00' });
    expect(rec.pattern).toBe(1);
    expect(rec.foreground?.argb).toBe(0xffffff00);
  });

  it('paints a cell solid fill without a foreground colour black, and a dxf one not at all', () => {
    const rec = { pattern: 1 as const, foreground: NONE, background: rgb(0xffff00) };
    expect(fillRecordToFormat(rec, { cell: true })).toEqual({ fill: '#000000' });
    expect(fillRecordToFormat(rec)).toEqual({});
    const literal = { kind: 1 as const, argb: 0, theme: 0, tint: 0, indexed: 0 };
    expect(fillRecordToFormat({ ...rec, foreground: literal })).toEqual({ fill: '#000000' });
  });

  it('round-trips back to CellFormat', () => {
    const rec = fillRecordFromFormat({ fill: '#abcdef' });
    expect(fillRecordToFormat(rec)).toEqual({ fill: '#abcdef' });
  });

  it.each([
    ['gray50', 2],
    ['gray75', 3],
    ['gray25', 4],
    ['darkHorizontal', 5],
    ['darkVertical', 6],
    ['darkDown', 7],
    ['darkUp', 8],
    ['darkGrid', 9],
    ['darkTrellis', 10],
    ['lightHorizontal', 11],
    ['lightVertical', 12],
    ['lightDown', 13],
    ['lightUp', 14],
    ['lightGrid', 15],
    ['lightTrellis', 16],
    ['gray125', 17],
    ['gray0625', 18],
  ] as const)('round-trips %s pattern using OOXML ordinal %i', (fillPattern, ordinal) => {
    const rec = fillRecordFromFormat({
      fill: '#abcdef',
      fillPattern,
      fillPatternColor: '#123456',
    });
    expect(rec).toEqual({
      pattern: ordinal,
      foreground: rgb(0xff123456),
      background: rgb(0xffabcdef),
    });
    expect(fillRecordToFormat(rec)).toEqual({
      fill: '#abcdef',
      fillPattern,
      fillPatternColor: '#123456',
    });
  });

  it.each([
    ['horizontal', 5, 'darkHorizontal'],
    ['vertical', 6, 'darkVertical'],
    ['diagonalDown', 7, 'darkDown'],
    ['diagonalUp', 8, 'darkUp'],
  ] as const)(
    'keeps legacy %s input writable and hydrates canonical %s',
    (fillPattern, ordinal, canonical) => {
      expect(fillRecordFromFormat({ fillPattern }).pattern).toBe(ordinal);
      expect(
        fillRecordToFormat({ pattern: ordinal, foreground: NONE, background: NONE }).fillPattern,
      ).toBe(canonical);
    },
  );

  it('preserves a colour but does not mislabel an unsupported pattern ordinal', () => {
    expect(
      fillRecordToFormat({
        pattern: 19 as FillRecord['pattern'],
        foreground: rgb(0xff123456),
        background: rgb(0xffabcdef),
      }),
    ).toEqual({
      fill: '#abcdef',
    });
  });

  it('hydrate produces empty fmt when pattern=0', () => {
    expect(fillRecordToFormat({ pattern: 0, foreground: NONE, background: NONE })).toEqual({});
  });
});

describe('borderRecordFromFormat / borderRecordToFormat', () => {
  it('encodes thin border on top side', () => {
    const rec = borderRecordFromFormat({ borders: { top: true } });
    expect(rec.top.style).toBe(1); // thin
    expect(rec.left.style).toBe(0);
  });

  it('encodes styled+colored border', () => {
    const rec = borderRecordFromFormat({
      borders: { left: { style: 'medium', color: '#ff0000' } },
    });
    expect(rec.left.style).toBe(2);
    expect(rec.left.color?.argb).toBe(0xffff0000);
  });

  it('round-trips top side back', () => {
    const rec = borderRecordFromFormat({ borders: { top: true } });
    const fmt = borderRecordToFormat(rec);
    expect(fmt.borders?.top).toEqual({ style: 'thin' });
  });
});

describe('numFmtToFormatCode / formatCodeToNumFmt', () => {
  it('general → null', () => {
    expect(numFmtToFormatCode({ kind: 'general' })).toBeNull();
    expect(formatCodeToNumFmt('General')).toBeNull();
  });

  it('fixed with thousands round-trip', () => {
    const code = numFmtToFormatCode({ kind: 'fixed', decimals: 2, thousands: true });
    expect(code).toBe('#,##0.00');
    expect(formatCodeToNumFmt(code ?? '')).toEqual({
      kind: 'fixed',
      decimals: 2,
      thousands: true,
    });
  });

  it.each([
    ['minus', '#,##0.00'],
    ['parens', '#,##0.00_);\\(#,##0.00\\)'],
    ['red', '#,##0.00;[Red]-#,##0.00'],
    ['red-parens', '#,##0.00_);[Red]\\(#,##0.00\\)'],
    ['red-plain', '#,##0.00;[Red]#,##0.00'],
    ['triangle', '#,##0.00;"△ "#,##0.00'],
    ['triangle-filled', '#,##0.00;"▲ "#,##0.00'],
  ] as const)('fixed negative style %s round-trips', (negativeStyle, expectedCode) => {
    const code = numFmtToFormatCode({
      kind: 'fixed',
      decimals: 2,
      thousands: true,
      negativeStyle,
    });
    expect(code).toBe(expectedCode);
    expect(formatCodeToNumFmt(code ?? '')).toEqual({
      kind: 'fixed',
      decimals: 2,
      thousands: true,
      ...(negativeStyle === 'minus' ? {} : { negativeStyle }),
    });
  });

  it.each([
    ['minus', '"¥"#,##0'],
    ['parens', '"¥"#,##0_);\\("¥"#,##0\\)'],
    ['red', '"¥"#,##0;[Red]-"¥"#,##0'],
    ['red-parens', '"¥"#,##0_);[Red]\\("¥"#,##0\\)'],
    ['red-plain', '"¥"#,##0;[Red]"¥"#,##0'],
    ['triangle', '"¥"#,##0;"△ ""¥"#,##0'],
    ['triangle-filled', '"¥"#,##0;"▲ ""¥"#,##0'],
    ['symbol-minus', '"¥"#,##0;"¥"\\-#,##0'],
    ['red-symbol-minus', '"¥"#,##0;[Red]"¥"\\-#,##0'],
  ] as const)('currency negative style %s round-trips', (negativeStyle, expectedCode) => {
    const code = numFmtToFormatCode({ kind: 'currency', decimals: 0, symbol: '¥', negativeStyle });
    expect(code).toBe(expectedCode);
    expect(formatCodeToNumFmt(code ?? '')).toEqual({
      kind: 'currency',
      decimals: 0,
      symbol: '¥',
      ...(negativeStyle === 'minus' ? {} : { negativeStyle }),
      pattern: code,
    });
  });

  it('percent round-trip', () => {
    expect(numFmtToFormatCode({ kind: 'percent', decimals: 2 })).toBe('0.00%');
    expect(formatCodeToNumFmt('0.00%')).toEqual({ kind: 'percent', decimals: 2 });
  });

  it('scientific round-trip', () => {
    expect(numFmtToFormatCode({ kind: 'scientific', decimals: 3 })).toBe('0.000E+00');
    expect(formatCodeToNumFmt('0.000E+00')).toEqual({ kind: 'scientific', decimals: 3 });
  });

  it('text → "@"', () => {
    expect(numFmtToFormatCode({ kind: 'text' })).toBe('@');
    expect(formatCodeToNumFmt('@')).toEqual({ kind: 'text' });
  });

  it('date pattern passes through', () => {
    expect(numFmtToFormatCode({ kind: 'date', pattern: 'yyyy-mm-dd' })).toBe('yyyy-mm-dd');
    expect(formatCodeToNumFmt('yyyy-mm-dd')).toEqual({ kind: 'date', pattern: 'yyyy-mm-dd' });
  });

  it('special pattern round-trips as Special instead of Custom', () => {
    expect(numFmtToFormatCode({ kind: 'special', pattern: '00000' })).toBe('00000');
    expect(formatCodeToNumFmt('00000')).toEqual({
      kind: 'special',
      pattern: '00000',
    });
    expect(numFmtToFormatCode({ kind: 'special', pattern: '00000-0000' })).toBe('00000-0000');
    expect(formatCodeToNumFmt('00000-0000')).toEqual({
      kind: 'special',
      pattern: '00000-0000',
    });
    expect(formatCodeToNumFmt('[DBNum1]0')).toEqual({ kind: 'special', pattern: '[DBNum1]0' });
  });

  it('reads spreadsheet locale-tagged currency formats', () => {
    expect(formatCodeToNumFmt('[$¥-411]#,##0;[Red]-[$¥-411]#,##0')).toEqual({
      kind: 'currency',
      decimals: 0,
      symbol: '¥',
      negativeStyle: 'red',
      pattern: '[$¥-411]#,##0;[Red]-[$¥-411]#,##0',
    });
  });

  it('reads spreadsheet accounting formats with spacing/fill directives', () => {
    const code = numFmtToFormatCode({ kind: 'accounting', decimals: 2, symbol: '$' });
    expect(code).toBe('_("$"* #,##0.00_);_("$"* \\(#,##0.00\\);_("$"* "-"??_);_(@_)');
    expect(formatCodeToNumFmt(code ?? '')).toEqual({
      kind: 'accounting',
      decimals: 2,
      symbol: '$',
      pattern: code,
    });
  });

  it('reads trailing and absent accounting symbols and keeps the code verbatim', () => {
    const trailing = '_-* #,##0.00\\ "€"_-;\\-* #,##0.00\\ "€"_-;_-* "-"??\\ "€"_-;_-@_-';
    expect(formatCodeToNumFmt(trailing)).toEqual({
      kind: 'accounting',
      decimals: 2,
      symbol: '€',
      pattern: trailing,
    });
    const comma = '_(* #,##0_);_(* \\(#,##0\\);_(* "-"_);_(@_)';
    expect(formatCodeToNumFmt(comma)).toEqual({
      kind: 'accounting',
      decimals: 0,
      symbol: '',
      pattern: comma,
    });
    expect(numFmtToFormatCode(formatCodeToNumFmt(trailing) ?? undefined)).toBe(trailing);
  });

  it('unknown patterns surface as custom', () => {
    expect(formatCodeToNumFmt('???xx???')).toEqual({ kind: 'custom', pattern: '???xx???' });
  });

  it('reads escaped currency symbols and escaped negative parentheses', () => {
    expect(formatCodeToNumFmt('\\$#,##0_);[Red]\\(\\$#,##0\\)')).toEqual({
      kind: 'currency',
      decimals: 0,
      symbol: '$',
      negativeStyle: 'red-parens',
      pattern: '\\$#,##0_);[Red]\\(\\$#,##0\\)',
    });
    const yen = '"¥"#,##0;[Red]"¥"\\-#,##0';
    expect(formatCodeToNumFmt(yen)).toEqual({
      kind: 'currency',
      decimals: 0,
      symbol: '¥',
      negativeStyle: 'red-symbol-minus',
      pattern: yen,
    });
    expect(numFmtToFormatCode(formatCodeToNumFmt(yen) ?? undefined)).toBe(yen);
  });

  it('keeps pattern codes verbatim so literals and locale tags survive', () => {
    for (const code of [
      'yyyy"年"m"月"d"日"',
      '[$-411]ggge"年"m"月"d"日"',
      'B1d\\-mmm\\-yy',
      'm"월"\\ d"일"',
      '0" items"',
    ]) {
      expect(numFmtToFormatCode(formatCodeToNumFmt(code) ?? undefined)).toBe(code);
    }
  });

  it('classifies by date and time tokens outside literals', () => {
    expect(formatCodeToNumFmt('h:mm')).toEqual({ kind: 'time', pattern: 'h:mm' });
    expect(formatCodeToNumFmt('[h]:mm:ss')).toEqual({ kind: 'time', pattern: '[h]:mm:ss' });
    expect(formatCodeToNumFmt('mmss.0')).toEqual({ kind: 'time', pattern: 'mmss.0' });
    expect(formatCodeToNumFmt('mm-dd-yy')).toEqual({ kind: 'date', pattern: 'mm-dd-yy' });
    expect(formatCodeToNumFmt('[$-411]ge.m.d')).toEqual({ kind: 'date', pattern: '[$-411]ge.m.d' });
    expect(formatCodeToNumFmt('m/d/yy h:mm')).toEqual({ kind: 'datetime', pattern: 'm/d/yy h:mm' });
    expect(formatCodeToNumFmt('0" days"')).toEqual({ kind: 'custom', pattern: '0" days"' });
    expect(formatCodeToNumFmt('##0.0E+0')).toEqual({ kind: 'custom', pattern: '##0.0E+0' });
  });
});

describe('buildXfRecord', () => {
  it('packs alignment ordinals + wrap flag', () => {
    const xf = buildXfRecord(1, 2, 3, 4, { align: 'center', vAlign: 'middle', wrap: true });
    expect(xf).toEqual({
      fontIndex: 1,
      fillIndex: 2,
      borderIndex: 3,
      numFmtId: 4,
      applyAlignment: true,
      horizontal: 2,
      vertical: 1,
      wrapText: true,
      justifyLastLine: null,
    });
  });

  it('defaults map to general/bottom/no-wrap', () => {
    // Unstated alignment is an absent attribute (the former `has*: false`).
    const xf = buildXfRecord(0, 0, 0, 0, {});
    expect(xf.horizontal).toBeNull();
    expect(xf.vertical).toBeNull();
    expect(xf.wrapText).toBeNull();
    expect(xf.justifyLastLine).toBeNull();
  });

  it('writes justify-last-line only for distributed alignment', () => {
    expect(
      buildXfRecord(0, 0, 0, 0, { align: 'distributed', justifyLastLine: true }),
    ).toMatchObject({
      horizontal: 7,
      justifyLastLine: true,
    });
    expect(
      buildXfRecord(0, 0, 0, 0, { align: 'left', justifyLastLine: true }).justifyLastLine,
    ).toBe(false);
  });

  it('serializes authored alignment defaults with explicit presence', () => {
    expect(
      buildXfRecord(0, 0, 0, 0, {
        align: 'left',
        vAlign: 'bottom',
        wrap: false,
        justifyLastLine: false,
        rotation: 0,
        indent: 0,
        shrinkToFit: false,
        textDirection: 'context',
      }),
    ).toMatchObject({
      horizontal: 1,
      vertical: 2,
      wrapText: false,
      justifyLastLine: false,
      textRotation: 0,
      indent: 0,
      shrinkToFit: false,
      readingOrder: 0,
    });
  });

  it('keeps alignment absent for an otherwise empty format', () => {
    const xf = buildXfRecord(0, 0, 0, 0, {});
    expect(xf.applyAlignment).toBeUndefined();
    expect(xf.horizontal).toBeNull();
    expect(xf.vertical).toBeNull();
    expect(xf.wrapText).toBeNull();
    expect(xf.justifyLastLine).toBeNull();
    expect(xf).not.toHaveProperty('textRotation');
    expect(xf).not.toHaveProperty('indent');
    expect(xf).not.toHaveProperty('shrinkToFit');
    expect(xf).not.toHaveProperty('readingOrder');
  });

  it('marks authored format groups as applied', () => {
    expect(
      buildXfRecord(0, 0, 0, 0, {
        numFmt: { kind: 'general' },
        bold: true,
        fill: '#fefefe',
        borders: { top: true },
        locked: false,
        formulaHidden: true,
      }),
    ).toMatchObject({
      applyNumberFormat: true,
      applyFont: true,
      applyFill: true,
      applyBorder: true,
      applyProtection: true,
      locked: false,
      hidden: true,
    });
  });

  it.each([
    ['left', 1],
    ['center', 2],
    ['right', 3],
    ['fill', 4],
    ['justify', 5],
    ['centerContinuous', 6],
    ['distributed', 7],
  ] as const)('maps horizontal alignment %s to ordinal %i', (align, ordinal) => {
    expect(buildXfRecord(0, 0, 0, 0, { align }).horizontal).toBe(ordinal);
  });

  it.each([
    ['top', 0],
    ['middle', 1],
    ['bottom', 2],
    ['justify', 3],
    ['distributed', 4],
  ] as const)('maps vertical alignment %s to ordinal %i', (vAlign, ordinal) => {
    expect(buildXfRecord(0, 0, 0, 0, { vAlign }).vertical).toBe(ordinal);
  });
});

describe('alignment XF translators', () => {
  it.each([
    [-90, 180],
    [-45, 135],
    [-0.6, 91],
    [-0.1, 0],
    [0, 0],
    [45, 45],
    [90, 90],
    [45.6, 46],
    [999, 90],
    [-999, 180],
  ] as const)('maps cell rotation %i to OOXML %i', (degrees, raw) => {
    expect(cellRotationToTextRotation(degrees)).toBe(raw);
  });

  it.each([
    [0, 0],
    [45, 45],
    [90, 90],
    [91, -1],
    [135, -45],
    [180, -90],
  ] as const)('maps OOXML rotation %i back to cell degrees %i', (raw, degrees) => {
    expect(textRotationToCellRotation(raw)).toBe(degrees);
  });

  it('maps the stacked-text sentinel to vertical both ways', () => {
    expect(textRotationToCellRotation(255)).toBe('vertical');
    expect(cellRotationToTextRotation('vertical')).toBe(255);
    expect(textRotationToCellRotation(undefined)).toBeUndefined();
    expect(textRotationToCellRotation(undefined)).toBeUndefined();
    expect(cellRotationToTextRotation(undefined)).toBeUndefined();
  });

  it.each([
    ['context', 0],
    ['ltr', 1],
    ['rtl', 2],
  ] as const)('maps %s text direction to readingOrder %i', (direction, raw) => {
    expect(textDirectionToReadingOrder(direction)).toBe(raw);
    expect(readingOrderToTextDirection(raw)).toBe(direction);
  });

  it('rejects unknown readingOrder values while preserving absent direction', () => {
    expect(readingOrderToTextDirection(3)).toBeUndefined();
    expect(textDirectionToReadingOrder(undefined)).toBeUndefined();
  });
});
