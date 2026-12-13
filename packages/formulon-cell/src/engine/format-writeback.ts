import type {
  CellXfInput,
  FillPattern as EngineFillPattern,
  HorizontalAlign,
  ReadingOrder,
  VerticalAlign,
} from '@libraz/formulon';
import { FontScheme } from '@libraz/formulon';
import type {
  CellBorderSide,
  CellBorders,
  CellFormat,
  FillPattern,
  TextDirection,
} from '../store/store.js';
import { fontCssPxToPoints, fontPointsToCssPx } from './font-units.js';
import { colorArgb, literalColor } from './style-records.js';
import { cssColorFromArgb, cssColorToArgb } from './theme-color.js';
import type { BorderRecord, BorderSide, FillRecord, FontRecord } from './types.js';

export {
  accountingFormatCode,
  formatCodeToNumFmt,
  type NumFmtCodeSource,
  numFmtToFormatCode,
  numFmtWithDecimals,
} from './num-fmt-code.js';
export { cssColorToArgb } from './theme-color.js';

/** Default font name + size used when a CellFormat omits these. Mirrors the
 *  workbook's default font; matches "Calibri 11". */
const DEFAULT_FONT_NAME = 'Calibri';
const DEFAULT_FONT_SIZE = 11;

/** ARGB packed value for opaque black. */
const BLACK_ARGB = 0xff000000;
/** ARGB packed value for "auto" (transparent — caller-defined default). */
const NO_COLOR_ARGB = 0;
/** `Color.kind` of a literal RGB colour. */
const LITERAL_COLOR_KIND = 1;

const UNDERLINE_ORDINALS = {
  single: 1,
  double: 2,
  singleAccounting: 3,
  doubleAccounting: 4,
} as const;

const UNDERLINE_FROM_ORDINAL = new Map<number, CellFormat['underline']>([
  [1, 'single'],
  [2, 'double'],
  [3, 'singleAccounting'],
  [4, 'doubleAccounting'],
]);

const underlineOrdinal = (underline: CellFormat['underline']): FontRecord['underline'] => {
  if (underline === true || underline === 'single') return UNDERLINE_ORDINALS.single;
  if (underline === 'double') return UNDERLINE_ORDINALS.double;
  if (underline === 'singleAccounting') return UNDERLINE_ORDINALS.singleAccounting;
  if (underline === 'doubleAccounting') return UNDERLINE_ORDINALS.doubleAccounting;
  return 0;
};

/** OOXML border-style ordinals — full repertoire. Mapping mirrors
 *  https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.spreadsheet.borderstylevalues */
const BORDER_STYLE_NONE = 0;
const BORDER_STYLE_THIN = 1;
const BORDER_STYLE_MEDIUM = 2;
const BORDER_STYLE_DASHED = 3;
const BORDER_STYLE_DOTTED = 4;
const BORDER_STYLE_THICK = 5;
const BORDER_STYLE_DOUBLE = 6;
const BORDER_STYLE_HAIR = 7;
const BORDER_STYLE_MEDIUM_DASHED = 8;
const BORDER_STYLE_DASH_DOT = 9;
const BORDER_STYLE_MEDIUM_DASH_DOT = 10;
const BORDER_STYLE_DASH_DOT_DOT = 11;
const BORDER_STYLE_MEDIUM_DASH_DOT_DOT = 12;
const BORDER_STYLE_SLANT_DASH_DOT = 13;

/** OOXML alignment ordinals. Mirrors `HorizontalAlign` / `VerticalAlign`. */
const HALIGN_GENERAL = 0;
const HALIGN_LEFT = 1;
const HALIGN_CENTER = 2;
const HALIGN_RIGHT = 3;
const HALIGN_FILL = 4;
const HALIGN_JUSTIFY = 5;
const HALIGN_CENTER_CONTINUOUS = 6;
const HALIGN_DISTRIBUTED = 7;
const VALIGN_TOP = 0;
const VALIGN_CENTER = 1;
const VALIGN_BOTTOM = 2;
const VALIGN_JUSTIFY = 3;
const VALIGN_DISTRIBUTED = 4;

/** OOXML pattern ordinals for the pattern names currently exposed by the UI.
 *  Pattern fills store the pattern colour in fgArgb and the background colour
 *  in bgArgb; solid fills instead store their visible colour in fgArgb. */
const FILL_PATTERN_ORDINALS: Record<FillPattern, EngineFillPattern> = {
  gray125: 17,
  gray0625: 18,
  gray25: 4,
  gray50: 2,
  gray75: 3,
  darkHorizontal: 5,
  darkVertical: 6,
  darkDown: 7,
  darkUp: 8,
  darkGrid: 9,
  darkTrellis: 10,
  lightHorizontal: 11,
  lightVertical: 12,
  lightDown: 13,
  lightUp: 14,
  lightGrid: 15,
  lightTrellis: 16,
  horizontal: 5,
  vertical: 6,
  diagonalDown: 7,
  diagonalUp: 8,
};

const FILL_PATTERN_FROM_ORDINAL = new Map<number, FillPattern>([
  [2, 'gray50'],
  [3, 'gray75'],
  [4, 'gray25'],
  [5, 'darkHorizontal'],
  [6, 'darkVertical'],
  [7, 'darkDown'],
  [8, 'darkUp'],
  [9, 'darkGrid'],
  [10, 'darkTrellis'],
  [11, 'lightHorizontal'],
  [12, 'lightVertical'],
  [13, 'lightDown'],
  [14, 'lightUp'],
  [15, 'lightGrid'],
  [16, 'lightTrellis'],
  [17, 'gray125'],
  [18, 'gray0625'],
]);

/** `GradientFill.type` ordinals. */
const GRADIENT_LINEAR = 0;
const GRADIENT_PATH = 1;

/** Built-in numFmt id for "General" — every engine reserves 0 for this. */
const BUILTIN_NUM_FMT_GENERAL = 0;

export const FONT_SCHEME_BY_NAME = { minor: FontScheme.Minor, major: FontScheme.Major } as const;

/** The workbook body font a cell format inherits; `size` is in points. */
export type WorkbookDefaultFont = Pick<FontRecord, 'name' | 'scheme'> & { size: number };

/** Build a FontRecord from the cell's UI format fields. Missing family/size
 * fall back to the supplied workbook default (or the legacy Calibri default
 * when the caller has no workbook context, such as a differential format). */
export function fontRecordFromFormat(
  fmt: CellFormat,
  workbookDefault?: WorkbookDefaultFont | null,
): FontRecord {
  const name = fmt.fontFamily ?? workbookDefault?.name ?? DEFAULT_FONT_NAME;
  const size = Number.isFinite(fmt.fontSize)
    ? fontCssPxToPoints(fmt.fontSize as number)
    : (workbookDefault?.size ?? DEFAULT_FONT_SIZE);
  return {
    name,
    sizePt: size,
    // A theme link belongs to the typeface, so it carries only while the cell
    // is still on the workbook's body font. Naming a family picks a literal
    // font, which is what unlinks it — bolding or resizing does not.
    scheme: fmt.fontScheme
      ? FONT_SCHEME_BY_NAME[fmt.fontScheme]
      : name === workbookDefault?.name
        ? workbookDefault.scheme
        : undefined,
    // A format that says nothing about bold leaves the `<b>` element out. For
    // a cell font that reads the same as "not bold"; for a differential font
    // it is the difference between "leave it alone" and "switch it off".
    bold: fmt.bold === undefined ? null : fmt.bold === true,
    italic: fmt.italic === undefined ? null : fmt.italic === true,
    strike: fmt.strike === undefined ? null : fmt.strike === true,
    underline: underlineOrdinal(fmt.underline),
    vertAlign: fmt.fontVertAlign === 'superscript' ? 1 : fmt.fontVertAlign === 'subscript' ? 2 : 0,
    color: literalColor(fmt.color ? (cssColorToArgb(fmt.color) ?? BLACK_ARGB) : BLACK_ARGB),
    outline: fmt.fontOutline === undefined ? null : fmt.fontOutline === true,
    shadow: fmt.fontShadow === undefined ? null : fmt.fontShadow === true,
    condense: fmt.fontCondense === undefined ? null : fmt.fontCondense === true,
    extend: fmt.fontExtend === undefined ? null : fmt.fontExtend === true,
  };
}

/** Build a FillRecord from the cell's fill fields. */
export function fillRecordFromFormat(fmt: CellFormat): FillRecord {
  if (fmt.fillGradient) {
    const g = fmt.fillGradient;
    return {
      pattern: 0,
      foreground: literalColor(NO_COLOR_ARGB),
      background: literalColor(NO_COLOR_ARGB),
      gradient: {
        type: g.type === 'path' ? GRADIENT_PATH : GRADIENT_LINEAR,
        angleDeg: g.degree,
        left: g.left,
        right: g.right,
        top: g.top,
        bottom: g.bottom,
        stops: g.stops.map((stop) => ({
          position: stop.position,
          color: literalColor(cssColorToArgb(stop.color) ?? BLACK_ARGB),
        })),
      },
    };
  }
  if (fmt.fillPattern) {
    return {
      pattern: FILL_PATTERN_ORDINALS[fmt.fillPattern],
      foreground: literalColor(
        fmt.fillPatternColor ? (cssColorToArgb(fmt.fillPatternColor) ?? BLACK_ARGB) : BLACK_ARGB,
      ),
      background: literalColor(
        fmt.fill ? (cssColorToArgb(fmt.fill) ?? NO_COLOR_ARGB) : NO_COLOR_ARGB,
      ),
    };
  }
  if (!fmt.fill) {
    return {
      pattern: 0,
      foreground: literalColor(NO_COLOR_ARGB),
      background: literalColor(NO_COLOR_ARGB),
    };
  }
  const fg = cssColorToArgb(fmt.fill) ?? NO_COLOR_ARGB;
  return { pattern: 1, foreground: literalColor(fg), background: literalColor(NO_COLOR_ARGB) };
}

/** Build a BorderRecord from the cell's `borders` field. Missing sides → none. */
export function borderRecordFromFormat(fmt: CellFormat): BorderRecord {
  const b: CellBorders = fmt.borders ?? {};
  return {
    left: borderSideToRecord(b.left),
    right: borderSideToRecord(b.right),
    top: borderSideToRecord(b.top),
    bottom: borderSideToRecord(b.bottom),
    diagonal: borderSideToRecord(b.diagonalUp ?? b.diagonalDown),
    diagonalUp: !!b.diagonalUp,
    diagonalDown: !!b.diagonalDown,
  };
}

function borderSideToRecord(side: CellBorderSide | undefined): BorderSide {
  if (!side) return { style: BORDER_STYLE_NONE, color: literalColor(BLACK_ARGB) };
  if (side === true) return { style: BORDER_STYLE_THIN, color: literalColor(BLACK_ARGB) };
  let style: BorderSide['style'] = BORDER_STYLE_THIN;
  switch (side.style) {
    case 'medium':
      style = BORDER_STYLE_MEDIUM;
      break;
    case 'thick':
      style = BORDER_STYLE_THICK;
      break;
    case 'dashed':
      style = BORDER_STYLE_DASHED;
      break;
    case 'dotted':
      style = BORDER_STYLE_DOTTED;
      break;
    case 'double':
      style = BORDER_STYLE_DOUBLE;
      break;
    case 'hair':
      style = BORDER_STYLE_HAIR;
      break;
    case 'mediumDashed':
      style = BORDER_STYLE_MEDIUM_DASHED;
      break;
    case 'dashDot':
      style = BORDER_STYLE_DASH_DOT;
      break;
    case 'mediumDashDot':
      style = BORDER_STYLE_MEDIUM_DASH_DOT;
      break;
    case 'dashDotDot':
      style = BORDER_STYLE_DASH_DOT_DOT;
      break;
    case 'mediumDashDotDot':
      style = BORDER_STYLE_MEDIUM_DASH_DOT_DOT;
      break;
    case 'slantDashDot':
      style = BORDER_STYLE_SLANT_DASH_DOT;
      break;
    default:
      style = BORDER_STYLE_THIN;
  }
  const argb = side.color ? (cssColorToArgb(side.color) ?? BLACK_ARGB) : BLACK_ARGB;
  return { style, color: literalColor(argb) };
}

/** Map a UI horizontal-align string to its OOXML ordinal. */
function halignOrdinal(align: CellFormat['align']): HorizontalAlign {
  switch (align) {
    case 'left':
      return HALIGN_LEFT;
    case 'center':
      return HALIGN_CENTER;
    case 'right':
      return HALIGN_RIGHT;
    case 'fill':
      return HALIGN_FILL;
    case 'justify':
      return HALIGN_JUSTIFY;
    case 'centerContinuous':
      return HALIGN_CENTER_CONTINUOUS;
    case 'distributed':
      return HALIGN_DISTRIBUTED;
    default:
      return HALIGN_GENERAL;
  }
}

/** Map a UI vertical-align string to its OOXML ordinal. the spreadsheet's default is
 *  bottom; we treat "middle" as ordinal 1 (center). */
function valignOrdinal(vAlign: CellFormat['vAlign']): VerticalAlign {
  switch (vAlign) {
    case 'top':
      return VALIGN_TOP;
    case 'middle':
      return VALIGN_CENTER;
    case 'justify':
      return VALIGN_JUSTIFY;
    case 'distributed':
      return VALIGN_DISTRIBUTED;
    default:
      return VALIGN_BOTTOM;
  }
}

/** OOXML's textRotation sentinel for characters stacked one per line. */
const STACKED_TEXT_ROTATION = 255;

/** Translate the CellFormat's signed rotation into OOXML's unsigned angle.
 * OOXML represents negative angles as the lower-half turn (90 - degrees). */
export function cellRotationToTextRotation(
  degrees: CellFormat['rotation'] | undefined,
): number | undefined {
  if (degrees === 'vertical') return STACKED_TEXT_ROTATION;
  if (degrees === undefined || !Number.isFinite(degrees)) return undefined;
  const clamped = Math.max(-90, Math.min(90, degrees));
  const rounded = Math.round(clamped);
  if (rounded === 0) return 0;
  return rounded < 0 ? 90 - rounded : rounded;
}

/** Translate an OOXML rotation back to the CellFormat's signed range, or to
 * `'vertical'` for the stacked-text sentinel. */
export function textRotationToCellRotation(
  raw: number | undefined,
): CellFormat['rotation'] | undefined {
  if (raw === STACKED_TEXT_ROTATION) return 'vertical';
  if (raw === undefined || !Number.isFinite(raw) || raw < 0 || raw > 180) return undefined;
  const rounded = Math.round(raw);
  return rounded <= 90 ? rounded : 90 - rounded;
}

/** Translate a CellFormat text direction into the OOXML readingOrder ordinal. */
export function textDirectionToReadingOrder(
  value: TextDirection | undefined,
): ReadingOrder | undefined {
  if (value === undefined) return undefined;
  if (value === 'context') return 0;
  if (value === 'ltr') return 1;
  if (value === 'rtl') return 2;
  return undefined;
}

/** Translate an OOXML readingOrder ordinal into the CellFormat direction. */
export function readingOrderToTextDirection(raw: number | undefined): TextDirection | undefined {
  if (raw === 0) return 'context';
  if (raw === 1) return 'ltr';
  if (raw === 2) return 'rtl';
  return undefined;
}

function authoredIndent(indent: number | undefined): number | undefined {
  if (indent === undefined || !Number.isFinite(indent)) return undefined;
  return Math.max(0, Math.min(255, Math.round(indent)));
}

/** Build a complete CellXf record from a CellFormat by resolving every
 *  sub-record. The caller passes pre-resolved indices for each sub-record. */
export function buildXfRecord(
  fontIndex: number,
  fillIndex: number,
  borderIndex: number,
  numFmtId: number,
  fmt: CellFormat,
): CellXfInput {
  const hasNumberFormat = Object.hasOwn(fmt, 'numFmt');
  const hasFont = [
    'fontFamily',
    'fontScheme',
    'fontSize',
    'bold',
    'italic',
    'underline',
    'strike',
    'fontVertAlign',
    'color',
    'fontOutline',
    'fontShadow',
    'fontCondense',
    'fontExtend',
  ].some((field) => Object.hasOwn(fmt, field));
  const hasFill = ['fill', 'fillPattern', 'fillPatternColor', 'fillGradient'].some((field) =>
    Object.hasOwn(fmt, field),
  );
  const hasBorder = Object.hasOwn(fmt, 'borders');
  const hasProtection = ['locked', 'formulaHidden'].some((field) => Object.hasOwn(fmt, field));
  const textRotation = cellRotationToTextRotation(fmt.rotation);
  const indent = authoredIndent(fmt.indent);
  const readingOrder = textDirectionToReadingOrder(fmt.textDirection);
  const hasHorizontalAlign = fmt.align !== undefined;
  const hasVerticalAlign = fmt.vAlign !== undefined;
  const hasWrapText = fmt.wrap !== undefined;
  const hasJustifyLastLine = fmt.justifyLastLine !== undefined;
  const hasAlignment =
    hasHorizontalAlign ||
    hasVerticalAlign ||
    hasWrapText ||
    hasJustifyLastLine ||
    textRotation !== undefined ||
    indent !== undefined ||
    fmt.shrinkToFit !== undefined ||
    readingOrder !== undefined;
  return {
    fontIndex,
    fillIndex,
    borderIndex,
    numFmtId,
    horizontal: hasHorizontalAlign ? halignOrdinal(fmt.align) : null,
    vertical: hasVerticalAlign ? valignOrdinal(fmt.vAlign) : null,
    wrapText: hasWrapText ? fmt.wrap === true : null,
    justifyLastLine: hasJustifyLastLine
      ? fmt.align === 'distributed' && fmt.justifyLastLine === true
      : null,
    ...(hasNumberFormat ? { applyNumberFormat: true } : {}),
    ...(hasFont ? { applyFont: true } : {}),
    ...(hasFill ? { applyFill: true } : {}),
    ...(hasBorder ? { applyBorder: true } : {}),
    ...(hasAlignment ? { applyAlignment: true } : {}),
    ...(hasProtection ? { applyProtection: true } : {}),
    ...(hasProtection
      ? {
          locked: fmt.locked !== false,
          hidden: fmt.formulaHidden === true,
        }
      : {}),
    ...(textRotation === undefined ? {} : { textRotation }),
    ...(indent === undefined ? {} : { indent }),
    ...(fmt.shrinkToFit === undefined ? {} : { shrinkToFit: fmt.shrinkToFit }),
    ...(readingOrder === undefined ? {} : { readingOrder }),
  };
}

/* ---------- Inverse translators (used during hydrate) ---------- */

/** Translate an engine FontRecord back into the CellFormat font fields. */
export function fontRecordToFormat(
  rec: FontRecord,
  workbookDefault: WorkbookDefaultFont | null = null,
): Partial<CellFormat> {
  const out: Partial<CellFormat> = {};
  const defaultName = workbookDefault?.name ?? DEFAULT_FONT_NAME;
  const defaultSize = workbookDefault?.size ?? DEFAULT_FONT_SIZE;
  // A resolved theme record may expose a different family name while keeping
  // the same raw scheme as the workbook default. It still means "inherit the
  // workbook body font" in the sparse CellFormat representation.
  // The engine uses 0 for a literal/unset scheme on some records. Only the
  // OOXML theme links are inheritance markers; treating 0 as a match would
  // erase an explicitly authored family such as Arial during hydrate.
  const isThemeScheme = (scheme: number | undefined): boolean => scheme === 1 || scheme === 2;
  const sameThemeBodyFont =
    isThemeScheme(rec.scheme) &&
    isThemeScheme(workbookDefault?.scheme) &&
    rec.scheme === workbookDefault?.scheme;
  if (rec.name !== defaultName && !sameThemeBodyFont) {
    out.fontFamily = rec.name;
    if (rec.scheme === FontScheme.Minor) out.fontScheme = 'minor';
    else if (rec.scheme === FontScheme.Major) out.fontScheme = 'major';
  }
  // Compare in native units before converting. A default 12 pt font must be
  // stripped even though its paint value is 16 CSS px.
  const size = rec.sizePt ?? defaultSize;
  if (size !== defaultSize) out.fontSize = fontPointsToCssPx(size);
  if (rec.bold) out.bold = true;
  if (rec.italic) out.italic = true;
  if (rec.strike) out.strike = true;
  if (rec.vertAlign === 1) out.fontVertAlign = 'superscript';
  else if (rec.vertAlign === 2) out.fontVertAlign = 'subscript';
  const underline = UNDERLINE_FROM_ORDINAL.get(rec.underline);
  if (underline) out.underline = underline;
  const fontArgb = colorArgb(rec.color);
  if (fontArgb !== BLACK_ARGB && fontArgb !== NO_COLOR_ARGB) {
    out.color = cssColorFromArgb(fontArgb);
  }
  if (rec.outline) out.fontOutline = true;
  if (rec.shadow) out.fontShadow = true;
  if (rec.condense) out.fontCondense = true;
  if (rec.extend) out.fontExtend = true;
  return out;
}

/** Translate an engine FillRecord back into the CellFormat fill fields. */
export function fillRecordToFormat(
  rec: FillRecord,
  options: { cell?: boolean } = {},
): Partial<CellFormat> {
  if (rec.gradient) {
    const g = rec.gradient;
    return {
      fillGradient: {
        type: g.type === GRADIENT_PATH ? 'path' : 'linear',
        degree: g.angleDeg,
        left: g.left,
        right: g.right,
        top: g.top,
        bottom: g.bottom,
        stops: g.stops.map((stop) => ({
          position: stop.position,
          color: cssColorFromArgb(colorArgb(stop.color)),
        })),
      },
    };
  }
  if (rec.pattern === 0) return {};
  const fgArgb = colorArgb(rec.foreground);
  const bgArgb = colorArgb(rec.background);
  if (rec.pattern === 1) {
    // A cell's solid fill without a foreground (`00000000` is read as none)
    // paints black; a differential format's fill takes its colour elsewhere.
    if (fgArgb === NO_COLOR_ARGB && rec.foreground?.kind !== LITERAL_COLOR_KIND) {
      return options.cell ? { fill: cssColorFromArgb(NO_COLOR_ARGB) } : {};
    }
    return { fill: cssColorFromArgb(fgArgb) };
  }
  const pattern = FILL_PATTERN_FROM_ORDINAL.get(rec.pattern);
  if (!pattern) {
    const preservedColor = bgArgb || fgArgb;
    return preservedColor === NO_COLOR_ARGB ? {} : { fill: cssColorFromArgb(preservedColor) };
  }
  const out: Partial<CellFormat> = { fillPattern: pattern };
  if (bgArgb !== NO_COLOR_ARGB) out.fill = cssColorFromArgb(bgArgb);
  if (fgArgb !== NO_COLOR_ARGB) out.fillPatternColor = cssColorFromArgb(fgArgb);
  return out;
}

/** Translate an engine BorderRecord back into the CellFormat borders field. */
export function borderRecordToFormat(rec: BorderRecord): Partial<CellFormat> {
  const sides: CellBorders = {};
  const map = (s: BorderSide): CellBorderSide | undefined => {
    if (s.style === BORDER_STYLE_NONE) return undefined;
    const style: NonNullable<Exclude<CellBorderSide, boolean | undefined>>['style'] = (() => {
      switch (s.style) {
        case BORDER_STYLE_MEDIUM:
          return 'medium';
        case BORDER_STYLE_THICK:
          return 'thick';
        case BORDER_STYLE_DASHED:
          return 'dashed';
        case BORDER_STYLE_DOTTED:
          return 'dotted';
        case BORDER_STYLE_DOUBLE:
          return 'double';
        case BORDER_STYLE_HAIR:
          return 'hair';
        case BORDER_STYLE_MEDIUM_DASHED:
          return 'mediumDashed';
        case BORDER_STYLE_DASH_DOT:
          return 'dashDot';
        case BORDER_STYLE_MEDIUM_DASH_DOT:
          return 'mediumDashDot';
        case BORDER_STYLE_DASH_DOT_DOT:
          return 'dashDotDot';
        case BORDER_STYLE_MEDIUM_DASH_DOT_DOT:
          return 'mediumDashDotDot';
        case BORDER_STYLE_SLANT_DASH_DOT:
          return 'slantDashDot';
        default:
          return 'thin';
      }
    })();
    const out: { style: typeof style; color?: string } = { style };
    const sideArgb = colorArgb(s.color);
    if (sideArgb !== BLACK_ARGB && sideArgb !== NO_COLOR_ARGB) {
      out.color = cssColorFromArgb(sideArgb);
    }
    return out;
  };
  const left = map(rec.left);
  const right = map(rec.right);
  const top = map(rec.top);
  const bottom = map(rec.bottom);
  if (left) sides.left = left;
  if (right) sides.right = right;
  if (top) sides.top = top;
  if (bottom) sides.bottom = bottom;
  if (rec.diagonalUp) sides.diagonalUp = map(rec.diagonal) ?? true;
  if (rec.diagonalDown) sides.diagonalDown = map(rec.diagonal) ?? true;
  if (Object.keys(sides).length === 0) return {};
  return { borders: sides };
}

/** Built-in numFmt id constant — exported so writeback can pass it as the
 *  fallback for `general` cells without a separate addNumFmt call. */
export { BUILTIN_NUM_FMT_GENERAL };
