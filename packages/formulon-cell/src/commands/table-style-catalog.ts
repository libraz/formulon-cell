import type { StyleElementFormats } from '../engine/table-style-elements.js';
import type { WorkbookHandle } from '../engine/workbook-handle.js';
import type { TableOverlay } from './format-as-table.js';

/** "Format As Table" overlay. With a table-authoring engine every overlay is
 * backed by an engine table of the same `name`, which the store mirror keeps
 * in step; without one it decorates a plain range for the session only. */
export type TableStyle = 'light' | 'medium' | 'dark';

/** The elements a custom table style paints: its family and hue. */
export function approximateTableStyleElements(
  style: TableStyle,
  color?: string,
): StyleElementFormats {
  const swatch = tableStyleSwatch(style, color);
  const header = { fill: swatch.header, color: swatch.headerText, bold: true };
  return {
    headerRow: header,
    totalRow: header,
    firstRowStripe: { fill: swatch.band },
    firstColumnStripe: { fill: swatch.band },
    firstColumn: { bold: true },
    lastColumn: { bold: true },
  };
}

/** The elements a gallery pick (family, hue, variant) is authored as: whole-table border in
 *  the hue, header fill and text, bold totals, optional stripe and first-column elements. */
export function galleryStyleElements(
  style: TableStyle,
  color: string,
  variant: TableVariant,
): StyleElementFormats {
  const swatch = tableStyleSwatch(style, color);
  const { banded, firstCol } = tableVariantOptions(variant);
  const side = { style: 'thin' as const, color };
  return {
    wholeTable: { borders: { top: side, bottom: side, left: side, right: side } },
    headerRow: { fill: swatch.header, color: swatch.headerText, bold: true },
    totalRow: { bold: true },
    ...(banded ? { firstRowStripe: { fill: swatch.band } } : {}),
    ...(firstCol ? { firstColumn: { bold: true } } : {}),
  };
}

/** Built-in table-style hues — one column per swatch in the style gallery,
 *  ordered to mirror the desktop spreadsheet's themed accent columns. */
const TABLE_STYLE_COLORS: readonly string[] = [
  '#808080',
  '#4472c4',
  '#ed7d31',
  '#a5a5a5',
  '#ffc000',
  '#5b9bd5',
  '#70ad47',
];

/** Fallback hue for overlays created before the gallery existed, or loaded
 *  from the engine without an explicit color. */
export const DEFAULT_TABLE_COLOR = '#4472c4';

const parseHex = (hex: string): [number, number, number] => {
  const h = hex.replace('#', '');
  return [
    Number.parseInt(h.slice(0, 2), 16),
    Number.parseInt(h.slice(2, 4), 16),
    Number.parseInt(h.slice(4, 6), 16),
  ];
};
const toHexByte = (n: number): string =>
  Math.max(0, Math.min(255, Math.round(n)))
    .toString(16)
    .padStart(2, '0');
const mixHex = (hex: string, toward: string, t: number): string => {
  const [r, g, b] = parseHex(hex);
  const [tr, tg, tb] = parseHex(toward);
  return `#${toHexByte(r + (tr - r) * t)}${toHexByte(g + (tg - g) * t)}${toHexByte(b + (tb - b) * t)}`;
};

/** Resolved fills for a table style — shared by the grid painter and the
 *  style-gallery thumbnails so the preview always matches the applied look. */
export interface TableStyleSwatch {
  base: string;
  header: string;
  headerText: string;
  band: string;
}

/** Banded-rows / first-column option pair of a table, as one gallery value. */
export type TableVariant = 'plain' | 'banded' | 'firstCol' | 'bandedFirstCol';

/** The stripe elements whose band size a custom style can set. */
export type StripeElement =
  | 'firstRowStripe'
  | 'secondRowStripe'
  | 'firstColumnStripe'
  | 'secondColumnStripe';

/** A custom table or PivotTable style: a format per element, plus stripe band sizes. */
export interface CustomTableStyle {
  id: string;
  label: string;
  elements: StyleElementFormats;
  /** Rows or columns per stripe band; absent or 1 is one row or column. */
  stripeSizes?: Partial<Record<StripeElement, number>>;
}

export interface PivotTableStyleAssignment {
  sheetIndex: number;
  pivotIndex: number;
  styleId: string;
}

/** Derive the header / banded-row fills for a `(style, color)` pair. */
function tableStyleSwatch(
  style: TableStyle,
  color: string = DEFAULT_TABLE_COLOR,
): TableStyleSwatch {
  if (style === 'light') {
    return {
      base: color,
      header: mixHex(color, '#ffffff', 0.72),
      headerText: '#1f1f1f',
      band: mixHex(color, '#ffffff', 0.92),
    };
  }
  if (style === 'dark') {
    return {
      base: color,
      header: mixHex(color, '#000000', 0.45),
      headerText: '#ffffff',
      band: mixHex(color, '#ffffff', 0.8),
    };
  }
  return {
    base: color,
    header: color,
    headerText: '#ffffff',
    band: mixHex(color, '#ffffff', 0.84),
  };
}

const CUSTOM_TABLE_STYLE_PREFIX = 'custom-table:';
const CUSTOM_PIVOT_TABLE_STYLE_PREFIX = 'custom-pivot-table:';

const BUILTIN_STYLE_PREFIX: Record<TableStyle, string> = {
  light: 'TableStyleLight',
  medium: 'TableStyleMedium',
  dark: 'TableStyleDark',
};
const BUILTIN_STYLE_COUNT: Record<TableStyle, number> = { light: 21, medium: 28, dark: 11 };

/** Index into `TABLE_STYLE_COLORS` nearest to `color`: no color, then the six accents. */
const paletteIndex = (color: string): number => {
  const [r, g, b] = parseHex(color);
  let best = 0;
  let bestDistance = Number.POSITIVE_INFINITY;
  TABLE_STYLE_COLORS.forEach((swatch, i) => {
    const [pr, pg, pb] = parseHex(swatch);
    const distance = (r - pr) ** 2 + (g - pg) ** 2 + (b - pb) ** 2;
    if (distance < bestDistance) {
      best = i;
      bestDistance = distance;
    }
  });
  return best;
};

/** One built-in table style: its family, 1-based number and engine name. */
export interface BuiltinTableStyle {
  family: TableStyle;
  index: number;
  name: string;
}

/** Every built-in table style, in gallery order: Light 1-21, Medium 1-28, Dark 1-11. */
export const BUILTIN_TABLE_STYLES: readonly BuiltinTableStyle[] = (
  ['light', 'medium', 'dark'] as const
).flatMap((family) =>
  Array.from({ length: BUILTIN_STYLE_COUNT[family] }, (_, i) => ({
    family,
    index: i + 1,
    name: `${BUILTIN_STYLE_PREFIX[family]}${i + 1}`,
  })),
);

/** A section of the table style gallery. */
export type TableStyleGallerySection<C = CustomTableStyle> =
  | { readonly kind: 'custom'; readonly styles: readonly C[] }
  | { readonly kind: TableStyle; readonly styles: readonly BuiltinTableStyle[] };

/** Which gallery a section list is for: the Table Design and PivotTable Design galleries start
 *  their Light section with None; Home > Format as Table does not. */
export interface StyleGallerySurface {
  readonly none: boolean;
}

/** The None entry of the table style gallery: no style. */
const TABLE_STYLE_NONE: BuiltinTableStyle = { family: 'light', index: 0, name: '' };

/** The table style gallery's sections in order, shared by the menus and the in-ribbon strip:
 *  Custom first, when there is one, then Light (after None on `surface.none`), Medium and Dark. */
export function tableStyleGallerySections<C>(
  customs: readonly C[],
  surface: StyleGallerySurface,
): TableStyleGallerySection<C>[] {
  return [
    ...(customs.length > 0 ? [{ kind: 'custom' as const, styles: customs }] : []),
    ...(['light', 'medium', 'dark'] as const).map((kind) => ({
      kind,
      styles: [
        ...(kind === 'light' && surface.none ? [TABLE_STYLE_NONE] : []),
        ...BUILTIN_TABLE_STYLES.filter((entry) => entry.family === kind),
      ],
    })),
  ];
}

/** A section of the PivotTable style gallery; an empty name is None. */
export type PivotStyleGallerySection<C = CustomTableStyle> =
  | { readonly kind: 'custom'; readonly styles: readonly C[] }
  | { readonly kind: TableStyle; readonly names: readonly string[] };

const PIVOT_FAMILY_NAMES = { light: 'Light', medium: 'Medium', dark: 'Dark' } as const;

/** The PivotTable style gallery's sections in order, shared by its strip and menu: Custom first,
 *  as in the table gallery, then Light 1-28 (after None on `surface.none`), Medium 1-28 and
 *  Dark 1-28. */
export function pivotStyleGallerySections<C>(
  customs: readonly C[],
  surface: StyleGallerySurface,
): PivotStyleGallerySection<C>[] {
  return [
    ...(customs.length > 0 ? [{ kind: 'custom' as const, styles: customs }] : []),
    ...(['light', 'medium', 'dark'] as const).map((kind) => ({
      kind,
      names: [
        ...(kind === 'light' && surface.none ? [''] : []),
        ...Array.from({ length: 28 }, (_, i) => `PivotStyle${PIVOT_FAMILY_NAMES[kind]}${i + 1}`),
      ],
    })),
  ];
}

/** Built-in engine style name for a gallery family and hue: the first block
 *  of each family, one style per palette column. */
export const tableStyleName = (style: TableStyle, color: string = DEFAULT_TABLE_COLOR): string =>
  `${BUILTIN_STYLE_PREFIX[style]}${paletteIndex(color) + 1}`;

/** Gallery family and hue of a built-in engine style name; null for any
 *  other name. Every block of a family maps onto its palette columns. */
export const parseTableStyleName = (name: string): { style: TableStyle; color: string } | null => {
  for (const style of ['light', 'medium', 'dark'] as const) {
    const prefix = BUILTIN_STYLE_PREFIX[style];
    if (!name.startsWith(prefix)) continue;
    const digits = name.slice(prefix.length);
    if (!/^[1-9]\d*$/.test(digits)) return null;
    const n = Number(digits);
    if (n > BUILTIN_STYLE_COUNT[style]) return null;
    // Dark8-11 follow the neutral / accent1+2 / accent3+4 / accent5+6 pairs; take the first of each.
    const column = style === 'dark' && n > 7 ? ([0, 1, 3, 5][n - 8] ?? 0) : (n - 1) % 7;
    return { style, color: TABLE_STYLE_COLORS[column] ?? DEFAULT_TABLE_COLOR };
  }
  return null;
};

/** Engine style name an overlay is written as. */
export const overlayStyleName = (
  table: Pick<TableOverlay, 'style' | 'color' | 'styleName'>,
): string => table.styleName ?? tableStyleName(table.style, table.color);

export function customTableStyleId(name: string): string {
  return `${CUSTOM_TABLE_STYLE_PREFIX}${name.trim()}`;
}

export function customPivotTableStyleId(name: string): string {
  return `${CUSTOM_PIVOT_TABLE_STYLE_PREFIX}${name.trim()}`;
}

/** Whether two style names are the same: the desktop app compares them case-insensitively. */
export const sameStyleName = (a: string, b: string): boolean =>
  a.toLocaleLowerCase() === b.toLocaleLowerCase();

/** The gallery id a table or PivotTable style name is shown as: the id of the custom style that
 *  label names (any case), else the name itself, which is a built-in name or '' for none. */
const galleryStyleIdOf = (customs: readonly CustomTableStyle[], name: string): string =>
  customs.find((style) => sameStyleName(style.label, name))?.id ?? name;

/** The table style gallery id the style name `name` is current as. */
export const currentTableStyleId = (
  state: { tables: { customTableStyles?: readonly CustomTableStyle[] } },
  name: string,
): string => galleryStyleIdOf(state.tables.customTableStyles ?? [], name);

/** The PivotTable style gallery id the style name `name` is current as. */
export const currentPivotStyleId = (
  state: { tables: { customPivotTableStyles?: readonly CustomTableStyle[] } },
  name: string,
): string => galleryStyleIdOf(state.tables.customPivotTableStyles ?? [], name);

/** Every built-in table and PivotTable style name. */
const builtinStyleNames = (): string[] => [
  ...BUILTIN_TABLE_STYLES.map((entry) => entry.name),
  ...pivotStyleGallerySections([], { none: false }).flatMap((section) =>
    section.kind === 'custom' ? [] : section.names,
  ),
];

/** Why `name` cannot name a custom style: another custom style of either kind, or a built-in
 *  table or PivotTable style, already has it. `exceptLabel` is the style being modified. */
export function customStyleNameError(
  state: {
    tables: {
      customTableStyles?: readonly CustomTableStyle[];
      customPivotTableStyles?: readonly CustomTableStyle[];
    };
  },
  name: string,
  options: { exceptLabel?: string } = {},
): 'exists' | null {
  const label = name.trim();
  const { exceptLabel } = options;
  const clash = [
    ...(state.tables.customTableStyles ?? []),
    ...(state.tables.customPivotTableStyles ?? []),
  ].some(
    (style) =>
      sameStyleName(style.label, label) &&
      !(exceptLabel !== undefined && sameStyleName(style.label, exceptLabel)),
  );
  return clash || builtinStyleNames().some((builtin) => sameStyleName(builtin, label))
    ? 'exists'
    : null;
}

export function listCustomTableStyles(state: {
  tables: { customTableStyles?: readonly CustomTableStyle[] };
}): readonly CustomTableStyle[] {
  return state.tables.customTableStyles ?? [];
}

export function listCustomPivotTableStyles(state: {
  tables: { customPivotTableStyles?: readonly CustomTableStyle[] };
}): readonly CustomTableStyle[] {
  return state.tables.customPivotTableStyles ?? [];
}

export function customTableStyleById(
  state: { tables: { customTableStyles?: readonly CustomTableStyle[] } },
  id: string,
): CustomTableStyle | null {
  return (state.tables.customTableStyles ?? []).find((style) => style.id === id) ?? null;
}

export function customPivotTableStyleById(
  state: { tables: { customPivotTableStyles?: readonly CustomTableStyle[] } },
  id: string,
): CustomTableStyle | null {
  return (state.tables.customPivotTableStyles ?? []).find((style) => style.id === id) ?? null;
}

export function pivotTableStyleAssignment(
  state: { tables: { pivotTableStyles?: readonly PivotTableStyleAssignment[] } },
  sheetIndex: number,
  pivotIndex: number,
): PivotTableStyleAssignment | null {
  return (
    (state.tables.pivotTableStyles ?? []).find(
      (style) => style.sheetIndex === sheetIndex && style.pivotIndex === pivotIndex,
    ) ?? null
  );
}

export function tableVariantFromOptions(input: {
  banded?: boolean;
  firstCol?: boolean;
}): TableVariant {
  if (input.banded && input.firstCol) return 'bandedFirstCol';
  if (input.firstCol) return 'firstCol';
  if (input.banded === false) return 'plain';
  return 'banded';
}

function tableVariantOptions(variant: TableVariant): {
  banded: boolean;
  firstCol: boolean;
} {
  switch (variant) {
    case 'plain':
      return { banded: false, firstCol: false };
    case 'firstCol':
      return { banded: false, firstCol: true };
    case 'bandedFirstCol':
      return { banded: true, firstCol: true };
    default:
      return { banded: true, firstCol: false };
  }
}

/** Overlay options for a built-in style id, a custom table style id or a family id; null for an
 *  id that names none of them. */
export function tableStyleOptionsById(
  state: { tables: { customTableStyles?: readonly CustomTableStyle[] } },
  styleId: string,
  color?: string,
  variant: TableVariant = 'banded',
):
  | (Pick<TableOverlay, 'banded' | 'firstCol' | 'styleName'> &
      Partial<Pick<TableOverlay, 'style' | 'color'>>)
  | null {
  const custom = customTableStyleById(state, styleId);
  if (custom) return { styleName: custom.label, ...tableVariantOptions(variant) };
  // A built-in name keeps the name; the grid approximates it by family and hue.
  const builtin = parseTableStyleName(styleId);
  if (builtin) {
    return {
      style: builtin.style,
      color: builtin.color,
      styleName: styleId,
      ...tableVariantOptions(variant),
    };
  }
  if (styleId !== 'light' && styleId !== 'medium' && styleId !== 'dark') return null;
  return { style: styleId, color, styleName: undefined, ...tableVariantOptions(variant) };
}

/** The built-in style a new table takes when the workbook names no default table style. */
const FALLBACK_TABLE_STYLE = 'TableStyleMedium2';

/** The style id a new table takes: the workbook's default table style, else Table Style Medium 2. */
export function defaultTableStyleId(
  state: { tables: { customTableStyles?: readonly CustomTableStyle[] } },
  workbook: Pick<WorkbookHandle, 'getTableStyleDefaults'> | null | undefined,
): string {
  const name = workbook?.getTableStyleDefaults()?.tableStyle ?? '';
  if (name === '') return FALLBACK_TABLE_STYLE;
  if (parseTableStyleName(name)) return name;
  return (
    listCustomTableStyles(state).find((style) => sameStyleName(style.label, name))?.id ??
    FALLBACK_TABLE_STYLE
  );
}
