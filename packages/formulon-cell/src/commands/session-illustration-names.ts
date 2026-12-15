/** Names of pictures, shapes and text boxes that no engine object names: the engine names every
 *  drawing it holds, so these serve only session-only drawings (an engine without drawings). */

import type { Strings } from '../i18n/strings.js';
import type { SessionIllustration, SessionShapeKind } from '../store/store.js';

/** Name templates of the drawing kinds; `{n}` is the drawing's number among its kind. */
export type IllustrationNameTemplates = Pick<
  Strings['sessionIllustrations'],
  | 'pictureName'
  | 'rectangleName'
  | 'roundedRectangleName'
  | 'ovalName'
  | 'triangleName'
  | 'diamondName'
  | 'lineName'
  | 'arrowName'
  | 'textBoxName'
>;

const SHAPE_NAME_TEMPLATE: Record<SessionShapeKind, keyof IllustrationNameTemplates> = {
  rectangle: 'rectangleName',
  'rounded-rectangle': 'roundedRectangleName',
  oval: 'ovalName',
  triangle: 'triangleName',
  diamond: 'diamondName',
  line: 'lineName',
  arrow: 'arrowName',
};

type NamedKind = Pick<SessionIllustration, 'kind' | 'shape' | 'textBox' | 'sheet'>;

const nameTemplate = (item: NamedKind, names: IllustrationNameTemplates): string =>
  item.kind === 'image'
    ? names.pictureName
    : item.textBox
      ? names.textBoxName
      : names[SHAPE_NAME_TEMPLATE[item.shape ?? 'rectangle']];

/** The numbered name of a drawing that carries none: its position among its kind on its sheet. */
export const defaultIllustrationName = (
  illustrations: readonly SessionIllustration[],
  item: SessionIllustration,
  names: IllustrationNameTemplates,
): string => {
  const sameKind = (entry: SessionIllustration): boolean =>
    entry.sheet === item.sheet &&
    entry.kind === item.kind &&
    entry.shape === item.shape &&
    !entry.textBox === !item.textBox;
  const index = illustrations.filter(sameKind).indexOf(item);
  return nameTemplate(item, names).replace('{n}', String(index + 1));
};

/** A drawing's name: the one it carries, else its numbered default. */
export const illustrationName = (
  illustrations: readonly SessionIllustration[],
  item: SessionIllustration,
  names: IllustrationNameTemplates,
): string => item.name ?? defaultIllustrationName(illustrations, item, names);
