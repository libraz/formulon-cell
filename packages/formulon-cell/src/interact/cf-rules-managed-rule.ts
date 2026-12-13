import { formatA1Range } from '../engine/address.js';
import type { Strings } from '../i18n/strings.js';
import type { ConditionalRule } from '../store/store.js';

/** Maps the engine's CF rule type ordinal to a localized display label.
 *  Ordinals mirror `formulon::cf::RuleType`. */
export const ruleTypeLabel = (type: number, t: Strings['cfRulesDialog']): string => {
  const labels: Readonly<Record<number, string>> = {
    0: t.ruleExpression,
    1: t.ruleCellIs,
    2: t.ruleColorScale,
    3: t.ruleDataBar,
    4: t.ruleIconSet,
    5: t.ruleTop10,
    6: t.ruleAboveAverage,
    7: t.ruleContainsText,
    8: t.ruleNotContainsText,
    9: t.ruleBeginsWith,
    10: t.ruleEndsWith,
    11: t.ruleContainsBlanks,
    12: t.ruleNotContainsBlanks,
    13: t.ruleContainsErrors,
    14: t.ruleNotContainsErrors,
    15: t.ruleTimePeriod,
    16: t.ruleDuplicateValues,
    17: t.ruleUniqueValues,
  };
  return labels[type] ?? `type=${type}`;
};

export const formatSqref = (
  sqref: ReadonlyArray<{
    firstRow: number;
    firstCol: number;
    lastRow: number;
    lastCol: number;
  }>,
): string => {
  if (sqref.length === 0) return '';
  return sqref
    .map((r) => {
      return formatA1Range({ r0: r.firstRow, c0: r.firstCol, r1: r.lastRow, c1: r.lastCol });
    })
    .join(' ');
};

export const sessionRuleTypeLabel = (
  rule: ConditionalRule,
  t: Strings['cfRulesDialog'],
): string => {
  switch (rule.kind) {
    case 'formula':
      return t.ruleExpression;
    case 'cell-value':
      return t.ruleCellIs;
    case 'color-scale':
      return t.ruleColorScale;
    case 'data-bar':
      return t.ruleDataBar;
    case 'icon-set':
      return t.ruleIconSet;
    case 'top-bottom':
      return t.ruleTop10;
    case 'average':
      return t.ruleAboveAverage;
    case 'text-contains':
      return t.ruleContainsText;
    case 'date-occurring':
      return t.ruleTimePeriod;
    case 'duplicates':
      return t.ruleDuplicateValues;
    case 'unique':
      return t.ruleUniqueValues;
    case 'blanks':
      return t.ruleContainsBlanks;
    case 'non-blanks':
      return t.ruleNotContainsBlanks;
    case 'errors':
      return t.ruleContainsErrors;
    case 'no-errors':
      return t.ruleNotContainsErrors;
  }
};

export type SqrefArea = { firstRow: number; firstCol: number; lastRow: number; lastCol: number };

export type ManagedRule =
  | {
      source: 'engine';
      index: number;
      id: string;
      priorityValue: number;
      priority: string;
      rule: string;
      format: string;
      range: string;
      stopIfTrue: boolean;
      /** Store indexes of the hydrated copies of this rule, one per range. */
      copies: number[];
      /** Number of areas in the rule's sqref; only a single area is editable here. */
      areas: number;
    }
  | {
      source: 'session';
      index: number;
      priority: string;
      rule: string;
      format: string;
      range: string;
      stopIfTrue: boolean;
    };
