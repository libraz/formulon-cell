export const RIBBON_KEYSHORTCUTS: Readonly<Record<string, string>> = {
  copy: 'Control+C Meta+C',
  cut: 'Control+X Meta+X',
  findHome: 'Control+F Meta+F',
  findReview: 'Control+F Meta+F',
  formatCells: 'Control+1 Meta+1',
  formatCellsHome: 'Control+1 Meta+1',
  fx: 'Shift+F3',
  fxInsert: 'Shift+F3',
  gotoSpecial: 'F5 Control+G Meta+G',
  gotoSpecialHome: 'F5 Control+G Meta+G',
  hyperlinkInsert: 'Control+K Meta+K',
  namedRanges: 'Control+F3',
  paste: 'Control+V Meta+V',
  recalcNow: 'F9',
  recalcSheet: 'Shift+F9',
  spellingReview: 'F7',
  redoHome: 'Control+Y Meta+Y Meta+Shift+Z',
  undoHome: 'Control+Z Meta+Z',
};

/** The same shortcut declaration drives the ribbon's ARIA metadata and the
 *  host-level commands that own the corresponding behavior.  ARIA accepts a
 *  space-separated list of alternatives (for example Control on Windows and
 *  Meta on macOS), so match each alternative exactly rather than maintaining
 *  a second modifier table in the host. */
type ShortcutKeyboardEvent = Pick<
  KeyboardEvent,
  'altKey' | 'ctrlKey' | 'key' | 'metaKey' | 'shiftKey'
>;

const shortcutMatches = (event: ShortcutKeyboardEvent, shortcut: string): boolean => {
  const parts = shortcut.split('+');
  const key = parts.at(-1);
  if (!key) return false;
  const has = (modifier: 'Alt' | 'Control' | 'Meta' | 'Shift'): boolean => parts.includes(modifier);
  return (
    event.altKey === has('Alt') &&
    event.ctrlKey === has('Control') &&
    event.metaKey === has('Meta') &&
    event.shiftKey === has('Shift') &&
    event.key.toLowerCase() === key.toLowerCase()
  );
};

/** Whether an event is one of the shortcut alternatives declared for a
 *  ribbon command. Unknown commands intentionally match nothing. */
export const matchesRibbonShortcut = (
  event: ShortcutKeyboardEvent,
  ...commandIds: readonly string[]
): boolean =>
  commandIds.some((commandId) =>
    (RIBBON_KEYSHORTCUTS[commandId] ?? '')
      .split(' ')
      .filter(Boolean)
      .some((shortcut) => shortcutMatches(event, shortcut)),
  );
