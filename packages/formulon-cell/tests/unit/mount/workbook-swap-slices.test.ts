import { describe, expect, it } from 'vitest';
import { WORKBOOK_SWAP_RESET, WORKBOOK_SWAP_SURVIVES } from '../../../src/mount.js';
import { createSpreadsheetStore } from '../../../src/store/store.js';

describe('workbook swap slice lists', () => {
  const keys = Object.keys(createSpreadsheetStore().getState()).sort();
  const reset = new Set<string>(WORKBOOK_SWAP_RESET);
  const survives = new Set(Object.keys(WORKBOOK_SWAP_SURVIVES));

  it.each(keys)('classifies %s as reset or kept, not both', (key) => {
    expect(reset.has(key) !== survives.has(key), key).toBe(true);
  });

  it('names only slices the store has, each once', () => {
    expect([...reset, ...survives].sort()).toEqual(keys);
    expect(reset.size).toBe(WORKBOOK_SWAP_RESET.length);
  });

  it('gives every kept slice a reason', () => {
    for (const [key, reason] of Object.entries(WORKBOOK_SWAP_SURVIVES)) {
      expect(reason.trim(), key).not.toBe('');
    }
  });
});
