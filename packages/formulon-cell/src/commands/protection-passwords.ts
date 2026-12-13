import {
  hashSheetProtectionPassword,
  legacySheetPasswordHash,
  verifySheetProtectionPasswordHash,
} from '../engine/protection-password.js';
import type { SheetProtectionPasswordHash, State } from '../store/store.js';

/** Sheets whose typed password is still being hashed. */
const pendingPasswordHashes = new Set<Promise<void>>();

/** Resolves once every typed password (sheet, workbook structure and allowed
 *  edit range) has been hashed and written; await it before saving to be sure
 *  the file carries the modern hash rather than the 16-bit verifier written
 *  immediately. */
export const whenSheetPasswordsHashed = async (): Promise<void> => {
  while (pendingPasswordHashes.size > 0) await Promise.all([...pendingPasswordHashes]);
};

interface PasswordFields {
  password?: string;
  legacyPasswordHash?: string;
  passwordHash?: SheetProtectionPasswordHash;
}

export const hasPasswordFields = (entry: PasswordFields): boolean =>
  !!entry.password || !!entry.passwordHash || !!entry.legacyPasswordHash;

/** Whether `password` matches typed text of this session, a modern salted
 *  hash, or the 16-bit verifier of a loaded file; true when none is set. */
const verifyPasswordFields = async (entry: PasswordFields, password: string): Promise<boolean> => {
  if (entry.password !== undefined) return password === entry.password;
  if (entry.passwordHash) return verifySheetProtectionPasswordHash(password, entry.passwordHash);
  if (entry.legacyPasswordHash !== undefined) {
    return legacySheetPasswordHash(password) === entry.legacyPasswordHash.toUpperCase();
  }
  return true;
};

/** Whether `password` unlocks the protected `sheet`. */
export async function verifySheetProtectionPassword(
  state: State,
  sheet: number,
  password: string,
): Promise<boolean> {
  const entry = state.protection.protectedSheets.get(sheet);
  return entry ? verifyPasswordFields(entry, password) : true;
}

/** Whether unprotecting `sheet` requires a password. */
export function sheetHasPassword(state: State, sheet: number): boolean {
  const entry = state.protection.protectedSheets.get(sheet);
  return !!entry && hasPasswordFields(entry);
}

export function protectedSheetPassword(state: State, sheet: number): string | undefined {
  return state.protection.protectedSheets.get(sheet)?.password;
}

export function protectedSheetPasswordHash(
  state: State,
  sheet: number,
): SheetProtectionPasswordHash | undefined {
  const passwordHash = state.protection.protectedSheets.get(sheet)?.passwordHash;
  return passwordHash ? { ...passwordHash } : undefined;
}

/** The workbook structure password typed this session.
 *  @deprecated It is undefined once the password is hashed (right after
 *  protecting) and for loaded files; use `verifyWorkbookStructurePassword`. */
export function workbookStructurePassword(state: State): string | undefined {
  return state.protection.workbookStructure?.password;
}

/** Whether unprotecting the workbook structure requires a password. */
export function workbookStructureHasPassword(state: State): boolean {
  const entry = state.protection.workbookStructure;
  return !!entry && hasPasswordFields(entry);
}

/** Whether `password` unlocks the protected workbook structure. */
export async function verifyWorkbookStructurePassword(
  state: State,
  password: string,
): Promise<boolean> {
  const entry = state.protection.workbookStructure;
  return entry ? verifyPasswordFields(entry, password) : true;
}

/** Swap a freshly typed password for its salted hash once computed, unless
 *  `current` no longer holds the typed text. The typed text is dropped. */
export const upgradeStoredPassword = <T extends PasswordFields>(
  password: string,
  current: () => T | undefined,
  apply: (entry: T, passwordHash: SheetProtectionPasswordHash) => void,
): void => {
  const task = hashSheetProtectionPassword(password)
    .then((passwordHash) => {
      const entry = current();
      if (!passwordHash || entry?.password !== password || entry.passwordHash) return;
      apply(entry, passwordHash);
    })
    .catch(() => {})
    .finally(() => {
      pendingPasswordHashes.delete(task);
    });
  pendingPasswordHashes.add(task);
};

/** Whether unlocking the allowed edit range `id` requires a password. */
export function allowedEditRangeHasPassword(state: State, id: string): boolean {
  const entry = state.protection.allowedEditRanges.find((e) => e.id === id);
  return !!entry && hasPasswordFields(entry);
}

/** Whether `password` unlocks the allowed edit range `id`. */
export async function verifyAllowedEditRangePassword(
  state: State,
  id: string,
  password: string,
): Promise<boolean> {
  const entry = state.protection.allowedEditRanges.find((e) => e.id === id);
  return entry ? verifyPasswordFields(entry, password) : true;
}
