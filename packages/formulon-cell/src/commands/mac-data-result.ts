/** Shared result and error shape of the Mac data tools. */
import type { Strings } from '../i18n/strings.js';
import { localizedDecisionReason, type RefusalLike } from './permission-reasons.js';

/** Keys of the localized `macData.errors` table. */
export type MacDataErrorCode = keyof Strings['mac']['data']['errors'];

export interface MacDataError {
  readonly status: 'rejected' | 'invalid' | 'unsupported' | 'stale' | 'nonconverged';
  readonly code: MacDataErrorCode;
  /** Detail supplied by the host policy, command pipeline, or a thrown error.
   *  Absent when the code alone describes the failure. */
  readonly reason?: string;
  /** The refusal that decided the failure; its built-in reason is localized
   *  by `describeMacDataError`, host text is shown as is. */
  readonly refusal?: RefusalLike;
}

/** Localized text for a failure: the refusal's reason, the detail supplied by
 *  the host or a thrown error, otherwise the table entry for its code. */
export const describeMacDataError = (strings: Strings, error: MacDataError): string =>
  error.refusal
    ? localizedDecisionReason(error.refusal, strings)
    : (error.reason ?? strings.mac.data.errors[error.code]);

export type MacDataResult<T> =
  | { readonly ok: true; readonly value: T }
  | { readonly ok: false; readonly error: MacDataError };

export const failure = (
  status: MacDataError['status'],
  code: MacDataErrorCode,
  detail?: string | RefusalLike,
): MacDataResult<never> => {
  if (detail === undefined) return { ok: false, error: { status, code } };
  if (typeof detail === 'string') return { ok: false, error: { status, code, reason: detail } };
  return {
    ok: false,
    error: {
      status,
      code,
      ...(detail.reason === undefined ? {} : { reason: detail.reason }),
      refusal: detail,
    },
  };
};

/** The message of a thrown value, when it carries one. */
export const thrownReason = (error: unknown): string | undefined =>
  error instanceof Error && error.message ? error.message : undefined;

export const success = <T>(value: T): MacDataResult<T> => ({ ok: true, value });
