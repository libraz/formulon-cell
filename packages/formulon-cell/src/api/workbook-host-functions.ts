import type {
  Workbook as EngineWorkbook,
  HostFunction,
  HostFunctionCallback,
  HostFunctionInput,
} from '@libraz/formulon';
import type { MemberSpec, WorkbookContext } from './facade-context.js';

/**
 * Functions the host implements in JavaScript and formulas call by name, as engine `Workbook`
 * members of the same name. Registering and removing them is not an undo step.
 */
export const WORKBOOK_HOST_FUNCTION_MEMBERS = {
  read: ['getHostFunction', 'listHostFunctions', 'hasPendingHostCalls'],
  change: { calc: ['addHostFunction', 'removeHostFunction', 'clearHostFunctions'] },
} as const satisfies MemberSpec<WorkbookContext>;

type HostFunctionReadName = (typeof WORKBOOK_HOST_FUNCTION_MEMBERS.read)[number];

declare module './workbook.js' {
  interface Workbook extends Pick<EngineWorkbook, HostFunctionReadName> {
    /**
     * Registers a function formulas in this workbook can call by `input.name`, and returns the
     * name as registered. Cells that already call the name calculate with it. An ASYNC result or
     * a STREAM value delivered later is calculated and shown as it arrives; under
     * `CalcMode.Manual` the cell reads `#BUSY!` until the next recalc. While mounted, the
     * formula editor offers the function as it offers a LAMBDA name.
     *
     * A registration is not an undo step and is not saved: a loaded copy keeps the formula and
     * its last value until the cell calculates again, as an edit or a full recalculation makes it,
     * and then reads `#NAME?`, unless the host registers the function on the loaded copy too.
     * @example
     * workbook.addHostFunction(
     *   { name: 'TAX', params: [{ name: 'amount' }] },
     *   (_call, amount) => Number(amount) * 0.1,
     * );
     * workbook.sheet(0).setFormula('B1', '=TAX(A1)');
     */
    addHostFunction(
      input: HostFunctionInput | HostFunction,
      callback: HostFunctionCallback,
    ): string;
    /**
     * Removes the host function `name` resolves to. Cells that call it read `#NAME?` at once,
     * including cells still waiting for an ASYNC or STREAM result, whose late delivery then
     * changes nothing. Not an undo step.
     */
    removeHostFunction(name: string): void;
    /** Removes every host function, as `removeHostFunction` removes one. Not an undo step. */
    clearHostFunctions(): void;
  }
}
