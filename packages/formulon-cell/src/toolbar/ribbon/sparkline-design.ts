import { SparklineType } from '@libraz/formulon';
import { isSheetProtected } from '../../commands/protection.js';
import {
  activeSparklineGroup,
  SPARKLINE_SHOW_COMMANDS,
  SPARKLINE_TYPE_COMMANDS,
  selectedSparklineCells,
  sparklineGroupIds,
} from '../../commands/sparkline-design.js';
import type { SpreadsheetInstance } from '../../mount/types.js';
import { projectOwnedDisabled } from '../menu-a11y.js';
import { indexRibbonButtons, type RibbonButtonIndex } from '../ribbon-active-state.js';
import { projectPressedState } from './button.js';
import { SPARKLINE_COMMANDS } from './sparkline-tabs.js';

/** The Axis menu and the Mac Axis dialog stay enabled on a protected sheet, their controls inert. */
const AXIS_COMMANDS: ReadonlySet<string> = new Set([
  SPARKLINE_COMMANDS.axis,
  SPARKLINE_COMMANDS.axisDialog,
]);

/** Marks a button this projection disabled, so a disabled state set elsewhere is left alone. */
const OWN_DISABLED = 'sparklineDisabled';
/** The command's own tooltip, kept so the disabled reason can come and go beneath it. */
const OWN_TITLE = 'sparklineTitle';

/** Sync the Sparkline tab under `host` with the group of the active cell: the pressed Type and
 *  Show toggles, Markers (line sparklines only), Group (two or more groups selected), and the
 *  greying a protected sheet asks for. The Axis menu and the Mac Axis dialog stay enabled on a
 *  protected sheet, with every control inert. The Style strip is refreshed to the group's preset. */
export const projectSparklineDesign = (
  host: HTMLElement,
  instance: SpreadsheetInstance,
  buttons: RibbonButtonIndex = indexRibbonButtons(host),
): void => {
  const state = instance.store.getState();
  const group = activeSparklineGroup(state);
  const protectedSheet = isSheetProtected(state, state.selection.active.sheet);
  const settings = group?.settings;
  const reason = instance.i18n.strings.mac.sparkline.protectedLocation;
  const oneGroup = sparklineGroupIds(state, selectedSparklineCells(state)).length < 2;
  for (const [id, group] of buttons) {
    const type = SPARKLINE_TYPE_COMMANDS[id];
    const flag = SPARKLINE_SHOW_COMMANDS[id];
    const isSparkline = type !== undefined || flag !== undefined || id.startsWith('sparkline');
    if (!isSparkline) continue;
    const toggle = type !== undefined || flag !== undefined;
    const pressed =
      type !== undefined ? settings?.type === type : !!flag && settings?.[flag] === true;
    const locked = !AXIS_COMMANDS.has(id) && protectedSheet;
    const disabled =
      !settings ||
      locked ||
      (id === 'sparklineShowMarkers' && settings.type !== SparklineType.Line) ||
      (id === SPARKLINE_COMMANDS.group && oneGroup);
    for (const button of group) {
      if (toggle) projectPressedState(button, pressed);
      projectOwnedDisabled(button, disabled, locked ? reason : null, OWN_DISABLED, {
        titleKey: OWN_TITLE,
        respectForeign: true,
      });
    }
  }
  host
    .querySelector(`[data-ribbon-gallery="${SPARKLINE_COMMANDS.styleGallery}"]`)
    ?.dispatchEvent(new Event('fc-ribbon-control-refresh'));
};
