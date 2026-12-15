import { describe, expect, it, vi } from 'vitest';
import {
  INSTANCE_API_COMMENT_ENTRY,
  INSTANCE_API_HYPERLINK_ENTRY,
  INSTANCE_API_NAME_MANAGER_ENTRY,
  INSTANCE_API_PAGE_SETUP_ENTRY,
  INSTANCE_API_VALIDATION_ENTRY,
} from '../../../src/interact/dialog-entry.js';
import {
  createInstanceDialogApi,
  type InstanceDialogApiDeps,
} from '../../../src/mount/instance-dialog-api.js';
import { createSpreadsheetStore } from '../../../src/store/store.js';

const setup = (permit = true) => {
  const dialog = () => ({ open: vi.fn(), close: vi.fn(), toggle: vi.fn() });
  const featureState = {
    conditionalDialog: dialog(),
    hyperlinkDialog: dialog(),
    commentDialog: dialog(),
    namedRangeDialog: dialog(),
    pageSetupDialog: dialog(),
    formatDialog: dialog(),
    goToDialog: dialog(),
    watchPanel: dialog(),
  };
  const alwaysOnDialogs = {
    openCellStyles: vi.fn(),
    openEvaluateFormula: vi.fn(),
  };
  const findReplace = dialog();
  const permits = vi.fn(() => permit);
  const api = createInstanceDialogApi({
    featureState,
    alwaysOnDialogs,
    store: createSpreadsheetStore(),
    getWb: () => {
      throw new Error('workbook is not read by the dialog routes');
    },
    getBinding: () => ({ findReplace }),
    getUserHandle: () => undefined,
    permits,
    ensureWatchWindow: vi.fn(),
    refreshFeaturesView: vi.fn(),
    insertCopiedCells: vi.fn(),
  } as unknown as InstanceDialogApiDeps);
  return { api, featureState, alwaysOnDialogs, findReplace, permits };
};

describe('instance dialog API routes', () => {
  it('forwards the conditional dialog options unchanged', () => {
    const { api, featureState } = setup();
    const options = { mode: 'highlight' } as unknown as Parameters<
      typeof api.openConditionalDialog
    >[0];
    api.openConditionalDialog(options);
    expect(featureState.conditionalDialog.open).toHaveBeenCalledWith(options);
  });

  it('opens the cell styles gallery only when the format operation is permitted', () => {
    const allowed = setup();
    allowed.api.openCellStylesGallery();
    expect(allowed.permits).toHaveBeenCalledWith('format');
    expect(allowed.alwaysOnDialogs.openCellStyles).toHaveBeenCalledOnce();

    const denied = setup(false);
    denied.api.openCellStylesGallery();
    expect(denied.alwaysOnDialogs.openCellStyles).not.toHaveBeenCalled();
  });

  it('opens Evaluate Formula without a permission check', () => {
    const { api, alwaysOnDialogs, permits } = setup(false);
    api.openEvaluateFormulaDialog();
    expect(alwaysOnDialogs.openEvaluateFormula).toHaveBeenCalledOnce();
    expect(permits).not.toHaveBeenCalled();
  });

  it('opens the hyperlink dialog under the instance API entry', () => {
    const { api, featureState } = setup();
    api.openHyperlinkDialog();
    expect(featureState.hyperlinkDialog.open).toHaveBeenCalledWith(INSTANCE_API_HYPERLINK_ENTRY);
  });

  it('opens the comment dialog with the caller options and the instance API entry', () => {
    const { api, featureState } = setup();
    const options = { mode: 'new' } as unknown as Parameters<typeof api.openCommentDialog>[0];
    api.openCommentDialog(options);
    expect(featureState.commentDialog.open).toHaveBeenCalledWith({
      ...options,
      entry: INSTANCE_API_COMMENT_ENTRY,
    });
  });

  it('closes find and replace through the engine binding', () => {
    const { api, findReplace } = setup();
    api.closeFindReplace();
    expect(findReplace.close).toHaveBeenCalledOnce();
  });

  it('opens the name manager under the instance API entry', () => {
    const { api, featureState } = setup();
    api.openNamedRangeDialog();
    expect(featureState.namedRangeDialog.open).toHaveBeenCalledWith(
      INSTANCE_API_NAME_MANAGER_ENTRY,
    );
  });

  it('opens page setup on the requested tab under the instance API entry', () => {
    const { api, featureState } = setup();
    api.openPageSetup('sheet');
    expect(featureState.pageSetupDialog.open).toHaveBeenCalledWith(
      'sheet',
      INSTANCE_API_PAGE_SETUP_ENTRY,
    );
  });

  it('opens data validation as the format dialog validation mode', () => {
    const { api, featureState } = setup();
    api.openDataValidationDialog();
    expect(featureState.formatDialog.open).toHaveBeenCalledWith('more', {
      mode: 'dataValidation',
      focus: 'validation',
      entry: INSTANCE_API_VALIDATION_ENTRY,
    });
  });

  it('opens Go To Special on its own tab', () => {
    const { api, featureState } = setup();
    api.openGoToSpecial();
    expect(featureState.goToDialog.open).toHaveBeenCalledWith('special');
  });

  it('closes the watch window panel', () => {
    const { api, featureState } = setup();
    api.closeWatchWindow();
    expect(featureState.watchPanel.close).toHaveBeenCalledOnce();
  });
});
