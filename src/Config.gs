/**
 * Identifies the control workbook when this project is used without a bound sheet.
 * A saved DIMS_CONTROL_SPREADSHEET_ID property takes precedence; a project
 * bound to the control workbook can resolve its parent during setup.
 */
var DIMS_BOOTSTRAP = {
  controlSpreadsheetId: 'CHANGE_ME'
};

/** Validates the control tables and migrates supported prior installations. */
function DIMSSetup() { return DIMSEngine.setup(); }
/** Prepares review rows for new datasets without replacing approved datasets' drafts. */
function DIMSDiscover() { return DIMSEngine.discover(); }
/** Approves reviewed new datasets owned by the current Google account. */
function DIMSApprove() { return DIMSEngine.approve(); }
/** Discovers only the dataset selected in DIMS Assets or DIMS Review, including a disabled draft. */
function DIMSDiscoverSelected() { return DIMSEngine.discover(DIMSControl.selectedAssetId()); }
/** Applies the configured owner's reviewed rules only to the selected dataset. */
function DIMSApproveSelected() { return DIMSEngine.approve(DIMSControl.selectedAssetId()); }
/** Adds required edit-trigger coverage and enables the selected approved dataset. */
function DIMSEnableSelected() { return DIMSEngine.activate(DIMSControl.selectedAssetId()); }
/** Stops scans for the selected dataset while leaving other datasets' monitoring running. */
function DIMSDisableSelected() { return DIMSEngine.deactivate(DIMSControl.selectedAssetId()); }
/** Forces a complete check of enabled, approved datasets using their saved contracts. */
function DIMSNow() { return DIMSEngine.scanNow(); }
/** Timer entry point: checks pending edits, confirmations, and unconditional scan intervals. */
function DIMSTick() { return DIMSEngine.tick(); }
/** Source edit entry point: records pending work without reading source cell contents. */
function DIMSEdited(e) { return DIMSEngine.edited(e); }
/** Creates the initial schedule or reconciles its source edit triggers without pausing the timer. */
function DIMSInstall() { return DIMSEngine.install(); }
/** Removes this installation's recorded triggers; approved contracts remain available. */
function DIMSDisable() { return DIMSEngine.disable(); }
/** Refreshes schedule and dataset health in DIMS Status. */
function DIMSShowStatus() { return DIMSEngine.showStatus(); }

/** Adds control-sheet actions; selected dataset actions use one Assets or Review data row. */
function DIMSMenu() {
  if (!SpreadsheetApp.getActiveSpreadsheet()) return;
  SpreadsheetApp.getUi().createMenu('Data Integrity Monitoring System')
    .addItem('Discover selected dataset', 'DIMSDiscoverSelected')
    .addItem('Approve selected dataset', 'DIMSApproveSelected')
    .addItem('Enable selected dataset', 'DIMSEnableSelected')
    .addItem('Disable selected dataset', 'DIMSDisableSelected')
    .addSeparator()
    .addItem('Scan enabled datasets now', 'DIMSNow')
    .addItem('Show status', 'DIMSShowStatus')
    .addSeparator()
    .addItem('Discover new datasets', 'DIMSDiscover')
    .addItem('Approve new datasets', 'DIMSApprove')
    .addSeparator()
    .addItem('Set up control sheets', 'DIMSSetup')
    .addItem('Enable schedule', 'DIMSInstall')
    .addItem('Disable schedule', 'DIMSDisable')
    .addToUi();
}

/** Google requires this reserved simple-trigger name. */
function onOpen() { DIMSMenu(); }
