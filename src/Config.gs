/** MonitorScan 0.3.3. Keep project-specific IDs in Google, not in GitHub. */
var MONITORSCAN_BOOTSTRAP = {
  // Leave this placeholder in Git. Standalone: set Script Property
  // MONITORSCAN_CONTROL_SPREADSHEET_ID to the control spreadsheet ID or URL.
  // A project opened through the control sheet can discover its parent itself.
  controlSpreadsheetId: 'CHANGE_ME'
};

function MonitorScanSetup() { return MonitorScanEngine.setup(); }
function MonitorScanDiscover() { return MonitorScanEngine.discover(); }
function MonitorScanApprove() { return MonitorScanEngine.approve(); }
function MonitorScanNow() { return MonitorScanEngine.scanNow(); }
function MonitorScanTick() { return MonitorScanEngine.tick(); }
function MonitorScanEdited(e) { return MonitorScanEngine.edited(e); }
function MonitorScanInstall() { return MonitorScanEngine.install(); }
function MonitorScanDisable() { return MonitorScanEngine.disable(); }
function MonitorScanShowStatus() { return MonitorScanEngine.showStatus(); }

/** This menu is available when the script is bound to the control spreadsheet. */
function MonitorScanMenu() {
  if (!SpreadsheetApp.getActiveSpreadsheet()) return;
  SpreadsheetApp.getUi().createMenu('MonitorScan')
    .addItem('Set up control sheets', 'MonitorScanSetup')
    .addItem('Discover columns', 'MonitorScanDiscover')
    .addItem('Approve reviewed baselines', 'MonitorScanApprove')
    .addSeparator()
    .addItem('Scan now', 'MonitorScanNow')
    .addItem('Show status', 'MonitorScanShowStatus')
    .addSeparator()
    .addItem('Enable schedule', 'MonitorScanInstall')
    .addItem('Disable schedule', 'MonitorScanDisable')
    .addToUi();
}

/** Google requires this reserved simple-trigger name. */
function onOpen() { MonitorScanMenu(); }
