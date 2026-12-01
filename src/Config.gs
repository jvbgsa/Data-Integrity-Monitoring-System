/** Monitor Lizard 0.3.0. Keep project-specific IDs in Google, not in GitHub. */
var MONITOR_LIZARD_BOOTSTRAP = {
  // Optional for a script bound to the CONTROL spreadsheet. Required standalone.
  controlSpreadsheetId: 'CHANGE_ME'
};

function monitorLizardSetup() { return MLMonitor.setup(); }
function monitorLizardDiscover() { return MLMonitor.discover(); }
function monitorLizardApprove() { return MLMonitor.approve(); }
function monitorLizardScanNow() { return MLMonitor.scanNow(); }
function monitorLizardTick() { return MLMonitor.tick(); }
function monitorLizardEdited(e) { return MLMonitor.edited(e); }
function monitorLizardInstall() { return MLMonitor.install(); }
function monitorLizardDisable() { return MLMonitor.disable(); }
function monitorLizardShowStatus() { return MLMonitor.showStatus(); }

/** This menu is available when the script is bound to the control spreadsheet. */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Monitor Lizard')
    .addItem('Set up control sheets', 'monitorLizardSetup')
    .addItem('Discover columns', 'monitorLizardDiscover')
    .addItem('Approve reviewed baselines', 'monitorLizardApprove')
    .addSeparator()
    .addItem('Scan now', 'monitorLizardScanNow')
    .addItem('Show status', 'monitorLizardShowStatus')
    .addSeparator()
    .addItem('Enable schedule', 'monitorLizardInstall')
    .addItem('Disable schedule', 'monitorLizardDisable')
    .addToUi();
}
