/**
 * Keeps previously installed trigger callbacks callable during an in-place rename.
 * Setup and scheduled reconciliation stage the DIMS handlers before retiring the
 * saved older trigger IDs. New installations register only DIMSTick/DIMSEdited.
 */

/** Forwards an installed pre-rename timer while its replacement is being registered. */
function MonitorScanTick() { return DIMSEngine.tick(); }

/** Preserves edit events received before the saved pre-rename trigger is retired. */
function MonitorScanEdited(e) { return DIMSEngine.edited(e); }

/** Accepts timer callbacks from the earliest supported installation. */
function monitorLizardTick() { return DIMSEngine.tick(); }

/** Accepts edit callbacks from the earliest supported installation. */
function monitorLizardEdited(e) { return DIMSEngine.edited(e); }
