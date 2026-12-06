/**
 * RDG Flo - setup
 * Builds the Control sheet tabs, the Drive folders next to it and the Gmail labels.
 * Safe to run more than once: it skips anything that already exists and never
 * overwrites values Steve has typed.
 * While testing, the inbox is checked by hand (RDG Flo > Check inbox now).
 * Once tested, run startAutoCheck() once to check it every 10 minutes.
 */
const TABS = {
  'Items':     ['Received', 'Supplier', 'Detail', 'Supplier invoice #', 'Invoice date', 'Currency', 'Amount on invoice', 'GST on invoice',
                'Amount to claim (NZD)', 'GST or No GST', 'Customer', 'Claim?', 'Status', 'RDG invoice #', 'PDF', 'Email', 'Notes'],
  'Suppliers': ['Name on invoice (or part of it)', 'Name to use', 'GST or No GST', 'Notes'],
  'Customers': ['Short name', 'Legal name', 'Project line', 'Heading line', 'Default? (yes)'],
  'Register':  ['RDG invoice #', 'Date', 'To', 'Project', 'GST or No GST', 'Total (NZD)', 'Paid date', 'PDF'],
  'Settings':  ['Setting', 'Value'],
  'Log':       ['Time', 'Subject', 'From', 'Result', 'Notes']
};

// Starting values, taken from Steve's own RDG invoices 1559 and 1560. Only written when the tab is empty.
const SEED = {
  'Settings': [
    ['RDG name', 'RDG Limited'],
    ['RDG GST number', '100-372-045'],
    ['RDG address line 1', 'PO Box 47264'],
    ['RDG address line 2', 'Ponsonby'],
    ['RDG address line 3', 'Auckland 1144'],
    ['Payment details', 'Kiwibank 38-9011-0378851-00'],
    ['Next RDG invoice number', 1561],
    ['Allowed senders (comma separated)', 'steve@urbanco.nz, steve@urbancollective.co.nz']
  ],
  'Customers': [
    ['TPIL', 'Triumph Property Investments Limited', 'Ponsonby Pompallier project', 'Reimbursement for marketing & advertising', 'yes']
  ],
  'Suppliers': [
    ['Google', 'Google', 'GST', ''],
    ['Trade Depot', 'Trade Depot', 'GST', ''],
    ['Pipedrive', 'Pipedrive', 'GST', 'Overseas, but Steve claims it with GST'],
    ['BB Digital', 'BB Digital', 'GST', ''],
    ['Klaviyo', 'Klaviyo', 'No GST', ''],
    ['Social Garden', 'Social Garden', 'No GST', 'Also invoices as The Garden'],
    ['Lead-Flo', 'Lead-Flo', 'No GST', 'Not GST registered']
  ]
};
const SETUP_LABELS = ['RDG Flo', 'RDG Flo/Processed', 'RDG Flo/Error', 'RDG Flo/Ignored'];
const FOLDERS = ['Invoices', 'Invoices/To claim'];

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // 1. Tabs, headers and starting values
  Object.keys(TABS).forEach(function (name) {
    const sheet = ss.getSheetByName(name) || ss.insertSheet(name);
    const headers = TABS[name];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers])
      .setFontWeight('bold').setBackground('#EAF3EE').setWrap(true);
    sheet.setFrozenRows(1);
    const seed = SEED[name];
    if (seed && sheet.getLastRow() < 2) sheet.getRange(2, 1, seed.length, seed[0].length).setValues(seed);
  });
  const blank = ss.getSheetByName('Sheet1');
  if (blank) ss.deleteSheet(blank);

  // 2. Drop-downs and formats on the Items tab
  const items = ss.getSheetByName('Items');
  const gstRule = SpreadsheetApp.newDataValidation().requireValueInList(['GST', 'No GST'], true).build();
  items.getRange('J2:J').setDataValidation(gstRule);
  ss.getSheetByName('Suppliers').getRange('C2:C').setDataValidation(gstRule);
  items.getRange('A2:A').setNumberFormat('dd/mm/yyyy');
  items.getRange('E2:E').setNumberFormat('dd/mm/yyyy');
  items.getRange('G2:I').setNumberFormat('0.00');
  ss.getSheetByName('Register').getRange('B2:B').setNumberFormat('dd/mm/yyyy');
  ss.getSheetByName('Register').getRange('F2:F').setNumberFormat('0.00');
  ss.getSheetByName('Register').getRange('G2:G').setNumberFormat('dd/mm/yyyy');

  // 3. Drive folders, inside the same folder as this sheet
  const parent = DriveApp.getFileById(ss.getId()).getParents().next();
  FOLDERS.forEach(function (path) {
    let f = parent;
    path.split('/').forEach(function (name) { f = subFolder_(f, name); });
  });

  // 4. Gmail labels
  SETUP_LABELS.forEach(function (name) {
    if (!GmailApp.getUserLabelByName(name)) GmailApp.createLabel(name);
  });

  // 5. Default AI model (the API key is added by hand in Project Settings > Script properties)
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('GEMINI_MODEL')) props.setProperty('GEMINI_MODEL', 'gemini-3.5-flash-lite');

  Logger.log('Setup done. Tabs, folders and labels are ready. Check the inbox with RDG Flo > Check inbox now.');
  if (!props.getProperty('GEMINI_API_KEY')) Logger.log('Still to do: add GEMINI_API_KEY in Project Settings > Script properties.');
}

// Run once, after testing: checks the inbox every 10 minutes (only ever makes one trigger)
function startAutoCheck() {
  const exists = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'processInbox'; });
  if (!exists) ScriptApp.newTrigger('processInbox').timeBased().everyMinutes(10).create();
  Logger.log('The inbox is now checked every 10 minutes.');
}

// The "RDG Flo" menu in the Control sheet
function onOpen() {
  SpreadsheetApp.getUi().createMenu('RDG Flo')
    .addItem('Check inbox now', 'processInbox')
    .addItem('Make RDG invoices', 'makeRdgInvoices')
    .addSeparator()
    .addItem('Retry failed emails', 'retryFailedEmails')
    .addToUi();
}
