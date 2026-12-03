/**
 * RDG Flo - make the RDG reimbursement invoices
 * Menu: RDG Flo > Make RDG invoices.
 * Takes every Items line with "Claim?" ticked that is not already on an RDG invoice, then for
 * each customer makes up to 2 PDFs, laid out like Steve's own invoices 1559 and 1560:
 *   - one for GST items:    lines show incl and excl GST; Balance (excl), GST and Total
 *   - one for No GST items: number ends in "NG"; lines in NZD; Balance, "NO GST", Total
 * Each PDF is saved in Invoices/<yyyy-MM> with the backups it covers (moved out of "To claim"),
 * added to the Register tab, and the Items lines are marked Claimed with the RDG number.
 * Numbers come from Settings > "Next RDG invoice number", which is moved on afterwards.
 */
const GST_RATE = 0.15;

function makeRdgInvoices() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ctx = loadCtx_(ss);
  const sh = ctx.items;
  const last = sh.getLastRow();
  if (last < 2) return tell_('There are no items on the Items tab yet.');
  const values = sh.getRange(2, 1, last - 1, ITEM_COLS).getValues();
  const formulas = sh.getRange(2, COL.pdf, last - 1, 1).getFormulas();

  // 1. Which lines to claim, and are they complete?
  const picked = [], problems = [];
  values.forEach(function (r, i) {
    if (r[COL.claim - 1] !== true || String(r[COL.rdgNo - 1]).trim() || r[COL.status - 1] === 'Claimed') return;
    const row = i + 2;
    const amount = num_(r[COL.claimNzd - 1]);
    const gstType = String(r[COL.gstType - 1]).trim();
    const custName = String(r[COL.customer - 1]).trim();
    const cust = custName ? findCustomer_(custName, ctx) : ctx.defaultCustomer;
    if (amount === null) problems.push('Row ' + row + ': no "Amount to claim (NZD)"');
    if (gstType !== 'GST' && gstType !== 'No GST') problems.push('Row ' + row + ': "GST or No GST" is not set');
    if (!cust) problems.push('Row ' + row + ': customer "' + custName + '" is not on the Customers tab');
    if (!String(r[COL.supplier - 1]).trim()) problems.push('Row ' + row + ': no supplier');
    picked.push({
      row: row, amount: amount, gstType: gstType, cust: cust,
      supplier: String(r[COL.supplier - 1]).trim(), detail: String(r[COL.detail - 1]).trim(), ref: String(r[COL.ref - 1]).trim(),
      currency: String(r[COL.currency - 1]).trim().toUpperCase() || 'NZD', original: num_(r[COL.amount - 1]),
      fileId: (/\/d\/([\w-]+)/.exec(formulas[i][0]) || /id=([\w-]+)/.exec(formulas[i][0]) || [])[1] || ''
    });
  });
  if (!picked.length) return tell_('Nothing to invoice: no lines have "Claim?" ticked that are not already on an RDG invoice.');
  if (problems.length) return tell_('Fix these on the Items tab first, then run it again:\n\n' + problems.join('\n'));

  // 2. Group by customer, GST invoice first then No GST
  const groups = [];
  ctx.customers.forEach(function (c) {
    ['GST', 'No GST'].forEach(function (type) {
      const lines = picked.filter(function (p) { return p.cust.short === c.short && p.gstType === type; });
      if (lines.length) groups.push({ cust: c, gstType: type, lines: lines });
    });
  });

  // 3. Check with Steve before anything is made
  const s = ctx.settings;
  let next = Number(s['Next RDG invoice number']);
  if (!next) return tell_('Settings > "Next RDG invoice number" is empty.');
  const preview = groups.map(function (g, n) {
    const t = rdgTotals_(g.lines, g.gstType);
    return 'RDG ' + (next + n) + (g.gstType === 'No GST' ? ' NG' : '') + ' to ' + g.cust.legal + ': ' + g.lines.length + ' item(s), ' + money_(t.total);
  }).join('\n');
  if (!confirm_('Make these RDG invoices?\n\n' + preview)) return;

  // 4. Make each invoice, file it with its backups, and record it
  const tz = Session.getScriptTimeZone();
  const today = new Date();
  const monthFolder = subFolder_(invoicesFolder_(), Utilities.formatDate(today, tz, 'yyyy-MM'));
  const register = ss.getSheetByName('Register');
  const made = [];

  groups.forEach(function (g) {
    const number = next++;
    const label = number + (g.gstType === 'No GST' ? ' NG' : '');
    const totals = rdgTotals_(g.lines, g.gstType);
    const html = rdgInvoiceHtml_({
      rdg: { name: s['RDG name'], gstNumber: s['RDG GST number'], address: [s['RDG address line 1'], s['RDG address line 2'], s['RDG address line 3']], payment: s['Payment details'] },
      customer: g.cust, date: Utilities.formatDate(today, tz, 'MMMM d, yyyy'), number: label, gstType: g.gstType,
      lines: g.lines, totals: totals
    });
    const fileName = (g.gstType === 'No GST' ? '*NO GST - RDG ' : 'RDG ') + number + '.pdf';
    const pdf = monthFolder.createFile(Utilities.newBlob(html, 'text/html', 'invoice.html').getAs('application/pdf').setName(fileName));

    register.appendRow([number, today, g.cust.legal, g.cust.project, g.gstType, totals.total, '', '=HYPERLINK("' + pdf.getUrl() + '","PDF")']);

    g.lines.forEach(function (p) {
      sh.getRange(p.row, COL.status).setValue('Claimed');
      sh.getRange(p.row, COL.rdgNo).setValue(label);
      sh.getRange(p.row, 1, 1, ITEM_COLS).setBackground('#EEEEEE');
      moveBackup_(p, monthFolder);
    });
    made.push('RDG ' + label + ' - ' + money_(totals.total));
  });

  setSetting_(ss, 'Next RDG invoice number', next);
  log_(ctx, 'Make RDG invoices', '', 'Made ' + made.length + ' invoice(s)', made.join('; '));
  tell_('Done. Saved in Invoices/' + monthFolder.getName() + ' with the backups:\n\n' + made.join('\n'));
}

// Totals the way Steve's invoices do them.
// GST: lines are GST-inclusive. Total = sum of lines; Balance = Total / 1.15; GST = Total - Balance.
// No GST: Balance = Total = sum of lines.
function rdgTotals_(lines, gstType) {
  const total = round2_(lines.reduce(function (a, p) { return a + p.amount; }, 0));
  if (gstType !== 'GST') return { balance: total, gst: 0, total: total };
  const balance = round2_(total / (1 + GST_RATE));
  return { balance: balance, gst: round2_(total - balance), total: total };
}

function round2_(n) { return Math.round((n + 1e-9) * 100) / 100; }

// The invoice page, laid out like Steve's RDG invoices (blue boxes, red rules, red invoice number)
function rdgInvoiceHtml_(d) {
  const esc = function (v) { return String(v == null ? '' : v).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); };
  const blue = '#1F3FD1', red = '#E02020';
  const isGst = d.gstType === 'GST';
  const cell = 'padding:3px 5px;border-bottom:1px dotted #555;font-size:9pt;';
  const num = cell + 'text-align:right;white-space:nowrap;';

  const rows = d.lines.map(function (p) {
    const foreign = (p.currency !== 'NZD' && p.original !== null) ? money_(p.original) + ' ' + p.currency : '';
    return '<tr><td style="' + cell + '">' + esc(p.supplier) + '</td><td style="' + cell + '">' + esc(p.detail) + '</td>' +
      '<td style="' + cell + '">' + esc(p.ref) + '</td><td style="' + num + '">' + esc(foreign) + '</td>' +
      '<td style="' + num + 'border-left:1px solid ' + blue + ';">' + money_(p.amount) + '</td>' +
      (isGst ? '<td style="' + num + 'border-left:1px solid ' + blue + ';">' + money_(round2_(p.amount / (1 + GST_RATE))) + '</td>' : '') + '</tr>';
  });
  const blanks = Math.max(0, 12 - rows.length);
  for (let i = 0; i < blanks; i++) {
    rows.push('<tr><td style="' + cell + '">&nbsp;</td><td style="' + cell + '"></td><td style="' + cell + '"></td><td style="' + cell + '"></td>' +
      '<td style="' + cell + 'border-left:1px solid ' + blue + ';"></td>' + (isGst ? '<td style="' + cell + 'border-left:1px solid ' + blue + ';"></td>' : '') + '</tr>');
  }
  const headCols = isGst
    ? '<td style="' + num + 'color:' + blue + ';border-left:1px solid ' + blue + ';">incl gst</td><td style="' + num + 'color:' + blue + ';border-left:1px solid ' + blue + ';">excl gst</td>'
    : '<td style="' + num + 'color:' + blue + ';border-left:1px solid ' + blue + ';">NZD</td>';

  const totalRow = function (label, value, bold) {
    return '<tr><td style="text-align:right;padding:2px 8px;font-size:9pt;' + (bold ? 'font-weight:bold;font-style:italic;' : '') + '">' + label + '</td>' +
      '<td style="text-align:right;padding:2px 6px;font-size:10pt;border:1px solid ' + blue + ';min-width:80px;">' + value + '</td></tr>';
  };
  const totals = isGst
    ? totalRow('Balance', money_(d.totals.balance)) + totalRow('GST', money_(d.totals.gst)) + totalRow('Total', money_(d.totals.total), true)
    : totalRow('Balance', money_(d.totals.balance)) + '<tr><td style="text-align:right;padding:2px 8px;font-size:9pt;font-weight:bold;">NO GST</td><td></td></tr>' + totalRow('Total', money_(d.totals.total), true);

  return [
    '<html><head><style>@page { size: A4; margin: 18mm 14mm; } body { font-family: Arial, Helvetica, sans-serif; color: #000; }</style></head><body>',
    '<div style="border-top:3px double ' + red + ';margin-bottom:10px;"></div>',
    '<table style="width:100%;border-collapse:collapse;"><tr>',
    '<td style="width:58%;border:1px solid ' + blue + ';padding:8px;vertical-align:top;font-size:9pt;color:' + blue + ';">',
    '<table style="border-collapse:collapse;">',
    '<tr><td style="padding:2px 12px 2px 0;">Name</td><td style="font-weight:bold;">' + esc(d.customer.legal) + '</td></tr>',
    '<tr><td style="padding:2px 12px 40px 0;vertical-align:top;">Address</td><td></td></tr>',
    '<tr><td style="padding:2px 12px 2px 0;">Date</td><td>' + esc(d.date) + '</td></tr>',
    '<tr><td style="padding:2px 12px 2px 0;">Invoice</td><td style="color:' + red + ';font-weight:bold;font-size:11pt;">' + esc(d.number) + '</td></tr>',
    '</table></td>',
    '<td style="vertical-align:top;padding-left:24px;font-weight:bold;font-size:10pt;color:' + blue + ';">',
    'TAX INVOICE<br>GST number ' + esc(d.rdg.gstNumber) + '<br><br>' + esc(d.rdg.name) + '<br>' + d.rdg.address.filter(String).map(esc).join('<br>'),
    '</td></tr></table>',
    '<table style="width:100%;border-collapse:collapse;border:1px solid ' + blue + ';margin-top:12px;">',
    '<tr><td style="' + cell + 'font-weight:bold;" colspan="4">' + esc(d.customer.project) + '</td>' + headCols + '</tr>',
    '<tr><td style="' + cell + '" colspan="4">' + esc(d.customer.heading) + '</td><td style="' + cell + 'border-left:1px solid ' + blue + ';"></td>' +
      (isGst ? '<td style="' + cell + 'border-left:1px solid ' + blue + ';"></td>' : '') + '</tr>',
    rows.join(''),
    '</table>',
    '<table style="width:100%;border-collapse:collapse;margin-top:6px;"><tr>',
    '<td style="width:60%;vertical-align:top;"><div style="border:1px solid ' + blue + ';padding:10px 16px;color:' + blue + ';font-weight:bold;font-size:10pt;">',
    'Payment Details:<br><br>' + esc(d.rdg.name) + '&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;' + esc(d.rdg.payment) + '</div></td>',
    '<td style="vertical-align:top;"><table style="margin-left:auto;border-collapse:collapse;">' + totals + '</table></td>',
    '</tr></table>',
    '<div style="border-top:3px double ' + red + ';margin-top:10px;"></div>',
    '</body></html>'
  ].join('');
}

// Moves a claimed backup PDF from "To claim" into the month folder, named for its GST setting
function moveBackup_(p, monthFolder) {
  if (!p.fileId) return;
  try {
    const f = DriveApp.getFileById(p.fileId);
    const base = fileNameFor_(p.supplier, p.ref, p.gstType);
    let name = base + '.pdf', n = 2;
    while (monthFolder.getFilesByName(name).hasNext()) name = base + ' (' + (n++) + ').pdf';
    f.setName(name);
    f.moveTo(monthFolder);
  } catch (e) {
    Logger.log('Could not move the PDF for row ' + p.row + ': ' + e);
  }
}

function setSetting_(ss, key, value) {
  const sh = ss.getSheetByName('Settings');
  const keys = sh.getRange(1, 1, sh.getLastRow(), 1).getValues();
  for (let i = 0; i < keys.length; i++) {
    if (String(keys[i][0]).trim() === key) { sh.getRange(i + 1, 2).setValue(value); return; }
  }
  sh.appendRow([key, value]);
}

// Shows a message in the sheet when run from the menu; writes to the log when run from the editor
function tell_(text) {
  try { SpreadsheetApp.getUi().alert('RDG Flo', text, SpreadsheetApp.getUi().ButtonSet.OK); }
  catch (e) { Logger.log(text); }
}

function confirm_(text) {
  try {
    const ui = SpreadsheetApp.getUi();
    return ui.alert('RDG Flo', text, ui.ButtonSet.YES_NO) === ui.Button.YES;
  } catch (e) {
    Logger.log(text + '\n(Run from the editor: going ahead without asking.)');
    return true;
  }
}
