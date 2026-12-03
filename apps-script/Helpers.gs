/**
 * RDG Flo - shared helpers
 * Items tab, suppliers and customers, files, email tracking, loading the Control sheet.
 * Used by Process.gs and Invoices.gs (all files share one scope in Apps Script).
 */

/* ---------- Items tab ---------- */

function addItem_(ctx, it) {
  const row = new Array(ITEM_COLS).fill('');
  const put = function (col, v) { row[col - 1] = (v === null || v === undefined) ? '' : v; };
  put(COL.received, it.received); put(COL.supplier, it.supplier); put(COL.detail, it.detail); put(COL.ref, it.ref);
  put(COL.invDate, it.invDate); put(COL.currency, it.currency); put(COL.amount, it.amount); put(COL.gst, it.gst);
  put(COL.claimNzd, it.claimNzd); put(COL.gstType, it.gstType); put(COL.customer, it.customer);
  put(COL.claim, !!it.claim); put(COL.status, it.status); put(COL.notes, it.notes);
  put(COL.pdf, it.pdf ? '=HYPERLINK("' + it.pdf + '","PDF")' : '');
  put(COL.email, it.email ? '=HYPERLINK("' + it.email + '","Email")' : '');
  ctx.items.appendRow(row);
  const r = ctx.items.getLastRow();
  ctx.items.getRange(r, COL.claim).insertCheckboxes().setValue(!!it.claim);
  ctx.items.getRange(r, 1, 1, ITEM_COLS).setBackground(it.status === 'Check' ? '#FCE8E6' : null);
}

function findDuplicate_(supplier, ref, ctx) {
  if (!ref) return null;
  const s = norm_(supplier), r = norm_(ref);
  return ctx.refs.filter(function (x) { return x.supplier === s && x.ref === r; })[0] || null;
}

/* ---------- Suppliers and customers ---------- */

function findSupplier_(name, ctx) {
  const n = norm_(name);
  if (!n) return null;
  return ctx.suppliers.filter(function (s) { return s.match && (n.indexOf(s.match) !== -1 || s.match.indexOf(n) !== -1); })[0] || null;
}

function addSupplier_(name, gst, ctx) {
  const clean = String(name).trim();
  ctx.suppliersSheet.appendRow([clean, clean, gst, 'Added automatically - check the GST setting']);
  const sup = { match: norm_(clean), name: clean, gst: gst };
  ctx.suppliers.push(sup);
  return sup;
}

function findCustomer_(name, ctx) {
  const n = norm_(name);
  if (!n) return null;
  return ctx.customers.filter(function (c) {
    return norm_(c.short) === n || norm_(c.legal).indexOf(n) !== -1 || n.indexOf(norm_(c.short)) !== -1;
  })[0] || null;
}

/* ---------- Files ---------- */

// "Supplier 12345", with "*no GST - " in front for no-GST items (Steve's own naming)
function fileNameFor_(supplier, ref, gstType) {
  const base = (String(supplier).trim() + ' ' + String(ref || '').trim()).trim();
  return ((gstType === 'No GST' ? '*no GST - ' : '') + base).replace(/[\/\\:]+/g, '-');
}

function saveToClaim_(blob, name) {
  const folder = toClaimFolder_();
  let finalName = name + '.pdf', n = 2;
  while (folder.getFilesByName(finalName).hasNext()) finalName = name + ' (' + (n++) + ').pdf';
  blob.setName(finalName);
  return folder.createFile(blob);
}

function homeFolder_() {
  return DriveApp.getFileById(SpreadsheetApp.getActiveSpreadsheet().getId()).getParents().next();
}
function invoicesFolder_() { return subFolder_(homeFolder_(), 'Invoices'); }
function toClaimFolder_() { return subFolder_(invoicesFolder_(), 'To claim'); }

function subFolder_(parent, name) {
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}

function emailAsPdf_(msg) {
  const esc = function (s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); };
  const html = '<h3>' + esc(msg.getSubject()) + '</h3><p>From: ' + esc(msg.getFrom()) + '<br>Date: ' + msg.getDate() + '</p><hr>' + msg.getBody();
  return Utilities.newBlob(html, 'text/html', 'email.html').getAs('application/pdf');
}

/* ---------- Tracking each email ---------- */

// Run by hand after a fix: puts emails that failed 3 times back in the queue, then checks the inbox
function retryFailedEmails() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Processed emails');
  if (!sh || sh.getLastRow() < 2) { Logger.log('Nothing to retry.'); return; }
  const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues();
  const ids = [];
  rows.forEach(function (r, i) {
    if (r[1] === 'failed') { sh.getRange(i + 2, 2, 1, 2).setValues([['retry', 0]]); ids.push(r[0]); }
  });
  ids.forEach(function (id) { try { GmailApp.getMessageById(id).getThread().moveToInbox(); } catch (e) { } });
  Logger.log(ids.length + ' failed email(s) put back in the queue.');
  if (ids.length) processInbox();
}

function markSeen_(ctx, id, status, attempts, note) {
  const row = [id, status, attempts || 0, String(note || '').slice(0, 500), new Date()];
  const s = ctx.seen[id];
  if (s) ctx.seenSheet.getRange(s.row, 1, 1, 5).setValues([row]);
  else { ctx.seenSheet.appendRow(row); ctx.seen[id] = { row: ctx.seenSheet.getLastRow() }; }
  ctx.seen[id].status = status;
  ctx.seen[id].attempts = attempts || 0;
}

function log_(ctx, subject, from, result, notes) {
  ctx.logSheet.appendRow([new Date(), subject, from, result, notes || '']);
}

/* ---------- Loading the Control sheet ---------- */

function loadCtx_(ss) {
  const rowsOf = function (name) {
    const sh = ss.getSheetByName(name);
    if (!sh) throw new Error('Tab "' + name + '" is missing. Run setup first.');
    return sh.getDataRange().getValues().slice(1);
  };

  let seenSheet = ss.getSheetByName('Processed emails');
  if (!seenSheet) {
    seenSheet = ss.insertSheet('Processed emails');
    seenSheet.getRange(1, 1, 1, 5).setValues([['Email ID', 'Status', 'Tries', 'Note', 'Updated']]).setFontWeight('bold');
    seenSheet.setFrozenRows(1);
    seenSheet.hideSheet();
  }
  const seen = {};
  seenSheet.getDataRange().getValues().slice(1).forEach(function (r, i) {
    if (r[0]) seen[r[0]] = { row: i + 2, status: r[1], attempts: Number(r[2]) || 0 };
  });

  const customers = rowsOf('Customers').filter(function (r) { return String(r[0]).trim(); }).map(function (r) {
    return { short: String(r[0]).trim(), legal: String(r[1]).trim(), project: String(r[2]).trim(), heading: String(r[3]).trim(), isDefault: /^y/i.test(String(r[4])) };
  });
  const refs = [];
  rowsOf('Items').forEach(function (r, i) {
    if (String(r[COL.ref - 1]).trim()) refs.push({ supplier: norm_(r[COL.supplier - 1]), ref: norm_(r[COL.ref - 1]), row: i + 2, rdg: String(r[COL.rdgNo - 1]).trim() });
  });

  return {
    settings: settings_(ss),
    customers: customers,
    defaultCustomer: customers.filter(function (c) { return c.isDefault; })[0] || customers[0] || null,
    suppliers: rowsOf('Suppliers').filter(function (r) { return String(r[0]).trim(); }).map(function (r) {
      return { match: norm_(r[0]), name: String(r[1] || r[0]).trim(), gst: /no/i.test(String(r[2])) ? 'No GST' : (String(r[2]).trim() ? 'GST' : '') };
    }),
    suppliersSheet: ss.getSheetByName('Suppliers'),
    items: ss.getSheetByName('Items'),
    refs: refs,
    logSheet: ss.getSheetByName('Log'),
    seenSheet: seenSheet,
    seen: seen
  };
}

// The Settings tab as { 'Setting name': value }
function settings_(ss) {
  const out = {};
  ss.getSheetByName('Settings').getDataRange().getValues().slice(1).forEach(function (r) {
    if (String(r[0]).trim()) out[String(r[0]).trim()] = r[1];
  });
  return out;
}

function isAllowed_(from, ctx) {
  const list = String(ctx.settings['Allowed senders (comma separated)'] || '').toLowerCase()
    .split(/[,;\s]+/).filter(String);
  return list.some(function (a) { return from.indexOf(a) !== -1; });
}

function labelOf_(name) { return GmailApp.getUserLabelByName(name) || GmailApp.createLabel(name); }

// The original email's date for a forward, if it looks believable; otherwise the date it arrived
function receivedDate_(original, arrived) {
  const d = toDate_(original);
  if (d instanceof Date && !isNaN(d) && d <= arrived && (arrived - d) < 400 * 24 * 3600 * 1000) return d;
  return arrived;
}

/* ---------- Small helpers ---------- */

function norm_(s) {
  return String(s == null ? '' : s).toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/[^a-z0-9]/g, '');
}
function num_(v) {
  if (v === '' || v === null || v === undefined) return null;
  const n = Number(String(v).replace(/[$,\s]/g, ''));
  return isNaN(n) ? null : n;
}
function money_(n) {
  const neg = n < 0, s = Math.abs(n).toFixed(2).replace(/\B(?=(\d{3})+(?!\d))/g, ',');
  return (neg ? '-$' : '$') + s;
}
function toDate_(s) {
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(s || ''));
  return m ? new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3])) : (s || '');
}
