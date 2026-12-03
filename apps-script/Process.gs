/**
 * RDG Flo - process the inbox (rdg@urbanco.nz)
 * Steve forwards each supplier invoice by hand. For each new email from an allowed sender:
 *   1. Gemini reads it (supplier, invoice number, date, currency, amounts, any note Steve typed).
 *   2. Plain code checks it (duplicate, missing total, foreign currency, new supplier).
 *   3. The PDF is saved in Invoices/To claim with Steve's naming: "Supplier 12345",
 *      or "*no GST - Supplier 12345" for no-GST suppliers.
 *   4. One line per invoice is added to the Items tab. Clean ones are Ready and ticked to claim;
 *      anything that needs Steve's eye is marked Check with the reason in Notes.
 * Runs every 10 minutes (trigger made by setup) or from the RDG Flo menu.
 */
const COL = {   // Items tab columns (1 = A)
  received: 1, supplier: 2, detail: 3, ref: 4, invDate: 5, currency: 6, amount: 7, gst: 8,
  claimNzd: 9, gstType: 10, customer: 11, claim: 12, status: 13, rdgNo: 14, pdf: 15, email: 16, notes: 17
};
const ITEM_COLS = 17;
const LABEL_DONE = 'RDG Flo/Processed';
const LABEL_ERROR = 'RDG Flo/Error';
const LABEL_IGNORED = 'RDG Flo/Ignored';
const MAX_RUN_MS = 4.5 * 60 * 1000;   // Apps Script stops at 6 minutes
const MAX_ATTEMPTS = 3;               // give up on an email after 3 failed tries

const SCHEMA = {
  type: 'OBJECT',
  properties: {
    category: { type: 'STRING', enum: ['invoice', 'other'] },
    other_summary: { type: 'STRING', nullable: true },
    original_received_date: { type: 'STRING', nullable: true },
    note: {
      type: 'OBJECT', nullable: true,
      properties: {
        text: { type: 'STRING', nullable: true },
        customer: { type: 'STRING', nullable: true },
        gst: { type: 'STRING', enum: ['GST', 'No GST'], nullable: true },
        amount_nzd: { type: 'NUMBER', nullable: true }
      }
    },
    invoices: {
      type: 'ARRAY',
      items: {
        type: 'OBJECT',
        properties: {
          supplier: { type: 'STRING' },
          invoice_number: { type: 'STRING', nullable: true },
          invoice_date: { type: 'STRING', nullable: true },
          detail: { type: 'STRING', nullable: true },
          currency: { type: 'STRING', nullable: true },
          total: { type: 'NUMBER', nullable: true },
          gst: { type: 'NUMBER', nullable: true },
          sure: { type: 'BOOLEAN' },
          source_attachment_index: { type: 'INTEGER' }
        },
        required: ['supplier', 'sure', 'source_attachment_index']
      }
    }
  },
  required: ['category', 'invoices']
};

function processInbox() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) { Logger.log('Another run is still going. Skipping this one.'); return; }
  try { runInbox_(); } finally { lock.releaseLock(); }
}

function runInbox_() {
  const started = Date.now();
  const ctx = loadCtx_(SpreadsheetApp.getActiveSpreadsheet());
  const done = labelOf_(LABEL_DONE), error = labelOf_(LABEL_ERROR), ignored = labelOf_(LABEL_IGNORED);
  const me = Session.getEffectiveUser().getEmail().toLowerCase();
  const threads = GmailApp.getInboxThreads(0, 100).reverse();   // oldest first
  let count = 0, stopped = false;

  for (let i = 0; i < threads.length && !stopped; i++) {
    const thread = threads[i], msgs = thread.getMessages();
    let touched = false, failed = false, skipped = false;
    for (let j = 0; j < msgs.length; j++) {
      const msg = msgs[j], id = msg.getId(), s = ctx.seen[id];
      if (s && (s.status === 'done' || s.status === 'failed' || s.status === 'ignored')) continue;
      const from = msg.getFrom().toLowerCase();
      if (from.indexOf(me) !== -1) { markSeen_(ctx, id, 'done', 0, 'Sent by this account'); continue; }
      if (!isAllowed_(from, ctx)) {
        markSeen_(ctx, id, 'ignored', 0, 'Not from an allowed sender');
        log_(ctx, msg.getSubject(), msg.getFrom(), 'Ignored', 'Not from an allowed sender (see Settings)');
        skipped = true;
        continue;
      }
      if (Date.now() - started > MAX_RUN_MS) { stopped = true; Logger.log('Stopping early to stay inside the time limit. The next run picks up the rest.'); break; }
      touched = true; count++;
      try {
        processMessage_(msg, ctx);
        markSeen_(ctx, id, 'done', s ? s.attempts : 0, '');
      } catch (e) {
        failed = true;
        const attempts = (s ? s.attempts : 0) + 1;
        const gaveUp = attempts >= MAX_ATTEMPTS;
        markSeen_(ctx, id, gaveUp ? 'failed' : 'retry', attempts, String(e));
        log_(ctx, msg.getSubject(), msg.getFrom(), gaveUp ? 'FAILED after ' + attempts + ' tries' : 'Error, will retry (try ' + attempts + ')', String(e));
        Logger.log('Error on "' + msg.getSubject() + '": ' + e);
      }
    }
    if (touched) {
      if (failed) thread.addLabel(error);
      else { thread.addLabel(done); thread.removeLabel(error); }
    } else if (skipped) thread.addLabel(ignored);
  }
  Logger.log(count + ' email(s) processed.');
}

// Reads one forwarded email and adds a line to Items for each invoice in it
function processMessage_(msg, ctx) {
  const pdfs = msg.getAttachments().filter(function (a) {
    return /pdf/i.test(a.getContentType()) || /\.pdf$/i.test(a.getName());
  });
  const ai = askGemini_(msg, pdfs, ctx);
  const note = ai.note || {};
  const received = receivedDate_(ai.original_received_date, msg.getDate());
  const emailLink = 'https://mail.google.com/mail/u/0/#all/' + msg.getThread().getId();
  const invoices = (ai.invoices || []).filter(function (inv) { return inv && inv.supplier; });

  // Not read as an invoice: still put it in front of Steve, because he forwarded it on purpose
  if (ai.category !== 'invoice' || !invoices.length) {
    const file = saveToClaim_(pdfs.length ? pdfs[0].copyBlob() : emailAsPdf_(msg), 'Check - ' + msg.getSubject());
    addItem_(ctx, {
      received: received, supplier: '', detail: ai.other_summary || msg.getSubject(), customer: '',
      status: 'Check', claim: false, pdf: file.getUrl(), email: emailLink,
      notes: 'Not read as an invoice. ' + (ai.other_summary || '')
    });
    log_(ctx, msg.getSubject(), msg.getFrom(), 'Check', 'Not read as an invoice');
    return;
  }

  invoices.forEach(function (inv) {
    const reasons = [];
    const ref = String(inv.invoice_number || '').trim();
    const currency = String(inv.currency || 'NZD').toUpperCase().trim() || 'NZD';
    const total = num_(inv.total), gstOnInv = num_(inv.gst);

    // Supplier and GST setting: Steve's note wins, then the Suppliers tab, then a guess
    let sup = findSupplier_(inv.supplier, ctx);
    if (!sup) {
      const guess = (currency === 'NZD' && gstOnInv) ? 'GST' : 'No GST';
      sup = addSupplier_(inv.supplier, guess, ctx);
      reasons.push('New supplier - check GST or No GST (also set it on the Suppliers tab)');
    }
    const gstType = note.gst || sup.gst || 'GST';

    // Customer: Steve's note, otherwise the default customer
    const cust = (note.customer && findCustomer_(note.customer, ctx)) || ctx.defaultCustomer;
    if (note.customer && !findCustomer_(note.customer, ctx)) reasons.push('Note names customer "' + note.customer + '", not on the Customers tab');

    // Amount to claim in NZD
    let claimNzd = null;
    if (note.amount_nzd && invoices.length === 1) claimNzd = num_(note.amount_nzd);
    else if (currency === 'NZD') claimNzd = total;
    if (total === null) reasons.push('Total not found on the invoice');
    if (claimNzd === null && currency !== 'NZD') reasons.push(currency + ' invoice - type the NZD amount from the bank in "Amount to claim (NZD)"');
    if (!ref) reasons.push('No invoice number found');
    if (!inv.sure) reasons.push('AI was unsure - check the details');
    const dup = findDuplicate_(sup.name, ref, ctx);
    if (dup) reasons.push(dup.rdg ? 'Already claimed on RDG ' + dup.rdg + ' (Items row ' + dup.row + ')' : 'Possible duplicate of Items row ' + dup.row);

    // Save the PDF with Steve's naming
    const idx = inv.source_attachment_index;
    let blob;
    if (typeof idx === 'number' && idx >= 0 && idx < pdfs.length) blob = pdfs[idx].copyBlob();
    else if (pdfs.length && idx !== -1) blob = pdfs[0].copyBlob();
    else blob = emailAsPdf_(msg);   // invoice written in the email itself
    const file = saveToClaim_(blob, fileNameFor_(sup.name, ref, gstType));

    addItem_(ctx, {
      received: received, supplier: sup.name, detail: inv.detail || '', ref: ref,
      invDate: toDate_(inv.invoice_date), currency: currency, amount: total, gst: gstOnInv,
      claimNzd: claimNzd, gstType: gstType, customer: cust ? cust.short : '',
      status: reasons.length ? 'Check' : 'Ready', claim: !reasons.length,
      pdf: file.getUrl(), email: emailLink,
      notes: [note.text ? 'Steve: ' + note.text : ''].concat(reasons).filter(String).join('. ')
    });
    if (ref) ctx.refs.push({ supplier: norm_(sup.name), ref: norm_(ref), row: ctx.items.getLastRow(), rdg: '' });
    log_(ctx, msg.getSubject(), msg.getFrom(), reasons.length ? 'Check' : 'Ready', sup.name + ' ' + ref);
  });
}

function askGemini_(msg, pdfs, ctx) {
  const customers = ctx.customers.map(function (c) { return '  - ' + c.short + ' (' + c.legal + ', ' + c.project + ')'; }).join('\n');
  const prompt = [
    'You read supplier invoices forwarded by Steve Groves of RDG Limited, a New Zealand company. RDG pays project costs (mostly marketing and advertising) and later invoices the project owner to be reimbursed. Reply with JSON matching the schema.',
    'Today is ' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd') + '.',
    '',
    '1. category: "invoice" if the email has one or more invoices or receipts (attached as PDFs or written in the email). "other" for anything else (renewal reminders, newsletters, statements). For "other", give a one-sentence other_summary and an empty invoices list.',
    '',
    '2. note: Steve may type a short note when forwarding (e.g. "no gst", "for Asset Managers", "claim 2833.33"). Capture his words in text.',
    '   customer: only if the note names who to bill, using the short name from this list where possible:',
    customers,
    '   gst: "GST" or "No GST" only if the note says so. amount_nzd: only if the note gives an amount to claim. Otherwise null. If there is no note, note is null.',
    '',
    'original_received_date: if this is a forward, the date of the original message as YYYY-MM-DD. Otherwise null.',
    '',
    '3. invoices: one entry per invoice or receipt.',
    '  - supplier: the company that issued it, as a short trading name (e.g. "Google", "Klaviyo", "Social Garden", "Trade Depot").',
    '  - invoice_number: exactly as printed (invoice, bill or receipt number). Null if none.',
    '  - invoice_date as YYYY-MM-DD.',
    '  - detail: 1 to 5 words saying what it was, the way Steve writes it (e.g. "October", "marketing software", "marketing, leads", "temporary vanity for PoP403"). For a monthly subscription, the month is enough.',
    '  - currency: 3-letter code (NZD, USD, AUD). NZD if only $ is shown and the supplier is in New Zealand.',
    '  - total: the amount charged on this invoice, including any tax, as a plain number with no $ or commas. Current charges only; ignore previous balances. Null if not printed. Never calculate or guess a missing number.',
    '  - gst: the GST or tax amount printed, or null.',
    '  - sure: false if anything above is a guess or hard to read.',
    '  - source_attachment_index: the ATTACHMENT number it came from, or -1 if it is written in the email itself.'
  ].join('\n');

  const parts = [
    { text: prompt },
    { text: 'EMAIL\nFrom: ' + msg.getFrom() + '\nSubject: ' + msg.getSubject() + '\nDate: ' + msg.getDate() + '\n\n' + msg.getPlainBody().slice(0, 20000) }
  ];
  pdfs.forEach(function (a, i) {
    parts.push({ text: 'ATTACHMENT ' + i + ': ' + a.getName() });
    parts.push({ inlineData: { mimeType: 'application/pdf', data: Utilities.base64Encode(a.getBytes()) } });
  });
  return geminiJson_(parts, SCHEMA);
}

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
