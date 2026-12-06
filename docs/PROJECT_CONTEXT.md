# Steve Flo: project context

RDG reimbursement workflow for Steve Groves.
Siloed: no link to Urban Collective's Invoice Flo (Anna's drawdown build). Patterns reused from `glenn-sys/urban-collective-invoice-flo/docs/PLAYBOOK.md`; no code copied.

## Who and what

- **Steve Groves:** director at Urban Collective, and also runs his own company, **RDG Limited**.
- RDG pays project costs (mostly marketing and advertising) up front, then invoices the project owner to get reimbursed.
- **Main customer:** Triumph Property Investments Limited (TPIL), project **POP** (Ponsonby Pompallier). Occasionally Urban Collective or others (for example Asset Managers Ltd, "table top").
- **Janine at Triumph** reads the backup PDFs, so file names must make sense to her.
- **Anna** gets a copy of the RDG invoices and all the backups each month.
- RDG has cash-flowed over $830k of reimbursements. Steve charges no admin or interest, so time saved is the whole point.

## Steve's process today (from his email)

1. Supplier invoices arrive at steve@urbanco.nz / steve@urbancollective.co.nz and trickle in during the month. He files them in a mail folder ("Invoices, ord...") in Mac Mail. Some have a PDF attached; some need downloading from a web link.
2. On invoicing day, for each one: check the invoice, check if he has already paid it, and check if he has already charged it to the project.
3. He makes a folder for the month and files a PDF of each one, with a clear name.
4. At the start of the month he downloads a bank CSV and works out which lines are reimbursable, and which are paid or still due. Sometimes he claims an item he hasn't paid yet, because he will pay it that week and would otherwise wait 2 months.
5. He writes **2 RDG invoices**: one **with GST** and one **with no GST**.
6. He emails Anna his 2 invoices plus all the backup invoices.
7. He keeps a manual register of RDG invoices and marks each one paid when Triumph pays.

## What the samples show

### Bank CSV (`reference/client-samples/Bank_export_oct8-nov4_2026.csv`)
- Kiwibank-style export. Columns: Transaction Date, Description, Code, Particulars, Reference, Other Party Name, Amount.
- **Column A is Steve's own tag:** `pop` = reimbursable for POP; `TPIL payment` = Triumph paying him.
- Money out is shown in brackets, for example `$(4,930.00)`.
- **Overseas charges** give the USD amount, the rate, and a fee in the Description. The NZD bank amount (fee included) is what he claims. Example: Pipedrive USD 165.38 → NZD 299.81.
- **Triumph payments quote the RDG invoice number** in Reference (`1557`, `1558`), so paid status can be matched automatically.

### RDG invoices (`RDG_1559_GST.pdf`, `RDG_1560_NO_GST.pdf`)
- Header: TAX INVOICE, customer name and GST number, RDG Limited address, date, invoice number, project ("Ponsonby Pompallier project"), "Reimbursement for marketing & advertising".
- **With-GST invoice:** one line per item showing supplier, what it was, the supplier's invoice number, the amount incl. GST and the amount excl. GST, then the Balance (excl.), GST and Total.
- **No-GST invoice:** number suffixed `NG` (for example `1560 NG`), one line per item, Balance, "NO GST", Total.
- Footer: payment details (RDG Limited bank account).
- Items seen: Google Ads, Trade Depot, Pipedrive and BB Digital on the GST invoice; Social Garden (AU) and Klaviyo (US) on the no-GST one.
- **GST or no GST is Steve's call per supplier, not simply "overseas = no GST"** (Pipedrive is overseas but sits on the GST invoice). So this has to be a setting per supplier.

### Month folder file names (screenshot)
- Pattern: `<Supplier> <supplier invoice number>`, for example `Google 5730439024`, `Trade Depot X4156507`.
- No-GST items have the prefix `*no GST - `, for example `*no GST - Klaviyo 3D107C66-0066`.
- The RDG invoices themselves are filed in the same folder (`RDG 1559`, `*NO GST - RDG 1560`).

### Register (screenshot)
- Columns: number, date, to (customer), project, GST / no GST, amount incl. GST, paid date.
- Usually 2 a month (one GST, one no GST). Running total about $832k.

## Where it runs

- **Steve's own folder on Urban Collective's Google Drive**, with its own Control sheet. Separate from Anna's build.
- **Trigger:** Steve manually forwards each invoice email as it comes in to **rdg@urbanco.nz** (new mailbox; Urban Collective's Workspace admin to create it).
- Apps Script bound to the Control sheet, running as that automation account.
- **No Xero.** A PDF of each RDG invoice is enough, as now.

## Proposed flow

1. **Collect.** Steve forwards each invoice. The AI reads it (supplier, invoice number, date, amount, currency, what it was). The PDF is renamed to Steve's pattern and filed in `Steve Flo/Invoices/<YYYY-MM>/`, and a line is added to the **Items** tab. No supplier sends a web link only, so there is no upload folder. As a safety net, an email with no readable invoice is flagged "no PDF found".
2. **Check.** Code (not the AI) flags duplicates (same supplier and invoice number), items already claimed on an earlier RDG invoice, and anything the AI is unsure about.
3. **Bank match.** Steve drops the month's bank CSV into a Drive folder. Each bank line is matched to an item by amount, date and supplier, and the item is marked Paid. For overseas lines the NZD bank amount is used. Bank lines tagged `pop` with no invoice get flagged "missing invoice".
4. **Choose.** On the Items tab Steve ticks what goes on this claim, including items not yet paid.
5. **Create.** One button makes the 2 RDG invoices as PDFs, with the next number (`NG` on the no-GST one), filed in the month folder. **The template is built in Apps Script** (HTML laid out to match `RDG_1559_GST.pdf` / `RDG_1560_NO_GST.pdf`, converted to PDF), the same HTML-to-PDF method Invoice Flo uses. Steve's own template file is not needed. RDG details (address, bank account, PO Box) live in the Control sheet, not in code.
6. **Send.** One email to Anna with **one merged PDF**: both RDG invoices, followed by all the backups.
7. **Get paid.** The **Register** tab fills itself. A `TPIL payment` bank line quoting the RDG number marks that invoice paid.

## Build status

**v1 (3 Dec 2026), built from Glenn's brief:** collect forwarded invoices, file the PDFs, add them to the Items tab, and make the 2 RDG invoices. Steve forwards each invoice by hand (no auto-forward rule).

- Bank CSV matching (step 3) and the merged pack to Anna (step 6): **later phases**, not in v1.
- Built in Apps Script, bound to the Control sheet in Steve's own folder on the Urban Collective Drive, running as rdg@urbanco.nz.

### Files (`apps-script/`)

| File | What it does |
|---|---|
| `Setup.gs` | `setup()`: tabs, starting values (from RDG 1559/1560), drop-downs, Drive folders, Gmail labels, 10-minute trigger. `onOpen()`: the **RDG Flo** menu. |
| `Process.gs` | `processInbox()`: reads each forwarded email with Gemini, checks it, saves the PDF to `Invoices/To claim`, adds a line to Items. |
| `Helpers.gs` | Items tab, suppliers/customers, files, `retryFailedEmails()`, loading the Control sheet, small helpers. |
| `Invoices.gs` | `makeRdgInvoices()`: ticked Items lines become one GST and one No GST invoice per customer, as PDFs in `Invoices/<yyyy-MM>` with their backups; Register updated; Items marked Claimed. |
| `Gemini.gs` | Gemini calls (schema JSON, retries, auto-switch if a model is retired), `testModelSpeed()`. |
| `appsscript.json` | Time zone Pacific/Auckland, V8. |

### Rules in v1

- **No sender list** (Glenn's call, 7 Dec 2026): every email that arrives at rdg@urbanco.nz is read. Anything that isn't an invoice lands on Items as a pink Check line.
- Steve can type a note when forwarding: "no gst", "for Asset Managers", "claim 2833.33". The note beats the AI and the Suppliers tab.
- **GST or No GST:** Steve's note, then the Suppliers tab, then a guess (NZD with GST shown = GST). A new supplier is added to Suppliers and the line marked Check.
- **Amount to claim (NZD):** the invoice total for NZD invoices. Foreign currency lines are left blank and marked Check, so Steve types the bank's NZD amount.
- **Check** (pink row, unticked) if: new supplier, foreign currency, no total, no invoice number, AI unsure, duplicate, or already claimed on an earlier RDG invoice.
- **GST maths** (matches 1559 exactly): Total = sum of the GST-inclusive lines; Balance = Total / 1.15; GST = Total - Balance. Each line's excl. figure = line / 1.15.
- Numbering: from Settings > Next RDG invoice number (starts at 1561); the GST invoice first, then No GST with `NG` on the number. Files: `RDG 1561.pdf`, `*NO GST - RDG 1562.pdf`.
- Backups are renamed to the final GST setting when they move into the month folder.

## Control sheet tabs

- **Items:** every supplier invoice, with status (New / Flagged / Paid / Due / Claimed on RDG ####).
- **Suppliers:** name, GST or no GST, short name for files, keywords. Learns as Steve confirms.
- **Customers:** name, GST number, project name, short code (TPIL / POP and others).
- **Register:** RDG invoices, with paid date.
- **Flagged**, **Log**, and **Processed emails** (hidden), as in the playbook.

## Open questions

- [x] Xero: not needed, the PDF is enough.
- [x] Inbox: rdg@urbanco.nz (waiting for Urban Collective's Workspace admin to create it).
- [x] Invoice template: built in Apps Script, no file needed from Steve.
- [x] Pack to Anna: one merged PDF.
- [x] Web-link-only suppliers: none.
- [ ] Later (not needed for this build): import Steve's register spreadsheet of past RDG numbers.
