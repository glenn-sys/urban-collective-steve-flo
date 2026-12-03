# Steve Flo (RDG reimbursement invoices)

Steve Groves forwards supplier invoices to **rdg@urbanco.nz**. The system files each PDF, lists it on a Control sheet, and makes his two RDG reimbursement invoices (GST and No GST) with one click.

Separate from Urban Collective's Invoice Flo. Patterns reused from `glenn-sys/urban-collective-invoice-flo/docs/PLAYBOOK.md`.

| Folder | What's in it |
|---|---|
| `apps-script/` | The code. Paste each file into the Control sheet's Apps Script project. |
| `docs/PROJECT_CONTEXT.md` | Steve's process, the rules, build status. Keep it up to date. |
| `reference/client-samples/` | Steve's real RDG invoices 1559 and 1560, and a bank export. |
| `reference/screenshots/` | His mail folder, month folder naming, and invoice register. |

## Using it (Steve)

1. Forward each supplier invoice to rdg@urbanco.nz. Add a note if needed ("no gst", "claim 2833.33").
2. On invoicing day, open the Control sheet, **Items** tab. Fix any pink **Check** lines, then tick **Claim?** on everything to invoice.
3. **RDG Flo > Make RDG invoices.** The PDFs and backups land in `Invoices/<month>`.
