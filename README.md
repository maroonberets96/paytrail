# PayTrail

Excel VBA modules and PowerShell/Python automation suite for **PayTrail**, a tamper-evident payment requisitions and invoice approval register built for Microsoft Excel (`.xlsm`).

PayTrail turns a structured payment workbook into a controlled finance workflow: numbered requisitions, automatic duplicate-invoice checks, single-PDF signing packs with supplier invoices appended, PIN-gated role separation, and a hash-chained audit trail.

## Repository Contents

```text
paytrail/
├── Dev scripts/
│   ├── InvoiceAttach.bas              # VBA module: invoice picker, image-to-PDF conversion, qpdf merge & OneDrive path resolver
│   ├── add_fields.py                  # Python (pypdf) script: adds fillable AcroForm fields & auto-summing JS to blank PDF template
│   ├── verify_register.ps1            # Read-only integrity verifier (audit chain, history baseline, lock fingerprints)
│   ├── add_invoice_attach.ps1         # Installs InvoiceAttach.bas and wires Save as PDF in Module1
│   ├── update_invoice_module.ps1      # Replaces InvoiceAttach.bas in-place with compile & audit-chain verification
│   ├── add_history_accept.ps1         # Adds hidden History Snapshot tab & PIN-gated Accept History Change workflow
│   ├── rebaseline_history.ps1         # Re-records imported history baseline after confirmed historical edits
│   ├── add_office_renovation.ps1      # Adds Office Renovation (Y/N) column, Print Req helper & lock fingerprint support
│   ├── add_user.ps1                   # Adds PIN-gated Add User button & VBA routine on the Users tab
│   ├── unlock_req.ps1                 # Administratively unlocks a locked requisition with audit logging
│   ├── update_dup_checks.ps1          # Normalised duplicate invoice checks + 60-day same-payee/same-amount warning
│   ├── update_status_auto.ps1         # Automatically advances requisition status forward when PDFs are exported
│   ├── update_one_pdf.ps1             # Combines Part 1 & Part 2 into a single two-page signing PDF
│   ├── update_print_req.ps1           # Merges Print Part 1 & Print Part 2 into a unified Print Req worksheet
│   ├── update_*.ps1                   # Incremental layout, column width, typography, signature line & filename migrations
│   ├── blank_export.ps1               # Exports blank Part 1 & Part 2 PDF and field bounding-box map for add_fields.py
│   ├── max_sample.ps1                 # Read-only stress-test PDF exporter (5-line Utility, Contractor & Staff Expense samples)
│   ├── office_renovation_samples.ps1  # Read-only sample PDF generator for Office Renovation layouts
│   └── regress_office_renovation.ps1  # Automated before/after regression suite comparing workbook snapshots & locks
└── Tools/
    └── qpdf/                          # License files for qpdf (place qpdf.exe here for invoice PDF merging)
```

## Core Workflow

1. **Enter Payment Lines:** Finance staff log supplier, utility, staff expense, board member, or tenant refund lines in `Payments` (`tblPay`). Built-in formulas normalise invoice references (ignoring spaces and punctuation) to catch duplicate invoices and flag matching payee + total amounts within 60 days.
2. **Generate Single Signing Pack (`Print Req`):** Selecting a requisition number populates Part 1 (payment details, bank details panel, dynamic payment breakdown lines, and certification blocks) on page 1, and Part 2 (second verification prior to bank authorisation, without bank details) on page 2.
3. **Attach Supplier Invoices (`InvoiceAttach.bas`):** Clicking **Save as PDF** prompts the user to attach one or more supplier invoices (`.pdf`, `.jpg`, `.jpeg`, `.png`). Images are automatically fitted onto A4 pages via Excel, and `qpdf` merges Part 1, Part 2, and all invoice pages into a single PDF pack.
4. **Lock & Advance Status:** Saving the PDF calculates a cryptographic fingerprint of the requisition lines, locks the rows in `Req Locks`, stamps the revision (`Rev A`, `Rev B`, …) and short reference into the PDF footer, and advances the requisition status forward automatically.
5. **E-Signature & Bank Authorisation:** Upload the combined PDF to your e-signature platform so Part 1 is signed first, followed by Part 2 second verification before payment release.
6. **Optional Cleanup:** Once attached successfully, `InvoiceAttach.bas` offers to remove the processed original files from `1. Invoices to be processed` while logging each deletion to the `Audit Log` (files chosen from outside that folder are never touched).

## VBA Module (`InvoiceAttach.bas`)

- **`PickInvoices`:** Multi-select file picker defaulting to `1. Invoices to be processed` beside the workbook.
- **`AttachInvoices`:** Copies source files locally (handling OneDrive Files On-Demand), converts images to A4 PDFs (`ImageToPdf`), merges everything via `qpdf.exe` in a temporary directory, and cleans up temp files. If merging fails (e.g., encrypted or damaged PDF), the requisition PDF is still preserved and the user is alerted.
- **`LocalFolder`:** Resolves OneDrive/SharePoint `https://` workbook paths back to local filesystem paths via Windows `HKCU\Software\SyncEngines\Providers\OneDrive` registry mounts, including shared folder shortcuts.
- **`OfferRemoveOriginals`:** Safely offers to delete originals only when located inside the designated inbox folder and records every deletion in `AuditLog`.

## Security & Integrity Model

- **Role Separation & PINs:** Users are assigned `Preparer` or `Preparer, Admin` roles on the protected `Users` tab. Sensitive actions (adding users, unlocking requisitions, entering/exiting maintenance mode, accepting history changes) require Admin role and PIN verification.
- **Tamper-Evident Hash-Chained Audit Log:** Every register migration, requisition lock/unlock, status change, and invoice attachment writes to `Audit Log`. All PowerShell update scripts verify `AuditLog.CheckLogChain` both before and after making changes and abort without saving if the chain is broken.
- **Requisition Lock Fingerprints (`Req Locks`):** Once exported as PDF, requisition fields are hashed and locked. Any out-of-band edit breaks the fingerprint and is caught by Integrity Check and `verify_register.ps1`.
- **Imported History Baseline (`History Snapshot`):** Legacy `OLD-` rows are hashed at import and snapshotted onto a hidden worksheet so deliberate edits can be diffed field-by-field, justified with a reason, PIN-approved, and re-baselined.
- **Safe Script Backups:** Every mutating PowerShell script creates a timestamped backup of the `.xlsm` register before opening it via Excel COM automation, and supports dry-run verification (`-noSave`) where applicable.

## Running Scripts

All automation scripts expect Microsoft Excel for Windows with **Trust access to the VBA project object model** enabled when modifying VBA modules, and run while no other user has the register open.

### Read-Only Integrity Check

```powershell
powershell -ExecutionPolicy Bypass -File ".\Dev scripts\verify_register.ps1" -book ".\PayTrail Register.xlsm"
```

### Installing or Updating the Invoice Attachment Module

Place `qpdf.exe` (and its required DLLs) in `Tools\qpdf\` beside the register, then run:

```powershell
powershell -ExecutionPolicy Bypass -File ".\Dev scripts\add_invoice_attach.ps1" `
  -pw "<sheet-password>" `
  -book ".\PayTrail Register.xlsm" `
  -module ".\Dev scripts\InvoiceAttach.bas" `
  -noSave
```

Remove `-noSave` once dry-run checks pass.

### Building a Fillable Blank PDF Template

Requires Python 3 with `pypdf` (`pip install pypdf`):

```powershell
powershell -ExecutionPolicy Bypass -File ".\Dev scripts\blank_export.ps1" -pw "<sheet-password>" -book ".\PayTrail Register.xlsm" -out ".\blank.pdf" -mark
python ".\Dev scripts\add_fields.py" ".\blank.pdf" ".\blank.pdf.json" ".\PayTrail Blank Template.pdf"
```

---

Designed & built by [Yafa Studio](https://yafastudio.com)
