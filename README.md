# Letterpress

A zero-install, offline single-file HTML letter writer for UK social housing teams. Pick a letter template, complete the highlighted fields, preview an A4 letterhead live, and print or save as PDF — individually or in bulk.

## Why Letterpress

- **No unfinished placeholders:** Printing is blocked while any required detail is missing, preventing unfinished merge fields from going out to tenants.
- **Consistent formatting:** Dates, GBP currency amounts, references, bank payment tables, advice helplines, and Housing Ombudsman statutory response deadlines are formatted automatically.
- **Live A4 preview & overflow warnings:** Shows an exact A4 print layout with an automatic indicator if content spills onto a second page.
- **Inline wording edits:** Click **Edit wording** to adjust any single letter directly on the page before printing, or copy clean rich text into Word or email.
- **Light & dark UI:** Follows system theme or toggles manually while always printing crisp white A4 letterhead.

## Included Templates

| Category | Templates |
| --- | --- |
| **Rent & Arrears** | Arrears Letters 1–4 (`AR1`–`AR4`), Payment Plan Agreed (`PP`, auto-calculates clearance date), Payment Plan Not Kept (`PPB`), Quarterly Rent Statement (`QRS`), Rent Verification (`RV`) |
| **Repairs & Visits** | Notice of Visit or Works (`TN`), Annual Gas Safety Check Appointment (`GS`), Repair Appointment (`RA`), Missed Appointment / No Access (`NA`) |
| **Complaints** | Stage 1 Complaint Acknowledgement (`CA`, calculates the 10-working-day Housing Ombudsman deadline excluding England & Wales bank holidays) |
| **General** | Blank Letter on organisation letterhead |

## Tenant Lookup & Batch Mail-Merge

- **Single letters:** Start typing a name, address, or property key in **Find a tenant** to auto-fill recipient details and tenant reference (all fields remain editable).
- **Several letters at once:** On batch-enabled letters (`AR1`–`AR4`, `QRS`, `TN`, `GS`), switch Recipient mode to **Several**:
  - Pick tenants individually, or type part of an address (for example `Maple Court`) and click **Add all**.
  - Paste tab- or comma-separated rows directly from Excel or **RentPulse** (including headings such as `Name`, `Address`, `Postcode`, `Ref`, `Balance`, `Salutation`).
  - Preview letters with the pager and print the entire batch in one job.

## Building & Customising

1. **Organisation details & wording:** Edit `ORG` (name, address, phone, email, regulatory footer, rent account details) and `LETTERS` in `source/letter-writer.src.html`.
2. **Logos (optional):** Place `brand_logo_dark.png` and `brand_logo_white.png` in `source/branding/` (or pass `-BrandDir <path>`). If omitted, clean inline SVG wordmarks are embedded automatically.
3. **Tenant lookup list (optional):** Drop a tenant export `.xlsx` into `source/` containing columns `Tenant Key`, `Tenant Name`, `Property Key`, `Address`, and `Tenancy Type Description`. Balances are never embedded.
4. **Build the standalone HTML file:**

```powershell
powershell -ExecutionPolicy Bypass -File .\source\build.ps1
```

This generates `Letterpress.html` in the repository root, ready to open in Microsoft Edge or Google Chrome with nothing to install.

## Privacy & Data Handling

- Runs 100% locally in the browser — nothing typed is uploaded, logged, or transmitted.
- Only the signer's name, job title, last selected template, and theme preference are stored in browser `localStorage`.
- If built with an embedded tenant directory (names, addresses, and references only — no balances), keep the generated `Letterpress.html` on internal shared storage and do not distribute externally.

---

Designed & built by [Yafa Studio](https://yafastudio.com)
