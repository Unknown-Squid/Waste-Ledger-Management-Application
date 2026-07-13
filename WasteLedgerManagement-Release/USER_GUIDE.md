# Waste Ledger Management — User Guide

**Version 3.0**

---

## Overview

**Waste Ledger Management** is a desktop billing application designed for waste hauling businesses. It tracks kilogram collections per tenant, computes billing amounts (with optional VAT and Withholding Tax), and generates professional PDF Statements of Account — all without an internet connection.

---

## Getting Started

### First Launch

1. Double-click **`WasteLedgerManagement.exe`**
2. A splash screen will appear while the app loads
3. The **Dashboard** opens automatically

> On first launch the app creates a `billing_data.db` file in the same folder as the EXE. **Do not delete this file** — it contains all your data. (See [Data & Security](#data--security))

---

## Dashboard

The Dashboard gives you a live overview for the selected month and year.

| Section | What it shows |
|---|---|
| **Total Tenants** | How many tenants are registered |
| **Total Kilos** | Combined kg collected this month |
| **Top Tenant** | Tenant with the highest kg this month |
| **Line Chart** | Monthly kilos trend (last 6 months) |
| **Bar Chart** | Kilos per tenant for the selected month |
| **Donut Chart** | How many tenants have data vs. missing |
| **Missing Data List** | Clickable list of tenants with no entries this month |

### Changing the Period

Use the **Year** and **Month** dropdowns at the top right, then click **Apply** to filter all cards, charts, and the missing list.

### Clicking a Missing Tenant

Click any row in the missing data list to jump directly to that tenant's page.

---

## Managing Tenants

### Adding a Tenant

1. Go to **Tenants** tab
2. Click **+ Add Tenant**
3. Fill in:
   - **Tenant Name** *(required)*
   - **Type** — e.g. `Food Waste`
   - **PHP Per Unit / KG** — billing rate per kilogram
   - **VAT** — enable and set percentage if applicable
   - **Withholding Tax (WHT)** — enable and set percentage if applicable
   - **Status** — Active or Inactive
4. Click **Save Tenant**

### Editing a Tenant

1. Click the tenant card to open their detail page
2. Click **Edit** in the header area
3. Make changes and click **Save**

### Deleting Tenants

**Single:** Open the tenant → click **Delete** in the header.

**Bulk delete:**
1. On the Tenants page click **Select**
2. Tick the checkboxes on the cards you want to remove
3. Click **Delete Selected** and confirm

> Deleting a tenant permanently removes all their consumption and billing records.

---

## Importing Data from Excel

### File Requirements

- Format: `.xlsx`
- Tenant names must appear as **column headers** (row 1, starting from column C onward)
- Dates must be in **column A** or **column B**
- Kilogram values must be numeric

### Running an Import

1. Go to **Import Excel**
2. Click **Browse…** and select your Excel file
3. Set the correct **Sheet Name** (default: `Sheet2`)
4. Select the **Period** (month and year) for the data
5. Click **Import Data**

### New Tenant Detection

If the file contains tenant names not yet in the system:

- **3 or fewer new names** — the app asks about each one individually
- **More than 3 new names** — a single dialog appears with three options:

| Option | What happens |
|---|---|
| **Add All (Food Waste)** | All unknown tenants are created instantly with type `Food Waste` |
| **Check 1 by 1** | Each unknown tenant is prompted individually |
| **Skip All** | Unknown tenants are ignored; only known ones are imported |

### Download Template

Click **Download Template** to get a blank Excel file pre-formatted for import.

---

## Tenant Detail Page

Click any tenant card to open their detail page.

### Monthly View

- Displays every day of the selected month with a Kilos input column
- Click **Edit** (controls row) to enter or update kg values
- The billing summary (Gross, VAT, WHT, Total Due) updates live as you type
- Click **Save** to commit changes

### Yearly View

- Shows a summary row per month for the selected year
- Includes Gross, VAT, WHT, and Total Due per month

### Navigating Months / Years

Use the **◀ ▶** arrows next to the period label to move backward or forward.

### Generating a PDF Statement

1. Make sure you are in **Monthly View** with kg data entered
2. Click **Generate PDF**
3. The PDF opens immediately in your default PDF viewer
4. Print or save from there

---

## Settings

### Changing the Theme

1. Go to **Settings**
2. Under **Appearance**, choose **Light** or **Dark**
3. Click **Save Theme**
4. **Restart the application** for the theme to take effect

### PDF Template

1. Go to **Settings → Edit PDF Template**
2. Edit **Company Info**: name, address, and phone number that appear on every PDF header
3. Edit **Bank Accounts**: add, edit, or remove payment options shown on each PDF
4. Click **View / Download Sample PDF** to preview the layout with your current company info

---

## Data & Security

### Where Your Data Is Stored

| File | Location | Purpose |
|---|---|---|
| `billing_data.db` | Same folder as the EXE | All tenants, consumption records, and billing history |
| `billing_data.bak` | `%APPDATA%\WasteLedgerManagement\` | Automatic backup updated every time the app starts |

### Database Protection

The `billing_data.db` file is automatically backed up to a secure location every time the application opens.

**If the database file is deleted:**

1. The app detects the missing file on next launch
2. A password dialog appears with two options:

   - **Restore My Data** — closes the dialog and silently restores the backup (no data loss)
   - **Reset Data** — permanently clears all data (requires the admin password)

> The admin password is provided separately by your system administrator. Keep it confidential.

---

## Troubleshooting

### The app won't open
- Make sure `WasteLedgerManagement.exe` and `billing_data.db` are in the **same folder**
- Try running as Administrator (right-click → Run as administrator)

### Charts are not showing
- Charts require the `matplotlib` library, which is bundled in the EXE
- If running from source code, run: `pip install matplotlib`

### PDF generation fails
- The `reportlab` library is required and is bundled in the EXE
- If running from source code, run: `pip install reportlab`

### Import says "Sheet not found"
- Check that the sheet name in the **Sheet Name** field matches exactly (case-sensitive)
- Default is `Sheet2`

### Data I entered is not showing
- Make sure you clicked **Save** after editing the kg table
- Check that the correct month/year is selected using the period arrows

---

## Keyboard Tips

| Action | How |
|---|---|
| Confirm a dialog | Press **Enter** |
| Navigate months | Click **◀ / ▶** arrows |
| Search tenants | Type in the **Search** box on the Tenants page |

---

*Waste Ledger Management — Built for West to East Hauling Service*
