# Amazon & Flipkart Reconciliation Website

This Streamlit app wraps the supplied Amazon and Flipkart reconciliation engines in one website.

## Daily use
Double-click:
    Start Reconciliation Website.bat

## First-time install
Open Command Prompt in this folder and run:
    py -m pip install -r requirements.txt

Then:
    py -m streamlit run app.py

Open:
    http://localhost:8501

## Workflow
1. Upload one Amazon or Flipkart Excel workbook.
2. The website auto-detects the marketplace from sheet names.
3. Run reconciliation.
4. Review KPIs, filters, status summary and clickable order detail.
5. Download the processed reconciliation workbook.

## Amazon workbook — single Excel file
The Amazon reconciliation uses ONE workbook containing all these sheets:
- Orders
- Reverse
- Payments
- Sales
- Replacement_Map
- Reimbursement

The `Replacement_Map` sheet must contain:
- Replacement Order Id
- Original Order Id
- Quantity

Replacement-order activity is rolled up to the original Amazon Order Id as per the supplied Amazon reconciliation logic.

## Flipkart workbook — single Excel file
The Flipkart reconciliation uses ONE workbook containing:
- ERP Sales Register
- Flipkart Payments
- Flipkart Returns
- Flipkart All Orders
- Flipkart Sales Report

## Security
Telegram bot credentials from the supplied scripts are disabled in this website package.


## New workflow in v4
- Pending tasks are created automatically from reconciliation Remarks.
- Task Owner Master maps Marketplace + Task Type to Owner Name and Email.
- Email alerts can be sent to owners through SMTP.
- Team Update Upload changes Pending -> Working -> Completed.
- Working Date, Completion Date and Aging Days are retained in a local SQLite database.
- Dashboard shows Pending / Working / Completed and ageing buckets.
- Completed tasks do not automatically reopen on later reconciliation runs.


## v5 - Microsoft 365 / Microsoft Graph Email

SMTP/Gmail password authentication has been removed from the website UI.

The website now uses Microsoft OAuth (MSAL) and Microsoft Graph delegated permissions.

### Microsoft Entra / IT setup required
Ask the Microsoft 365 administrator to create an App Registration and provide:
- Tenant ID
- Application (Client) ID

The app registration needs delegated permissions:
- Mail.Send
- User.Read
- offline_access

Public client / device-code authentication must be allowed.

### Website flow
1. Save Tenant ID, Client ID and company sender email.
2. Click Start Microsoft Sign-In.
3. Open the Microsoft device-login page and enter the displayed code.
4. Sign in with the authorized Microsoft 365 mailbox.
5. Click Complete Microsoft Sign-In.
6. Send a Test Email.
7. Send Pending Task Emails.

### Email tracking
Pending tasks retain:
- Last Email Date
- Email Status: Sent / Failed
- Email Error

No Gmail password or Microsoft mailbox password is stored in the website.


## v6
- Individual pending tasks can now be opened and updated directly on the dashboard.
- Branch is captured from Amazon Order Branch Code / Flipkart Branch Code.
- Branch-wise task assignment is supported.
- The same Branch + Task Type can be assigned to multiple people by adding multiple owner-master rows.
- CN Pending can therefore be distributed branch-wise to multiple responsible people.
- Multiple emails on a task are supported and Microsoft 365 sends the task to each assigned person.


## v8 - Four Individual MIR Options

Separate MIR workspaces:
- MIR 1600 — Rajan & Sashikant
- MIR 5400 — Karthik & Sonia
- MIR 5600 — Jitendra & Sonia
- MIR 7800 — Sachin & Sonia

Upload columns:
Order No | Invoice No | Inv Date | Inv Qty | MIR No | MIR Date | TEI No | TEI Date | SR No | SR Date | Remarks

Each branch can:
- upload only its own MIR sheet
- view its own MIR register
- search MIR records
- update one row individually
- download its current MIR data


## v8.1 MIR Template Revision
MIR upload now follows the attached branch template exactly:
Order No | Invoice No | Inv Date | Inv Qty | Price | Product Code | MIR No | MIR Date | TEI No | TEI Date | SR No | SR Date | Remarks


## v8.2 Navigation Fix
The website Workspace navigation now visibly includes:
- MIR 1600
- MIR 5400
- MIR 5600
- MIR 7800

Each MIR branch page uses the revised upload columns:
Order No | Invoice No | Inv Date | Inv Qty | Price | Product Code | MIR No | MIR Date | TEI No | TEI Date | SR No | SR Date | Remarks


## v8.4 Team Update Fix
Team Update no longer requires Marketplace or Order ID.
It matches open tasks using Branch + Task Type.
'All Branch' applies the Task Type across all branches.
Blank Status rows are ignored.
Attached template structure is used:
Branch | Task Type | Status | Working Date | Completion Date | Owner Name | Owner Email | Remarks | Ageing Days of Pendency | Ageing Days for Completed


## v8.6 Team Update Template
Exact columns:
Branch | Order ID | Task Type | Status | Working Date | Completion Date | Remarks | Ageing Days of Pendency | Ageing Days for Completed

Matching logic: Branch + Order ID + Task Type.
Owner Name / Owner Email are no longer part of Team Update Upload.


## v8.7 Global Branch Owner Setup
Marketplace has been removed from Branch Owner & Email Setup.
Owner mapping is now:
Branch | Task Type | Owner Name | Owner Email
The same mapping applies to Amazon and Flipkart.
Existing marketplace-specific saved mappings are migrated automatically.
