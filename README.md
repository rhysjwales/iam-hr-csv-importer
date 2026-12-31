# IAM ERP Access Importer (Excel + VBA)



> **Flagship hub:** Try the interactive cyber defence game, Identity Drill and offline Audit Workbench in [Agent Gate (interactive IAM & AI security hub)](https://rhysj.wales/tools/agent-gate/) on [rhysj.wales](https://rhysj.wales/tools/agent-gate/).

An Excel macro workbook for requesting access to a Generic Enterprise ERP. A requester enters a person's full name, email and job role, and the `ExportErpImportCsv` macro looks the role up in a hidden role-based access control (RBAC) matrix and writes one combined CSV with one row per user and entitlement, ready to load into the ERP.

[Read the case study](https://rhysj.wales/tools/hr-csv-importer/case-study/) | [More of my work on rhysj.wales](https://rhysj.wales)

![ERP access importer showing sample data](docs/screenshot.png)

*The sample workbook rendered for this page.*

This replaces the earlier PowerShell HR CSV validator, so the repo now focuses on one tool: the Excel importer used by the access team.

All company and staff details are fictional. The company is "Taff Valley Services" and every email uses the reserved `taffvalley.example` domain.

## Why it matters

Giving people access based on their job role keeps requests consistent and avoids typing out each permission by hand.

## What this project shows

Excel, VBA and Python, role-based access control, and validating requests before they're imported into another system.

The included sample data is fictional. No real people, companies or access records are used in the samples.

## Files

```
ERP-Access-Importer.xlsx     The workbook: UserInput sheet plus a hidden RoleMatrix sheet
vba/
  ExportErpImportCsv.bas     The VBA macro module
scripts/
  Generate-Workbook.py       Rebuilds the workbook and the sample CSV with openpyxl
output/
  erp-import-ready.csv       Sample output produced from the 8 sample users
.gitignore
```

The sample output is committed so you can see the result here on GitHub without opening Excel.

## How it fits together

```
UserInput (visible)            RoleMatrix (hidden)              erp-import-ready.csv
-------------------            -------------------              -------------------
FullName  Email  Role   --->   JobRole -> ErpModule,      --->  one row per user
                               EntitlementCode                  and entitlement
```

1. **`UserInput`** is the only sheet users see. It has three columns, `FullName`, `Email` and `Role`, with the headers on row 3 and a short instructions box beside the table. The `Role` column has a dropdown so only valid job roles can be picked.
2. **`RoleMatrix`** is hidden. It holds the list of 7 job roles that feeds the dropdown (`A2:A8`), and below that the pure RBAC mapping of each job role to its ERP modules and entitlement codes, with 2 to 4 entitlements per role.
3. **The macro** validates each input row, expands each valid role into its entitlements and writes the CSV.

Keeping the mapping on a hidden sheet means the access team can change which entitlements a role grants without editing any code.

## Job roles and entitlements

| Job role | ERP module | Entitlement codes |
| --- | --- | --- |
| Accounts Payable Clerk | Accounts Payable, General Ledger | `AP_INVOICE_ENTRY`, `AP_SUPPLIER_VIEW`, `GL_JOURNAL_VIEW` |
| Procurement Officer | Procurement | `PO_CREATE`, `PO_VIEW`, `SUPPLIER_VIEW` |
| Finance Manager | Accounts Payable, General Ledger, Procurement | `AP_PAYMENT_APPROVE`, `GL_JOURNAL_POST`, `GL_JOURNAL_VIEW`, `PO_APPROVE` |
| Warehouse Supervisor | Inventory, Procurement | `INV_STOCK_ADJUST`, `INV_STOCK_VIEW`, `GOODS_RECEIPT_ENTRY` |
| HR Administrator | HR Core | `HR_RECORD_VIEW`, `HR_RECORD_MAINTAIN` |
| IT Support Analyst | System Admin, Audit | `ERP_USER_READ`, `ERP_USER_MAINTAIN`, `ERP_AUDIT_READ` |
| Read-Only Auditor | Audit, General Ledger, System Admin | `ERP_AUDIT_READ`, `GL_JOURNAL_VIEW`, `ERP_USER_READ` |

## Validation

Each input row is skipped, and listed in the summary message, when it has:

- a missing `FullName`
- an email without an `@` and a `.` after it, or containing spaces
- an email that already appeared on an earlier row (not case sensitive)
- a blank role, or a role that is not in `RoleMatrix`

Completely blank rows are ignored.

## Setting up the macro

The workbook is saved as `.xlsx` with the macro supplied separately, so the code can be reviewed on GitHub.

1. Open `ERP-Access-Importer.xlsx` in Excel.
2. Press `Alt + F11` to open the Visual Basic Editor.
3. Choose **File > Import File** and select `vba/ExportErpImportCsv.bas`.
4. Press `Ctrl + S`, choose **Excel Macro-Enabled Workbook (*.xlsm)** and save.
5. To see the hidden matrix, right-click a sheet tab and choose **Unhide > RoleMatrix**.

## Running it

1. Fill in `FullName`, `Email` and `Role` from row 4 downwards.
2. Press `Alt + F8`, select `ExportErpImportCsv` and click **Run**.
3. The macro saves `erp-import-ready.csv` in the same folder as the workbook and shows a summary of exported, skipped and entitlement rows.

## Output format

One combined CSV, one row per user and entitlement:

```csv
FullName,Email,JobRole,ErpModule,EntitlementCode,Action
Hannah Clarke,hannah.clarke@taffvalley.example,Accounts Payable Clerk,Accounts Payable,AP_INVOICE_ENTRY,GRANT
Hannah Clarke,hannah.clarke@taffvalley.example,Accounts Payable Clerk,Accounts Payable,AP_SUPPLIER_VIEW,GRANT
Hannah Clarke,hannah.clarke@taffvalley.example,Accounts Payable Clerk,General Ledger,GL_JOURNAL_VIEW,GRANT
Carys Lewis,carys.lewis@taffvalley.example,Procurement Officer,Procurement,PO_CREATE,GRANT
```

Values containing commas or quotes are CSV-escaped by the macro. The full sample, 8 users and 24 entitlement rows, is in [`output/erp-import-ready.csv`](output/erp-import-ready.csv).

## Rebuilding the workbook

```bash
pip install openpyxl
python3 scripts/Generate-Workbook.py
```

This recreates `ERP-Access-Importer.xlsx` and `output/erp-import-ready.csv` from the data in the script.

## Ideas for later

- Add a `REVOKE` action so the same sheet can be used for leavers and movers.
- Add a button on `UserInput` that runs the macro.
- Check the requested entitlements against SoD rules before export.
