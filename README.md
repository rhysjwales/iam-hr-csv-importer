# IAM HR CSV Importer

A small PowerShell 7 script that checks a messy HR CSV feed before it is imported into an identity system, and splits it into clean rows and quarantined rows. HR exports often arrive with duplicate IDs, missing managers, badly formed emails or dates typed in different formats, and those problems cause failed imports or wrong access further down the joiner, mover and leaver process.

All company, staff and email details in the sample data are fictional. The company is "Taff Valley Services" and every email uses the reserved `taffvalley.example` domain.

## Files

```
Import-HrFeed.ps1            The script, with comment-based help
data/
  sample-hr-feed.csv         Sample HR feed with 13 rows, including deliberate defects
  valid-departments.json     Valid department codes and names
output/
  clean-import.csv           Sample result: rows that passed, cleaned and normalised
  quarantine-errors.csv      Sample result: rejected rows with the exact failure reason
.gitignore
```

The sample outputs in `output/` are committed so you can see the results here on GitHub.

## What it checks

- Missing or duplicate `EmployeeId`
- Missing first name, last name, job title or status
- Missing or badly formed email address
- Missing `ManagerId` (allowed only for manager, director and head of roles)
- Department code not listed in `data/valid-departments.json`
- Missing or invalid `StartDate` (accepts `yyyy-MM-dd` and UK `dd/MM/yyyy`)
- Unknown `Status` (must be `Active`, `OnLeave` or `Terminated`)

Every problem on a row is recorded, separated by semicolons, so one pass shows everything that needs fixing.

## Cleaning applied to accepted rows

- Leading and trailing spaces removed from every field
- Emails converted to lowercase
- Department codes converted to upper case
- Start dates normalised to `yyyy-MM-dd`

## Running it

Requires PowerShell 7 or later (`pwsh`).

```powershell
# Validate the sample feed
pwsh ./Import-HrFeed.ps1

# Validate your own feed and write results to another folder
pwsh ./Import-HrFeed.ps1 -InputCsv ./my-hr-feed.csv -OutputDirectory ./checked

# Show the built-in help
Get-Help ./Import-HrFeed.ps1 -Full
```

| Parameter | Default | Description |
| --- | --- | --- |
| `-InputCsv` | `data/sample-hr-feed.csv` | HR feed to validate |
| `-DepartmentsFile` | `data/valid-departments.json` | Valid department codes |
| `-OutputDirectory` | `output` | Folder for the two output files |

The script returns exit code 2 if any row is quarantined, which makes it easy to use in a scheduled import. The input feed is never changed.

## Sample result

```
HR feed check: sample-hr-feed.csv
------------------------------------------------------------
  Rows read        13
  Clean             7  -> clean-import.csv
  Quarantined       6  -> quarantine-errors.csv

Quarantined rows:
  Row 5   TVS004  Missing Email
  Row 6   TVS005  Missing ManagerId
  Row 7   TVS006  Invalid StartDate '31/02/2024'
  Row 8   TVS007  Unknown Department code 'MKT'
  Row 9   TVS008  Malformed Email 'hannah.clarke.taffvalley.example'
  Row 10  TVS003  Duplicate EmployeeId TVS003 (first seen on row 4)
```

See [`output/clean-import.csv`](output/clean-import.csv) and [`output/quarantine-errors.csv`](output/quarantine-errors.csv) for the full files.

## Ideas for later

- Check that every `ManagerId` points to an employee who exists in the feed.
- Write the clean file straight into a staging table or identity platform import.
- Keep a dated history of quarantine files to track HR data quality over time.
