<#
.SYNOPSIS
    Validates a messy HR CSV feed before it is imported into an identity system.

.DESCRIPTION
    Reads an HR export and checks every row for common problems:
      - missing or duplicate EmployeeId
      - missing first name, last name, job title or status
      - missing or badly formed email address
      - missing manager (allowed only for manager and director roles)
      - department code that is not in the list of valid departments
      - missing or invalid start date
      - unknown employment status

    Accepted rows are written to clean-import.csv with trimmed fields, lowercase
    emails and upper-case department codes, and dates normalised to yyyy-MM-dd.
    Rejected rows are written to quarantine-errors.csv with a RowNumber and a
    FailureReason that lists every problem found on that row.

    The script only reads the feed and never changes it.

.PARAMETER InputCsv
    HR feed to validate. Default is ./data/sample-hr-feed.csv.

.PARAMETER DepartmentsFile
    JSON file of valid department codes and names. Default is ./data/valid-departments.json.

.PARAMETER OutputDirectory
    Folder for the output files. Default is ./output.

.EXAMPLE
    pwsh ./Import-HrFeed.ps1

.EXAMPLE
    pwsh ./Import-HrFeed.ps1 -InputCsv ./my-hr-feed.csv -OutputDirectory ./checked
#>
[CmdletBinding()]
param(
    [string]$InputCsv = (Join-Path $PSScriptRoot 'data/sample-hr-feed.csv'),
    [string]$DepartmentsFile = (Join-Path $PSScriptRoot 'data/valid-departments.json'),
    [string]$OutputDirectory = (Join-Path $PSScriptRoot 'output')
)

$ErrorActionPreference = 'Stop'

foreach ($path in $InputCsv, $DepartmentsFile) {
    if (-not (Test-Path -LiteralPath $path)) { throw "File not found: $path" }
}

# Load the feed and the list of valid department codes.
$feed = @(Import-Csv -LiteralPath $InputCsv)
$validDepartments = @((Get-Content -LiteralPath $DepartmentsFile -Raw | ConvertFrom-Json).PSObject.Properties.Name)
$validStatuses = 'Active', 'OnLeave', 'Terminated'
$requiredColumns = 'EmployeeId', 'FirstName', 'LastName', 'Email', 'Department', 'JobTitle', 'ManagerId', 'StartDate', 'Status'

$columns = @($feed[0].PSObject.Properties.Name)
$missingColumns = $requiredColumns | Where-Object { $_ -notin $columns }
if ($missingColumns) { throw "Feed is missing required columns: $($missingColumns -join ', ')" }

# Parses a date in ISO (yyyy-MM-dd) or UK (dd/MM/yyyy) format, or returns $null.
function ConvertTo-NormalisedDate {
    param([string]$Value)
    $parsed = [datetime]::MinValue
    $formats = [string[]]@('yyyy-MM-dd', 'dd/MM/yyyy')
    $ok = [datetime]::TryParseExact($Value, $formats, [cultureinfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::None, [ref]$parsed)
    if ($ok) { return $parsed.ToString('yyyy-MM-dd') }
    return $null
}

$seenIds = @{}
$clean = [System.Collections.Generic.List[object]]::new()
$quarantine = [System.Collections.Generic.List[object]]::new()
$rowNumber = 1   # The header is row 1, so the first data row is row 2.

foreach ($row in $feed) {
    $rowNumber++
    $reasons = [System.Collections.Generic.List[string]]::new()

    # Trim every field once, so later checks are not tripped up by stray spaces.
    $r = [ordered]@{}
    foreach ($col in $columns) { $r[$col] = "$($row.$col)".Trim() }

    # EmployeeId: required and unique within the feed.
    if (-not $r.EmployeeId) {
        $reasons.Add('Missing EmployeeId')
    }
    elseif ($seenIds.ContainsKey($r.EmployeeId)) {
        $reasons.Add("Duplicate EmployeeId $($r.EmployeeId) (first seen on row $($seenIds[$r.EmployeeId]))")
    }
    else {
        $seenIds[$r.EmployeeId] = $rowNumber
    }

    foreach ($field in 'FirstName', 'LastName', 'JobTitle') {
        if (-not $r[$field]) { $reasons.Add("Missing $field") }
    }

    # Email: required, and must look like a normal address.
    $r.Email = $r.Email.ToLowerInvariant()
    if (-not $r.Email) {
        $reasons.Add('Missing Email')
    }
    elseif ($r.Email -notmatch '^[^@\s]+@[^@\s]+\.[^@\s]+$') {
        $reasons.Add("Malformed Email '$($r.Email)'")
    }

    # Manager: required, except for senior roles that sit at the top of the structure.
    $isSenior = $r.JobTitle -match 'Manager|Director|Head of'
    if (-not $r.ManagerId -and -not $isSenior) { $reasons.Add('Missing ManagerId') }

    # Department: must be a known code.
    $r.Department = $r.Department.ToUpperInvariant()
    if (-not $r.Department) {
        $reasons.Add('Missing Department')
    }
    elseif ($r.Department -notin $validDepartments) {
        $reasons.Add("Unknown Department code '$($r.Department)'")
    }

    # Start date: required, and normalised to yyyy-MM-dd.
    if (-not $r.StartDate) {
        $reasons.Add('Missing StartDate')
    }
    else {
        $normalised = ConvertTo-NormalisedDate $r.StartDate
        if ($normalised) { $r.StartDate = $normalised }
        else { $reasons.Add("Invalid StartDate '$($r.StartDate)'") }
    }

    # Status: must be one of the known values.
    if ($r.Status -notin $validStatuses) { $reasons.Add("Unknown Status '$($r.Status)'") }

    if ($reasons.Count -eq 0) {
        $clean.Add([pscustomobject]$r)
    }
    else {
        $out = [ordered]@{ RowNumber = $rowNumber }
        foreach ($col in $columns) { $out[$col] = $row.$col }
        $out['FailureReason'] = $reasons -join '; '
        $quarantine.Add([pscustomobject]$out)
    }
}

# Write the results. Empty lists still produce a file with just the header.
New-Item -ItemType Directory -Path $OutputDirectory -Force | Out-Null
$cleanPath = Join-Path $OutputDirectory 'clean-import.csv'
$quarantinePath = Join-Path $OutputDirectory 'quarantine-errors.csv'

if ($clean.Count) { $clean | Export-Csv -LiteralPath $cleanPath -NoTypeInformation -Encoding utf8 }
else { ($requiredColumns -join ',') | Set-Content -LiteralPath $cleanPath -Encoding utf8 }

if ($quarantine.Count) { $quarantine | Export-Csv -LiteralPath $quarantinePath -NoTypeInformation -Encoding utf8 }
else { (@('RowNumber') + $columns + 'FailureReason' -join ',') | Set-Content -LiteralPath $quarantinePath -Encoding utf8 }

# Concise summary for the console.
Write-Host ''
Write-Host "HR feed check: $(Split-Path $InputCsv -Leaf)"
Write-Host ('-' * 60)
Write-Host ("  Rows read      {0,4}" -f $feed.Count)
Write-Host ("  Clean          {0,4}  -> clean-import.csv" -f $clean.Count)
Write-Host ("  Quarantined    {0,4}  -> quarantine-errors.csv" -f $quarantine.Count)
if ($quarantine.Count) {
    Write-Host ''
    Write-Host 'Quarantined rows:'
    foreach ($q in $quarantine) {
        Write-Host ("  Row {0,-3} {1,-7} {2}" -f $q.RowNumber, $q.EmployeeId, $q.FailureReason)
    }
}
Write-Host ''

# Exit code 2 if anything was quarantined, handy for scheduled imports.
if ($quarantine.Count) { exit 2 }
