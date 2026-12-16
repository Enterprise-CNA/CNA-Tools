<#
.SYNOPSIS
    Creates an HTML report of roles and reporting lines from Active Directory (read-only).

.DESCRIPTION
    Reads user accounts from one domain or OU and writes a self-contained HTML table
    showing each person's title, department, email, business phone, OU, manager and
    reporting chain. Missing or inconsistent manager/title data is flagged, never guessed.

    The script does not modify the directory, change logging, elevate, or request
    credentials. It runs as the current user and sees only what that user can read.

.PARAMETER SearchBase
    Distinguished name of the domain or OU to report on. Child OUs are included.

.PARAMETER OutputPath
    Local path of the .html file to create. The folder must already exist.

.PARAMETER Server
    Optional domain controller or domain DNS name. Defaults to the domain in SearchBase.

.PARAMETER IncludeDisabled
    Also report disabled accounts. By default only enabled accounts are returned.

.PARAMETER Force
    Overwrite an existing report file.

.EXAMPLE
    .\Export-ADOrgReport.ps1 -SearchBase "OU=Staff,DC=contoso,DC=com" -OutputPath "C:\Reports\Org.html"

.EXAMPLE
    .\Export-ADOrgReport.ps1 -SearchBase "DC=contoso,DC=com" -Server "dc01.contoso.com" -OutputPath .\Org.html -Force -Verbose

.NOTES
    Prerequisites
      * Windows PowerShell 3.0 or later. Built in from Windows Server 2012;
        Server 2008 R2 needs a Windows Management Framework update.
      * ActiveDirectory module (RSAT).
          Server 2012+:    Install-WindowsFeature RSAT-AD-PowerShell
          Server 2008 R2:  Import-Module ServerManager; Add-WindowsFeature RSAT-AD-PowerShell
      * A domain controller running Active Directory Web Services (TCP 9389).
      * An account with read access to the scope and the attributes reported.
      * If your organization requires signed scripts, have this one signed through
        the normal process. Do not bypass the execution policy.

    The report contains employee contact data. Save it to an access-controlled folder.
#>

#Requires -Version 3.0

[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string]$SearchBase,

    [Parameter(Mandatory = $true)]
    [ValidateNotNullOrEmpty()]
    [string]$OutputPath,

    [string]$Server,

    [switch]$IncludeDisabled,

    [switch]$Force
)

$ErrorActionPreference = 'Stop'

# Splits a distinguished name on unescaped commas only, so "CN=Doe\, Jane" stays whole.
$DnSeparator = '(?<=(?<!\\)(?:\\\\)*),'

#region Helper functions (local text handling only; no directory queries)

function Get-DnDomain {
    param([string]$Dn)
    $labels = $Dn -split $DnSeparator |
        ForEach-Object { $_.Trim() } |
        Where-Object { $_ -like 'DC=*' } |
        ForEach-Object { $_.Substring(3) }
    return ($labels -join '.')
}

function Get-RdnValue {
    param([string]$Dn)
    $first = @($Dn -split $DnSeparator)[0]
    return (($first -replace '^\s*[^=]+=', '') -replace '\\([,+"\\<>;=# /])', '$1')
}

function Get-OUPath {
    param([string]$Dn)
    $containers = @($Dn -split $DnSeparator |
            Select-Object -Skip 1 |
            Where-Object { $_.Trim() -notlike 'DC=*' })
    if ($containers.Count -eq 0) { return '(domain root)' }
    [array]::Reverse($containers)
    $names = foreach ($part in $containers) {
        if ($part.Trim() -like 'CN=*') { '{0} (container)' -f (Get-RdnValue $part) }
        else { Get-RdnValue $part }
    }
    return ($names -join ' / ')
}

function Get-PersonLabel {
    param($Person)
    if ([string]::IsNullOrWhiteSpace($Person.displayName)) {
        return '[no display name] {0}' -f $Person.Name
    }
    return [string]$Person.displayName
}

# Ignores case, spacing and most punctuation, so "Sr. Engineer" matches "sr engineer".
function Get-TitleKey {
    param([string]$Title)
    return ($Title.ToLowerInvariant() -replace '[^\p{L}\p{Nd}+#]', '')
}

# All directory values are encoded so they cannot be interpreted as HTML or script.
function ConvertTo-SafeHtml {
    param([string]$Text)
    return [System.Net.WebUtility]::HtmlEncode($Text)
}

function ConvertTo-Cell {
    param([string]$Text)
    if ([string]::IsNullOrWhiteSpace($Text)) { return '<td class="missing">(missing)</td>' }
    return '<td>{0}</td>' -f (ConvertTo-SafeHtml $Text)
}

#endregion

# --- 1. Check the output location before contacting the directory ---
$fullPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputPath)

if ($fullPath -notmatch '\.html?$') { throw "OutputPath must end in .html or .htm: $fullPath" }

# Network shares and mapped drives are refused so the export causes no network writes.
$root = [System.IO.Path]::GetPathRoot($fullPath)
if ($root -like '\\*' -or ([System.IO.DriveInfo]$root).DriveType -eq 'Network') {
    throw "OutputPath must be on a local drive: $fullPath"
}
$folder = [System.IO.Path]::GetDirectoryName($fullPath)
if (-not (Test-Path -LiteralPath $folder -PathType Container)) {
    throw "The output folder does not exist: $folder"
}
if ((Test-Path -LiteralPath $fullPath) -and -not $Force) {
    throw "The file already exists. Use -Force to overwrite it: $fullPath"
}

# --- 2. Load the Active Directory module ---
# Prevents the module creating its default AD: drive, which would contact the logon
# domain even when you are reporting on a different one.
$env:ADPS_LoadDefaultDrive = '0'
try { Import-Module ActiveDirectory }
catch { throw "Could not load the ActiveDirectory module. Check that RSAT is installed. $($_.Exception.Message)" }

# --- 3. Validate the scope ---
if (-not $Server) { $Server = Get-DnDomain $SearchBase }
if (-not $Server) { throw 'SearchBase must be a distinguished name that includes DC= parts.' }

# QUERY 1: reads the one object named by SearchBase, to confirm that it exists and
# is readable, and to obtain its canonical distinguished name.
Write-Verbose "Checking scope '$SearchBase' on '$Server'"
try { $scope = Get-ADObject -Identity $SearchBase -Server $Server }
catch { throw "Cannot read '$SearchBase' on '$Server'. Check the name, connectivity and permissions. $($_.Exception.Message)" }

if (@('domainDNS', 'organizationalUnit', 'container') -notcontains $scope.ObjectClass) {
    throw "SearchBase must be a domain, OU or container, not '$($scope.ObjectClass)'."
}
$scopeDN = $scope.DistinguishedName
$scopeDomain = Get-DnDomain $scopeDN

# --- 4. Read user accounts ---
# QUERY 2: user accounts at or below the scope.
#   sAMAccountType=805306368   normal user accounts (not computers or trust accounts)
#   userAccountControl bit 2   disabled; excluded unless -IncludeDisabled is used
# The domain controller evaluates both tests. Neither attribute is returned.
$filter = '(&(objectCategory=person)(objectClass=user)(sAMAccountType=805306368)'
if (-not $IncludeDisabled) { $filter += '(!(userAccountControl:1.2.840.113556.1.4.803:=2))' }
$filter += ')'

# Get-ADObject is used instead of Get-ADUser because Get-ADUser also returns SIDs,
# logon names and other default properties. Get-ADObject returns only
# distinguishedName, name, objectClass and objectGUID, plus the attributes below.
$attributes = 'displayName', 'title', 'department', 'mail', 'telephoneNumber', 'manager'

Write-Verbose 'Reading user accounts'
try {
    $users = @(Get-ADObject -LDAPFilter $filter -SearchBase $scopeDN -SearchScope Subtree `
            -Server $Server -Properties $attributes -ResultPageSize 500)
}
catch { throw "The directory query failed; no report was written. $($_.Exception.Message)" }

if ($users.Count -eq 0) {
    Write-Warning "No matching user accounts were found under '$scopeDN'. No report was written."
    return
}

# --- 5. Build lookups. Everything from here on uses results in memory; no more queries ---
$byDN = @{}
$titleSpellings = @{}   # normalized title -> exact spellings found

foreach ($user in $users) {
    $byDN[$user.DistinguishedName] = $user
    if (-not [string]::IsNullOrWhiteSpace($user.title)) {
        $key = Get-TitleKey $user.title
        if (-not $titleSpellings.ContainsKey($key)) {
            # New-Object gives a case-sensitive table, unlike @{}.
            $titleSpellings[$key] = New-Object System.Collections.Hashtable
        }
        $titleSpellings[$key][[string]$user.title] = $true
    }
}

# --- 6. Resolve reporting chains and flag data problems ---
$report = foreach ($user in $users) {
    $flags = @()
    $chain = @()

    $title = [string]$user.title
    if ([string]::IsNullOrWhiteSpace($title)) {
        $flags += 'Title missing: none recorded'
    }
    else {
        $key = Get-TitleKey $title
        if (@('', 'tbd', 'tba', 'na', 'none', 'unknown', 'title', 'test') -contains $key) {
            $flags += "Title placeholder: '$title'"
        }
        else {
            $others = @($titleSpellings[$key].PSBase.Keys | Where-Object { $_ -cne $title } | Sort-Object)
            if ($others.Count -gt 0) {
                $flags += "Title spelling varies: also entered as '$($others -join "', '")'"
            }
        }
    }

    # Follow manager links upward. $seen stops circular data from looping forever.
    $seen = @{}
    $seen[$user.DistinguishedName] = $true
    $current = $user

    while ($current.manager) {
        $nextDN = [string]$current.manager
        $isDirect = $current.DistinguishedName -eq $user.DistinguishedName

        if ($seen.ContainsKey($nextDN)) {
            $label = Get-PersonLabel $byDN[$nextDN]
            $chain += "[loop] $label"
            if ($isDirect -and $nextDN -eq $current.DistinguishedName) {
                $flags += 'Manager is self: the manager field points to this account'
            }
            else {
                $flags += "Reporting loop: the chain repeats at $label"
            }
            break
        }

        if (-not $byDN.ContainsKey($nextDN)) {
            # Managers that were not returned are NOT looked up. The name shown comes
            # from the manager value already retrieved.
            $inScope = ((Get-DnDomain $nextDN) -eq $scopeDomain) -and
                $nextDN.EndsWith(",$scopeDN", [System.StringComparison]::OrdinalIgnoreCase)
            if ($inScope) {
                $tag = '[not returned]'
                $reason = 'Manager not returned: not a user account, not readable, or disabled and excluded'
            }
            else {
                $tag = '[outside scope]'
                $reason = 'Manager outside scope: not looked up'
            }
            $label = "$tag $(Get-RdnValue $nextDN)"
            $chain += $label
            if ($isDirect) { $flags += $reason }
            else { $flags += "Chain incomplete: stops at $label" }
            break
        }

        $current = $byDN[$nextDN]
        $seen[$nextDN] = $true
        $chain += Get-PersonLabel $current
    }

    if ($chain.Count -eq 0) {
        $managerLabel = '(none recorded)'
        $flags += 'No manager: expected only at the top of the organization'
    }
    else {
        $managerLabel = $chain[0]
    }

    [PSCustomObject]@{
        Name       = Get-PersonLabel $user
        Title      = $title
        Department = [string]$user.department
        Email      = [string]$user.mail
        Phone      = [string]$user.telephoneNumber
        OU         = Get-OUPath $user.DistinguishedName
        Manager    = $managerLabel
        Chain      = $chain
        Flags      = $flags
    }
}
$report = @($report | Sort-Object Department, Name)

# --- 7. Write the HTML report (no scripts or external resources) ---
$rows = foreach ($p in $report) {
    $class = ''
    if (@($p.Flags).Count -gt 0) { $class = ' class="flagged"' }
    $chainHtml = (@($p.Chain) | ForEach-Object { ConvertTo-SafeHtml $_ }) -join ' &rarr; '
    $flagHtml = (@($p.Flags) | ForEach-Object { ConvertTo-SafeHtml $_ }) -join '<br>'
    $cells = @(
        ConvertTo-Cell $p.Name
        ConvertTo-Cell $p.Title
        ConvertTo-Cell $p.Department
        ConvertTo-Cell $p.Email
        ConvertTo-Cell $p.Phone
        ConvertTo-Cell $p.OU
        ConvertTo-Cell $p.Manager
        "<td>$chainHtml</td>"
        "<td>$flagHtml</td>"
    )
    "<tr$class>$($cells -join '')</tr>"
}

$flaggedCount = @($report | Where-Object { @($_.Flags).Count -gt 0 }).Count
$summary = $report |
    ForEach-Object { $_.Flags } |
    ForEach-Object { ($_ -split ':', 2)[0] } |
    Group-Object |
    Sort-Object Name |
    ForEach-Object { '<li>{0}: {1}</li>' -f (ConvertTo-SafeHtml $_.Name), $_.Count }

$disabledNote = 'excluded'
if ($IncludeDisabled) { $disabledNote = 'included' }

$html = @"
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<title>Organization directory report</title>
<style>
body { font-family: Segoe UI, Arial, sans-serif; margin: 24px; color: #222; background: #fff; }
table { border-collapse: collapse; width: 100%; font-size: 13px; }
th, td { border: 1px solid #bbb; padding: 6px 8px; text-align: left; vertical-align: top; }
th { background: #e9edf2; }
tr.flagged { background: #fff6d6; }
.missing { color: #a33; font-style: italic; }
</style>
</head>
<body>
<h1>Organization directory report</h1>
<p><strong>Internal use only.</strong><br>
Scope: $(ConvertTo-SafeHtml $scopeDN)<br>
Queried: $(ConvertTo-SafeHtml $Server)<br>
Generated: $(Get-Date -Format 'yyyy-MM-dd HH:mm zzz')<br>
Accounts: $($report.Count) (disabled accounts $disabledNote). Rows with flags: $flaggedCount</p>
<ul>
$($summary -join "`n")
</ul>
<table>
<thead><tr><th>Name</th><th>Title</th><th>Department</th><th>Email</th><th>Business phone</th><th>OU</th><th>Manager</th><th>Reporting chain (direct manager first)</th><th>Data flags</th></tr></thead>
<tbody>
$($rows -join "`n")
</tbody>
</table>
</body>
</html>
"@

try {
    [System.IO.File]::WriteAllText($fullPath, $html, (New-Object System.Text.UTF8Encoding($true)))
}
catch { throw "Could not write the report to '$fullPath'. $($_.Exception.Message)" }

Write-Output "Report written: $fullPath ($($report.Count) accounts, $flaggedCount with flags)"
