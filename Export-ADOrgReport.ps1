<#
.SYNOPSIS
    Creates an HTML report of roles and reporting lines from Active Directory (read-only).

.DESCRIPTION
    Reads user accounts from one domain or OU and writes a self-contained HTML table
    showing each person's title, department, email, business phone, OU, manager and
    reporting chain. Names in the Manager and Reporting chain columns are links that
    jump to that person's row. Missing or inconsistent manager/title data is flagged.

    By default nothing is guessed. With -InferMissingManagers the report suggests a
    manager for accounts that have none recorded. Those suggestions are clearly marked
    as inferred in the report and are never written to the directory.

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

.PARAMETER InferMissingManagers
    Opt-in. For an account with no manager recorded, suggest one:
      1. A person in the same OU whose title is more senior (see $TitleTiers below).
         If several people share the nearest seniority level, none is chosen here.
      2. Otherwise the head of the organization (see -OrgHeadTitle).
    A manager that IS recorded in the directory is never replaced. Inferred managers are
    labeled in the Manager and Reporting chain columns, and a notice is placed above the
    table. Off by default.

.PARAMETER OrgHeadTitle
    Titles treated as the head of the organization when -InferMissingManagers is used.
    Case and punctuation are ignored. Exactly one account in scope must match, otherwise
    no head is applied. The head must be inside the scope you search.

.PARAMETER Force
    Overwrite an existing report file.

.EXAMPLE
    .\Export-ADOrgReport.ps1 -SearchBase "OU=Staff,DC=contoso,DC=com" -OutputPath "C:\Reports\Org.html"

.EXAMPLE
    .\Export-ADOrgReport.ps1 -SearchBase "OU=Staff,DC=contoso,DC=com" -OutputPath .\Org.html -IncludeDisabled -InferMissingManagers -OrgHeadTitle 'Chief Executive Officer' -Force -Verbose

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

    [switch]$InferMissingManagers,

    [string[]]$OrgHeadTitle = @('Chief Executive Officer', 'CEO', 'President', 'President and CEO',
        'President & CEO', 'Managing Director', 'Executive Director'),

    [switch]$Force
)

$ErrorActionPreference = 'Stop'

# Splits a distinguished name on unescaped commas only, so "CN=Doe\, Jane" stays whole.
$DnSeparator = '(?<=(?<!\\)(?:\\\\)*),'

# Seniority by title keyword, highest first. Used ONLY with -InferMissingManagers.
# An inferred same-OU manager must outrank the person, which also prevents loops.
# Edit these patterns to match the titles used in your organization.
$TitleTiers = @(
    @{ Tier = 4; Pattern = '\b(chief|ceo|vice president|vp)\b|^president\b' }
    @{ Tier = 3; Pattern = '\b(director|head)\b' }
    @{ Tier = 2; Pattern = '\bmanager\b' }
    @{ Tier = 1; Pattern = '\bsupervisor\b' }
)
# Titles matching this are never treated as managers (for example "Assistant to the Director").
$TitleNotManager = '\b(assistant|intern)\b'

#region Helper functions (local text handling only; no directory queries)

function Get-DnDomain {
    param([string]$Dn)
    $labels = $Dn -split $DnSeparator |
        ForEach-Object { $_.Trim() } |
        Where-Object { $_ -like 'DC=*' } |
        ForEach-Object { $_.Substring(3) }
    return ($labels -join '.')
}

function Get-ParentDn {
    param([string]$Dn)
    $parts = @($Dn -split $DnSeparator)
    if ($parts.Count -lt 2) { return '' }
    return (($parts | Select-Object -Skip 1) -join ',')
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

# 0 = not a manager-level title; higher numbers are more senior.
function Get-TitleTier {
    param([string]$Title)
    if ([string]::IsNullOrWhiteSpace($Title)) { return 0 }
    if ($Title -match $TitleNotManager) { return 0 }
    foreach ($rule in $TitleTiers) {
        if ($Title -match $rule.Pattern) { return $rule.Tier }
    }
    return 0
}

# One step in a reporting chain. Id links to the person's row; Basis is set only when
# this step was inferred by the script rather than read from the directory.
function New-ChainEntry {
    param([string]$Text, [string]$Id = '', [string]$Tag = '', [string]$Basis = '')
    return [PSCustomObject]@{ Text = $Text; Id = $Id; Tag = $Tag; Basis = $Basis }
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

# Renders one chain step. People in the results become links to their row.
function ConvertTo-ChainHtml {
    param($Entry, [switch]$OmitBasis)
    $text = ConvertTo-SafeHtml $Entry.Text
    if ($Entry.Id) { $text = '<a href="#{0}">{1}</a>' -f $Entry.Id, $text }
    if ($Entry.Tag) { $text = '{0} {1}' -f (ConvertTo-SafeHtml $Entry.Tag), $text }
    if ($Entry.Basis -and -not $OmitBasis) {
        $text += ' <span class="inferred">(inferred: {0})</span>' -f (ConvertTo-SafeHtml $Entry.Basis)
    }
    return $text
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
# QUERY 2: user accounts at or below the scope (nested OUs are included).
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
    Write-Warning "No matching user accounts were found under '$scopeDN'. No report was written. Disabled accounts are excluded unless -IncludeDisabled is used."
    return
}

# --- 5. Build lookups. Everything from here on uses results in memory; no more queries ---
$byDN = @{}
$idByDN = @{}           # row anchor used by the report links
$titleSpellings = @{}   # normalized title -> exact spellings found
$index = 0

foreach ($user in $users) {
    $index++
    $byDN[$user.DistinguishedName] = $user
    $idByDN[$user.DistinguishedName] = "p$index"
    if (-not [string]::IsNullOrWhiteSpace($user.title)) {
        $key = Get-TitleKey $user.title
        if (-not $titleSpellings.ContainsKey($key)) {
            # New-Object gives a case-sensitive table, unlike @{}.
            $titleSpellings[$key] = New-Object System.Collections.Hashtable
        }
        $titleSpellings[$key][[string]$user.title] = $true
    }
}

# --- 5b. Optional: suggest managers for accounts that have none recorded ---
$inferred = @{}      # person DN -> @{ Manager = DN; Basis = text }
$inferFailed = @{}   # person DN -> reason no manager could be suggested
$head = $null
$headProblem = ''

if ($InferMissingManagers) {
    Write-Verbose 'Inferring managers for accounts with none recorded'

    # Head of organization: exactly one account in scope must match a listed title.
    $headKeys = @($OrgHeadTitle | ForEach-Object { Get-TitleKey $_ } | Where-Object { $_ })
    $heads = @($users | Where-Object { $_.title -and ($headKeys -contains (Get-TitleKey $_.title)) })
    if ($heads.Count -eq 1) {
        $head = $heads[0]
    }
    elseif ($heads.Count -gt 1) {
        $headProblem = 'more than one account matches a head-of-organization title (' +
            ((@($heads | ForEach-Object { Get-PersonLabel $_ }) | Sort-Object) -join ', ') + ')'
    }
    else {
        $headProblem = 'no account in scope matches a head-of-organization title'
    }

    # Group manager-level people by the OU that directly contains them.
    $tierByDN = @{}
    $candidatesByOU = @{}
    foreach ($user in $users) {
        $tier = Get-TitleTier $user.title
        $tierByDN[$user.DistinguishedName] = $tier
        if ($tier -gt 0) {
            $ouDn = Get-ParentDn $user.DistinguishedName
            if (-not $candidatesByOU.ContainsKey($ouDn)) { $candidatesByOU[$ouDn] = @() }
            $candidatesByOU[$ouDn] += $user
        }
    }

    foreach ($user in $users) {
        $dn = $user.DistinguishedName
        if ($user.manager) { continue }                                  # recorded managers are never replaced
        if ($head -and $dn -eq $head.DistinguishedName) { continue }     # the head has no manager

        $myTier = $tierByDN[$dn]
        $ouDn = Get-ParentDn $dn
        $above = @()
        if ($candidatesByOU.ContainsKey($ouDn)) {
            $above = @($candidatesByOU[$ouDn] | Where-Object { $tierByDN[$_.DistinguishedName] -gt $myTier })
        }

        if ($above.Count -gt 0) {
            $nearest = ($above | ForEach-Object { $tierByDN[$_.DistinguishedName] } | Measure-Object -Minimum).Minimum
            $nearestPeople = @($above | Where-Object { $tierByDN[$_.DistinguishedName] -eq $nearest })
            if ($nearestPeople.Count -eq 1) {
                $inferred[$dn] = @{
                    Manager = $nearestPeople[0].DistinguishedName
                    Basis   = 'more senior title in the same OU'
                }
                continue
            }
            $names = (@($nearestPeople | ForEach-Object { Get-PersonLabel $_ }) | Sort-Object) -join ', '
            $note = "several equally senior people in the same OU: $names"
        }
        else {
            $note = 'no more senior title found in the same OU'
        }

        if ($head) {
            $inferred[$dn] = @{
                Manager = $head.DistinguishedName
                Basis   = "defaulted to head of organization; $note"
            }
        }
        else {
            $inferFailed[$dn] = "$note; $headProblem"
        }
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

    while ($true) {
        $isDirect = $current.DistinguishedName -eq $user.DistinguishedName

        # The recorded manager is used when there is one; otherwise an inferred one, if any.
        $nextDN = [string]$current.manager
        $basis = ''
        if (-not $nextDN -and $inferred.ContainsKey($current.DistinguishedName)) {
            $nextDN = $inferred[$current.DistinguishedName].Manager
            $basis = $inferred[$current.DistinguishedName].Basis
        }
        if (-not $nextDN) { break }

        if ($seen.ContainsKey($nextDN)) {
            $label = Get-PersonLabel $byDN[$nextDN]
            $chain += New-ChainEntry -Text $label -Id $idByDN[$nextDN] -Tag '[loop]' -Basis $basis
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
            $name = Get-RdnValue $nextDN
            $chain += New-ChainEntry -Text $name -Tag $tag
            if ($isDirect) { $flags += $reason }
            else { $flags += "Chain incomplete: stops at $tag $name" }
            break
        }

        $current = $byDN[$nextDN]
        $seen[$nextDN] = $true
        $chain += New-ChainEntry -Text (Get-PersonLabel $current) -Id $idByDN[$nextDN] -Basis $basis
        if ($isDirect -and $basis) {
            $flags += "Manager inferred: none recorded in the directory; $basis"
        }
    }

    if (-not $user.manager) {
        $flags += 'No manager: none recorded (expected only at the top of the organization)'
        if ($inferFailed.ContainsKey($user.DistinguishedName)) {
            $flags += "Manager inference failed: $($inferFailed[$user.DistinguishedName])"
        }
    }

    [PSCustomObject]@{
        Id         = $idByDN[$user.DistinguishedName]
        Name       = Get-PersonLabel $user
        Title      = $title
        Department = [string]$user.department
        Email      = [string]$user.mail
        Phone      = [string]$user.telephoneNumber
        OU         = Get-OUPath $user.DistinguishedName
        Chain      = $chain
        Flags      = $flags
    }
}
$report = @($report | Sort-Object Department, Name)

# --- 7. Write the HTML report (no scripts or external resources) ---
$rows = foreach ($p in $report) {
    $class = ''
    if (@($p.Flags).Count -gt 0) { $class = ' class="flagged"' }

    $chainEntries = @($p.Chain)
    $chainHtml = ($chainEntries | ForEach-Object { ConvertTo-ChainHtml $_ }) -join ' &rarr; '
    $flagHtml = (@($p.Flags) | ForEach-Object { ConvertTo-SafeHtml $_ }) -join '<br>'

    # The Manager cell repeats the first chain step, with a disclaimer if it was inferred.
    if ($chainEntries.Count -eq 0) {
        $managerCell = '<td class="missing">(none recorded)</td>'
    }
    else {
        $managerCell = '<td>' + (ConvertTo-ChainHtml $chainEntries[0] -OmitBasis)
        if ($chainEntries[0].Basis) {
            $managerCell += '<br><span class="inferred">Inferred, not recorded in the directory: ' +
                (ConvertTo-SafeHtml $chainEntries[0].Basis) + '.</span>'
        }
        $managerCell += '</td>'
    }

    $cells = @(
        ConvertTo-Cell $p.Name
        ConvertTo-Cell $p.Title
        ConvertTo-Cell $p.Department
        ConvertTo-Cell $p.Email
        ConvertTo-Cell $p.Phone
        ConvertTo-Cell $p.OU
        $managerCell
        "<td>$chainHtml</td>"
        "<td>$flagHtml</td>"
    )
    '<tr id="' + $p.Id + '"' + $class + '>' + ($cells -join '') + '</tr>'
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

# Notice shown above the table when managers were inferred.
$notice = ''
if ($InferMissingManagers) {
    $sameOuCount = @($inferred.Values | Where-Object { $_.Basis -like 'more senior*' }).Count
    $headCount = $inferred.Count - $sameOuCount
    if ($head) { $headText = 'Head of organization used: ' + (Get-PersonLabel $head) + '.' }
    else { $headText = 'No head of organization was applied: ' + $headProblem + '.' }
    $notice = @"
<div class="notice">
<strong>Notice: this report was dynamically generated.</strong>
Where the directory has no manager recorded, this script suggested one: a person with a more senior title in the same OU, otherwise the head of the organization.
These managers are <em>inferred</em>, not read from the directory. They are marked "inferred" in the Manager and Reporting chain columns and should be verified before use.
<br>$($inferred.Count) managers inferred ($sameOuCount from the same OU, $headCount defaulted to the head of the organization); $($inferFailed.Count) could not be inferred.
$(ConvertTo-SafeHtml $headText)
</div>
"@
}

$html = @"
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<title>Organization directory report</title>
<style>
html { scroll-behavior: smooth; }
body { font-family: Segoe UI, Arial, sans-serif; margin: 24px; color: #222; background: #fff; }
table { border-collapse: collapse; width: 100%; font-size: 13px; }
th, td { border: 1px solid #bbb; padding: 6px 8px; text-align: left; vertical-align: top; }
th { background: #e9edf2; }
tr { scroll-margin-top: 16px; }
tr.flagged { background: #fff6d6; }
tr:target { background: #cfe0ff; outline: 2px solid #0b57d0; }
a { color: #0b57d0; }
.missing { color: #a33; font-style: italic; }
.inferred { color: #7a4b00; font-style: italic; }
.notice { border: 1px solid #c9a227; background: #fff8e1; padding: 10px 12px; margin: 12px 0; font-size: 13px; }
.hint { font-size: 13px; color: #555; }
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
<p class="hint">Click a name in the Manager or Reporting chain column to jump to that person's row. Use your browser's Back button to return.</p>
$notice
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
