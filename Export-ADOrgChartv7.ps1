<#
.SYNOPSIS
    Creates a scrollable HTML org chart (flow chart), with a user table, from Active Directory (read-only).

.DESCRIPTION
    Fork of Export-ADOrgReport.ps1. It reads the same attributes from the same scope, with
    the same read-only behavior, but writes a flow chart. The report's user table is included
    on the same page as a drop-down section.

    Choosing the scope
      * -SearchBase names one domain or OU to chart.
      * -Auto finds the scope for you: it reads the domain name (the DC= parts) from the
        directory, lists the OUs directly under the domain root and charts all of them,
        with everything below each. It is meant for directories where there is no single
        root OU holding everything else. Use -ExcludeOU to leave out OUs you do not want.
      * -FullAuto is -Auto and -InferMissingManagers in one flag, and saves the chart in the
        current directory, so a complete run needs no other parameters.

    How the chart is laid out
      * The top of the chart holds people who have no manager in the results. The head of
        the organization (see -OrgHeadTitle) comes first, then the rest by title level.
      * Arrows run from each manager down to the people who report to them. A solid line
        means the manager is recorded in the directory. A dashed line, or a dashed box,
        means the manager was inferred (see -InferMissingManagers).
      * People with the same manager, the same title level and the same department are
        grouped in one framed box, labeled with the level and the department. Boxes are
        ordered by level, then by department. Title levels come from keywords in the
        title (see $TitleTiers below).
      * Every person is their own box. Click it to open a panel with the same details as the
        report's table columns: title, department, email, business phone, OU, manager,
        reporting chain and data flags.
      * The chart scrolls in both directions. Zoom buttons and a "Find a person" list help
        with large organizations. The block at the top (scope, key and instructions) folds
        away with the arrow beside the title, and the chart then fills the window. The chart
        has its own "Org chart" bar that folds the chart (and its zoom and find controls)
        away, which leaves room for the user table.

    The user table
      * The "User table" bar at the bottom of the page opens a table of the same people, with
        the columns of Export-ADOrgReport.ps1: name, title, department, email, business phone,
        OU, manager, reporting chain and data flags. Names in it open the same details panel.
      * A filter box narrows the rows to those containing every word you type, in any column,
        including the manager and the reporting chain (so a manager's name finds their team).
        An "Only people with data flags" button keeps just the rows that need attention, and a
        "Jump to a person" list (A to Z) scrolls the table straight to that person.
      * When the other sections are folded away, the table grows to fill the window.

    The output is one self-contained HTML file with no external resources. Its only script is
    a few lines that power the user table's text filter; everything else works without it.
    Open it in a current browser (Edge, Chrome or Firefox).

    The script does not modify the directory, change logging, elevate, or request
    credentials. It runs as the current user and sees only what that user can read.

.PARAMETER SearchBase
    Distinguished name of the domain or OU to chart. Child OUs are included. Required
    unless -Auto is used; the two cannot be combined.

.PARAMETER Auto
    Find the scope automatically instead of naming it:
      1. Read the domain's distinguished name (its domain components, for example
         DC=contoso,DC=com) from the directory.
      2. List the OUs directly under the domain root.
      3. Chart the people in all of those OUs, including nested OUs.
    The domain is the one you are logged on to, or the one that -Server belongs to.
    Accounts that sit directly in the domain root or in the default containers (CN=Users,
    CN=Builtin and so on) are not included, which keeps built-in administrator and service
    accounts out. If the domain has no OUs at all, the whole domain is searched instead and
    the chart says so. Every OU that was included is listed in the chart.

.PARAMETER ExcludeOU
    Only with -Auto or -FullAuto. Names (or distinguished names) of top-level OUs to leave out, for
    example 'Service Accounts', 'Admins'. A name that matches no OU is reported and ignored.

.PARAMETER FullAuto
    One flag for a complete automatic run. It means -Auto and -InferMissingManagers together
    and, unless you also give -OutputPath, saves the chart in the current directory as
    OrgChart-yyyyMMdd-HHmmss.html. It can be combined with -ExcludeOU, -IncludeDisabled,
    -Server, -OrgHeadTitle and -Force. Inferred managers are marked in the chart, with a
    notice, exactly as described under -InferMissingManagers.

.PARAMETER OutputPath
    Local path of the .html file to create. The folder must already exist. Optional with
    -FullAuto, required otherwise.

.PARAMETER Server
    Optional domain controller or domain DNS name. Defaults to the domain in SearchBase.
    With -Auto it chooses which domain to discover (default: the domain you are logged on to).

.PARAMETER IncludeDisabled
    Also include disabled accounts. By default only enabled accounts are returned.

.PARAMETER InferMissingManagers
    Opt-in. For an account with no manager recorded, suggest one:
      1. A person in the same OU whose title is more senior (see $TitleTiers below).
         If several people share the nearest seniority level, none is chosen here.
      2. Otherwise the head of the organization (see -OrgHeadTitle).
    A manager that IS recorded in the directory is never replaced. Inferred links are drawn
    with dashed lines and boxes, labeled in the details panel, and a notice is shown above
    the chart. Without this switch, people with no manager recorded simply sit at the top
    level, unconnected. Off by default.

.PARAMETER OrgHeadTitle
    Titles treated as the head of the organization. The head is placed first at the top of
    the chart and is the fallback manager when -InferMissingManagers is used. Case and
    punctuation are ignored. Exactly one account in scope must match, otherwise no head is
    applied. The head must be inside the scope you search.

.PARAMETER Force
    Overwrite an existing chart file.

.EXAMPLE
    .\Export-ADOrgChart.ps1 -SearchBase "OU=Staff,DC=contoso,DC=com" -OutputPath "C:\Reports\OrgChart.html"

.EXAMPLE
    .\Export-ADOrgChart.ps1 -FullAuto

.EXAMPLE
    .\Export-ADOrgChart.ps1 -FullAuto -ExcludeOU 'Service Accounts','Admins' -IncludeDisabled

.EXAMPLE
    .\Export-ADOrgChart.ps1 -Auto -OutputPath "C:\Reports\OrgChart.html"

.EXAMPLE
    .\Export-ADOrgChart.ps1 -Auto -ExcludeOU 'Service Accounts','Admins' -OutputPath .\OrgChart.html -InferMissingManagers -Verbose

.EXAMPLE
    .\Export-ADOrgChart.ps1 -SearchBase "OU=Staff,DC=contoso,DC=com" -OutputPath .\OrgChart.html -IncludeDisabled -InferMissingManagers -OrgHeadTitle 'Chief Executive Officer' -Force -Verbose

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

    With -SearchBase the script only talks to the domain you name. With -Auto it also
    contacts a domain controller of the domain you are logged on to (or of -Server) to read
    the domain name and list the top-level OUs. Check the OU list printed on the console and
    shown in the chart, and use -ExcludeOU for anything that should not be included.

    The chart contains employee contact data. Save it to an access-controlled folder.
#>

#Requires -Version 3.0

[CmdletBinding(DefaultParameterSetName = 'Manual')]
param(
    [Parameter(Mandatory = $true, ParameterSetName = 'Manual')]
    [ValidateNotNullOrEmpty()]
    [string]$SearchBase,

    [Parameter(Mandatory = $true, ParameterSetName = 'Auto')]
    [switch]$Auto,

    [Parameter(Mandatory = $true, ParameterSetName = 'FullAuto')]
    [switch]$FullAuto,

    [Parameter(ParameterSetName = 'Auto')]
    [Parameter(ParameterSetName = 'FullAuto')]
    [string[]]$ExcludeOU,

    [Parameter(Mandatory = $true, ParameterSetName = 'Manual')]
    [Parameter(Mandatory = $true, ParameterSetName = 'Auto')]
    [Parameter(ParameterSetName = 'FullAuto')]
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

# Problems found while building the chart. Each one is reported on the console and again in
# the chart itself, and the people involved are still drawn.
$problems = New-Object System.Collections.ArrayList
# Where the script is up to. It is added to any fatal error message to make the cause easy to find.
$script:Stage = 'starting up'

# -FullAuto is shorthand for -Auto plus -InferMissingManagers, with the chart saved in the
# current directory under a time-stamped name unless -OutputPath says otherwise.
if ($FullAuto) {
    $Auto = $true
    $InferMissingManagers = $true
    if (-not $OutputPath) {
        $here = Get-Location
        if ($here.Provider.Name -ne 'FileSystem') {
            throw '-FullAuto saves the chart in the current directory, but the current location is not a folder on disk. Change to a folder first, or give -OutputPath.'
        }
        $OutputPath = Join-Path -Path $here.ProviderPath -ChildPath ('OrgChart-{0}.html' -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
    }
    Write-Host ('FullAuto: automatic scope and inferred managers; saving to {0}' -f $OutputPath)
}

# Splits a distinguished name on unescaped commas only, so "CN=Doe\, Jane" stays whole.
$DnSeparator = '(?<=(?<!\\)(?:\\\\)*),'

# Seniority by title keyword, highest first. It decides which people count as having
# similar power (they are grouped in one box) and, with -InferMissingManagers, which
# same-OU person can be suggested as a manager. An inferred manager must outrank the
# person, which also prevents loops. Edit these patterns to match your titles.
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

function Get-TierLabel {
    param([int]$Tier)
    switch ($Tier) {
        4 { return 'Executive level' }
        3 { return 'Director level' }
        2 { return 'Manager level' }
        1 { return 'Supervisor level' }
        default { return 'Other roles' }
    }
}

# Frame label: title level, department and head count, for example "Manager level: Oncology (3)".
function Get-GroupLabel {
    param([int]$Tier, [string]$Department, [int]$Count)
    $dept = $Department
    if ([string]::IsNullOrWhiteSpace($dept)) { $dept = 'no department' }
    return '{0}: {1} ({2})' -f (Get-TierLabel $Tier), $dept, $Count
}

# True if a distinguished name is in the domain being charted and under one of the searched
# places. Used to tell a manager who is "outside scope" from one who was "not returned".
function Test-InScope {
    param([string]$Dn)
    if ((Get-DnDomain $Dn) -ne $scopeDomain) { return $false }
    foreach ($base in $scopeDNs) {
        if ($Dn.EndsWith(",$base", [System.StringComparison]::OrdinalIgnoreCase)) { return $true }
    }
    return $false
}

# Records one problem (shown on the console now, and in the chart at the end).
function Add-Problem {
    param([string]$Stage, [string]$Who, [string]$Message)
    [void]$problems.Add([PSCustomObject]@{ Stage = $Stage; Who = $Who; Message = $Message })
    Write-Warning ('{0}: {1} - {2}' -f $Stage, $Who, $Message)
}

# People who report to the person with this DN and have not been drawn yet. Always returns
# an array, empty when nobody reports to them. (A person with no reports has no entry in
# $childrenOf, and passing that missing entry straight into Where-Object would run the
# filter once on a null value.)
function Get-PendingKids {
    param([string]$Dn)
    $found = New-Object System.Collections.ArrayList
    if ($Dn -and $childrenOf.ContainsKey($Dn)) {
        foreach ($k in $childrenOf[$Dn]) {
            if ($k -and $k.DN -and -not $rendered.ContainsKey($k.DN)) { [void]$found.Add($k) }
        }
    }
    return $found.ToArray()
}

# Stand-in record for a person whose details could not be processed. They still appear in
# the chart, at the top level, with the reason shown as a data flag.
function New-ErrorRecord {
    param($User, [string]$Id, [string]$Message)
    $dn = [string]$User.DistinguishedName
    if (-not $Id) { $Id = 'e' + [Guid]::NewGuid().ToString('N') }
    return [PSCustomObject]@{
        Id             = $Id
        DN             = $dn
        Name           = ('[error] ' + (Get-RdnValue $dn))
        Title          = ''
        Department     = ''
        Email          = ''
        Phone          = ''
        OU             = (Get-OUPath $dn)
        Chain          = @()
        Flags          = @(New-Flag -Category 'Processing error' -Text $Message)
        Tier           = 0
        DeptKey        = ''
        ParentDN       = ''
        ParentInferred = $false
        IsHead         = $false
        HasChildren    = $false
        LoopRoot       = $false
    }
}

# A person reference. Id links to that person's details; Tag is a prefix such as [loop];
# Basis is set only when this step was inferred by the script, not read from the directory.
function New-ChainEntry {
    param([string]$Text, [string]$Id = '', [string]$Tag = '', [string]$Basis = '')
    return [PSCustomObject]@{ Text = $Text; Id = $Id; Tag = $Tag; Basis = $Basis }
}

# One line of text with optional people (links) shown after it.
function New-FlagLine {
    param([string]$Text, $People = @())
    return [PSCustomObject]@{ Text = $Text; People = @($People | Where-Object { $_ }) }
}

# A data flag: bold category, short text and optional people on the first line, then
# optional indented detail lines (each a New-FlagLine).
function New-Flag {
    param([string]$Category, [string]$Text = '', $People = @(), $Lines = @())
    return [PSCustomObject]@{
        Category = $Category
        Text     = $Text
        People   = @($People | Where-Object { $_ })
        Lines    = @($Lines | Where-Object { $_ })
    }
}

# All directory values are encoded so they cannot be interpreted as HTML or script.
function ConvertTo-SafeHtml {
    param([string]$Text)
    return [System.Net.WebUtility]::HtmlEncode($Text)
}

function ConvertTo-Field {
    param([string]$Text)
    if ([string]::IsNullOrWhiteSpace($Text)) { return '<span class="missing">(missing)</span>' }
    return ConvertTo-SafeHtml $Text
}

# A table cell for the user table; blank values are shown as (missing).
function ConvertTo-Cell {
    param([string]$Text)
    if ([string]::IsNullOrWhiteSpace($Text)) { return '<td class="missing">(missing)</td>' }
    return '<td>{0}</td>' -f (ConvertTo-SafeHtml $Text)
}

# Renders one person reference. People in the results become links that open their details.
function ConvertTo-ChainHtml {
    param($Entry, [switch]$OmitBasis)
    $text = ConvertTo-SafeHtml $Entry.Text
    if ($Entry.Id) { $text = '<a href="#d-{0}">{1}</a>' -f $Entry.Id, $text }
    if ($Entry.Tag) { $text = '{0} {1}' -f (ConvertTo-SafeHtml $Entry.Tag), $text }
    if ($Entry.Basis -and -not $OmitBasis) {
        $text += ' <span class="inferred">(inferred: {0})</span>' -f (ConvertTo-SafeHtml $Entry.Basis)
    }
    return $text
}

# Renders text followed by its people as comma-separated links.
function ConvertTo-LineHtml {
    param($Line)
    $html = ConvertTo-SafeHtml $Line.Text
    $people = @($Line.People)
    if ($people.Count -gt 0) {
        $html += ' ' + (($people | ForEach-Object { ConvertTo-ChainHtml $_ }) -join ', ')
    }
    return $html
}

function ConvertTo-FlagHtml {
    param($Flag)
    $class = 'flag'
    if ($Flag.Category -like 'Manager infer*') { $class = 'flag inf' }
    $main = ConvertTo-LineHtml (New-FlagLine -Text $Flag.Text -People $Flag.People)
    $html = '<div class="{0}"><strong>{1}</strong>: {2}' -f $class, (ConvertTo-SafeHtml $Flag.Category), $main
    foreach ($line in @($Flag.Lines)) {
        $html += '<div class="detail">' + (ConvertTo-LineHtml $line) + '</div>'
    }
    return $html + '</div>'
}

# The clickable box for one person in the chart. Clicking opens the details panel.
# -ShowDepartment adds the department as a third line. It is used for people who are not
# inside a labeled frame, because the frame label already names the department.
function New-NodeHtml {
    param($Person, [switch]$ShowDepartment)
    $class = 'node'
    $flagCount = @($Person.Flags).Count
    if ($flagCount -gt 0) { $class += ' flagged' }
    if ($Person.ParentInferred) { $class += ' infer' }
    if ($Person.IsHead) { $class += ' head' }
    if ($Person.LoopRoot) { $class += ' looproot' }

    if ([string]::IsNullOrWhiteSpace($Person.Title)) { $titleHtml = '<span class="tt none">(no title)</span>' }
    else { $titleHtml = '<span class="tt">{0}</span>' -f (ConvertTo-SafeHtml $Person.Title) }

    $deptHtml = ''
    if ($ShowDepartment -and -not [string]::IsNullOrWhiteSpace($Person.Department)) {
        $deptHtml = '<span class="dp">{0}</span>' -f (ConvertTo-SafeHtml $Person.Department)
    }

    $badge = ''
    if ($flagCount -gt 0) { $badge = '<span class="fl" title="{0} data flag(s)">!</span>' -f $flagCount }

    return '<a class="{0}" id="n-{1}" href="#d-{1}"><span class="nm">{2}</span>{3}{4}{5}</a>' -f `
        $class, $Person.Id, (ConvertTo-SafeHtml $Person.Name), $titleHtml, $deptHtml, $badge
}

# The list of everyone who reports to one person, as chart items.
function New-ChildListHtml {
    param($Kids)
    $allInferred = $true
    foreach ($k in @($Kids)) { if (-not $k.ParentInferred) { $allInferred = $false } }
    $class = ''
    if ($allInferred) { $class = ' class="inf"' }
    return '<ul{0}>{1}</ul>' -f $class, (ConvertTo-ItemsHtml $Kids)
}

# Turns a set of people who share a manager (or sit at the top) into chart items.
# People with the same title level and the same department are grouped in one frame, so
# each department's executives and managers stay together. People who have reports of
# their own are kept apart from those who do not, so each arrow still starts at the right
# person. Items are ordered by title level (highest first), then by department.
# Uses the script-level tables $childrenOf and $rendered.
function ConvertTo-ItemsHtml {
    param($People)

    $groups = @($People | Group-Object { '{0}|{1}|{2}|{3}' -f $_.Tier, ([int]$_.HasChildren), ([int]$_.IsHead), $_.DeptKey })
    $sortKeys = @(
        @{ Expression = { [int]$_.Group[0].IsHead }; Descending = $true },
        @{ Expression = { $_.Group[0].Tier }; Descending = $true },
        @{ Expression = { [int]$_.Group[0].HasChildren }; Descending = $true },
        @{ Expression = { if ($_.Group[0].DeptKey) { 0 } else { 1 } }; Descending = $false },
        @{ Expression = { $_.Group[0].Department }; Descending = $false },
        @{ Expression = { $_.Group[0].Name }; Descending = $false }
    )
    $ordered = @($groups | Sort-Object -Property $sortKeys)

    $items = foreach ($g in $ordered) {
        $members = @($g.Group | Sort-Object Name)
        $first = $members[0]
        $count = $members.Count
        $script:Stage = 'laying out the chart near "{0}"' -f $first.Name

        # The connector into this item is dashed only if every member's manager is inferred.
        $liClass = ''
        if (@($members | Where-Object { -not $_.ParentInferred }).Count -eq 0) { $liClass = ' class="inf"' }

        if ($count -eq 1) {
            # One person: a box, with their reports below.
            $rendered[$first.DN] = $true
            $inner = New-NodeHtml $first -ShowDepartment
            $kids = @(Get-PendingKids $first.DN)
            if ($kids.Count -gt 0) { $inner += (New-ChildListHtml $kids) }
            '<li{0}>{1}</li>' -f $liClass, $inner
        }
        elseif (-not $first.HasChildren) {
            # Several people with no reports: one frame, boxes wrapped into rows of at most
            # ten. The width is set exactly (180 px per box) so that the frame, and the
            # space the page reserves for it, always agree however many people it holds.
            $cols = [Math]::Min(10, [Math]::Min($count, [Math]::Max(4, [int][Math]::Ceiling([Math]::Sqrt($count * 2)))))
            $width = $cols * 180
            $boxes = @($members | ForEach-Object { $rendered[$_.DN] = $true; New-NodeHtml $_ }) -join ' '
            $label = Get-GroupLabel $first.Tier $first.Department $count
            '<li{0}><div class="frame"><div class="flabel">{1}</div><div class="members" style="width:{2}px">{3}</div></div></li>' -f `
                $liClass, (ConvertTo-SafeHtml $label), $width, $boxes
        }
        else {
            # Several people who each have reports: boxes in one frame, each with its own
            # reports hanging below it. A table keeps each subtree under its manager.
            foreach ($m in $members) { $rendered[$m.DN] = $true }
            $label = Get-GroupLabel $first.Tier $first.Department $count
            $labelRow = '<tr><td class="bgl" colspan="{0}">{1}</td></tr>' -f $count, (ConvertTo-SafeHtml $label)
            $boxCells = ''
            $subCells = ''
            foreach ($m in $members) {
                $boxCells += '<td class="bgm">' + (New-NodeHtml $m) + '</td>'
                $kids = @(Get-PendingKids $m.DN)
                $sub = ''
                if ($kids.Count -gt 0) { $sub = New-ChildListHtml $kids }
                $subCells += '<td class="bgs">' + $sub + '</td>'
            }
            '<li{0}><div class="bgwrap"><table class="bg">{1}<tr>{2}</tr><tr>{3}</tr></table></div></li>' -f `
                $liClass, $labelRow, $boxCells, $subCells
        }
    }
    return ($items -join '')
}

#endregion

# Last-resort handler. Anything not handled where it happens ends up here: the message says
# which stage failed and on which script line, and no partial file is written. Errors from
# the first four steps (output path, module, scope and query) already explain themselves
# and are passed on unchanged.
trap {
    if ($script:Stage -eq 'starting up') { throw $_ }
    $e = $_
    $where = ('' + $e.InvocationInfo.Line).Trim()
    throw ('The chart could not be built while {0}. {1} (script line {2}: {3}) No chart was written.' -f `
        $script:Stage, $e.Exception.Message, $e.InvocationInfo.ScriptLineNumber, $where)
}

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

# --- 3. Work out the scope ---
# $scopeDNs lists the places that will be searched: the one domain or OU named by
# -SearchBase, or, with -Auto, the OUs the script finds for itself.
$scopeDNs = @()
$scopeDomain = ''
$scopeLabel = ''
$autoInfo = $null

if ($Auto) {
    # AUTO QUERY 1: reads the root DSE of a domain controller. That is a small public
    # description of the server. It holds the distinguished name of the domain, whose DC=
    # parts are the domain components (for example DC=contoso,DC=com). Without -Server this
    # is the domain you are logged on to; with -Server it is the domain that server is in.
    Write-Verbose 'Auto: reading the domain name from the directory'
    $rootDseArgs = @{}
    if ($Server) { $rootDseArgs['Server'] = $Server }
    try { $rootDse = Get-ADRootDSE @rootDseArgs }
    catch { throw "Auto could not read the domain from the directory. Check connectivity, or name a domain controller with -Server. $($_.Exception.Message)" }

    $domainDN = [string]$rootDse.defaultNamingContext
    if (-not $domainDN) { throw 'Auto could not work out the domain: the directory returned no default naming context.' }
    $scopeDomain = Get-DnDomain $domainDN

    # Keep using the server that answered, so every later query sees the same data.
    $Server = [string]$rootDse.dnsHostName
    if (-not $Server) { $Server = $scopeDomain }

    # AUTO QUERY 2: the OUs directly under the domain root (one level only). Each one is then
    # searched together with everything below it, so nested OUs are covered without being
    # listed here. Get-ADObject returns just the name, DN, class and GUID of each OU.
    Write-Verbose "Auto: listing the top-level OUs under '$domainDN'"
    try {
        $topOUs = @(Get-ADObject -LDAPFilter '(objectClass=organizationalUnit)' -SearchBase $domainDN `
                -SearchScope OneLevel -Server $Server)
    }
    catch { throw "Auto could not list the OUs under '$domainDN' on '$Server'. $($_.Exception.Message)" }

    $keptOUs = @()
    $skippedOUs = @()
    foreach ($ou in ($topOUs | Sort-Object Name)) {
        $skip = $false
        foreach ($x in @($ExcludeOU)) {
            if ($x -and (($ou.Name -eq $x) -or ($ou.DistinguishedName -eq $x))) { $skip = $true }
        }
        if ($skip) { $skippedOUs += $ou } else { $keptOUs += $ou }
    }
    foreach ($x in @($ExcludeOU)) {
        $matched = $false
        foreach ($ou in $topOUs) {
            if (($ou.Name -eq $x) -or ($ou.DistinguishedName -eq $x)) { $matched = $true }
        }
        if ($x -and -not $matched) { Write-Warning "-ExcludeOU '$x' does not match any top-level OU, so it was ignored." }
    }

    $fallback = $false
    if ($keptOUs.Count -gt 0) {
        $scopeDNs = @($keptOUs | ForEach-Object { [string]$_.DistinguishedName })
    }
    elseif ($topOUs.Count -eq 0) {
        # No OUs at all: the users sit in the default containers, so search the whole domain.
        $fallback = $true
        $scopeDNs = @($domainDN)
        Write-Warning "Auto found no OUs under '$domainDN', so the whole domain will be searched. That includes default containers such as CN=Users."
    }
    else {
        throw 'Auto found OUs under the domain, but every one was excluded by -ExcludeOU. There is nothing to report on.'
    }

    $scopeLabel = 'Automatic: domain {0}' -f $scopeDomain
    $autoInfo = [PSCustomObject]@{
        DomainDN = $domainDN
        Domain   = $scopeDomain
        Server   = $Server
        Included = @($keptOUs | ForEach-Object { [string]$_.Name })
        Excluded = @($skippedOUs | ForEach-Object { [string]$_.Name })
        Fallback = $fallback
    }

    if ($fallback) { $foundText = 'no OUs found, searching the whole domain' }
    else { $foundText = '{0} top-level OU(s): {1}' -f $keptOUs.Count, ($autoInfo.Included -join ', ') }
    Write-Host ('Auto scope: domain {0}, server {1}; {2}' -f $scopeDomain, $Server, $foundText)
}
else {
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
    $scopeDNs = @([string]$scope.DistinguishedName)
    $scopeDomain = Get-DnDomain $scopeDNs[0]
    $scopeLabel = $scopeDNs[0]
}

# --- 4. Read user accounts ---
# QUERY 2: user accounts at or below each place in the scope (nested OUs are included).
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

$userList = New-Object System.Collections.ArrayList
$userSeen = @{}
$basesRead = 0
foreach ($base in $scopeDNs) {
    Write-Verbose "Reading user accounts under '$base'"
    try {
        $batch = @(Get-ADObject -LDAPFilter $filter -SearchBase $base -SearchScope Subtree `
                -Server $Server -Properties $attributes -ResultPageSize 500)
        $basesRead++
    }
    catch {
        # With a single place to search, a failure is fatal. With several (-Auto), one OU that
        # cannot be read is recorded and the others are still read, so the chart is not lost.
        if ($scopeDNs.Count -eq 1) { throw "The directory query failed; no chart was written. $($_.Exception.Message)" }
        Add-Problem -Stage 'Reading OU' -Who $base -Message ('this OU could not be read, so its people are missing from the chart. ' + $_.Exception.Message)
        continue
    }
    foreach ($u in $batch) {
        if ($u.DistinguishedName -and -not $userSeen.ContainsKey($u.DistinguishedName)) {
            $userSeen[$u.DistinguishedName] = $true
            [void]$userList.Add($u)
        }
    }
}
if ($basesRead -eq 0) { throw 'The directory query failed for every OU in the scope; no chart was written.' }
$users = @($userList)

if ($users.Count -eq 0) {
    Write-Warning "No matching user accounts were found in the scope ($scopeLabel). No chart was written. Disabled accounts are excluded unless -IncludeDisabled is used."
    return
}

$script:Stage = 'preparing the list of people'
# --- 5. Build lookups. Everything from here on uses results in memory; no more queries ---
$byDN = @{}
$idByDN = @{}           # anchor used by the chart's links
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

$script:Stage = 'looking for the head of the organization'
# --- 5b. Head of the organization ---
# Exactly one account in scope must match a listed title. The head is placed first in the
# chart, and is the fallback manager when -InferMissingManagers is used.
$head = $null
$headLine = $null    # explains why no head of organization was applied
$headKeys = @($OrgHeadTitle | ForEach-Object { Get-TitleKey $_ } | Where-Object { $_ })
$heads = @($users | Where-Object { $_.title -and ($headKeys -contains (Get-TitleKey $_.title)) })
if ($heads.Count -eq 1) {
    $head = $heads[0]
}
elseif ($heads.Count -gt 1) {
    $headPeople = @($heads |
            ForEach-Object { New-ChainEntry -Text (Get-PersonLabel $_) -Id $idByDN[$_.DistinguishedName] } |
            Sort-Object Text)
    $headLine = New-FlagLine -Text 'Head of organization: several accounts match a head title, so none chosen:' -People $headPeople
}
else {
    $headLine = New-FlagLine -Text 'Head of organization: no account in scope matches a head title'
}

$script:Stage = 'suggesting missing managers'
# --- 5c. Optional: suggest managers for accounts that have none recorded ---
$inferred = @{}      # person DN -> @{ Manager; Basis; Summary; Lines }
$inferFailed = @{}   # person DN -> detail lines explaining why no manager could be suggested

if ($InferMissingManagers) {
    Write-Verbose 'Inferring managers for accounts with none recorded'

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
        $dn = [string]$user.DistinguishedName
        try {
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
                        Basis   = 'same-OU match'
                        Summary = 'chosen as the nearest more senior title in the same OU'
                        Lines   = @()
                    }
                    continue
                }
                $tied = @($nearestPeople |
                        ForEach-Object { New-ChainEntry -Text (Get-PersonLabel $_) -Id $idByDN[$_.DistinguishedName] } |
                        Sort-Object Text)
                $ouLine = New-FlagLine -Text 'Same OU: several equally senior, so none chosen:' -People $tied
            }
            else {
                $ouLine = New-FlagLine -Text 'Same OU: no more senior title found'
            }

            if ($head) {
                $inferred[$dn] = @{
                    Manager = $head.DistinguishedName
                    Basis   = 'head-of-organization default'
                    Summary = 'defaulted to the head of the organization'
                    Lines   = @($ouLine)
                }
            }
            else {
                $inferFailed[$dn] = @($ouLine, $headLine)
            }
        }
        catch {
            Add-Problem -Stage 'Inferring manager' -Who $dn -Message $_.Exception.Message
        }
    }
}

# --- 6. Resolve reporting chains and flag data problems ---
$script:Stage = 'reading people and reporting chains'
$report = foreach ($user in $users) {
    try {
        $flags = @()
        $chain = @()
        $parentDN = ''           # who this person hangs under in the chart
        $parentInferred = $false

        $title = [string]$user.title
        if ([string]::IsNullOrWhiteSpace($title)) {
            $flags += New-Flag -Category 'Title missing' -Text 'none recorded'
        }
        else {
            $key = Get-TitleKey $title
            if (@('', 'tbd', 'tba', 'na', 'none', 'unknown', 'title', 'test') -contains $key) {
                $flags += New-Flag -Category 'Title placeholder' -Text "'$title'"
            }
            else {
                $others = @($titleSpellings[$key].PSBase.Keys | Where-Object { $_ -cne $title } | Sort-Object)
                if ($others.Count -gt 0) {
                    $flags += New-Flag -Category 'Title spelling varies' -Text "also entered as '$($others -join "', '")'"
                }
            }
        }

        if (-not $user.manager) {
            $flags += New-Flag -Category 'No manager' -Text 'none recorded (expected only at the top of the organization)'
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
                    $flags += New-Flag -Category 'Manager is self' -Text 'the manager field points to this account'
                }
                else {
                    $flags += New-Flag -Category 'Reporting loop' -Text 'the chain repeats at' `
                        -People (New-ChainEntry -Text $label -Id $idByDN[$nextDN])
                }
                break
            }

            if (-not $byDN.ContainsKey($nextDN)) {
                # Managers that were not returned are NOT looked up. The name shown comes
                # from the manager value already retrieved.
                $inScope = Test-InScope $nextDN
                if ($inScope) {
                    $tag = '[not returned]'
                    $category = 'Manager not returned'
                    $reason = 'not a user account, not readable, or disabled and excluded'
                }
                else {
                    $tag = '[outside scope]'
                    $category = 'Manager outside scope'
                    $reason = 'not looked up'
                }
                $name = Get-RdnValue $nextDN
                $chain += New-ChainEntry -Text $name -Tag $tag
                if ($isDirect) {
                    $flags += New-Flag -Category $category -Text $reason
                }
                else {
                    $flags += New-Flag -Category 'Chain incomplete' -Text "stops at $tag $name, the manager of" `
                        -People (New-ChainEntry -Text (Get-PersonLabel $current) -Id $idByDN[$current.DistinguishedName])
                }
                break
            }

            $current = $byDN[$nextDN]
            $seen[$nextDN] = $true
            $chain += New-ChainEntry -Text (Get-PersonLabel $current) -Id $idByDN[$nextDN] -Basis $basis
            if ($isDirect) {
                $parentDN = $nextDN
                $parentInferred = [bool]$basis
                if ($basis) {
                    $inf = $inferred[$user.DistinguishedName]
                    $flags += New-Flag -Category 'Manager inferred' -Text "none recorded in the directory; $($inf.Summary)" -Lines $inf.Lines
                }
            }
        }

        if (-not $user.manager -and $inferFailed.ContainsKey($user.DistinguishedName)) {
            $flags += New-Flag -Category 'Manager inference failed' -Text 'no manager could be suggested' `
                -Lines $inferFailed[$user.DistinguishedName]
        }

        [PSCustomObject]@{
            Id             = $idByDN[$user.DistinguishedName]
            DN             = $user.DistinguishedName
            Name           = Get-PersonLabel $user
            Title          = $title
            Department     = [string]$user.department
            Email          = [string]$user.mail
            Phone          = [string]$user.telephoneNumber
            OU             = Get-OUPath $user.DistinguishedName
            Chain          = $chain
            Flags          = $flags
            Tier           = (Get-TitleTier $title)
            DeptKey        = (Get-TitleKey ([string]$user.department))
            ParentDN       = $parentDN
            ParentInferred = $parentInferred
            IsHead         = [bool]($head -and ($user.DistinguishedName -eq $head.DistinguishedName))
            HasChildren    = $false
            LoopRoot       = $false
        }
    }
    catch {
        # A problem with one person (for example an unexpected attribute value) is
        # recorded, and that person is still drawn with the reason shown as a data flag.
        $who = [string]$user.DistinguishedName
        Add-Problem -Stage 'Reading person' -Who $who -Message ("$($_.Exception.Message) (script line $($_.InvocationInfo.ScriptLineNumber))")
        New-ErrorRecord -User $user -Id $idByDN[$who] -Message $_.Exception.Message
    }
}

# Safety check: keep only well-formed records, and say so if any were dropped.
$report = @($report | Where-Object { $_ -and $_.DN } | Sort-Object Name)
if ($report.Count -ne $users.Count) {
    Add-Problem -Stage 'Reading people' -Who 'all accounts' -Message ('{0} accounts were read but {1} usable records were built' -f $users.Count, $report.Count)
}

$script:Stage = 'laying out the chart'
# --- 7. Lay out the chart ---
$people = @{}        # DN -> person
$childrenOf = @{}    # manager DN -> the people who report to them
$rendered = @{}      # DN -> $true once a person has been drawn

foreach ($p in $report) { $people[$p.DN] = $p }
foreach ($p in $report) {
    if ($p.ParentDN) {
        if (-not $childrenOf.ContainsKey($p.ParentDN)) {
            $childrenOf[$p.ParentDN] = New-Object System.Collections.ArrayList
        }
        [void]$childrenOf[$p.ParentDN].Add($p)
    }
}
foreach ($p in $report) { $p.HasChildren = $childrenOf.ContainsKey($p.DN) }

# The top of the chart: everyone with no manager in the results.
$rootPeople = @($report | Where-Object { -not $_.ParentDN })
$topHtml = ConvertTo-ItemsHtml $rootPeople

# Anyone not drawn yet belongs to a reporting loop (A reports to B, B reports to A). Break
# each loop at one person so that nobody is left out, and show those charts separately.
$loopHtml = ''
foreach ($p in $report) {
    if ($rendered.ContainsKey($p.DN)) { continue }
    try {
        $cur = $p
        $walk = @{}
        while (-not $walk.ContainsKey($cur.DN)) {
            $walk[$cur.DN] = $true
            if (-not $cur.ParentDN -or -not $people.ContainsKey($cur.ParentDN)) {
                throw ('no manager in the results to follow from {0}' -f $cur.Name)
            }
            $cur = $people[$cur.ParentDN]
        }
        # $cur is now a member of the loop. Detach it from its manager and draw it as a root.
        $parent = $people[$cur.ParentDN]
        $remaining = New-Object System.Collections.ArrayList
        foreach ($s in $childrenOf[$parent.DN]) {
            if ($s.DN -ne $cur.DN) { [void]$remaining.Add($s) }
        }
        $childrenOf[$parent.DN] = $remaining
        $parent.HasChildren = ($remaining.Count -gt 0)
        $cur.ParentDN = ''
        $cur.ParentInferred = $false
        $cur.LoopRoot = $true
        $loopHtml += ConvertTo-ItemsHtml @($cur)
    }
    catch {
        # Do not lose the person: record the problem and draw them on their own.
        Add-Problem -Stage 'Placing person in chart' -Who $p.DN -Message $_.Exception.Message
        if (-not $rendered.ContainsKey($p.DN)) {
            $p.ParentDN = ''
            $p.ParentInferred = $false
            $p.LoopRoot = $true
            $loopHtml += ConvertTo-ItemsHtml @($p)
        }
    }
}

$script:Stage = 'building the details panels'
# --- 8. Build the details panels and the page ---
$panels = foreach ($p in $report) {
    try {
        $chainEntries = @($p.Chain)

        if ($chainEntries.Count -eq 0) {
            $managerHtml = '<span class="missing">(none recorded)</span>'
            $chainHtml = '<span class="missing">(none)</span>'
        }
        else {
            $managerHtml = ConvertTo-ChainHtml $chainEntries[0] -OmitBasis
            if ($chainEntries[0].Basis) {
                $managerHtml += '<br><span class="inferred">Inferred, not recorded in the directory: ' +
                    (ConvertTo-SafeHtml $chainEntries[0].Basis) + '.</span>'
            }
            $chainHtml = ($chainEntries | ForEach-Object { ConvertTo-ChainHtml $_ }) -join ' &rarr; '
        }

        if (@($p.Flags).Count -gt 0) {
            $flagHtml = (@($p.Flags) | ForEach-Object { ConvertTo-FlagHtml $_ }) -join ''
        }
        else {
            $flagHtml = '<span class="none">None</span>'
        }

        $fields = @(
            '<dt>Title</dt><dd>' + (ConvertTo-Field $p.Title) + '</dd>'
            '<dt>Department</dt><dd>' + (ConvertTo-Field $p.Department) + '</dd>'
            '<dt>Email</dt><dd>' + (ConvertTo-Field $p.Email) + '</dd>'
            '<dt>Business phone</dt><dd>' + (ConvertTo-Field $p.Phone) + '</dd>'
            '<dt>OU</dt><dd>' + (ConvertTo-Field $p.OU) + '</dd>'
            '<dt>Manager</dt><dd>' + $managerHtml + '</dd>'
            '<dt>Reporting chain</dt><dd>' + $chainHtml + '</dd>'
            '<dt>Data flags</dt><dd>' + $flagHtml + '</dd>'
        ) -join ''

        '<div class="drawer" id="d-' + $p.Id + '"><a class="close" href="#_">Close</a><h2>' +
            (ConvertTo-SafeHtml $p.Name) + '</h2><dl>' + $fields + '</dl>' +
            '<p class="actions"><a href="#n-' + $p.Id + '">Show in chart</a></p></div>'
    }
    catch {
        Add-Problem -Stage 'Building details panel' -Who $p.DN -Message $_.Exception.Message
        '<div class="drawer" id="d-' + $p.Id + '"><a class="close" href="#_">Close</a><h2>' +
            (ConvertTo-SafeHtml $p.Name) + '</h2><p>The details for this person could not be built: ' +
            (ConvertTo-SafeHtml $_.Exception.Message) + '</p></div>'
    }
}

$script:Stage = 'building the user table'
# The user table: the same people as the chart, one row each, sorted by department and then
# name (people with no department last). A row that cannot be built is replaced by a note.
$tableOrder = @(
    @{ Expression = { if ($_.Department) { 0 } else { 1 } }; Descending = $false },
    @{ Expression = { $_.Department }; Descending = $false },
    @{ Expression = { $_.Name }; Descending = $false }
)
$tableRows = foreach ($p in @($report | Sort-Object -Property $tableOrder)) {
    try {
        $class = ''
        if (@($p.Flags).Count -gt 0) { $class = ' class="flagged"' }

        $chainEntries = @($p.Chain)
        $chainHtml = ($chainEntries | ForEach-Object { ConvertTo-ChainHtml $_ }) -join ' &rarr; '
        $flagHtml = (@($p.Flags) | ForEach-Object { ConvertTo-FlagHtml $_ }) -join ''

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
            ('<td><a href="#d-{0}">{1}</a></td>' -f $p.Id, (ConvertTo-SafeHtml $p.Name))
            ConvertTo-Cell $p.Title
            ConvertTo-Cell $p.Department
            ConvertTo-Cell $p.Email
            ConvertTo-Cell $p.Phone
            ConvertTo-Cell $p.OU
            $managerCell
            "<td>$chainHtml</td>"
            ('<td class="flags">' + $flagHtml + '</td>')
        )
        '<tr id="r-' + $p.Id + '"' + $class + '>' + ($cells -join '') + '</tr>'
    }
    catch {
        Add-Problem -Stage 'Building table row' -Who $p.DN -Message $_.Exception.Message
        '<tr id="r-' + $p.Id + '" class="flagged"><td colspan="9">' + (ConvertTo-SafeHtml $p.Name) +
            ': this row could not be built (' + (ConvertTo-SafeHtml $_.Exception.Message) + ')</td></tr>'
    }
}
$tableFlagSummary = (@($report | ForEach-Object { $_.Flags } | Group-Object Category | Sort-Object Name |
            ForEach-Object { '{0}: {1}' -f (ConvertTo-SafeHtml $_.Name), $_.Count })) -join ' &nbsp;|&nbsp; '
if (-not $tableFlagSummary) { $tableFlagSummary = 'none' }

$script:Stage = 'assembling the page'
$finder = ($report | ForEach-Object { '<a href="#n-{0}">{1}</a>' -f $_.Id, (ConvertTo-SafeHtml $_.Name) }) -join ''
$tableFinder = ($report | ForEach-Object { '<a href="#r-{0}">{1}</a>' -f $_.Id, (ConvertTo-SafeHtml $_.Name) }) -join ''

$flaggedCount = @($report | Where-Object { @($_.Flags).Count -gt 0 }).Count
$disabledNote = 'excluded'
if ($IncludeDisabled) { $disabledNote = 'included' }

# One-line summary that stays visible when the header block is folded away.
$inferNote = ''
if ($InferMissingManagers) { $inferNote = ' | includes inferred managers (dashed)' }
$sumLine = (ConvertTo-SafeHtml ('{0} people | Scope: {1}' -f $report.Count, $scopeLabel)) + $inferNote

# Problems found while building (shown in the header block, and counted in the summary line).
$problemsHtml = ''
if ($problems.Count -gt 0) {
    $shown = @($problems | Select-Object -First 50)
    $problemItems = ($shown | ForEach-Object {
            '<li><strong>{0}</strong>: {1} &ndash; {2}</li>' -f (ConvertTo-SafeHtml $_.Stage), (ConvertTo-SafeHtml $_.Who), (ConvertTo-SafeHtml $_.Message)
        }) -join ''
    if ($problems.Count -gt $shown.Count) {
        $problemItems += '<li>and {0} more (see the warnings printed by the script)</li>' -f ($problems.Count - $shown.Count)
    }
    $problemsHtml = '<div class="notice problems"><strong>{0} problem(s) occurred while building this chart.</strong> The people involved are still shown. Details:<ul>{1}</ul></div>' -f $problems.Count, $problemItems
    $sumLine += ' | <span class="warnline">{0} build problem(s)</span>' -f $problems.Count
}

# What -Auto found (shown in the header block).
$autoHtml = ''
if ($autoInfo) {
    $included = @($autoInfo.Included)
    $shownOUs = @($included | Select-Object -First 40)
    $includedText = ($shownOUs | ForEach-Object { ConvertTo-SafeHtml $_ }) -join ', '
    if ($included.Count -gt $shownOUs.Count) { $includedText += ', and {0} more' -f ($included.Count - $shownOUs.Count) }
    if ($autoInfo.Fallback) {
        $autoDetail = 'No OUs were found under the domain root, so the whole domain was searched. That includes default containers such as CN=Users.'
    }
    else {
        $autoDetail = 'Top-level OUs included ({0}): {1}.' -f $included.Count, $includedText
        if (@($autoInfo.Excluded).Count -gt 0) {
            $autoDetail += ' Left out by -ExcludeOU ({0}): {1}.' -f @($autoInfo.Excluded).Count, ((@($autoInfo.Excluded) | ForEach-Object { ConvertTo-SafeHtml $_ }) -join ', ')
        }
        $autoDetail += ' Accounts in the default containers (such as CN=Users) are not included, and a manager who lives outside these OUs is shown as outside scope.'
    }
    $autoHtml = '<div class="notice plain"><strong>Scope found automatically (-Auto).</strong> Domain {0}, read from {1}. {2}</div>' -f (ConvertTo-SafeHtml $autoInfo.Domain), (ConvertTo-SafeHtml $autoInfo.Server), $autoDetail
}

# Legend entries that only apply when managers were inferred.
$legendInferred = ''
if ($InferMissingManagers) {
    $legendInferred = '<span><i class="ln dash"></i>Manager inferred, not recorded</span>' +
        '<span><i class="sw dashbox"></i>Dashed box: manager inferred</span>'
}

$notice = ''
if ($InferMissingManagers) {
    $sameOuCount = @($inferred.Values | Where-Object { $_.Basis -like 'same-OU*' }).Count
    $headCount = $inferred.Count - $sameOuCount
    if ($head) {
        $headEntry = New-ChainEntry -Text (Get-PersonLabel $head) -Id $idByDN[$head.DistinguishedName]
        $headHtml = 'Head of organization used: ' + (ConvertTo-ChainHtml $headEntry) + '.'
    }
    else {
        $headHtml = ConvertTo-LineHtml $headLine
    }
    $notice = @"
<div class="notice">
<strong>Notice: this chart was dynamically generated.</strong>
Where the directory has no manager recorded, this script suggested one: a person with a more senior title in the same OU, otherwise the head of the organization.
These links are <em>inferred</em>, not read from the directory. They are drawn with dashed lines and boxes, and the details panel says how each was chosen. Verify them before relying on them.
<br>$($inferred.Count) managers inferred ($sameOuCount from the same OU, $headCount defaulted to the head of the organization); $($inferFailed.Count) could not be inferred.
<br>$headHtml
</div>
"@
}

$rootNote = ''
if ($rootPeople.Count -gt 1) {
    $more = ''
    if (-not $InferMissingManagers) { $more = ' Add -InferMissingManagers to connect them.' }
    $rootNote = '<div class="notice plain">{0} people sit at the top level because their manager is not recorded or is not in these results.{1}</div>' -f $rootPeople.Count, $more
}

$loopSection = ''
if ($loopHtml) {
    $loopSection = '<p class="looplabel">Reporting loops: each chart below starts at the person where the loop was broken.</p><ul>' + $loopHtml + '</ul>'
}

$html = @"
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Organization chart</title>
<style>
html, body { margin: 0; padding: 0; }
body { font-family: Segoe UI, Arial, sans-serif; color: #1b2430; background: #fff; }
a { color: #0b57d0; }
.info > summary { cursor: pointer; padding: 10px 22px; font-size: 12.5px; color: #55606e; }
.info > summary .ttl { font-size: 19px; font-weight: bold; color: #1b2430; margin-right: 14px; }
.infobody { padding: 0 22px 12px; }
.meta { font-size: 12.5px; color: #55606e; line-height: 1.55; }
.legend { font-size: 12px; color: #3d4856; margin: 9px 0 0; }
.legend span { display: inline-block; margin: 0 18px 3px 0; }
.ln { display: inline-block; width: 26px; border-top: 2px solid #7f8b9b; vertical-align: middle; margin-right: 5px; }
.ln.dash { border-top-style: dashed; }
.sw { display: inline-block; width: 22px; height: 12px; border: 2px solid #b4c0d0; background: #eaeff6; border-radius: 4px; vertical-align: middle; margin-right: 5px; }
.sw.flagged { background: #fff6d6; border-color: #d4a017; }
.sw.dashbox { background: #fff; border: 2px dashed #8d9db3; }
.notice { border: 1px solid #c9a227; background: #fff8e1; padding: 9px 12px; margin: 10px 0 0; font-size: 12.5px; max-width: 980px; line-height: 1.5; }
.notice.plain { border-color: #c5ccd6; background: #f3f5f8; }
.notice.problems { border-color: #b3261e; background: #fdecea; }
.notice ul { margin: 6px 0 0 18px; padding: 0; }
.warnline { color: #b3261e; font-weight: bold; }
.zr { display: none; }
.toolbar { padding: 7px 22px; font-size: 13px; background: #f3f5f8; border-top: 1px solid #d5dae1; border-bottom: 1px solid #d5dae1; }
.toolbar label { display: inline-block; padding: 2px 10px; margin-right: 4px; border: 1px solid #b4bcc8; border-radius: 3px; background: #fff; cursor: pointer; }
#z100:checked ~ .toolbar label[for=z100], #z75:checked ~ .toolbar label[for=z75], #z50:checked ~ .toolbar label[for=z50], #z35:checked ~ .toolbar label[for=z35] { background: #1b2430; border-color: #1b2430; color: #fff; }
#z75:checked ~ .viewport .tree { zoom: 0.75; }
#z50:checked ~ .viewport .tree { zoom: 0.5; }
#z35:checked ~ .viewport .tree { zoom: 0.35; }
.finder { display: inline-block; position: relative; vertical-align: top; margin-left: 18px; }
.finder summary { cursor: pointer; font-weight: bold; }
.idx { position: absolute; top: 100%; left: 0; z-index: 30; width: 660px; max-width: 90vw; max-height: 320px; overflow: auto; margin-top: 6px; padding: 8px 14px; background: #fff; border: 1px solid #b4bcc8; box-shadow: 0 6px 18px rgba(0,0,0,0.2); -webkit-column-width: 200px; column-width: 200px; -webkit-column-gap: 16px; column-gap: 16px; font-weight: normal; }
.idx a { display: block; padding: 1px 0; }
.viewport { overflow: auto; height: 76vh; min-height: 420px; padding: 26px 22px 48px; background: #fafbfc; }
.tree { display: table; margin: 0 auto; }
.tree ul { list-style: none; margin: 0; padding: 22px 0 0; position: relative; white-space: nowrap; text-align: center; }
.tree li { display: inline-block; vertical-align: top; list-style: none; position: relative; padding: 22px 12px 0; text-align: center; white-space: normal; }
.tree > ul { padding-top: 0; }
.tree > ul + ul { margin-top: 36px; }
.tree > ul > li { padding-top: 0; margin: 0 14px; }
.tree li::before, .tree li::after { content: ''; position: absolute; top: 0; right: 50%; width: 50%; height: 22px; border-top: 2px solid #7f8b9b; }
.tree li::after { right: auto; left: 50%; border-left: 2px solid #7f8b9b; }
.tree li:only-child::before, .tree li:only-child::after { display: none; }
.tree li:only-child { padding-top: 0; }
.tree li:first-child::before, .tree li:last-child::after { border: 0 none; }
.tree li:last-child::before { border-right: 2px solid #7f8b9b; border-radius: 0 6px 0 0; }
.tree li:first-child::after { border-radius: 6px 0 0 0; }
.tree ul ul::before { content: ''; position: absolute; top: 0; left: 50%; width: 0; height: 22px; border-left: 2px solid #7f8b9b; }
.tree li.inf::before, .tree li.inf::after { border-top-style: dashed; }
.tree li.inf::after { border-left-style: dashed; }
.tree li.inf:last-child::before { border-right-style: dashed; }
.tree ul.inf::before { border-left-style: dashed; }
.tree > ul > li::before, .tree > ul > li::after { display: none; }
.tree li > .node, .tree li > .frame, .tree li > .bgwrap { position: relative; }
.tree li > .node::before, .tree li > .frame::before, .tree li > .bgwrap::before { content: ''; position: absolute; top: -10px; left: 50%; margin-left: -6px; width: 0; height: 0; border-left: 6px solid transparent; border-right: 6px solid transparent; border-top: 10px solid #7f8b9b; }
.tree > ul > li > .node::before, .tree > ul > li > .frame::before, .tree > ul > li > .bgwrap::before { display: none; }
.node { display: inline-block; position: relative; vertical-align: top; width: 172px; padding: 7px 9px 8px; font-size: 13px; border: 2px solid #9aabc2; border-radius: 6px; background: #fff; color: #1b2430; text-decoration: none; text-align: center; -webkit-box-sizing: border-box; -moz-box-sizing: border-box; box-sizing: border-box; }
.node:hover, .node:focus { border-color: #1b2430; background: #eef3fa; }
.node .nm { display: block; font-weight: bold; font-size: 13px; line-height: 1.25; word-wrap: break-word; }
.node .tt { display: block; font-size: 11.5px; color: #55606e; margin-top: 2px; line-height: 1.25; word-wrap: break-word; }
.node .tt.none { font-style: italic; color: #8a94a1; }
.node .dp { display: block; font-size: 11px; color: #2f5d8a; margin-top: 3px; line-height: 1.25; word-wrap: break-word; }
.node.flagged { border-color: #d4a017; background: #fffbea; }
.node.infer { border-style: dashed; }
.node.head { border-width: 3px; border-color: #1b2430; background: #e8eef7; }
.node.looproot { border-color: #b3261e; }
.node:target { outline: 3px solid #0b57d0; outline-offset: 2px; background: #d6e4fb; }
.fl { position: absolute; top: -9px; right: -9px; width: 18px; height: 18px; line-height: 18px; border-radius: 9px; background: #d4a017; color: #fff; font-size: 12px; font-weight: bold; text-align: center; }
.frame { display: inline-block; vertical-align: top; border: 2px solid #b4c0d0; border-radius: 8px; background: #eaeff6; padding: 6px 8px 8px; white-space: normal; }
.flabel { font-size: 12px; font-weight: bold; color: #3d4856; text-align: left; margin: 0 0 5px 2px; }
.members { font-size: 0; margin: 0 auto; text-align: center; }
.members .node { margin: 4px; }
.bgwrap { display: inline-block; vertical-align: top; white-space: normal; }
table.bg { border-collapse: separate; border-spacing: 0; }
td.bgl { background: #eaeff6; border: 2px solid #b4c0d0; border-bottom: 0; border-radius: 8px 8px 0 0; padding: 6px 10px 2px; font-size: 12px; font-weight: bold; color: #3d4856; text-align: left; }
td.bgm { background: #eaeff6; border-bottom: 2px solid #b4c0d0; padding: 4px 8px 8px; text-align: center; vertical-align: top; }
td.bgm:first-child { border-left: 2px solid #b4c0d0; border-bottom-left-radius: 8px; }
td.bgm:last-child { border-right: 2px solid #b4c0d0; border-bottom-right-radius: 8px; }
td.bgs { padding: 0; text-align: center; vertical-align: top; }
.looplabel { font-size: 12.5px; color: #55606e; text-align: center; margin: 40px 0 0; }
.drawer { display: none; position: fixed; top: 0; right: 0; bottom: 0; width: 430px; max-width: 94%; overflow: auto; padding: 18px 22px 30px; background: #fff; border-left: 3px solid #1b2430; box-shadow: -6px 0 18px rgba(0,0,0,0.22); z-index: 50; -webkit-box-sizing: border-box; -moz-box-sizing: border-box; box-sizing: border-box; }
.drawer:target { display: block; }
.drawer h2 { margin: 0 56px 0 0; font-size: 19px; line-height: 1.25; }
.drawer .close { position: absolute; top: 14px; right: 18px; font-size: 13px; }
.drawer dl { margin: 10px 0 0; }
.drawer dt { margin-top: 13px; font-size: 12px; font-weight: bold; color: #55606e; }
.drawer dd { margin: 2px 0 0; font-size: 13.5px; line-height: 1.5; word-wrap: break-word; }
.drawer .actions { margin: 18px 0 0; font-size: 13px; }
.missing, .none { color: #8a94a1; font-style: italic; }
.inferred { color: #7a4b00; font-style: italic; }
.flag { margin: 0 0 7px 0; }
.flag.inf strong { color: #7a4b00; }
.detail { margin: 2px 0 0 12px; font-size: 12.5px; color: #3d4856; }
.tablebar > summary, .chartbar > summary { cursor: pointer; padding: 8px 22px; font-size: 13px; font-weight: bold; background: #f3f5f8; border-top: 1px solid #d5dae1; }
.tablebar > summary .sumline, .chartbar > summary .sumline { font-weight: normal; margin-left: 12px; }
.chartbar ~ .toolbar { border-top: 0; }
.chartbar:not([open]) ~ .toolbar, .chartbar:not([open]) ~ .viewport { display: none; }
.tablebar:not([open]) ~ .tablepane { display: none; }
.tablewrap { overflow: auto; max-height: 38vh; padding: 0 22px 14px; }
.tsum { font-size: 12.5px; color: #3d4856; margin: 8px 0; }
table.utable { border-collapse: collapse; width: 100%; font-size: 13px; }
.utable th, .utable td { border: 1px solid #bbb; padding: 6px 8px; text-align: left; vertical-align: top; }
.utable th { background: #e9edf2; position: sticky; top: 0; z-index: 1; }
.utable tr.flagged { background: #fff6d6; }
.utable td.flags { min-width: 260px; }
.utable tbody tr { scroll-margin-top: 44px; }
.utable tr:target { outline: 2px solid #0b57d0; background: #d6e4fb; }
.tablecontrols { padding: 7px 22px; font-size: 13px; background: #fafbfc; border-top: 1px solid #d5dae1; border-bottom: 1px solid #d5dae1; }
.tablecontrols .finder { margin: 0 18px 0 0; }
.tablecontrols input[type=search] { width: 300px; max-width: 50vw; padding: 3px 7px; font-size: 13px; border: 1px solid #b4bcc8; border-radius: 3px; }
.tablecontrols button, .tbtn { padding: 2px 10px; font-family: inherit; font-size: 13px; color: #1b2430; border: 1px solid #b4bcc8; border-radius: 3px; background: #fff; cursor: pointer; }
.tbtn { display: inline-block; }
.tcount { margin: 0 14px 0 8px; color: #55606e; }
#tflagged:checked ~ .tablecontrols .tbtn { background: #1b2430; border-color: #1b2430; color: #fff; }
#tflagged:checked ~ .tablewrap tbody tr:not(.flagged) { display: none; }
.jsonly { display: none; }
.js .jsonly { display: inline-block; }
@supports (width: max-content) {
.tree { display: block; width: max-content; min-width: 100%; }
.tree li, .tree .frame, .tree .bgwrap { width: max-content; }
}
@supports (display: flex) {
.app { display: flex; flex-direction: column; height: 100vh; height: 100dvh; overflow: hidden; }
.top { flex: 0 1 auto; max-height: 40vh; overflow: auto; }
.viewport { flex: 3 1 0px; height: auto; min-height: 120px; }
.tablebar, .chartbar { flex: 0 0 auto; }
.tablepane { flex: 2 1 0px; display: flex; flex-direction: column; min-height: 0; }
.tablewrap { flex: 1 1 auto; min-height: 0; max-height: none; }
}
</style>
</head>
<body>
<div class="app">
<input type="radio" name="zoom" id="z100" class="zr" checked>
<input type="radio" name="zoom" id="z75" class="zr">
<input type="radio" name="zoom" id="z50" class="zr">
<input type="radio" name="zoom" id="z35" class="zr">
<div class="top">
<details class="info" open>
<summary><span class="ttl">Organization chart</span><span class="sumline">$sumLine</span></summary>
<div class="infobody">
<div class="meta">
Scope: $(ConvertTo-SafeHtml $scopeLabel)<br>
Queried: $(ConvertTo-SafeHtml $Server) &nbsp;|&nbsp; Generated: $(Get-Date -Format 'yyyy-MM-dd HH:mm zzz')<br>
People: $($report.Count) (disabled accounts $disabledNote) &nbsp;|&nbsp; With data flags: $flaggedCount &nbsp;|&nbsp; Internal use only
</div>
<p class="legend">
<span><i class="ln"></i>Manager recorded in the directory</span>
$legendInferred
<span><i class="sw"></i>Group: same manager, level and department</span>
<span><i class="sw flagged"></i>Yellow box with ! has data flags</span>
</p>
<p class="legend">Click a person to see their details. Names inside the details panel are links to other people. Use &ldquo;Find a person&rdquo; to locate someone in the chart and the zoom buttons to see more at once. Click the arrow beside the title to hide this block and give the chart more room. The &ldquo;Org chart&rdquo; and &ldquo;User table&rdquo; bars fold the chart and the table. The table lists the same people, with a filter box and a jump list.</p>
$autoHtml
$notice
$rootNote
$problemsHtml
</div>
</details>
</div>
<details class="chartbar" open>
<summary>Org chart<span class="sumline">$($report.Count) people. Click to show or hide the chart.</span></summary>
</details>
<div class="toolbar">Zoom: <label for="z100">100%</label><label for="z75">75%</label><label for="z50">50%</label><label for="z35">35%</label><details class="finder"><summary>Find a person (A to Z)</summary><div class="idx">$finder</div></details></div>
<div class="viewport">
<div class="tree">
<ul>$topHtml</ul>
$loopSection
</div>
</div>
<details class="tablebar">
<summary>User table<span class="sumline">$($report.Count) people. Click to show or hide the table.</span></summary>
</details>
<div class="tablepane">
<input type="checkbox" id="tflagged" class="zr">
<div class="tablecontrols">
<details class="finder"><summary>Jump to a person (A to Z)</summary><div class="idx">$tableFinder</div></details>
<label class="jsonly" for="tfilter">Filter:</label>
<input type="search" id="tfilter" class="jsonly" placeholder="Any text in a row" autocomplete="off" aria-label="Filter the user table">
<button type="button" id="tclear" class="jsonly">Clear</button>
<span id="tcount" class="jsonly tcount"></span>
<label class="tbtn" for="tflagged">Only people with data flags</label>
</div>
<div class="tablewrap">
<p class="tsum">Data flags by type: $tableFlagSummary</p>
<table class="utable">
<thead><tr><th>Name</th><th>Title</th><th>Department</th><th>Email</th><th>Business phone</th><th>OU</th><th>Manager</th><th>Reporting chain (direct manager first)</th><th>Data flags</th></tr></thead>
<tbody>
$($tableRows -join "`n")
</tbody>
</table>
</div>
</div>
</div>
$($panels -join "`n")
<script>
(function () {
  document.documentElement.className += ' js';
  var box = document.getElementById('tfilter');
  var only = document.getElementById('tflagged');
  var clear = document.getElementById('tclear');
  var note = document.getElementById('tcount');
  var rows = document.querySelectorAll('.utable tbody tr');
  if (!box || !note || !rows.length) { return; }

  var text = [];
  for (var i = 0; i < rows.length; i++) {
    text.push((rows[i].textContent || '').toLowerCase());
  }

  function apply() {
    var terms = box.value.toLowerCase().split(/\s+/);
    var flaggedOnly = only && only.checked;
    var shown = 0;
    for (var r = 0; r < rows.length; r++) {
      var ok = true;
      for (var t = 0; t < terms.length; t++) {
        if (terms[t] && text[r].indexOf(terms[t]) < 0) { ok = false; break; }
      }
      rows[r].style.display = ok ? '' : 'none';
      if (ok && (!flaggedOnly || (' ' + rows[r].className + ' ').indexOf(' flagged ') >= 0)) { shown++; }
    }
    note.textContent = shown + ' of ' + rows.length + ' shown';
  }

  // A jump to a person who is currently filtered out clears the filters first.
  function reveal() {
    var id = location.hash.replace('#', '');
    if (id.indexOf('r-') !== 0) { return; }
    var row = document.getElementById(id);
    if (row && row.offsetParent === null) {
      box.value = '';
      if (only) { only.checked = false; }
      apply();
      row.scrollIntoView();
    }
  }

  box.addEventListener('input', apply);
  if (only) { only.addEventListener('change', apply); }
  if (clear) { clear.addEventListener('click', function () { box.value = ''; apply(); box.focus(); }); }
  window.addEventListener('hashchange', reveal);
  apply();
})();
</script>
</body>
</html>
"@

$script:Stage = 'writing the file'
try {
    [System.IO.File]::WriteAllText($fullPath, $html, (New-Object System.Text.UTF8Encoding($true)))
}
catch { throw "Could not write the chart to '$fullPath'. $($_.Exception.Message)" }

if ($problems.Count -gt 0) {
    Write-Warning "Finished with $($problems.Count) problem(s). They are listed in the red notice at the top of the chart."
}
Write-Output "Chart written: $fullPath ($($report.Count) people, $flaggedCount with data flags, $($problems.Count) problem(s))"
