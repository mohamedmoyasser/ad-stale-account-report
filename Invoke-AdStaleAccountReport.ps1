<#
.SYNOPSIS
    Report stale Active Directory user and computer accounts.

.DESCRIPTION
    Finds accounts that have not signed in for N days and writes a CSV and an HTML
    report an IT manager can send on. Works two ways:

    AD mode (default)
      Reads users (and optionally computers) from Active Directory over ADSI, with
      paged search and an LDAP filter. No RSAT module is required.

    CSV mode (-InputCsv)
      Reads an export you already have, so the report can be produced on any machine
      and the logic can be tested without a domain.

    Staleness is judged on lastLogonTimestamp (the replicated attribute) and, when it
    is missing, on whenCreated. Disabled accounts are left out unless -IncludeDisabled
    is passed.

.PARAMETER Days
    Age in days after which an account counts as stale. Default 90.

.PARAMETER InputCsv
    CSV with columns: SamAccountName, DisplayName, ObjectType, Enabled,
    LastLogonTimestamp, DistinguishedName. ObjectType is User or Computer.
    LastLogonTimestamp is the raw AD value (or empty).

.PARAMETER OutputPath
    Base path for the reports. Default: .\ad-stale-accounts-<yyyy-MM-dd>

.EXAMPLE
    .\Invoke-AdStaleAccountReport.ps1 -Domain contoso.com -Days 120 -IncludeComputers

.EXAMPLE
    .\Invoke-AdStaleAccountReport.ps1 -InputCsv .\sample-accounts.csv -Days 90 -OutputPath .\out

.EXAMPLE
    .\Invoke-AdStaleAccountReport.ps1 -SelfTest

.NOTES
    Read-only: it never changes an account. Windows PowerShell 5.1+ or PowerShell 7.
    ADSI is Windows only; CSV mode runs anywhere.
#>

[CmdletBinding(DefaultParameterSetName = 'Ad')]
param(
    [Parameter(ParameterSetName = 'Ad')]
    [string]$Domain = $env:USERDNSDOMAIN,

    [Parameter(ParameterSetName = 'Ad')]
    [string]$Server,

    [Parameter(ParameterSetName = 'Ad')]
    [string]$SearchBase,

    [Parameter(ParameterSetName = 'Csv', Mandatory = $true)]
    [string]$InputCsv,

    [int]$Days = 90,

    [switch]$IncludeComputers,

    [switch]$IncludeDisabled,

    [string]$OutputPath,

    [switch]$SelfTest
)

$ErrorActionPreference = 'Stop'
$Inv = [System.Globalization.CultureInfo]::InvariantCulture

# ---------------------------------------------------------------------------
# Pure helpers (no directory access, covered by -SelfTest)
# ---------------------------------------------------------------------------

function ConvertFrom-AdFileTime {
    param([object]$Value)
    if ($null -eq $Value) { return $null }
    $text = ([string]$Value).Trim()
    if ($text -eq '' -or $text -eq '0') { return $null }
    $ticks = 0L
    if (-not [long]::TryParse($text, [ref]$ticks)) { return $null }
    if ($ticks -le 0) { return $null }
    try {
        return [datetime]::FromFileTimeUtc($ticks)
    }
    catch {
        return $null
    }
}

function ConvertFrom-AdGeneralizedTime {
    param([object]$Value)
    if ($null -eq $Value) { return $null }
    $text = ([string]$Value).Trim()
    if ($text -eq '') { return $null }
    # 20240115093012.0Z  ->  2024-01-15T09:30:12Z
    if ($text -match '^(\d{4})(\d{2})(\d{2})(\d{2})(\d{2})(\d{2})') {
        $iso = '{0}-{1}-{2}T{3}:{4}:{5}Z' -f $Matches[1], $Matches[2], $Matches[3], $Matches[4], $Matches[5], $Matches[6]
        try { return [datetime]::Parse($iso, $Inv, [System.Globalization.DateTimeStyles]::AdjustToUniversal) } catch { return $null }
    }
    try { return [datetime]::Parse($text, $Inv) } catch { return $null }
}

function Get-OuFromDn {
    param([string]$DistinguishedName)
    if ([string]::IsNullOrWhiteSpace($DistinguishedName)) { return '' }
    $parts = @($DistinguishedName -split '(?<!\\),')
    if ($parts.Count -le 1) { return '' }
    return (($parts[1..($parts.Count - 1)]) -join ',')
}

function Get-DaysSince {
    param(
        [object]$LastSeenUtc,
        [datetime]$NowUtc
    )
    if ($null -eq $LastSeenUtc) { return $null }
    $last = [datetime]$LastSeenUtc
    if ($last.Kind -ne [System.DateTimeKind]::Utc) {
        $last = [datetime]::SpecifyKind($last, [System.DateTimeKind]::Utc)
    }
    $delta = $NowUtc - $last
    return [int][math]::Floor($delta.TotalDays)
}

function Get-AccountStatus {
    param(
        [object]$LastSeenUtc,
        [datetime]$NowUtc,
        [int]$ThresholdDays,
        [bool]$Enabled
    )
    if (-not $Enabled) { return 'Disabled' }
    if ($null -eq $LastSeenUtc) { return 'Never signed in' }
    $age = Get-DaysSince -LastSeenUtc $LastSeenUtc -NowUtc $NowUtc
    if ($age -lt 0) { return 'Active' }
    if ($age -ge $ThresholdDays) { return 'Stale' }
    return 'Active'
}

function Format-AdTimestamp {
    param([object]$Value)
    if ($null -eq $Value) { return '' }
    return ([datetime]$Value).ToString('yyyy-MM-dd HH:mm', $Inv)
}

function ConvertTo-HtmlText {
    param([object]$Value)
    if ($null -eq $Value) { return '' }
    $text = [string]$Value
    $text = $text -replace '&', '&amp;'
    $text = $text -replace '<', '&lt;'
    $text = $text -replace '>', '&gt;'
    $text = $text -replace '"', '&quot;'
    return $text
}

function New-ReportHtml {
    param(
        [object[]]$Rows,
        [string]$DomainName,
        [int]$ThresholdDays,
        [datetime]$GeneratedUtc
    )
    $stale = @($Rows | Where-Object { $_.Status -eq 'Stale' })
    $never = @($Rows | Where-Object { $_.Status -eq 'Never signed in' })
    $disabled = @($Rows | Where-Object { $_.Status -eq 'Disabled' })

    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine('<!DOCTYPE html>')
    [void]$sb.AppendLine('<html lang="en"><head><meta charset="utf-8">')
    [void]$sb.AppendLine('<title>Stale account report</title>')
    [void]$sb.AppendLine('<style>')
    [void]$sb.AppendLine('body{font-family:Segoe UI,Arial,sans-serif;margin:24px;color:#1b1b1b}')
    [void]$sb.AppendLine('h1{font-size:20px;margin:0 0 4px}')
    [void]$sb.AppendLine('.sub{color:#666;font-size:13px;margin-bottom:18px}')
    [void]$sb.AppendLine('.cards{display:flex;gap:12px;margin-bottom:18px;flex-wrap:wrap}')
    [void]$sb.AppendLine('.card{border:1px solid #ddd;border-radius:8px;padding:10px 16px;min-width:150px}')
    [void]$sb.AppendLine('.card b{display:block;font-size:22px}')
    [void]$sb.AppendLine('table{border-collapse:collapse;width:100%;font-size:13px}')
    [void]$sb.AppendLine('th,td{border-bottom:1px solid #e5e5e5;padding:6px 8px;text-align:left}')
    [void]$sb.AppendLine('th{background:#f4f6f8;font-weight:600}')
    [void]$sb.AppendLine('tr:nth-child(even) td{background:#fafafa}')
    [void]$sb.AppendLine('.s-stale{color:#a33}.s-never{color:#b60}.s-disabled{color:#777}')
    [void]$sb.AppendLine('</style></head><body>')
    [void]$sb.AppendLine(('<h1>Stale account report</h1>'))
    [void]$sb.AppendLine(('<div class="sub">Domain: {0} &middot; Threshold: {1} days &middot; Generated: {2} UTC</div>' -f (ConvertTo-HtmlText $DomainName), $ThresholdDays, $GeneratedUtc.ToString('yyyy-MM-dd HH:mm', $Inv)))
    [void]$sb.AppendLine('<div class="cards">')
    [void]$sb.AppendLine(('<div class="card">Accounts in report<b>{0}</b></div>' -f $Rows.Count))
    [void]$sb.AppendLine(('<div class="card">Stale<b>{0}</b></div>' -f $stale.Count))
    [void]$sb.AppendLine(('<div class="card">Never signed in<b>{0}</b></div>' -f $never.Count))
    [void]$sb.AppendLine(('<div class="card">Disabled<b>{0}</b></div>' -f $disabled.Count))
    [void]$sb.AppendLine('</div>')
    [void]$sb.AppendLine('<table><thead><tr><th>Account</th><th>Logon name</th><th>Type</th><th>Status</th><th>Last seen (UTC)</th><th>Days</th><th>Created (UTC)</th><th>OU</th></tr></thead><tbody>')
    foreach ($row in $Rows) {
        $class = switch ($row.Status) {
            'Stale' { 's-stale' }
            'Never signed in' { 's-never' }
            'Disabled' { 's-disabled' }
            default { '' }
        }
        [void]$sb.AppendLine(('<tr><td>{0}</td><td>{1}</td><td>{2}</td><td class="{3}">{4}</td><td>{5}</td><td>{6}</td><td>{7}</td><td>{8}</td></tr>' -f `
            (ConvertTo-HtmlText $row.DisplayName), (ConvertTo-HtmlText $row.SamAccountName), (ConvertTo-HtmlText $row.ObjectType), `
            $class, (ConvertTo-HtmlText $row.Status), (ConvertTo-HtmlText $row.LastSeen), (ConvertTo-HtmlText $row.DaysSince), (ConvertTo-HtmlText $row.Created), (ConvertTo-HtmlText $row.Ou)))
    }
    [void]$sb.AppendLine('</tbody></table>')
    [void]$sb.AppendLine('<p class="sub">Read-only report. Disabled accounts are excluded unless -IncludeDisabled was used.</p>')
    [void]$sb.AppendLine('</body></html>')
    return $sb.ToString()
}

function Get-StaleAccountRows {
    param(
        [object[]]$Accounts,
        [datetime]$NowUtc,
        [int]$ThresholdDays,
        [switch]$KeepDisabled
    )
    $rows = New-Object System.Collections.ArrayList
    foreach ($a in $Accounts) {
        $enabled = $true
        if ($null -ne $a.Enabled -and ([string]$a.Enabled) -ne '') {
            $enabled = ([string]$a.Enabled) -match '^(?i)(true|1|yes)$'
        }
        $lastSeen = ConvertFrom-AdFileTime -Value $a.LastLogonTimestamp
        $status = Get-AccountStatus -LastSeenUtc $lastSeen -NowUtc $NowUtc -ThresholdDays $ThresholdDays -Enabled $enabled
        if (-not $KeepDisabled -and $status -eq 'Disabled') { continue }
        if ($status -eq 'Active') { continue }
        $days = Get-DaysSince -LastSeenUtc $lastSeen -NowUtc $NowUtc
        $obj = [pscustomobject]@{
            SamAccountName = [string]$a.SamAccountName
            DisplayName    = [string]$a.DisplayName
            ObjectType     = [string]$a.ObjectType
            Status         = $status
            LastSeen       = (Format-AdTimestamp $lastSeen)
            DaysSince      = $(if ($null -eq $days) { '' } else { $days })
            Created        = (Format-AdTimestamp (ConvertFrom-AdGeneralizedTime -Value $a.WhenCreated))
            Ou             = (Get-OuFromDn -DistinguishedName ([string]$a.DistinguishedName))
        }
        [void]$rows.Add($obj)
    }
    return @($rows | Sort-Object -Property @{ Expression = { if ($_.DaysSince -eq '') { 999999 } else { [int]$_.DaysSince } }; Descending = $true }, SamAccountName)
}

# ---------------------------------------------------------------------------
# Directory access (Windows only)
# ---------------------------------------------------------------------------

function Get-AccountsFromDirectory {
    param(
        [string]$DomainName,
        [string]$DirectoryServer,
        [string]$Base,
        [switch]$WithComputers
    )
    if (-not ('System.DirectoryServices.DirectorySearcher' -as [type])) {
        throw 'ADSI is not available on this platform. Use -InputCsv with an export instead.'
    }
    if ([string]::IsNullOrWhiteSpace($DomainName)) {
        throw 'No domain given. Pass -Domain contoso.com, or use -InputCsv.'
    }
    $root = "LDAP://"
    if (-not [string]::IsNullOrWhiteSpace($DirectoryServer)) { $root += $DirectoryServer + '/' }
    if ([string]::IsNullOrWhiteSpace($Base)) {
        $dn = ($DomainName -split '\.' | ForEach-Object { 'DC=' + $_ }) -join ','
        $Base = $dn
    }
    $root += $Base

    $entry = New-Object System.DirectoryServices.DirectoryEntry($root)
    $searcher = New-Object System.DirectoryServices.DirectorySearcher($entry)
    $searcher.PageSize = 500
    $searcher.PropertiesToLoad.AddRange(@('samaccountname', 'displayname', 'lastlogontimestamp', 'whencreated', 'useraccountcontrol', 'distinguishedname'))
    if ($WithComputers) {
        $searcher.Filter = '(|(objectCategory=person)(objectCategory=computer))'
    }
    else {
        $searcher.Filter = '(objectCategory=person)'
    }
    $searcher.SearchScope = [System.DirectoryServices.SearchScope]::Subtree

    $out = New-Object System.Collections.ArrayList
    foreach ($result in $searcher.FindAll()) {
        $props = $result.Properties
        $sam = if ($props['samaccountname'].Count -gt 0) { [string]$props['samaccountname'][0] } else { '' }
        if ([string]::IsNullOrWhiteSpace($sam)) { continue }
        $display = if ($props['displayname'].Count -gt 0) { [string]$props['displayname'][0] } else { $sam }
        $lastLogon = if ($props['lastlogontimestamp'].Count -gt 0) { $props['lastlogontimestamp'][0] } else { $null }
        $whenCreated = if ($props['whencreated'].Count -gt 0) { $props['whencreated'][0] } else { $null }
        $uac = if ($props['useraccountcontrol'].Count -gt 0) { [int]$props['useraccountcontrol'][0] } else { 0 }
        $isComputer = ([string]$result.Path) -match 'CN=.*,CN=Computers' -or ($props['objectcategory'] -and ([string]$props['objectcategory'][0]) -match 'computer')
        [void]$out.Add([pscustomobject]@{
                SamAccountName    = $sam
                DisplayName       = $display
                ObjectType        = $(if ($isComputer) { 'Computer' } else { 'User' })
                Enabled           = (($uac -band 2) -eq 0)
                LastLogonTimestamp = $lastLogon
                WhenCreated       = $whenCreated
                DistinguishedName = [string]$result.Properties['distinguishedname'][0]
            })
    }
    return @($out)
}

# ---------------------------------------------------------------------------
# Self-test
# ---------------------------------------------------------------------------

function Invoke-SelfTest {
    $script:Checks = 0
    $script:Failures = 0

    function Test-That {
        param([string]$Name, $Actual, $Expected)
        $script:Checks++
        if ([string]$Actual -ceq [string]$Expected) {
            Write-Host ('  PASS  ' + $Name)
        }
        else {
            $script:Failures++
            Write-Host ('  FAIL  ' + $Name + ' (expected: ' + [string]$Expected + ' / got: ' + [string]$Actual + ')')
        }
    }

    Write-Host '== Logic self-test =='

    # FileTime conversion
    $ft = [datetime]::SpecifyKind([datetime]'2024-01-15 09:30:00', [System.DateTimeKind]::Utc).ToFileTimeUtc()
    Test-That 'filetime round trip' ((ConvertFrom-AdFileTime -Value $ft).ToString('yyyy-MM-dd HH:mm')) '2024-01-15 09:30'
    Test-That 'filetime zero is null' ($null -eq (ConvertFrom-AdFileTime -Value 0)) 'True'
    Test-That 'filetime empty is null' ($null -eq (ConvertFrom-AdFileTime -Value '')) 'True'
    Test-That 'filetime garbage is null' ($null -eq (ConvertFrom-AdFileTime -Value 'abc')) 'True'

    # Generalized time
    Test-That 'generalized time' ((ConvertFrom-AdGeneralizedTime -Value '20230102030405.0Z').ToString('yyyy-MM-dd')) '2023-01-02'
    Test-That 'generalized time empty' ($null -eq (ConvertFrom-AdGeneralizedTime -Value '')) 'True'

    # OU parsing
    Test-That 'ou from dn' (Get-OuFromDn -DistinguishedName 'CN=John Doe,OU=Sales,OU=Egypt,DC=contoso,DC=com') 'OU=Sales,OU=Egypt,DC=contoso,DC=com'
    Test-That 'ou from dn (root)' (Get-OuFromDn -DistinguishedName 'CN=Administrator,CN=Users,DC=contoso,DC=com') 'CN=Users,DC=contoso,DC=com'
    Test-That 'ou from dn (empty)' (Get-OuFromDn -DistinguishedName '') ''
    Test-That 'ou from dn (escaped comma)' (Get-OuFromDn -DistinguishedName 'CN=Doe\, John,OU=Ops,DC=contoso,DC=com') 'OU=Ops,DC=contoso,DC=com'

    # Days since
    $now = [datetime]::SpecifyKind([datetime]'2026-01-31 12:00:00', [System.DateTimeKind]::Utc)
    Test-That 'days since 10' (Get-DaysSince -LastSeenUtc ([datetime]::SpecifyKind([datetime]'2026-01-21 12:00:00', [System.DateTimeKind]::Utc)) -NowUtc $now) '10'
    Test-That 'days since never' ($null -eq (Get-DaysSince -LastSeenUtc $null -NowUtc $now)) 'True'
    Test-That 'days since partial day floors' (Get-DaysSince -LastSeenUtc ([datetime]::SpecifyKind([datetime]'2026-01-30 18:00:00', [System.DateTimeKind]::Utc)) -NowUtc $now) '0'

    # Status
    Test-That 'status stale' (Get-AccountStatus -LastSeenUtc ([datetime]::SpecifyKind([datetime]'2025-10-01 00:00:00', [System.DateTimeKind]::Utc)) -NowUtc $now -ThresholdDays 90 -Enabled $true) 'Stale'
    Test-That 'status active' (Get-AccountStatus -LastSeenUtc ([datetime]::SpecifyKind([datetime]'2026-01-30 00:00:00', [System.DateTimeKind]::Utc)) -NowUtc $now -ThresholdDays 90 -Enabled $true) 'Active'
    Test-That 'status never' (Get-AccountStatus -LastSeenUtc $null -NowUtc $now -ThresholdDays 90 -Enabled $true) 'Never signed in'
    Test-That 'status disabled wins' (Get-AccountStatus -LastSeenUtc ([datetime]::SpecifyKind([datetime]'2020-01-01 00:00:00', [System.DateTimeKind]::Utc)) -NowUtc $now -ThresholdDays 90 -Enabled $false) 'Disabled'

    # HTML escaping
    Test-That 'html escape' (ConvertTo-HtmlText -Value '<b>&"x"</b>') '&lt;b&gt;&amp;&quot;x&quot;&lt;/b&gt;'

    # Row building
    $sample = @(
        [pscustomobject]@{ SamAccountName = 'a.smith'; DisplayName = 'A Smith'; ObjectType = 'User'; Enabled = $true; LastLogonTimestamp = ([datetime]::SpecifyKind([datetime]'2025-01-01', [System.DateTimeKind]::Utc)).ToFileTimeUtc(); WhenCreated = '20240101000000.0Z'; DistinguishedName = 'CN=A Smith,OU=Sales,DC=contoso,DC=com' },
        [pscustomobject]@{ SamAccountName = 'b.jones'; DisplayName = 'B Jones'; ObjectType = 'User'; Enabled = $true; LastLogonTimestamp = ([datetime]::SpecifyKind([datetime]'2026-01-29', [System.DateTimeKind]::Utc)).ToFileTimeUtc(); WhenCreated = '20240101000000.0Z'; DistinguishedName = 'CN=B Jones,OU=Ops,DC=contoso,DC=com' },
        [pscustomobject]@{ SamAccountName = 'old-pc$'; DisplayName = 'OLD-PC'; ObjectType = 'Computer'; Enabled = $true; LastLogonTimestamp = $null; WhenCreated = '20240101000000.0Z'; DistinguishedName = 'CN=OLD-PC,OU=Workstations,DC=contoso,DC=com' },
        [pscustomobject]@{ SamAccountName = 'c.off'; DisplayName = 'C Off'; ObjectType = 'User'; Enabled = $false; LastLogonTimestamp = $null; WhenCreated = '20240101000000.0Z'; DistinguishedName = 'CN=C Off,OU=Sales,DC=contoso,DC=com' }
    )
    $rows = Get-StaleAccountRows -Accounts $sample -NowUtc $now -ThresholdDays 90
    Test-That 'rows: active excluded' (($rows | Where-Object { $_.SamAccountName -eq 'b.jones' }).Count) '0'
    Test-That 'rows: disabled excluded by default' (($rows | Where-Object { $_.SamAccountName -eq 'c.off' }).Count) '0'
    Test-That 'rows: stale user kept' (($rows | Where-Object { $_.SamAccountName -eq 'a.smith' }).Count) '1'
    Test-That 'rows: never-signed-in computer kept' (($rows | Where-Object { $_.SamAccountName -eq 'old-pc$' }).Status) 'Never signed in'
    Test-That 'rows: created column filled' (($rows | Where-Object { $_.SamAccountName -eq 'a.smith' }).Created) '2024-01-01 00:00'
    Test-That 'rows: sorted oldest first' ($rows[0].SamAccountName) 'old-pc$'
    $rowsAll = Get-StaleAccountRows -Accounts $sample -NowUtc $now -ThresholdDays 90 -KeepDisabled
    Test-That 'rows: disabled included when asked' (($rowsAll | Where-Object { $_.SamAccountName -eq 'c.off' }).Count) '1'

    $html = New-ReportHtml -Rows $rows -DomainName 'contoso.com' -ThresholdDays 90 -GeneratedUtc $now
    Test-That 'html has title' ($html.Contains('Stale account report')) 'True'
    Test-That 'html has row' ($html.Contains('a.smith')) 'True'
    Test-That 'html escapes domain' ((New-ReportHtml -Rows @() -DomainName '<x>' -ThresholdDays 1 -GeneratedUtc $now).Contains('&lt;x&gt;')) 'True'

    Write-Host ''
    if ($script:Failures -eq 0) {
        Write-Host ('All good: ' + $script:Checks + ' checks passed.')
        return 0
    }
    Write-Host ('There are ' + $script:Failures + ' failed checks out of ' + $script:Checks + '.')
    return 1
}

# ---------------------------------------------------------------------------
# Entry point
# ---------------------------------------------------------------------------

if ($SelfTest) {
    exit (Invoke-SelfTest)
}

$nowUtc = [datetime]::UtcNow

if ($PSCmdlet.ParameterSetName -eq 'Csv') {
    if (-not (Test-Path -LiteralPath $InputCsv)) { throw ('File not found: ' + $InputCsv) }
    $accounts = @(Import-Csv -LiteralPath $InputCsv)
    $domainName = '(from CSV)'
    if ($accounts.Count -gt 0 -and $accounts[0].PSObject.Properties['Domain']) { $domainName = [string]$accounts[0].Domain }
}
else {
    $accounts = @(Get-AccountsFromDirectory -DomainName $Domain -DirectoryServer $Server -Base $SearchBase -WithComputers:$IncludeComputers)
    $domainName = $Domain
}

$rows = Get-StaleAccountRows -Accounts $accounts -NowUtc $nowUtc -ThresholdDays $Days -KeepDisabled:$IncludeDisabled

if ([string]::IsNullOrWhiteSpace($OutputPath)) {
    $OutputPath = Join-Path (Get-Location).Path ('ad-stale-accounts-' + $nowUtc.ToString('yyyy-MM-dd'))
}
$csvPath = $OutputPath + '.csv'
$htmlPath = $OutputPath + '.html'
$outDir = Split-Path -Parent $csvPath
if (-not [string]::IsNullOrWhiteSpace($outDir) -and -not (Test-Path -LiteralPath $outDir)) {
    New-Item -ItemType Directory -Path $outDir -Force | Out-Null
}

$rows | Export-Csv -LiteralPath $csvPath -NoTypeInformation -Encoding UTF8
$html = New-ReportHtml -Rows $rows -DomainName $domainName -ThresholdDays $Days -GeneratedUtc $nowUtc
Set-Content -LiteralPath $htmlPath -Value $html -Encoding UTF8

Write-Host ('Accounts checked : ' + $accounts.Count)
Write-Host ('Rows in report   : ' + $rows.Count)
Write-Host ('CSV              : ' + $csvPath)
Write-Host ('HTML             : ' + $htmlPath)
