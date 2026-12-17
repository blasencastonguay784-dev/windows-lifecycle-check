<#
.SYNOPSIS
    Reports how long the Windows and Office installations on a machine remain supported.

.DESCRIPTION
    Reads the installed Windows edition, version and build, checks activation
    state, and matches the result against published end-of-servicing dates.
    Also detects an installed Click-to-Run Office and reports its version.

    The output is a plain-text or Markdown report suitable for pasting into a
    ticket, a handover note, or an asset inventory.

    Nothing is changed on the machine. No product keys are read or printed.

.PARAMETER Markdown
    Emit Markdown instead of plain text.

.PARAMETER Json
    Emit a JSON object instead of plain text.

.EXAMPLE
    .\Get-WindowsLifecycle.ps1
    .\Get-WindowsLifecycle.ps1 -Markdown
    .\Get-WindowsLifecycle.ps1 -Json | ConvertFrom-Json

.NOTES
    Dates reflect Microsoft's published lifecycle information and are stored
    in the table below so the script works offline. Re-check against
    https://mylicensekeys.com/guides/windows-office-end-of-support-dates
    before relying on a date for a migration deadline.
#>
[CmdletBinding()]
param(
    [switch]$Markdown,
    [switch]$Json
)

$ErrorActionPreference = 'Stop'

# ---------------------------------------------------------------------------
# End of updates, by version, keyed on the 24-month or 36-month servicing track.
# Source: Microsoft Lifecycle and Windows release information.
# ---------------------------------------------------------------------------
$WindowsDates = @{
    '26H2' = @{ Short = '2028-10-09'; Long = '2029-10-09' }
    '26H1' = @{ Short = '2028-03-14'; Long = '2029-03-13' }
    '25H2' = @{ Short = '2027-10-12'; Long = '2028-10-10' }
    '24H2' = @{ Short = '2026-10-13'; Long = '2027-10-12' }
    '23H2' = @{ Short = '2025-11-11'; Long = '2026-11-10' }
    '22H2' = @{ Short = '2024-10-08'; Long = '2025-10-14' }
    '21H2' = @{ Short = '2023-10-10'; Long = '2024-10-08' }
}

$ServerDates = @{
    '2016' = '2027-01-12'
    '2019' = '2029-01-09'
    '2022' = '2031-10-14'
}

$OfficeDates = @{
    '2016' = @{ Windows = '2025-10-14'; Mac = '2020-10-13' }
    '2019' = @{ Windows = '2025-10-14'; Mac = '2021-10-13' }
    '2021' = @{ Windows = '2026-10-13'; Mac = '2026-10-13' }
    '2024' = @{ Windows = '2029-10-09'; Mac = '2029-10-09' }
}

function Get-EditionTrack {
    param([string]$Caption)

    # Enterprise, Education and their variants sit on the 36-month track.
    if ($Caption -match 'Enterprise|Education|IoT') { return 'Long' }
    return 'Short'
}

function ConvertTo-DateOrNull {
    param([string]$Text)
    if ([string]::IsNullOrWhiteSpace($Text)) { return $null }
    try { return [datetime]::ParseExact($Text, 'yyyy-MM-dd', $null) }
    catch { return $null }
}

# ---------------------------------------------------------------------------
# Operating system
# ---------------------------------------------------------------------------
$os = Get-CimInstance -ClassName Win32_OperatingSystem
$caption = $os.Caption
$cv = Get-ItemProperty -Path 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion'
$displayVersion = $cv.DisplayVersion
$build = $cv.CurrentBuildNumber
$ubr = $cv.UBR

$editionId = [string]$cv.EditionID
$isServer = ($caption -match 'Server') -or ($editionId -match '^Server')
$isLtsc = $editionId -match 'EnterpriseS|IoTEnterprise'
# EditionID is language-neutral; the display name is localised, so match both.
$track = Get-EditionTrack -Caption ($caption + ' ' + $editionId)

$endText = $null
$matchedOn = $null

# Windows 10 and Windows 11 share version labels (both have a 22H2) with
# different end dates, so match on the build number first.
$Windows10Builds = @{
    17763 = @{ Date = '2029-01-09'; Name = 'Windows 10 Enterprise LTSC 2019' }
    19044 = @{ Date = '2027-01-12'; Name = 'Windows 10 Enterprise LTSC 2021' }
    19045 = @{ Date = '2025-10-14'; Name = 'Windows 10 22H2' }
}

$Windows11Builds = @{
    22000 = '21H2'
    22621 = '22H2'
    22631 = '23H2'
    26100 = '24H2'
    26200 = '25H2'
    28000 = '26H1'
    26300 = '26H2'
}

$buildNum = 0
[void][int]::TryParse($build, [ref]$buildNum)

if ($isServer) {
    foreach ($k in $ServerDates.Keys) {
        if ($caption -match [regex]::Escape($k)) {
            $endText = $ServerDates[$k]
            $matchedOn = "Windows Server $k"
            break
        }
    }
}
elseif ($Windows10Builds.ContainsKey($buildNum)) {
    $endText = $Windows10Builds[$buildNum].Date
    $matchedOn = $Windows10Builds[$buildNum].Name
}
elseif ($isLtsc -and ($buildNum -eq 26100 -or $displayVersion -eq '24H2')) {
    $endText = '2029-10-09'
    $matchedOn = 'Windows 11 Enterprise LTSC 2024'
}
else {
    $winVer = $null
    if ($Windows11Builds.ContainsKey($buildNum)) { $winVer = $Windows11Builds[$buildNum] }
    elseif ($displayVersion) { $winVer = $displayVersion }

    if ($winVer -and $WindowsDates.ContainsKey($winVer)) {
        $endText = $WindowsDates[$winVer][$track]
        $matchedOn = "Windows 11 $winVer ($track track)"
    }
}

$endDate = ConvertTo-DateOrNull -Text $endText
$today = Get-Date
$daysLeft = $null
$state = 'Unknown'
if ($endDate) {
    $daysLeft = [int]($endDate - $today).TotalDays
    if ($daysLeft -lt 0) { $state = 'Ended' } else { $state = 'Supported' }
}

# ---------------------------------------------------------------------------
# Activation
# ---------------------------------------------------------------------------
$activation = 'Unknown'
try {
    $winAppId = '55c92734-d682-4d71-983e-d6ec3f16059f'
    $lic = Get-CimInstance -ClassName SoftwareLicensingProduct -Filter "ApplicationID='$winAppId' AND PartialProductKey IS NOT NULL" -ErrorAction Stop |
           Select-Object -First 1
    if ($lic) {
        switch ($lic.LicenseStatus) {
            0 { $activation = 'Unlicensed' }
            1 { $activation = 'Licensed' }
            2 { $activation = 'Out-of-box grace' }
            3 { $activation = 'Out-of-tolerance grace' }
            4 { $activation = 'Non-genuine grace' }
            5 { $activation = 'Notification (not activated)' }
            6 { $activation = 'Extended grace' }
            default { $activation = "Status $($lic.LicenseStatus)" }
        }
    }
    else {
        $activation = 'No licence found'
    }
} catch {
    $activation = 'Could not be read'
}

# ---------------------------------------------------------------------------
# Office (Click-to-Run). Version only; no product identifiers are printed.
# ---------------------------------------------------------------------------
$office = $null
$c2rPaths = @(
    'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration',
    'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Office\ClickToRun\Configuration'
)
foreach ($p in $c2rPaths) {
    $cfg = Get-ItemProperty -Path $p -ErrorAction SilentlyContinue
    if ($cfg -and $cfg.VersionToReport) {
        $major = ($cfg.VersionToReport -split '\.')[0]
        $office = [pscustomobject]@{
            Version = $cfg.VersionToReport
            Major   = $major
            Platform = $cfg.Platform
        }
        break
    }
}

# ---------------------------------------------------------------------------
# Report
# ---------------------------------------------------------------------------
$hostName = $env:COMPUTERNAME
$nowIso = $today.ToString('yyyy-MM-dd')

if ($Json) {
    $obj = [ordered]@{
        machine        = $hostName
        checked        = $nowIso
        osCaption      = $caption
        version        = $displayVersion
        build          = "$build.$ubr"
        track          = if ($isServer) { 'fixed' } else { $track }
        activation     = $activation
        endOfUpdates   = $endText
        matchedOn      = $matchedOn
        state          = $state
        daysRemaining  = $daysLeft
        office         = $office
    }
    $obj | ConvertTo-Json -Depth 4
    return
}

$lines = New-Object System.Collections.Generic.List[string]

if ($Markdown) {
    $lines.Add('# Support status: ' + $hostName)
    $lines.Add('')
    $lines.Add('| Field | Value |')
    $lines.Add('| --- | --- |')
    $lines.Add('| Checked | ' + $nowIso + ' |')
    $lines.Add('| Operating system | ' + $caption + ' |')
    $lines.Add('| Version | ' + $displayVersion + ' |')
    $lines.Add('| Build | ' + $build + '.' + $ubr + ' |')
    $lines.Add('| Activation | ' + $activation + ' |')
    $lines.Add('| End of updates | ' + ($(if ($endText) { $endText } else { 'not in the built-in table' })) + ' |')
    $lines.Add('| Status | ' + $state + $(if ($daysLeft -ne $null) { ' (' + $daysLeft + ' days)' } else { '' }) + ' |')
    if ($office) {
        $lines.Add('| Office | version ' + $office.Version + ' (' + $office.Platform + ') |')
    }
    $lines.Add('')
}
else {
    $lines.Add('Machine     : ' + $hostName)
    $lines.Add('Checked     : ' + $nowIso)
    $lines.Add('OS          : ' + $caption)
    $lines.Add('Version     : ' + $displayVersion)
    $lines.Add('Build       : ' + $build + '.' + $ubr)
    $lines.Add('Activation  : ' + $activation)
    $lines.Add('End of updates: ' + $(if ($endText) { $endText } else { 'not in the built-in table' }))
    if ($daysLeft -ne $null) {
        $lines.Add('Status      : ' + $state + ' (' + $daysLeft + ' days)')
    }
    else {
        $lines.Add('Status      : ' + $state)
    }
    if ($office) {
        $lines.Add('Office      : version ' + $office.Version + ' (' + $office.Platform + ')')
    }
    $lines.Add('')
}

$lines.Add('Full table: https://mylicensekeys.com/guides/windows-office-end-of-support-dates')
$lines.Add('')

$lines -join [Environment]::NewLine
