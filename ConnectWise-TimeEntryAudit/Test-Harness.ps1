#requires -Version 7.2
# Run with: pwsh -NoProfile -File .\ConnectWise-TimeEntryAudit\Test-Harness.ps1
$ErrorActionPreference = 'Stop'
$runPath = Join-Path $PSScriptRoot 'run.ps1'
$testRoot = Join-Path ([IO.Path]::GetTempPath()) ("time-audit-test-" + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $testRoot | Out-Null

$settings = @{
    ConnectWisePsa_ApiBaseUrl = 'https://example.invalid'
    ConnectWisePsa_ApiCompanyId = 'company'
    ConnectWisePsa_ApiPublicKey = 'public'
    ConnectWisePsa_ApiPrivateKey = 'private'
    ConnectWisePsa_ApiClientId = 'client'
    Ms365_TenantId = 'tenant'
    Ms365_AuthAppId = 'app'
    Ms365_CertBase64 = 'certificate'
    Ms365_CertPassword = 'password'
    TimeEntryAudit_BusinessTimeZoneId = 'UTC'
    TimeEntryAudit_ReportDate = (Get-Date).ToUniversalTime().AddDays(-10).ToString('yyyy-MM-dd')
    TimeEntryAudit_LocalStagingPath = $testRoot
    TimeEntryAudit_KeepLocalFiles = 'false'
    TimeEntryAudit_SkipSharePointUpload = 'false'
    TimeEntryAudit_PendingTimesheetRunDays = 'Monday,Tuesday,Wednesday,Thursday,Friday,Saturday,Sunday'
    TimeEntryAudit_HRMemberIdentifiers = ''
    TimeEntryAudit_HRDepartmentRegex = '(?i)\b(HR|Human Resources)\b'
    TimeEntryAudit_HRWorkRoleRegex = '(?i)\b(HR|Human Resources)\b'
}
$previousSettings = @{}
foreach ($key in $settings.Keys) {
    $previousSettings[$key] = [Environment]::GetEnvironmentVariable($key)
    [Environment]::SetEnvironmentVariable($key, $settings[$key])
}

function Assert-Test {
    param([string]$Name, [bool]$Condition)
    if (-not $Condition) { throw "FAIL: $Name" }
    Write-Host "PASS: $Name"
}

function Import-Module {
    param([string]$Name)
    if ($Name -ne 'PnP.PowerShell') { throw "Unexpected module: $Name" }
}
function Start-Sleep { param($Milliseconds) }
function Connect-PnPOnline { param($Url, $ClientId, $Tenant, $CertificateBase64Encoded, $CertificatePassword) }
function Disconnect-PnPOnline {}
function Resolve-PnPFolder { param($SiteRelativePath) }
function Get-PnPFile {
    param($Url, [switch]$AsListItem, [switch]$AsString)
    if ($global:AuditScenario.DenyLookup) { throw [UnauthorizedAccessException]::new('Access denied') }
    $name = $Url.Substring($Url.LastIndexOf('/') + 1)
    if (-not $global:AuditScenario.Files.ContainsKey($name)) {
        if ($global:AuditScenario.NotFoundError) { throw [IO.FileNotFoundException]::new('Missing file') }
        return $null
    }
    if ($AsString) { return $global:AuditScenario.Files[$name] }
    return [pscustomobject]@{ Name = $name }
}
function Add-PnPFile {
    param($Path, $Folder)
    $name = [IO.Path]::GetFileName($Path)
    if ($global:AuditScenario.FailUpload -and $name -like $global:AuditScenario.FailUpload) {
        throw 'Simulated upload failure'
    }
    $global:AuditScenario.Uploads.Add($name)
    $global:AuditScenario.Files[$name] = Get-Content -LiteralPath $Path -Raw
}
function Export-Csv {
    [CmdletBinding()]
    param([Parameter(ValueFromPipeline)]$InputObject, $Path, [switch]$NoTypeInformation, $Encoding)
    begin { $items = [System.Collections.Generic.List[object]]::new() }
    process { if ($null -ne $InputObject) { $items.Add($InputObject) } }
    end {
        if ($global:AuditScenario.FailCsv) { throw 'Simulated CSV write failure' }
        $items | Microsoft.PowerShell.Utility\Export-Csv -Path $Path -NoTypeInformation -Encoding $Encoding
    }
}
function Invoke-RestMethod {
    param($Method, $Uri, $Headers, $TimeoutSec)
    $global:AuditScenario.Requests.Add([uri]::UnescapeDataString($Uri))
    $relative = [uri]::UnescapeDataString($Uri) -replace '^.*/apis/3\.0/', ''
    if ($relative -match '^time/sheets\?') {
        if ($global:AuditScenario.FailSheets) { throw 'Simulated sheets failure' }
        return @(
            [pscustomobject]@{ id = 101; status = 'Pending Approval'; member = [pscustomobject]@{ id = 1; identifier = 'a/b'; name = 'Member One' } },
            [pscustomobject]@{ id = 102; status = 'Pending Approval'; member = [pscustomobject]@{ id = 2; identifier = 'a?b'; name = 'Member Two' } }
        )
    }
    if ($relative -match '^time/entries\?') { return @($global:AuditScenario.Entry) }
    if ($relative -match '^system/members/') { return $global:AuditScenario.Member }
    if ($relative -match '^service/tickets/42/notes\?') {
        if ($global:AuditScenario.FailNotes) { throw 'Simulated notes failure' }
        return @($global:AuditScenario.Notes)
    }
    if ($relative -eq 'service/tickets/42') { return [pscustomobject]@{ id = 42; summary = 'Test ticket' } }
    throw "Unexpected request: $relative"
}

function Reset-Scenario {
    $global:AuditScenario = @{
        Entry = [pscustomobject]@{
            id = 7; member = [pscustomobject]@{ id = 1; identifier = 'a/b'; name = 'Member One' }
            chargeToType = 'ServiceTicket'; chargeToId = 42; actualHours = 1
            workRole = [pscustomobject]@{ name = 'Service' }
            workType = [pscustomobject]@{ name = 'General' }
        }
        Member = [pscustomobject]@{ department = [pscustomobject]@{ name = 'Support' } }
        Notes = @()
        Files = @{}
        Uploads = [System.Collections.Generic.List[string]]::new()
        Requests = [System.Collections.Generic.List[string]]::new()
        DenyLookup = $false; NotFoundError = $false; FailUpload = $null; FailCsv = $false; FailSheets = $false; FailNotes = $false
    }
}
function Invoke-Audit {
    & $runPath $null @{}
}
function Get-UploadedManifest {
    $name = @($global:AuditScenario.Uploads | Where-Object { $_ -like '*.manifest.json' })[0]
    return $global:AuditScenario.Files[$name] | ConvertFrom-Json
}
function Assert-CleanStaging {
    Assert-Test 'staging is cleaned' (@(Get-ChildItem -LiteralPath $testRoot -Force).Count -eq 0)
}

try {
    Reset-Scenario
    $weekStart = [datetime]::ParseExact($settings.TimeEntryAudit_ReportDate, 'yyyy-MM-dd', [cultureinfo]::InvariantCulture).AddDays(1)
    $weekStart = $weekStart.AddDays(-7 - (([int]$weekStart.DayOfWeek + 6) % 7))
    $legacy = "ConnectWise-Timesheet-a_b-$($weekStart.ToString('yyyy-MM-dd')).json"
    $global:AuditScenario.Files[$legacy] = '{"TimesheetId":101}'
    Invoke-Audit
    $manifest = Get-UploadedManifest
    $results = @($manifest.PendingTimesheets.Results)
    Assert-Test 'legacy timesheet identified by ID' (($results | Where-Object TimesheetId -eq 101).Result -eq 'AlreadyExported')
    Assert-Test 'colliding legacy filename does not suppress another ID' (($results | Where-Object TimesheetId -eq 102).Result -eq 'Uploaded')
    Assert-Test 'new filename includes timesheet ID' (($results | Where-Object TimesheetId -eq 102).File -match '-102\.json$')
    Assert-Test 'manifest is uploaded last' ($global:AuditScenario.Uploads[-1] -like '*.manifest.json')
    Assert-Test 'manifest lists only uploaded files' ($manifest.Files.Count -eq $global:AuditScenario.Uploads.Count -and @($manifest.Files | Where-Object { $_ -like '*.csv' }).Count -eq 0)
    $dailyName = @($global:AuditScenario.Uploads | Where-Object { $_ -like 'ConnectWise-TimeEntries-*.json' -and $_ -notlike '*.manifest.json' })[0]
    $daily = @($global:AuditScenario.Files[$dailyName] | ConvertFrom-Json)
    Assert-Test 'no notes produce empty array and zero count' ($daily[0].TicketNotesCount -eq 0 -and $daily[0].TicketNotesJson -eq '[]' -and $daily[0].TicketNotes -eq '')
    Assert-Test 'entry pagination uses stable ID order' (@($global:AuditScenario.Requests | Where-Object { $_ -match 'time/entries\?' -and $_ -notmatch 'orderBy=id asc' }).Count -eq 0)
    Assert-CleanStaging

    Reset-Scenario
    $global:AuditScenario.Notes = @([pscustomobject]@{ id = 9; text = 'One note' })
    Invoke-Audit
    $dailyName = @($global:AuditScenario.Uploads | Where-Object { $_ -like 'ConnectWise-TimeEntries-*.json' -and $_ -notlike '*.manifest.json' })[0]
    $daily = @($global:AuditScenario.Files[$dailyName] | ConvertFrom-Json)
    Assert-Test 'single note remains a JSON array' ($daily[0].TicketNotesCount -eq 1 -and $daily[0].TicketNotesJson -match '^\[')
    Assert-Test 'colliding sanitized names have distinct ID-based files' (@($global:AuditScenario.Uploads | Where-Object { $_ -like 'ConnectWise-Timesheet-*.json' }).Count -eq 2)
    Assert-CleanStaging

    Reset-Scenario
    $global:AuditScenario.NotFoundError = $true
    $global:AuditScenario.Notes = @([pscustomobject]@{ id = 9; text = 'First' }, [pscustomobject]@{ id = 10; text = 'Second' })
    Invoke-Audit
    $dailyName = @($global:AuditScenario.Uploads | Where-Object { $_ -like 'ConnectWise-TimeEntries-*.json' -and $_ -notlike '*.manifest.json' })[0]
    $daily = @($global:AuditScenario.Files[$dailyName] | ConvertFrom-Json)
    Assert-Test 'confirmed missing files are exported' (@($global:AuditScenario.Uploads | Where-Object { $_ -like 'ConnectWise-Timesheet-*.json' }).Count -eq 2)
    Assert-Test 'multiple notes remain a JSON array' ($daily[0].TicketNotesCount -eq 2 -and @($daily[0].TicketNotesJson | ConvertFrom-Json).Count -eq 2)
    Assert-CleanStaging

    Reset-Scenario
    $global:AuditScenario.Entry.workType.name = 'Human Resources'
    Invoke-Audit
    $dailyName = @($global:AuditScenario.Uploads | Where-Object { $_ -like 'ConnectWise-TimeEntries-*.json' -and $_ -notlike '*.manifest.json' })[0]
    $daily = @($global:AuditScenario.Files[$dailyName] | ConvertFrom-Json)
    Assert-Test 'HR match in a later field redacts the record' ($daily[0].HRRedacted -and $daily[0].MemberIdentifier -eq '[HR-REDACTED]')
    Assert-CleanStaging

    Reset-Scenario
    $global:AuditScenario.Entry.member.identifier = $null
    $global:AuditScenario.Member | Add-Member -NotePropertyName identifier -NotePropertyValue 'hr-person'
    [Environment]::SetEnvironmentVariable('TimeEntryAudit_HRMemberIdentifiers', 'hr-person')
    Invoke-Audit
    $dailyName = @($global:AuditScenario.Uploads | Where-Object { $_ -like 'ConnectWise-TimeEntries-*.json' -and $_ -notlike '*.manifest.json' })[0]
    $daily = @($global:AuditScenario.Files[$dailyName] | ConvertFrom-Json)
    Assert-Test 'HR list checks the retrieved member identifier' ($daily[0].HRRedacted)
    [Environment]::SetEnvironmentVariable('TimeEntryAudit_HRMemberIdentifiers', '')
    Assert-CleanStaging

    Reset-Scenario
    $global:AuditScenario.DenyLookup = $true
    $failed = $false
    try { Invoke-Audit } catch { $failed = $true }
    $manifest = Get-UploadedManifest
    Assert-Test 'lookup errors cause an incomplete invocation' ($failed -and $manifest.WarningCount -gt 0)
    Assert-Test 'lookup errors do not upload timesheets' (@($global:AuditScenario.Uploads | Where-Object { $_ -like 'ConnectWise-Timesheet-*.json' }).Count -eq 0)
    Assert-CleanStaging

    Reset-Scenario
    $global:AuditScenario.FailUpload = '*-102.json'
    $failed = $false
    try { Invoke-Audit } catch { $failed = $true }
    $manifest = Get-UploadedManifest
    Assert-Test 'upload failure fails invocation after manifest' ($failed -and $global:AuditScenario.Uploads[-1] -like '*.manifest.json')
    Assert-Test 'failed upload is represented accurately' (($manifest.PendingTimesheets.Results | Where-Object TimesheetId -eq 102).Result -eq 'Failed' -and @($manifest.Files | Where-Object { $_ -like '*-102.json' }).Count -eq 0)
    Assert-CleanStaging

    Reset-Scenario
    $global:AuditScenario.FailNotes = $true
    $failed = $false
    try { Invoke-Audit } catch { $failed = $true }
    $manifest = Get-UploadedManifest
    Assert-Test 'enrichment failure is published and fails invocation' ($failed -and $manifest.WarningCount -gt 0)
    Assert-CleanStaging

    Reset-Scenario
    $global:AuditScenario.FailSheets = $true
    $failed = $false
    try { Invoke-Audit } catch { $failed = $true }
    $manifest = Get-UploadedManifest
    Assert-Test 'timesheet listing failure is published and fails invocation' ($failed -and $manifest.WarningCount -gt 0)
    Assert-CleanStaging

    Reset-Scenario
    $global:AuditScenario.FailCsv = $true
    $failed = $false
    try { Invoke-Audit } catch { $failed = $true }
    Assert-Test 'file creation failure propagates' $failed
    Assert-CleanStaging

    Reset-Scenario
    [Environment]::SetEnvironmentVariable('TimeEntryAudit_SkipSharePointUpload', 'true')
    [Environment]::SetEnvironmentVariable('TimeEntryAudit_KeepLocalFiles', 'true')
    Invoke-Audit
    $retainedDirectory = @(Get-ChildItem -LiteralPath $testRoot -Directory)[0]
    $localManifest = Get-ChildItem -LiteralPath $retainedDirectory.FullName -Filter '*.manifest.json' | Get-Content -Raw | ConvertFrom-Json
    Assert-Test 'local-only manifest does not claim uploads' ($localManifest.Files.Count -eq 0 -and $localManifest.LocalFiles.Count -gt 0)
    Assert-Test 'local-only timesheets are staged, not uploaded' (@($localManifest.PendingTimesheets.Results | Where-Object Result -eq 'Staged').Count -eq 2)
    Remove-Item -LiteralPath $retainedDirectory.FullName -Recurse -Force
    [Environment]::SetEnvironmentVariable('TimeEntryAudit_SkipSharePointUpload', 'false')
    [Environment]::SetEnvironmentVariable('TimeEntryAudit_KeepLocalFiles', 'false')
    Assert-CleanStaging

    Reset-Scenario
    [Environment]::SetEnvironmentVariable('TimeEntryAudit_ReportDate', $null)
    $zone = if ([datetime]::UtcNow.Hour -eq 0) { 'Etc/GMT+2' } else { 'UTC' }
    [Environment]::SetEnvironmentVariable('TimeEntryAudit_BusinessTimeZoneId', $zone)
    & $runPath ([pscustomobject]@{ IsPastDue = $false }) @{}
    Assert-Test 'scheduled non-midnight invocation does not call ConnectWise' ($global:AuditScenario.Requests.Count -eq 0)
    Assert-CleanStaging
    [Environment]::SetEnvironmentVariable('TimeEntryAudit_ReportDate', $settings.TimeEntryAudit_ReportDate)
    [Environment]::SetEnvironmentVariable('TimeEntryAudit_BusinessTimeZoneId', 'UTC')

    $tokens = $null
    $parseErrors = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($runPath, [ref]$tokens, [ref]$parseErrors)
    Assert-Test 'function script parses' ($parseErrors.Count -eq 0)
    $definition = $ast.Find({ param($node) $node -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $node.Name -eq 'Test-ShouldRunAudit' }, $true)
    . ([scriptblock]::Create($definition.Extent.Text))
    $tz = [TimeZoneInfo]::FindSystemTimeZoneById('America/New_York')
    foreach ($case in @(
        @{ Utc = '2026-12-23T04:00:00Z'; Expected = $false },
        @{ Utc = '2026-12-23T05:00:00Z'; Expected = $true },
        @{ Utc = '2026-07-23T04:00:00Z'; Expected = $true },
        @{ Utc = '2026-07-23T05:00:00Z'; Expected = $false }
    )) {
        $local = [TimeZoneInfo]::ConvertTime([DateTimeOffset]::Parse($case.Utc), $tz).DateTime
        $actual = Test-ShouldRunAudit -Timer @{} -PastDue $false -ReportDateOverride '' -NowLocal $local
        Assert-Test "scheduled gate at $($case.Utc)" ($actual -eq $case.Expected)
    }
    Assert-Test 'past-due invocation bypasses gate' (Test-ShouldRunAudit -Timer @{} -PastDue $true -ReportDateOverride '' -NowLocal ([datetime]'2026-12-22T23:00:00'))
    Assert-Test 'manual date override bypasses gate' (Test-ShouldRunAudit -Timer @{} -PastDue $false -ReportDateOverride '2026-12-20' -NowLocal ([datetime]'2026-12-22T23:00:00'))

    $year = (Get-Date).Year - 1
    $marchFirst = [datetime]::new($year, 3, 1)
    $novemberFirst = [datetime]::new($year, 11, 1)
    $spring = $marchFirst.AddDays(((7 - [int]$marchFirst.DayOfWeek) % 7) + 7)
    $fall = $novemberFirst.AddDays((7 - [int]$novemberFirst.DayOfWeek) % 7)
    [Environment]::SetEnvironmentVariable('TimeEntryAudit_BusinessTimeZoneId', 'America/New_York')
    foreach ($case in @(@{ Date = $spring; Hours = 23 }, @{ Date = $fall; Hours = 25 })) {
        Reset-Scenario
        [Environment]::SetEnvironmentVariable('TimeEntryAudit_ReportDate', $case.Date.ToString('yyyy-MM-dd'))
        Invoke-Audit
        $manifest = Get-UploadedManifest
        $hours = ([DateTimeOffset]::Parse($manifest.DateEnteredWindowUtc.EndExclusive) - [DateTimeOffset]::Parse($manifest.DateEnteredWindowUtc.StartInclusive)).TotalHours
        Assert-Test "DST report window has $($case.Hours) hours" ($hours -eq $case.Hours)
        Assert-CleanStaging
    }
}
finally {
    foreach ($key in $settings.Keys) { [Environment]::SetEnvironmentVariable($key, $previousSettings[$key]) }
    Remove-Item -LiteralPath $testRoot -Recurse -Force
    Remove-Variable -Name AuditScenario -Scope Global -ErrorAction SilentlyContinue
}
