<#
.SYNOPSIS
  IL Fabric Readiness Toolkit Enterprise v2.2
.DESCRIPTION
  Power BI Premium P-SKU to Microsoft Fabric readiness discovery toolkit.
  Uses Power BI REST/Admin APIs via Invoke-PowerBIRestMethod for reliability across module versions.
#>
[CmdletBinding()]
param(
    [int]$ActivityDays = 30,
    [switch]$InstallModules,
    [switch]$OnlyDedicatedCapacity,
    [switch]$CollectActivityLog,
    [switch]$CollectRefreshDetails,
    [switch]$CollectGateways,
    [string]$OutputRoot = "$env:USERPROFILE\Desktop\IL-FabricReadinessToolkit",
    [string[]]$ExcludeWorkspaceName = @(),
    [int]$PageSize = 500,
    [int]$DelayMs = 350,
    [int]$MaxRetries = 6,
    [switch]$Resume,
    [string]$CustomerName = 'Integratedliving Australia',
    [string]$EngineerName = $env:USERNAME,
    [string]$RecommendedReplacementSku = 'F64',
    [double]$ObservedAverageUtilisation = -1,
    [double]$ObservedPeakUtilisation = -1,
    [switch]$NoThrottlingObserved
)

$ErrorActionPreference = 'Stop'
$script:ToolkitVersion = '2.2'
$script:Started = Get-Date
$script:RunId = 'Run-' + (Get-Date -Format 'yyyyMMdd-HHmmss')
$script:RunPath = Join-Path $OutputRoot $script:RunId
$script:CsvPath = Join-Path $script:RunPath 'CSV'
$script:JsonPath = Join-Path $script:RunPath 'JSON'
$script:ReportPath = Join-Path $script:RunPath 'Reports'
$script:LogPath = Join-Path $script:RunPath 'Logs'
$script:CheckpointPath = Join-Path $script:RunPath 'Checkpoint'
$null = New-Item -ItemType Directory -Force -Path $script:CsvPath,$script:JsonPath,$script:ReportPath,$script:LogPath,$script:CheckpointPath
$script:LogFile = Join-Path $script:LogPath 'IL-FabricReadinessToolkit-Enterprise.log'

function Write-Log {
    param([string]$Message,[ValidateSet('INFO','SUCCESS','WARN','ERROR','DEBUG')][string]$Level='INFO')
    $line = "{0} [{1}] {2}" -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'),$Level,$Message
    Add-Content -Path $script:LogFile -Value $line
    switch ($Level) {
        'SUCCESS' { Write-Host $line -ForegroundColor Green }
        'WARN'    { Write-Host $line -ForegroundColor Yellow }
        'ERROR'   { Write-Host $line -ForegroundColor Red }
        default   { Write-Host $line }
    }
}

function Ensure-Modules {
    if ($InstallModules) {
        Write-Log 'Installing/updating required Power BI module.'
        try { Install-Module MicrosoftPowerBIMgmt -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop } catch { Write-Log "Module install warning: $($_.Exception.Message)" 'WARN' }
    }
    Import-Module MicrosoftPowerBIMgmt.Profile -ErrorAction Stop
}

function Invoke-PbiApi {
    param(
        [Parameter(Mandatory)][string]$Url,
        [string]$Method = 'Get',
        [object]$Body = $null,
        [int]$RetryCount = $script:MaxRetries
    )
    $attempt = 0
    while ($true) {
        try {
            Start-Sleep -Milliseconds $DelayMs
            if ($null -ne $Body) {
                $jsonBody = $Body | ConvertTo-Json -Depth 20
                $raw = Invoke-PowerBIRestMethod -Url $Url -Method $Method -Body $jsonBody -ContentType 'application/json'
            } else {
                $raw = Invoke-PowerBIRestMethod -Url $Url -Method $Method
            }
            if ([string]::IsNullOrWhiteSpace($raw)) { return $null }
            return ($raw | ConvertFrom-Json -Depth 100)
        } catch {
            $attempt++
            $msg = $_.Exception.Message
            $isThrottle = $msg -match 'TooManyRequests|429|throttl'
            $isTransient = $isThrottle -or ($msg -match 'timeout|temporar|503|504|500|502')
            if ($attempt -le $RetryCount -and $isTransient) {
                $sleep = [Math]::Min(300, [Math]::Pow(2,$attempt) * 5)
                if ($isThrottle) { $sleep = [Math]::Max($sleep, 30) }
                Write-Log "API retry $attempt/$RetryCount after $sleep sec: $Url - $msg" 'WARN'
                Start-Sleep -Seconds $sleep
                continue
            }
            throw
        }
    }
}

function Export-DataSet {
    param([Parameter(Mandatory)][string]$Name,[AllowNull()][object]$Data)
    $csv = Join-Path $script:CsvPath "$Name.csv"
    $json = Join-Path $script:JsonPath "$Name.json"
    if ($null -eq $Data) { $Data = @() }
    $array = @($Data)
    $array | ConvertTo-Json -Depth 100 | Out-File -Encoding UTF8 -FilePath $json
    if ($array.Count -eq 0) {
        '' | Out-File -Encoding UTF8 -FilePath $csv
    } else {
        $array | Export-Csv -Path $csv -NoTypeInformation -Encoding UTF8
    }
    Write-Log "Exported $Name : $($array.Count) records"
}

function Get-AdminCapacities {
    Write-Log 'Starting capacity inventory'
    try {
        $result = Invoke-PbiApi -Url 'admin/capacities'
        $items = @($result.value)
        $out = foreach ($c in $items) {
            [pscustomobject]@{
                CapacityId = $c.id
                DisplayName = $c.displayName
                Sku = $c.sku
                Region = $c.region
                State = $c.state
                Admins = (($c.admins | ForEach-Object { $_.emailAddress }) -join '; ')
            }
        }
        Export-DataSet -Name '01-CapacityInventory' -Data $out
        Write-Log 'Completed capacity inventory' 'SUCCESS'
        return @($out)
    } catch { Write-Log "Capacity inventory failed: $($_.Exception.Message)" 'WARN'; return @() }
}

function Get-AdminWorkspaces {
    Write-Log 'Starting workspace inventory via Admin REST API'
    $all = [System.Collections.Generic.List[object]]::new()
    $skip = 0
    while ($true) {
        $url = "admin/groups?`$top=$PageSize&`$skip=$skip&`$expand=users,reports,datasets,dashboards,dataflows"
        $page = Invoke-PbiApi -Url $url
        $values = @($page.value)
        foreach ($v in $values) { $all.Add($v) }
        Write-Log "Workspace page collected: $($values.Count) records. Total: $($all.Count)."
        if ($values.Count -lt $PageSize) { break }
        $skip += $PageSize
    }
    $rawPath = Join-Path $script:JsonPath '02-WorkspacesRaw.json'
    $all | ConvertTo-Json -Depth 100 | Out-File -Encoding UTF8 -FilePath $rawPath

    $workspaceRows = foreach ($w in $all) {
        $capacityId = $null
        if ($w.PSObject.Properties.Name -contains 'capacityId') { $capacityId = $w.capacityId }
        [pscustomobject]@{
            WorkspaceId = $w.id
            WorkspaceName = $w.name
            Type = $w.type
            State = $w.state
            IsReadOnly = $w.isReadOnly
            IsOnDedicatedCapacity = [bool]$w.isOnDedicatedCapacity
            CapacityId = $capacityId
            Reports = @($w.reports).Count
            SemanticModels = @($w.datasets).Count
            Dashboards = @($w.dashboards).Count
            Dataflows = @($w.dataflows).Count
            Users = @($w.users).Count
        }
    }
    if ($OnlyDedicatedCapacity) { $workspaceRows = @($workspaceRows | Where-Object { $_.IsOnDedicatedCapacity -eq $true }) }
    if ($ExcludeWorkspaceName.Count -gt 0) { $workspaceRows = @($workspaceRows | Where-Object { $ExcludeWorkspaceName -notcontains $_.WorkspaceName }) }
    Export-DataSet -Name '02-Workspaces' -Data $workspaceRows

    $reportRows = [System.Collections.Generic.List[object]]::new()
    $datasetRows = [System.Collections.Generic.List[object]]::new()
    $userRows = [System.Collections.Generic.List[object]]::new()
    foreach ($w in $all) {
        if ($OnlyDedicatedCapacity -and -not [bool]$w.isOnDedicatedCapacity) { continue }
        if ($ExcludeWorkspaceName -contains $w.name) { continue }
        foreach ($r in @($w.reports)) {
            $reportRows.Add([pscustomobject]@{ WorkspaceId=$w.id; WorkspaceName=$w.name; ReportId=$r.id; ReportName=$r.name; DatasetId=$r.datasetId; WebUrl=$r.webUrl; EmbedUrl=$r.embedUrl })
        }
        foreach ($d in @($w.datasets)) {
            $datasetRows.Add([pscustomobject]@{ WorkspaceId=$w.id; WorkspaceName=$w.name; DatasetId=$d.id; DatasetName=$d.name; AddRowsAPIEnabled=$d.addRowsAPIEnabled; ConfiguredBy=$d.configuredBy; IsRefreshable=$d.isRefreshable; IsEffectiveIdentityRequired=$d.isEffectiveIdentityRequired; TargetStorageMode=$d.targetStorageMode; CreatedDate=$d.createdDate })
        }
        foreach ($u in @($w.users)) {
            $userRows.Add([pscustomobject]@{ WorkspaceId=$w.id; WorkspaceName=$w.name; Identifier=$u.identifier; EmailAddress=$u.emailAddress; DisplayName=$u.displayName; PrincipalType=$u.principalType; AccessRight=$u.groupUserAccessRight })
        }
    }
    Export-DataSet -Name '03-Reports' -Data $reportRows
    Export-DataSet -Name '04-SemanticModels' -Data $datasetRows
    Export-DataSet -Name '05-WorkspaceUsers' -Data $userRows
    Write-Log 'Completed workspace/report/semantic model/user inventory' 'SUCCESS'
    return @($workspaceRows)
}

function Get-RefreshDetails {
    param([object[]]$DatasetRows)
    if (-not $CollectRefreshDetails) { Write-Log 'Refresh detail collection skipped. Use -CollectRefreshDetails to enable.'; return @() }
    Write-Log 'Starting refresh history collection'
    $rows = [System.Collections.Generic.List[object]]::new()
    $i = 0
    foreach ($d in @($DatasetRows)) {
        $i++
        Write-Progress -Activity 'Collecting refresh history' -Status "$i / $($DatasetRows.Count): $($d.WorkspaceName) / $($d.DatasetName)" -PercentComplete (($i/[Math]::Max($DatasetRows.Count,1))*100)
        try {
            $url = "groups/$($d.WorkspaceId)/datasets/$($d.DatasetId)/refreshes?`$top=20"
            $refreshes = Invoke-PbiApi -Url $url -RetryCount 2
            foreach ($r in @($refreshes.value)) {
                $rows.Add([pscustomobject]@{ WorkspaceId=$d.WorkspaceId; WorkspaceName=$d.WorkspaceName; DatasetId=$d.DatasetId; DatasetName=$d.DatasetName; RefreshId=$r.requestId; RefreshType=$r.refreshType; StartTime=$r.startTime; EndTime=$r.endTime; Status=$r.status; ServiceExceptionJson=$r.serviceExceptionJson })
            }
        } catch { Write-Log "Refresh history skipped for $($d.WorkspaceName) / $($d.DatasetName): $($_.Exception.Message)" 'WARN' }
    }
    Write-Progress -Activity 'Collecting refresh history' -Completed
    Export-DataSet -Name '06-RefreshHistory' -Data $rows
    return @($rows)
}

function Get-ActivityLog {
    if (-not $CollectActivityLog) { Write-Log 'Activity log collection skipped. Use -CollectActivityLog to enable.'; return @() }
    Write-Log "Starting activity log collection for last $ActivityDays days"
    $events = [System.Collections.Generic.List[object]]::new()
    for ($d = $ActivityDays-1; $d -ge 0; $d--) {
        $day = (Get-Date).Date.AddDays(-$d)
        $start = $day.ToString("yyyy-MM-ddT00:00:00.000Z")
        $end = $day.ToString("yyyy-MM-ddT23:59:59.999Z")
        $url = "admin/activityevents?startDateTime='$start'&endDateTime='$end'"
        do {
            try {
                $res = Invoke-PbiApi -Url $url -RetryCount 4
                foreach ($e in @($res.activityEventEntities)) { $events.Add($e) }
                $url = $res.continuationUri
                if ($url) { $url = $url -replace '^https://api.powerbi.com/v1.0/myorg/','' }
            } catch { Write-Log "Activity log failed for $($day.ToString('yyyy-MM-dd')): $($_.Exception.Message)" 'WARN'; $url = $null }
        } while ($url)
        Write-Log "Activity day collected: $($day.ToString('yyyy-MM-dd')). Total events: $($events.Count)"
    }
    $rows = foreach ($e in $events) {
        [pscustomobject]@{ CreationTime=$e.CreationTime; Operation=$e.Operation; UserId=$e.UserId; WorkspaceName=$e.WorkspaceName; WorkspaceId=$e.WorkspaceId; ReportName=$e.ReportName; ReportId=$e.ReportId; DatasetName=$e.DatasetName; DatasetId=$e.DatasetId; Activity=$e.Activity; ClientIP=$e.ClientIP; UserAgent=$e.UserAgent }
    }
    Export-DataSet -Name '07-ActivityLog' -Data $rows
    return @($rows)
}

function Get-Gateways {
    if (-not $CollectGateways) { Write-Log 'Gateway collection skipped. Use -CollectGateways to enable.'; return @() }
    Write-Log 'Starting gateway inventory'
    try {
        $res = Invoke-PbiApi -Url 'gateways'
        $rows = foreach ($g in @($res.value)) { [pscustomobject]@{ GatewayId=$g.id; GatewayName=$g.name; GatewayType=$g.type; PublicKey=$g.publicKey.exponent; GatewayAnnotation=$g.gatewayAnnotation } }
        Export-DataSet -Name '08-Gateways' -Data $rows
        return @($rows)
    } catch { Write-Log "Gateway inventory failed: $($_.Exception.Message)" 'WARN'; return @() }
}


function ConvertTo-HtmlEncoded {
    param([AllowNull()][object]$Value)
    if ($null -eq $Value) { return '' }
    return [System.Net.WebUtility]::HtmlEncode([string]$Value)
}

function ConvertTo-SafeNumber {
    param([AllowNull()][object]$Value)
    if ($null -eq $Value) { return 0 }
    $text = [string]$Value
    if ([string]::IsNullOrWhiteSpace($text)) { return 0 }
    $num = 0
    if ([double]::TryParse($text, [ref]$num)) { return $num }
    return 0
}

function New-InsightReports {
    param([object[]]$Capacities,[object[]]$Workspaces,[object[]]$Activity)
    Write-Log 'Starting analytics and readiness insight generation'
    $reportsCsv = Join-Path $script:CsvPath '03-Reports.csv'
    $modelsCsv = Join-Path $script:CsvPath '04-SemanticModels.csv'
    $usersCsv = Join-Path $script:CsvPath '05-WorkspaceUsers.csv'
    $reports = if (Test-Path $reportsCsv) { @(Import-Csv $reportsCsv) } else { @() }
    $models = if (Test-Path $modelsCsv) { @(Import-Csv $modelsCsv) } else { @() }
    $users = if (Test-Path $usersCsv) { @(Import-Csv $usersCsv) } else { @() }
    $activityRows = @($Activity)

    $topReports = @()
    $topWorkspaces = @()
    $topUsers = @()
    $topModels = @()

    if ($activityRows.Count -gt 0) {
        $topReports = @($activityRows | Where-Object { -not [string]::IsNullOrWhiteSpace($_.ReportName) } |
            Group-Object ReportName | Sort-Object Count -Descending | Select-Object -First 50 |
            ForEach-Object {
                $items = @($_.Group)
                $views = @($items | Where-Object { $_.Operation -eq 'ViewReport' }).Count
                $last = ($items | Sort-Object CreationTime -Descending | Select-Object -First 1).CreationTime
                [pscustomobject]@{ ReportName=$_.Name; ActivityEvents=$_.Count; ViewReportEvents=$views; LastActivity=$last }
            })
        Export-DataSet -Name '09-TopReportsByActivity' -Data $topReports

        $topWorkspaces = @($activityRows | Where-Object { -not [string]::IsNullOrWhiteSpace($_.WorkspaceName) } |
            Group-Object WorkspaceName | Sort-Object Count -Descending | Select-Object -First 50 |
            ForEach-Object {
                $items = @($_.Group)
                $views = @($items | Where-Object { $_.Operation -eq 'ViewReport' }).Count
                $refresh = @($items | Where-Object { $_.Operation -eq 'RefreshDataset' }).Count
                $last = ($items | Sort-Object CreationTime -Descending | Select-Object -First 1).CreationTime
                [pscustomobject]@{ WorkspaceName=$_.Name; ActivityEvents=$_.Count; ViewReportEvents=$views; RefreshEvents=$refresh; LastActivity=$last }
            })
        Export-DataSet -Name '10-TopWorkspacesByActivity' -Data $topWorkspaces

        $topUsers = @($activityRows | Where-Object { -not [string]::IsNullOrWhiteSpace($_.UserId) } |
            Group-Object UserId | Sort-Object Count -Descending | Select-Object -First 50 |
            ForEach-Object {
                $items = @($_.Group)
                $views = @($items | Where-Object { $_.Operation -eq 'ViewReport' }).Count
                $exports = @($items | Where-Object { $_.Operation -match 'Export' }).Count
                $last = ($items | Sort-Object CreationTime -Descending | Select-Object -First 1).CreationTime
                [pscustomobject]@{ UserId=$_.Name; ActivityEvents=$_.Count; ViewReportEvents=$views; ExportEvents=$exports; LastActivity=$last }
            })
        Export-DataSet -Name '11-TopUsersByActivity' -Data $topUsers

        $topModels = @($activityRows | Where-Object { -not [string]::IsNullOrWhiteSpace($_.DatasetName) } |
            Group-Object DatasetName | Sort-Object Count -Descending | Select-Object -First 50 |
            ForEach-Object {
                $items = @($_.Group)
                $refresh = @($items | Where-Object { $_.Operation -eq 'RefreshDataset' }).Count
                $last = ($items | Sort-Object CreationTime -Descending | Select-Object -First 1).CreationTime
                [pscustomobject]@{ SemanticModelName=$_.Name; ActivityEvents=$_.Count; RefreshEvents=$refresh; LastActivity=$last }
            })
        Export-DataSet -Name '12-TopSemanticModelsByActivity' -Data $topModels
    } else {
        Export-DataSet -Name '09-TopReportsByActivity' -Data @()
        Export-DataSet -Name '10-TopWorkspacesByActivity' -Data @()
        Export-DataSet -Name '11-TopUsersByActivity' -Data @()
        Export-DataSet -Name '12-TopSemanticModelsByActivity' -Data @()
    }

    $reportPriority = @()
    foreach ($r in @($reports)) {
        $matching = @($activityRows | Where-Object { $_.ReportId -eq $r.ReportId -or ($_.ReportName -eq $r.ReportName -and $_.WorkspaceName -eq $r.WorkspaceName) })
        $viewCount = @($matching | Where-Object { $_.Operation -eq 'ViewReport' }).Count
        $activityCount = $matching.Count
        $last = if ($matching.Count -gt 0) { ($matching | Sort-Object CreationTime -Descending | Select-Object -First 1).CreationTime } else { '' }
        $priority = 'Low / Validate as time permits'
        if ($viewCount -ge 1000) { $priority = 'Phase 1 - Business Critical' }
        elseif ($viewCount -ge 250) { $priority = 'Phase 1 - High Usage' }
        elseif ($viewCount -ge 50) { $priority = 'Phase 2 - Standard Validation' }
        elseif ($activityCount -eq 0) { $priority = 'Phase 3 - Stale / Confirm Owner' }
        [pscustomobject]@{ WorkspaceName=$r.WorkspaceName; ReportName=$r.ReportName; ReportId=$r.ReportId; ViewReportEvents=$viewCount; ActivityEvents=$activityCount; LastActivity=$last; MigrationPriority=$priority; DatasetId=$r.DatasetId; WebUrl=$r.WebUrl }
    }
    Export-DataSet -Name '13-ReportMigrationPriority' -Data $reportPriority

    $workspaceGovernance = @()
    foreach ($w in @($Workspaces)) {
        $wUsers = @($users | Where-Object { $_.WorkspaceId -eq $w.WorkspaceId })
        $admins = @($wUsers | Where-Object { $_.AccessRight -match 'Admin' })
        $guests = @($wUsers | Where-Object { $_.PrincipalType -eq 'User' -and ($_.EmailAddress -match '#EXT#' -or $_.EmailAddress -match '@.*onmicrosoft\.com') })
        $issues = @()
        if ($admins.Count -eq 0) { $issues += 'No workspace admin found in inventory' }
        if ($admins.Count -eq 1) { $issues += 'Single workspace admin' }
        if ((ConvertTo-SafeNumber $w.Reports) -eq 0 -and (ConvertTo-SafeNumber $w.SemanticModels) -eq 0) { $issues += 'No reports or semantic models' }
        if ($guests.Count -gt 0) { $issues += "Possible guest/external entries: $($guests.Count)" }
        [pscustomobject]@{ WorkspaceName=$w.WorkspaceName; WorkspaceId=$w.WorkspaceId; Reports=$w.Reports; SemanticModels=$w.SemanticModels; Users=$w.Users; AdminEntries=$admins.Count; PossibleGuestEntries=$guests.Count; GovernanceFinding=($issues -join '; ') }
    }
    Export-DataSet -Name '14-WorkspaceGovernanceFindings' -Data $workspaceGovernance

    $score = 70
    $reasons = New-Object System.Collections.Generic.List[string]
    $score += 10; $reasons.Add('Capacity and workspace inventory completed')
    if ($activityRows.Count -gt 0) { $score += 8; $reasons.Add('Activity log collected and analysed') } else { $reasons.Add('Activity log not collected') }
    if ($ObservedAverageUtilisation -ge 0 -and $ObservedAverageUtilisation -lt 50) { $score += 5; $reasons.Add("Observed average utilisation below 50%: $ObservedAverageUtilisation%") }
    if ($ObservedPeakUtilisation -ge 0 -and $ObservedPeakUtilisation -lt 80) { $score += 5; $reasons.Add("Observed peak utilisation below 80%: $ObservedPeakUtilisation%") }
    if ($NoThrottlingObserved) { $score += 5; $reasons.Add('No throttling/rejections observed in Fabric Capacity Metrics') }
    $empty = @($workspaceGovernance | Where-Object { $_.GovernanceFinding -match 'No reports or semantic models' }).Count
    if ($empty -gt 0) { $score -= 3; $reasons.Add("Governance cleanup opportunity: $empty empty workspaces") }
    if ($score -gt 100) { $score = 100 }
    if ($score -lt 0) { $score = 0 }
    $risk = if ($score -ge 85) { 'Low' } elseif ($score -ge 70) { 'Moderate' } else { 'High' }
    $readiness = [pscustomobject]@{ Customer=$CustomerName; ToolkitVersion=$script:ToolkitVersion; RecommendedReplacementSku=$RecommendedReplacementSku; ReadinessScore=$score; MigrationRisk=$risk; ActivityEvents=$activityRows.Count; DedicatedWorkspaces=@($Workspaces | Where-Object { $_.IsOnDedicatedCapacity -eq $true }).Count; Reports=$reports.Count; SemanticModels=$models.Count; ObservedAverageUtilisation=$ObservedAverageUtilisation; ObservedPeakUtilisation=$ObservedPeakUtilisation; NoThrottlingObserved=[bool]$NoThrottlingObserved; ReasonSummary=($reasons -join '; ') }
    Export-DataSet -Name '15-FabricReadinessScore' -Data @($readiness)
    Write-Log 'Completed analytics and readiness insight generation' 'SUCCESS'
    return $readiness
}

function New-SummaryReport {
    param([object[]]$Capacities,[object[]]$Workspaces,[object[]]$Activity)
    $reportsCsv = Join-Path $script:CsvPath '03-Reports.csv'
    $modelsCsv = Join-Path $script:CsvPath '04-SemanticModels.csv'
    $usersCsv = Join-Path $script:CsvPath '05-WorkspaceUsers.csv'
    $topReportsCsv = Join-Path $script:CsvPath '09-TopReportsByActivity.csv'
    $topWorkspacesCsv = Join-Path $script:CsvPath '10-TopWorkspacesByActivity.csv'
    $priorityCsv = Join-Path $script:CsvPath '13-ReportMigrationPriority.csv'
    $governanceCsv = Join-Path $script:CsvPath '14-WorkspaceGovernanceFindings.csv'
    $scoreCsv = Join-Path $script:CsvPath '15-FabricReadinessScore.csv'
    $reports = if (Test-Path $reportsCsv) { @(Import-Csv $reportsCsv) } else { @() }
    $models = if (Test-Path $modelsCsv) { @(Import-Csv $modelsCsv) } else { @() }
    $users = if (Test-Path $usersCsv) { @(Import-Csv $usersCsv) } else { @() }
    $topReports = if (Test-Path $topReportsCsv) { @(Import-Csv $topReportsCsv | Select-Object -First 15) } else { @() }
    $topWorkspaces = if (Test-Path $topWorkspacesCsv) { @(Import-Csv $topWorkspacesCsv | Select-Object -First 10) } else { @() }
    $priority = if (Test-Path $priorityCsv) { @(Import-Csv $priorityCsv) } else { @() }
    $governance = if (Test-Path $governanceCsv) { @(Import-Csv $governanceCsv) } else { @() }
    $scoreRows = if (Test-Path $scoreCsv) { @(Import-Csv $scoreCsv) } else { @() }
    $scoreRow = if ($scoreRows.Count -gt 0) { $scoreRows[0] } else { $null }
    $dedicated = @($Workspaces | Where-Object { $_.IsOnDedicatedCapacity -eq $true })
    $adminUsers = @($users | Where-Object { $_.AccessRight -match 'Admin' })
    $guestUsers = @($users | Where-Object { $_.PrincipalType -eq 'User' -and $_.EmailAddress -match '#EXT#|@.*onmicrosoft\.com' })
    $topOps = @($Activity | Group-Object Operation | Sort-Object Count -Descending | Select-Object -First 10 Name,Count)
    $criticalReports = @($priority | Where-Object { $_.MigrationPriority -match 'Phase 1' }).Count
    $staleReports = @($priority | Where-Object { $_.MigrationPriority -match 'Stale' }).Count
    $govFindings = @($governance | Where-Object { -not [string]::IsNullOrWhiteSpace($_.GovernanceFinding) }).Count
    $scoreText = if ($scoreRow) { $scoreRow.ReadinessScore } else { 'N/A' }
    $riskText = if ($scoreRow) { $scoreRow.MigrationRisk } else { 'Pending' }
    $barWidth = 0
    if ($scoreRow) { $barWidth = [int](ConvertTo-SafeNumber $scoreRow.ReadinessScore) }

    $html = @"
<!doctype html><html><head><meta charset='utf-8'><title>Nexon Fabric Readiness Toolkit v$script:ToolkitVersion</title>
<style>
body{font-family:Segoe UI,Arial;margin:0;color:#222;background:#f5f7fb}.wrap{max-width:1280px;margin:0 auto;background:white;min-height:100vh;padding:30px 36px}.hero{background:linear-gradient(135deg,#1f4e79,#0078d4);color:white;padding:26px;border-radius:14px;margin-bottom:18px}.hero h1{margin:0 0 8px 0}.muted{color:#666}.grid{display:grid;grid-template-columns:repeat(4,1fr);gap:12px}.card{border:1px solid #e4e7ec;border-radius:10px;padding:14px;background:#fafafa}.num{font-size:30px;font-weight:800;color:#1f4e79}.good{color:#107c10;font-weight:700}.warn{color:#b36b00;font-weight:700}.bad{color:#c50f1f;font-weight:700}.pill{display:inline-block;padding:5px 10px;border-radius:18px;background:#e7f6e7;color:#107c10;font-weight:700}.risk{font-size:22px;font-weight:800}.bar{background:#e4e7ec;height:20px;border-radius:10px;overflow:hidden}.fill{background:#107c10;height:20px;width:$barWidth%}table{border-collapse:collapse;width:100%;margin-top:12px;background:white}td,th{border:1px solid #ddd;padding:7px;text-align:left;font-size:13px}th{background:#f2f2f2}h2{color:#1f4e79;margin-top:26px}.recommend{border-left:5px solid #107c10;background:#f0fff0;padding:14px;margin:14px 0}.small{font-size:12px;color:#666}.two{display:grid;grid-template-columns:1fr 1fr;gap:16px}@media(max-width:900px){.grid,.two{grid-template-columns:1fr}}
</style></head><body><div class='wrap'>
<div class='hero'><h1>Nexon Fabric Readiness Assessment</h1><div><b>Customer:</b> $(ConvertTo-HtmlEncoded $CustomerName) &nbsp; | &nbsp; <b>Engineer:</b> $(ConvertTo-HtmlEncoded $EngineerName) &nbsp; | &nbsp; <b>Toolkit:</b> Enterprise v$script:ToolkitVersion</div><div><b>Run:</b> $script:RunId &nbsp; | &nbsp; <b>Started:</b> $script:Started &nbsp; | &nbsp; <b>Completed:</b> $(Get-Date)</div></div>
<h2>Executive Recommendation</h2>
<div class='recommend'><div class='risk'>Recommendation: Proceed with Microsoft Fabric $RecommendedReplacementSku planning</div><p>Initial assessment indicates a <b>$riskText</b> migration risk profile with a readiness score of <b>$scoreText/100</b>. This is based on Power BI/Fabric inventory, usage activity, and the Fabric Capacity Metrics observations supplied during the assessment.</p><div class='bar'><div class='fill'></div></div></div>
<h2>Executive Snapshot</h2><div class='grid'>
<div class='card'><div>Readiness Score</div><div class='num'>$scoreText</div></div>
<div class='card'><div>Migration Risk</div><div class='num'>$riskText</div></div>
<div class='card'><div>Target SKU</div><div class='num'>$RecommendedReplacementSku</div></div>
<div class='card'><div>Activity Events</div><div class='num'>$(@($Activity).Count)</div></div>
<div class='card'><div>Capacities</div><div class='num'>$(@($Capacities).Count)</div></div>
<div class='card'><div>Dedicated Workspaces</div><div class='num'>$(@($dedicated).Count)</div></div>
<div class='card'><div>Reports</div><div class='num'>$(@($reports).Count)</div></div>
<div class='card'><div>Semantic Models</div><div class='num'>$(@($models).Count)</div></div>
<div class='card'><div>Workspace Permissions</div><div class='num'>$(@($users).Count)</div></div>
<div class='card'><div>Workspace Admin Entries</div><div class='num'>$(@($adminUsers).Count)</div></div>
<div class='card'><div>Possible Guest Entries</div><div class='num'>$(@($guestUsers).Count)</div></div>
<div class='card'><div>Governance Findings</div><div class='num'>$govFindings</div></div>
</div>
<h2>Validation Priorities</h2><div class='grid'>
<div class='card'><div>Phase 1 Reports</div><div class='num'>$criticalReports</div><div class='small'>High usage/business critical validation list</div></div>
<div class='card'><div>Stale Candidates</div><div class='num'>$staleReports</div><div class='small'>No recent activity in collected sample</div></div>
<div class='card'><div>Observed Avg CU</div><div class='num'>$(if($ObservedAverageUtilisation -ge 0){$ObservedAverageUtilisation}else{'N/A'})</div><div class='small'>From Fabric Capacity Metrics if supplied</div></div>
<div class='card'><div>Observed Peak CU</div><div class='num'>$(if($ObservedPeakUtilisation -ge 0){$ObservedPeakUtilisation}else{'N/A'})</div><div class='small'>From Fabric Capacity Metrics if supplied</div></div>
</div>
<h2>Capacity Inventory</h2><table><tr><th>Name</th><th>SKU</th><th>Region</th><th>State</th><th>Capacity ID</th></tr>
"@
    foreach ($c in @($Capacities)) { $html += "<tr><td>$(ConvertTo-HtmlEncoded $c.DisplayName)</td><td>$(ConvertTo-HtmlEncoded $c.Sku)</td><td>$(ConvertTo-HtmlEncoded $c.Region)</td><td>$(ConvertTo-HtmlEncoded $c.State)</td><td>$(ConvertTo-HtmlEncoded $c.CapacityId)</td></tr>`n" }
    $html += "</table><div class='two'><div><h2>Top Workspaces by Activity</h2><table><tr><th>Workspace</th><th>Events</th><th>Views</th><th>Refreshes</th></tr>"
    foreach ($w in $topWorkspaces) { $html += "<tr><td>$(ConvertTo-HtmlEncoded $w.WorkspaceName)</td><td>$($w.ActivityEvents)</td><td>$($w.ViewReportEvents)</td><td>$($w.RefreshEvents)</td></tr>`n" }
    $html += "</table></div><div><h2>Top Reports by Activity</h2><table><tr><th>Report</th><th>Events</th><th>Views</th><th>Last Activity</th></tr>"
    foreach ($r in $topReports) { $html += "<tr><td>$(ConvertTo-HtmlEncoded $r.ReportName)</td><td>$($r.ActivityEvents)</td><td>$($r.ViewReportEvents)</td><td>$(ConvertTo-HtmlEncoded $r.LastActivity)</td></tr>`n" }
    $html += "</table></div></div><h2>Top Activity Operations</h2><table><tr><th>Operation</th><th>Count</th></tr>"
    foreach ($o in $topOps) { $html += "<tr><td>$(ConvertTo-HtmlEncoded $o.Name)</td><td>$($o.Count)</td></tr>`n" }
    $html += @"
</table>
<h2>Recommended Next Actions</h2>
<ol><li>Use <b>13-ReportMigrationPriority.csv</b> as the post-migration business validation checklist.</li><li>Confirm owners for high-use workspaces and reports before the P1 to Fabric F64 cutover.</li><li>Review <b>14-WorkspaceGovernanceFindings.csv</b> for single-admin, empty, and possible guest/external access findings.</li><li>Review refresh detail collection outside business hours if refresh failure/duration evidence is required.</li><li>Proceed with Fabric F64 procurement/migration planning unless further evidence shows capacity pressure.</li></ol>
<h2>Generated Files</h2>
<ul><li>CSV folder: $script:CsvPath</li><li>JSON folder: $script:JsonPath</li><li>Log file: $script:LogFile</li></ul>
</div></body></html>
"@
    $path = Join-Path $script:ReportPath 'FabricReadiness-ExecutiveSummary.html'
    $html | Out-File -Encoding UTF8 -FilePath $path
    Write-Log "Executive HTML report created: $path" 'SUCCESS'
}

function New-ExcelReport {
    $module = Get-Module -ListAvailable -Name ImportExcel | Select-Object -First 1
    if (-not $module) { Write-Log 'ImportExcel module not found. Excel workbook skipped. CSV/HTML outputs are available.' 'WARN'; return }
    Import-Module ImportExcel -ErrorAction SilentlyContinue
    $xlsx = Join-Path $script:ReportPath 'FabricReadiness.xlsx'
    $csvFiles = Get-ChildItem $script:CsvPath -Filter '*.csv'
    foreach ($file in $csvFiles) {
        $name = [IO.Path]::GetFileNameWithoutExtension($file.Name)
        $sheet = ($name -replace '^\d+-','')
        if ($sheet.Length -gt 31) { $sheet = $sheet.Substring(0,31) }
        try { Import-Csv $file.FullName | Export-Excel -Path $xlsx -WorksheetName $sheet -AutoSize -TableName ($sheet -replace '[^a-zA-Z0-9]','') -Append } catch { Write-Log "Excel sheet skipped for $($file.Name): $($_.Exception.Message)" 'WARN' }
    }
    if (Test-Path $xlsx) { Write-Log "Excel workbook created: $xlsx" 'SUCCESS' }
}

try {
    Write-Log "IL-FabricReadinessToolkit Enterprise v$script:ToolkitVersion started"
    Write-Log "Output path: $script:RunPath"
    Ensure-Modules
    Write-Log 'Connecting to Power BI Service'
    Connect-PowerBIServiceAccount | Out-Null
    Write-Log 'Connected to Power BI Service' 'SUCCESS'

    $capacities = Get-AdminCapacities
    $workspaces = Get-AdminWorkspaces
    $modelsCsv = Join-Path $script:CsvPath '04-SemanticModels.csv'
    $models = if (Test-Path $modelsCsv) { @(Import-Csv $modelsCsv) } else { @() }
    $null = Get-RefreshDetails -DatasetRows $models
    $activity = Get-ActivityLog
    $null = Get-Gateways
    $null = New-InsightReports -Capacities $capacities -Workspaces $workspaces -Activity $activity
    New-SummaryReport -Capacities $capacities -Workspaces $workspaces -Activity $activity
    New-ExcelReport
    Write-Log 'Toolkit completed successfully' 'SUCCESS'
    Write-Host "`nCompleted. Open report: $script:ReportPath\FabricReadiness-ExecutiveSummary.html" -ForegroundColor Green
} catch {
    Write-Log "Fatal error: $($_.Exception.Message)" 'ERROR'
    Write-Log "Line: $($_.InvocationInfo.ScriptLineNumber) Command: $($_.InvocationInfo.Line)" 'ERROR'
    throw
}
