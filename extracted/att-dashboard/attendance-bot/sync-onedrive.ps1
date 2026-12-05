param(
  [Parameter(Mandatory = $true)]
  [string]$DashboardUrl,

  [string]$WatchFolder = "C:\Users\mabde121\OneDrive - Foundever Operating Corporation\Shortcuts\Romania WFM - Documents\Samsung\WFM\Attendance WFM\2026\12 Dec",

  [string]$Pattern = "Samsung Attendance *.xls*",

  [switch]$Watch,

  [int]$IntervalSeconds = 60
)

$ErrorActionPreference = "Stop"
$endpoint = ($DashboardUrl.TrimEnd("/")) + "/api/sharepoint/webhook-import"
$stateFile = Join-Path $env:TEMP "sei-onedrive-sync-state.json"

function Get-LastSyncedState {
  if (Test-Path $stateFile) {
    try { return Get-Content $stateFile -Raw | ConvertFrom-Json } catch {}
  }
  return $null
}

function Save-LastSyncedState($fileName, $ticks) {
  @{ fileName = $fileName; ticks = $ticks } | ConvertTo-Json | Set-Content $stateFile -Encoding UTF8
}

function Sync-LatestFile {
  if (-not (Test-Path $WatchFolder)) {
    Write-Warning "Folder not found: $WatchFolder"
    return
  }

  $latest = Get-ChildItem -Path $WatchFolder -Filter $Pattern -File |
    Where-Object { $_.Extension -match '\.(xlsx|xlsm)$' -and -not $_.Name.StartsWith('~$') } |
    Sort-Object LastWriteTimeUtc -Descending |
    Select-Object -First 1

  if (-not $latest) {
    Write-Host "No matching .xlsx/.xlsm files found in $WatchFolder"
    return
  }

  $last = Get-LastSyncedState
  if ($last -and $last.fileName -eq $latest.Name -and $last.ticks -eq $latest.LastWriteTimeUtc.Ticks) {
    Write-Host "Already synced: $($latest.Name)"
    return
  }

  Write-Host "Uploading $($latest.Name) ($([Math]::Round($latest.Length / 1KB, 1)) KB) to $endpoint ..."
  $bytes = [System.IO.File]::ReadAllBytes($latest.FullName)
  $b64 = [Convert]::ToBase64String($bytes)

  $payload = @{
    fileName   = $latest.Name
    fileBase64 = $b64
  } | ConvertTo-Json -Compress

  $response = Invoke-RestMethod -Uri $endpoint -Method Post -ContentType "application/json" -Body $payload
  Save-LastSyncedState $latest.Name $latest.LastWriteTimeUtc.Ticks
  Write-Host "✓ Synced $($latest.Name) ($($response.recordsCount) records)" -ForegroundColor Green
}

Sync-LatestFile

if ($Watch) {
  Write-Host "Watching $WatchFolder every $IntervalSeconds seconds. Press Ctrl+C to stop."
  while ($true) {
    Start-Sleep -Seconds $IntervalSeconds
    try {
      Sync-LatestFile
    } catch {
      Write-Warning "Sync error: $($_.Exception.Message)"
    }
  }
}
