param(
    [int]$IntervalSeconds = 2,
    [string]$OutputDir = 'C:\Users\Public\Documents\Codex\2026-07-16\files-mentioned-by-the-user-2026\outputs\GameCrashMonitor'
)

$ErrorActionPreference = 'Continue'
$runId = Get-Date -Format 'yyyyMMdd_HHmmss'
$startedAt = Get-Date
$metricsPath = Join-Path $OutputDir "metrics_$runId.csv"
$eventsPath = Join-Path $OutputDir "events_$runId.log"
$metaPath = Join-Path $OutputDir "session_$runId.json"
$pidPath = Join-Path $OutputDir 'active_monitor_pid.txt'

New-Item -ItemType Directory -Force -Path $OutputDir | Out-Null

$bios = Get-CimInstance Win32_BIOS | Select-Object SMBIOSBIOSVersion, ReleaseDate
$cpuInfo = Get-CimInstance Win32_Processor | Select-Object -First 1 Name, NumberOfCores, NumberOfLogicalProcessors
$systemInfo = Get-CimInstance Win32_ComputerSystem | Select-Object Model, TotalPhysicalMemory
[pscustomobject]@{
    RunId = $runId
    StartedAt = $startedAt.ToString('o')
    BIOS = $bios
    CPU = $cpuInfo
    System = $systemInfo
    IntervalSeconds = $IntervalSeconds
} | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath $metaPath -Encoding UTF8

'timestamp,cpu_percent,cpu_privileged_percent,available_memory_mb,committed_memory_percent,gpu_name,gpu_temp_c,gpu_util_percent,gpu_memory_util_percent,gpu_power_w,gpu_memory_used_mb,gpu_memory_total_mb,acpi_thermal_zone_c' | Set-Content -LiteralPath $metricsPath -Encoding UTF8
[System.IO.File]::WriteAllText($pidPath, "$PID`nRunId=$runId`nStartedAt=$($startedAt.ToString('o'))")
Add-Content -LiteralPath $eventsPath -Value "[$($startedAt.ToString('o'))] Monitor started. PID=$PID"

$seenEventRecords = [System.Collections.Generic.HashSet[long]]::new()
$lastEventCheck = [datetime]::MinValue

function CsvField([object]$value) {
    if ($null -eq $value) { return 'NA' }
    return ('"' + ([string]$value).Replace('"', '""') + '"')
}

while ($true) {
    $timestamp = Get-Date
    try {
        $cpu = Get-CimInstance Win32_PerfFormattedData_PerfOS_Processor -Filter "Name='_Total'"
        $memory = Get-CimInstance Win32_PerfFormattedData_PerfOS_Memory
        $thermal = Get-CimInstance -Namespace root\wmi -ClassName MSAcpi_ThermalZoneTemperature -ErrorAction SilentlyContinue | Select-Object -First 1
        $thermalC = if ($thermal -and $thermal.CurrentTemperature) { [math]::Round(($thermal.CurrentTemperature / 10) - 273.15, 1) } else { 'NA' }

        $gpuRaw = & "$env:WINDIR\System32\nvidia-smi.exe" --query-gpu=name,temperature.gpu,utilization.gpu,utilization.memory,power.draw,memory.used,memory.total --format=csv,noheader,nounits 2>$null | Select-Object -First 1
        $gpu = if ($gpuRaw) { $gpuRaw -split ',\s*' } else { @('NA','NA','NA','NA','NA','NA','NA') }
        $row = @(
            $timestamp.ToString('o'),
            $cpu.PercentProcessorTime,
            $cpu.PercentPrivilegedTime,
            $memory.AvailableMBytes,
            $memory.PercentCommittedBytesInUse,
            (CsvField $gpu[0]),
            $gpu[1], $gpu[2], $gpu[3], $gpu[4], $gpu[5], $gpu[6], $thermalC
        ) -join ','
        Add-Content -LiteralPath $metricsPath -Value $row
    } catch {
        Add-Content -LiteralPath $eventsPath -Value "[$($timestamp.ToString('o'))] Sampling error: $($_.Exception.Message)"
    }

    if ((($timestamp - $lastEventCheck).TotalSeconds -ge 10)) {
        $lastEventCheck = $timestamp
        try {
            $systemEvents = Get-WinEvent -FilterHashtable @{ LogName = 'System'; StartTime = $startedAt } -ErrorAction SilentlyContinue |
                Where-Object {
                    $_.ProviderName -in @('Microsoft-Windows-WHEA-Logger', 'Microsoft-Windows-Kernel-Power', 'EventLog', 'Display', 'nvlddmkm', 'Disk', 'stornvme') -or
                    $_.Id -in @(41, 6008, 1001)
                }
            foreach ($event in $systemEvents) {
                if ($seenEventRecords.Add([long]$event.RecordId)) {
                    $message = ($event.Message -replace "[\r\n]+", ' | ')
                    Add-Content -LiteralPath $eventsPath -Value "[$($event.TimeCreated.ToString('o'))] Provider=$($event.ProviderName); Id=$($event.Id); Level=$($event.LevelDisplayName); $message"
                }
            }
        } catch {
            Add-Content -LiteralPath $eventsPath -Value "[$((Get-Date).ToString('o'))] Event read error: $($_.Exception.Message)"
        }
    }

    Start-Sleep -Seconds $IntervalSeconds
}
