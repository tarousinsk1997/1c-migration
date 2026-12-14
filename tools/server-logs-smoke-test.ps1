[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$InfoBase,
    [string]$ExternalProcessor = (Join-Path $PSScriptRoot '..\build\research-deferred-initialization\COMМиграторДанных.epf'),
    [string]$COMConnector = 'V85.COMConnector'
)

# Writes synthetic JSONL only; does not write infobase data or run migration.
$ErrorActionPreference = 'Stop'
function Invoke-COMMethod($Target, [string]$Name, [object[]]$Arguments = @()) {
    return ,$Target.GetType().InvokeMember($Name, [Reflection.BindingFlags]::InvokeMethod,
        $null, $Target, $Arguments)
}
function Get-COMProperty($Target, [string]$Name) {
    return ,$Target.GetType().InvokeMember($Name, [Reflection.BindingFlags]::GetProperty,
        $null, $Target, $null)
}
$connector = New-Object -ComObject $COMConnector
$connection = $connector.Connect('File="' + $InfoBase.Replace('"', '""') + '";')
$protection = Invoke-COMMethod $connection 'NewObject' @('UnsafeOperationProtectionDescription')
$protection.GetType().InvokeMember('UnsafeOperationWarnings', [Reflection.BindingFlags]::SetProperty,
    $null, $protection, @($false)) | Out-Null
$manager = Get-COMProperty $connection 'ExternalDataProcessors'
$processor = Invoke-COMMethod $manager 'Create' @([IO.Path]::GetFullPath($ExternalProcessor), $false, $protection)
. (Join-Path $PSScriptRoot 'assert-migrator-version.ps1')
Assert-MigratorVersion -Processor $processor
Invoke-COMMethod $processor 'УстановитьОбходСодержимогоХранилищ' @($true) | Out-Null
$folder = Join-Path ([IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..\build'))) ('server-logs-test-' + [guid]::NewGuid().ToString('N'))
$folder = [IO.Path]::GetFullPath($folder)
Invoke-COMMethod $processor 'ВыполнитьСамопроверкуСерверныхЖурналов' @($folder, $false) | Out-Null
function Read-LogRows {
    $rows = @()
    foreach ($file in Get-ChildItem -LiteralPath $folder -Filter '*.jsonl') {
        $text = [IO.File]::ReadAllText($file.FullName)
        if ($text.Contains('server-log-secret')) { throw 'Anonymization failed' }
        foreach ($line in ($text -split "`n")) {
            if ([string]::IsNullOrWhiteSpace($line)) { continue }
            $row = $line | ConvertFrom-Json
            $rows += [pscustomobject]@{ File=$file.Name; Row=$row }
        }
    }
    return $rows
}
$before = @(Read-LogRows)
$events = @($before | Where-Object { $_.Row.type -eq 'event' })
if ($events.Count -ne 24) { throw 'Events not flushed before completion packet' }
$structureFiles = @()
foreach ($marker in @('SERVER_REFERENCE_STRUCTURE_TEST','SERVER_REGISTER_STRUCTURE_TEST')) {
    $found = @($before | Where-Object { ($_.Row | ConvertTo-Json -Compress) -like "*$marker*" })
    if ($found.Count -ne 1) { throw "Structural error duplicated or lost: $marker" }
    $structureFiles += $found[0].File
}
if ($structureFiles[0] -eq $structureFiles[1]) { throw 'Structural errors not separated' }
$packet = (Invoke-COMMethod $processor 'ВыполнитьСамопроверкуСерверныхЖурналов' @($folder, $true)) | ConvertFrom-Json
if (-not $packet.ЗаписаноНаСервере -or -not $packet.ОшибкаСерверногоВызова -or $packet.Файлы.Count -ne 0) {
    throw 'Invalid server completion packet; client must not write files'
}
$after = @(Read-LogRows)
$compact = @($after | Where-Object { $_.File -like '00-diagnostic-compact-*' })
$footer = @($compact | Where-Object { $_.Row.type -eq 'footer' })
$structure = @($compact | Where-Object { $_.Row.type -eq 'structure_file_summary' -and $_.Row.eventCount -eq 21 })
if ($footer.Count -ne 1 -or $footer[0].Row.eventOccurrenceCount -ne 25 -or
    $footer[0].Row.totalErrorCount -ne 4 -or $structure.Count -ne 1 -or $structure[0].Row.errorCount -ne 1) {
    throw 'Server compact totals or structural counters changed'
}
$eventsAfter = @($after | Where-Object { $_.Row.type -eq 'event' -and -not $_.Row.PSObject.Properties['occurrences'] })
if ($eventsAfter.Count -ne 25) { throw 'Incomplete server exception journal' }
foreach ($marker in @('SERVER_REFERENCE_STRUCTURE_TEST','SERVER_REGISTER_STRUCTURE_TEST')) {
    $found = @($after | Where-Object { ($_.Row | ConvertTo-Json -Compress) -like "*$marker*" })
    if ($found.Count -ne 1) { throw "Structural error duplicated in compact log: $marker" }
}
[ordered]@{ Выполнено=$true; СобытийДоЗавершения=$events.Count; СобытийПослеОшибки=$eventsAfter.Count; Каталог=$folder; ЗаписейИБ=0 } | ConvertTo-Json -Compress
