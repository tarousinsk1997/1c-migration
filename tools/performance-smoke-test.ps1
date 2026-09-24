[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$InfoBase,
    [string]$ExternalProcessor = (Join-Path $PSScriptRoot '..\build\research-deferred-initialization\COMМиграторДанных.epf'),
    [string]$COMConnector = 'V85.COMConnector'
)

# The BSL self-test creates only in-memory values and synthetic references.
# It neither writes catalog objects nor starts migration phases.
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
if ((Get-COMProperty (Invoke-COMMethod $processor 'ВыполнитьСамопроверкуРежимовХранилища' @($connection)) 'Выполнено') -ne $true) { throw 'Storage modes failed' }
if ((Invoke-COMMethod $processor 'ОбходСодержимогоХранилищРазрешен') -ne $false) { throw 'Storage traversal must default to OFF' }
$packet = (Invoke-COMMethod $processor 'ВыполнитьСамопроверкуЗамеровПроизводительности') | ConvertFrom-Json
$metrics = @()
foreach ($file in $packet.Файлы) {
    foreach ($line in $file.Строки) {
        if ($line.Contains('performance-secret')) { throw 'Anonymization failed' }
        $row = $line | ConvertFrom-Json
        if ($row.type -eq 'event' -and $row.phase -eq 'Performance') {
            if (-not $file.ИмяФайла.StartsWith('00-performance-')) { throw 'Timing routed to wrong file' }
            $metrics += $row.details | ConvertFrom-Json
        }
    }
}
$completed = @($metrics | Where-Object status -ne 'started')
if ($metrics.Count -ne 8 -or $completed.Count -ne 4) { throw 'Missing timing start/end' }
$type = $completed | Where-Object scope -eq 'reference_type'
if ($type.counters.СтрокПрочитано -ne 3 -or $type.counters.XDTOFallback -ne 2 -or $type.status -ne 'completed_with_errors') { throw 'Incorrect type counters' }
$skip = $completed | Where-Object status -eq 'skipped_checkpoint'
if (@($skip.counters.PSObject.Properties).Count -ne 0) { throw 'Historical checkpoint rows counted as current work' }
$failed = $completed | Where-Object { $_.phase -eq 'FullWrite' -and $_.status -eq 'failed' }
if (-not $failed) { throw 'Early phase failure missing' }
foreach ($row in $completed) { if ($row.elapsedMs -lt 0) { throw 'Negative duration' } }
[ordered]@{Выполнено=$true;Замеров=$completed.Count;РежимовХранилища=2;ЗаписейИБ=0} | ConvertTo-Json -Compress
