[CmdletBinding()]
param(
    [string]$InfoBase = 'C:\1c-dbs\.tmp-deferred-init-session-20260923',
    [string]$ExternalProcessor = (Join-Path $PSScriptRoot '..\build\research-deferred-initialization\COMМиграторДанных.epf')
)
$ErrorActionPreference = 'Stop'
if ((Split-Path -Leaf $InfoBase) -notlike '.tmp-*') { throw 'Dedicated test IB required.' }
function M($t, $n, [object[]]$a = @()) { return ,$t.GetType().InvokeMember($n, [Reflection.BindingFlags]::InvokeMethod, $null, $t, $a) }
function P($t, $n) { return ,$t.GetType().InvokeMember($n, [Reflection.BindingFlags]::GetProperty, $null, $t, $null) }
function S($t, $n, $v) { $t.GetType().InvokeMember($n, [Reflection.BindingFlags]::SetProperty, $null, $t, @($v)) | Out-Null }
$c = (New-Object -ComObject V85.COMConnector).Connect('File="' + $InfoBase + '";')
$protection = M $c NewObject @('UnsafeOperationProtectionDescription')
S $protection UnsafeOperationWarnings $false
$epfPath = [IO.Path]::GetFullPath($ExternalProcessor)
. (Join-Path $PSScriptRoot 'assert-migrator-version.ps1')
foreach ($client in @($false, $true)) {
    $epf = M (P $c ExternalDataProcessors) Create @($epfPath, $false, $protection)
    Assert-MigratorVersion -Processor $epf
    $folder = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot ('..\build\unified-logs-' + [guid]::NewGuid().ToString('N'))))
    $packet = (M $epf 'ВыполнитьСамопроверкуЕдиногоКомплектаЖурналов' @($folder, $client)) | ConvertFrom-Json
    $files = @{}
    if ($client) {
        foreach ($file in $packet.Файлы) { $files[$file.ИмяФайла] = $file.Строки }
    } else {
        foreach ($file in Get-ChildItem -LiteralPath $folder -Filter '*.jsonl') { $files[$file.Name] = @(Get-Content -LiteralPath $file.FullName) }
    }
    foreach ($prefix in @('bsp-update-state-', '00-diagnostic-summary-', 'reference-structure-mismatches-', 'metadata-identifier-map-')) {
        $names = @($files.Keys | Where-Object { $_.StartsWith($prefix) })
        if ($names.Count -ne 1) { throw "Expected one $prefix file, got $($names.Count): $($files.Keys)" }
        $lines = $files[$names[0]]
        if (($lines -join '') -match 'unified-secret') { throw 'Secret leaked.' }
        $rows = @($lines | ForEach-Object { $_ | ConvertFrom-Json })
        if (@($rows | Where-Object type -eq header).Count -ne 1 -or @($rows | Where-Object type -eq footer).Count -ne 1) { throw 'Multiple headers/footers or missing final footer.' }
        if ($prefix -ne '00-diagnostic-summary-') {
            $events = @($rows | Where-Object type -eq event)
            $expectedCount = if ($prefix -eq 'metadata-identifier-map-') { 6 } else { 3 }
            if ($events.Count -ne $expectedCount -or ($events.seq -join ',') -ne ((1..$expectedCount) -join ',')) { throw 'Lost, duplicated, or renumbered events.' }
            if ($rows[-1].eventCount -ne $expectedCount) { throw 'Wrong total.' }
            if ($prefix -eq 'metadata-identifier-map-') {
                $snapshots = @($events | Where-Object message -eq 'Состояние главного узла РИБ приёмника.')
                $errors = @($events | Where-Object message -eq 'UNIFIED_METADATA_TEST')
                if ($snapshots.Count -ne 3 -or $errors.Count -ne 3) { throw 'Missing RIB snapshots or metadata errors.' }
                foreach ($snapshot in $snapshots) {
                    if ($snapshot.details -notmatch '^stage=BeforeIdentifierRefresh; targetFingerprint=sha256:[A-Za-z0-9+/]{43}=; platformMainNodeSet=(true|false); savedMainNodeSet=(true|false); savedMainNodeType=[^;]+; bspDetachPending=(true|false)$') {
                        throw 'Incomplete RIB snapshot.'
                    }
                    $pending = $Matches[1] -eq 'false' -and $Matches[2] -eq 'true'
                    if (($Matches[3] -eq 'true') -ne $pending) { throw 'Incorrect pending-detach status.' }
                }
                foreach ($event in $errors) {
                    if ($event.details -notlike '*Справочник "Идентификаторы объектов метаданных"*' -or
                        $event.details -notlike '*Справочник "Идентификаторы объектов расширений"*') {
                        throw 'Metadata catalog names were redacted.'
                    }
                    if ($event.details -match 'private-(catalog|record|password)-value|52b195bb-d82e-40aa-a7fa-d4a57a4c3612' -or
                        $event.details -notlike '*Справочник "<redacted>"*' -or
                        $event.details -notlike '*<redacted-uuid>*') {
                        throw 'Redaction failed for the metadata diagnostic.'
                    }
                }
            }
        } elseif (@($rows | Where-Object type -eq section_start).Count -ne 3) { throw 'Lost phase boundaries.' }
    }
}
@{passed=$true; server=$true; client=$true; phases=3; oneFilePerChannel=$true; sequentialEvents=$true; anonymization=$true} | ConvertTo-Json
