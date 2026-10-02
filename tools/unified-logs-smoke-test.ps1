[CmdletBinding()]
param([string]$InfoBase = 'C:\1c-dbs\.tmp-deferred-init-session-20260923')
$ErrorActionPreference = 'Stop'
if ((Split-Path -Leaf $InfoBase) -notlike '.tmp-*') { throw 'Dedicated test IB required.' }
function M($t, $n, [object[]]$a = @()) { return ,$t.GetType().InvokeMember($n, [Reflection.BindingFlags]::InvokeMethod, $null, $t, $a) }
function P($t, $n) { return ,$t.GetType().InvokeMember($n, [Reflection.BindingFlags]::GetProperty, $null, $t, $null) }
function S($t, $n, $v) { $t.GetType().InvokeMember($n, [Reflection.BindingFlags]::SetProperty, $null, $t, @($v)) | Out-Null }
$c = (New-Object -ComObject V85.COMConnector).Connect('File="' + $InfoBase + '";')
$protection = M $c NewObject @('UnsafeOperationProtectionDescription')
S $protection UnsafeOperationWarnings $false
$epfPath = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..\build\research-deferred-initialization\COMМиграторДанных.epf'))
foreach ($client in @($false, $true)) {
    $epf = M (P $c ExternalDataProcessors) Create @($epfPath, $false, $protection)
    $folder = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot ('..\build\unified-logs-' + [guid]::NewGuid().ToString('N'))))
    $packet = (M $epf 'ВыполнитьСамопроверкуЕдиногоКомплектаЖурналов' @($folder, $client)) | ConvertFrom-Json
    $files = @{}
    if ($client) {
        foreach ($file in $packet.Файлы) { $files[$file.ИмяФайла] = $file.Строки }
    } else {
        foreach ($file in Get-ChildItem -LiteralPath $folder -Filter '*.jsonl') { $files[$file.Name] = @(Get-Content -LiteralPath $file.FullName) }
    }
    foreach ($prefix in @('bsp-update-state-', '00-diagnostic-summary-', 'reference-structure-mismatches-')) {
        $names = @($files.Keys | Where-Object { $_.StartsWith($prefix) })
        if ($names.Count -ne 1) { throw "Expected one $prefix file, got $($names.Count): $($files.Keys)" }
        $lines = $files[$names[0]]
        if (($lines -join '') -match 'unified-secret') { throw 'Secret leaked.' }
        $rows = @($lines | ForEach-Object { $_ | ConvertFrom-Json })
        if (@($rows | Where-Object type -eq header).Count -ne 1 -or @($rows | Where-Object type -eq footer).Count -ne 1) { throw 'Multiple headers/footers or missing final footer.' }
        if ($prefix -ne '00-diagnostic-summary-') {
            $events = @($rows | Where-Object type -eq event)
            if ($events.Count -ne 3 -or ($events.seq -join ',') -ne '1,2,3') { throw 'Lost, duplicated, or renumbered events.' }
            if ($rows[-1].eventCount -ne 3) { throw 'Wrong total.' }
        } elseif (@($rows | Where-Object type -eq section_start).Count -ne 3) { throw 'Lost phase boundaries.' }
    }
}
@{passed=$true; server=$true; client=$true; phases=3; oneFilePerChannel=$true; sequentialEvents=$true; anonymization=$true} | ConvertTo-Json
