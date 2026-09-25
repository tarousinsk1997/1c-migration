[CmdletBinding()]
param(
    [string]$InfoBase = 'C:\1c-dbs\.tmp-deferred-init-session-20260923',
    [string]$ExternalProcessor = (Join-Path $PSScriptRoot '..\build\research-deferred-initialization\COMМиграторДанных.epf')
)
$ErrorActionPreference = 'Stop'
if ((Split-Path -Leaf $InfoBase) -notlike '.tmp-*') { throw 'Only disposable test databases are allowed.' }
function P($t, $n) { return ,$t.GetType().InvokeMember($n, [Reflection.BindingFlags]::GetProperty, $null, $t, $null) }
function S($t, $n, $v) { $t.GetType().InvokeMember($n, [Reflection.BindingFlags]::SetProperty, $null, $t, @($v)) | Out-Null }
function M($t, $n, [object[]]$a = @()) { return ,$t.GetType().InvokeMember($n, [Reflection.BindingFlags]::InvokeMethod, $null, $t, $a) }
$connector = New-Object -ComObject V85.COMConnector
$c = $connector.Connect('File="' + $InfoBase + '";')
$protection = M $c NewObject @('UnsafeOperationProtectionDescription')
S $protection UnsafeOperationWarnings $false
$ExternalProcessor = [IO.Path]::GetFullPath($ExternalProcessor)
$epf = M (P $c ExternalDataProcessors) Create @($ExternalProcessor, $false, $protection)
. (Join-Path $PSScriptRoot 'assert-migrator-version.ps1')
Assert-MigratorVersion -Processor $epf
$journal = M $epf СоздатьТаблицуЖурнала
$phases = @('ExchangePlanSourceDiagnostics', 'ObjectDataXDTO', 'ObjectDataCoverage',
    'ReferenceEquivalence', 'InitializationFinalization', 'RegisterInventory', 'FullWrite',
    'Preflight', 'ПроверкаРасширений', 'ВозвратЖурналовНаКлиент', 'ReferenceStructureMismatch',
    'RegisterStructureMismatch', 'Future/Phase', 'Future\Phase', 'НоваяФаза', '')
foreach ($phase in $phases) {
    $row = M $journal Add
    S $row Момент ([datetime]::Now)
    S $row Фаза $phase
    S $row Уровень 'Предупреждение'
    S $row ОбъектМетаданных ''
    S $row КлючОбъекта ''
    S $row Сообщение 'LOG_ROUTING_PROBE'
    S $row Подробности 'password=routing-test-secret'
}
$pkg = M $epf СформироватьПакетКлиентскихЖурналов @($journal, 'routing probe', $true)
$files = P $pkg Файлы
$routes = @{}
for ($i = 0; $i -lt (M $files Count); $i++) {
    $file = M $files Get @($i)
    $name = P $file ИмяФайла
    if ($name -match '99-other|[\\/:*?"<>|]|\.\.') { throw "Unsafe/other filename: $name" }
    $lines = P $file Строки
    for ($j = 0; $j -lt (M $lines Count); $j++) {
        $line = M $lines Get @($j)
        if ($line -match 'routing-test-secret') { throw 'Secret leaked.' }
        $event = $line | ConvertFrom-Json
        if ($event.type -ne 'event' -or $name.StartsWith('00-diagnostic-compact-')) { continue }
        $phase = [string]$event.phase
        if ($routes.ContainsKey($phase)) { throw "Duplicate event: $phase" }
        $routes[$phase] = $name
    }
}
if ($routes.Count -ne $phases.Count) { throw "Lost events: $($routes.Count)" }
if (($routes.Values | Sort-Object -Unique).Count -ne $phases.Count) { throw 'Different phases merged.' }
if (-not $routes['ExchangePlanSourceDiagnostics'].StartsWith('05-exchange-plan-diagnostics-')) {
    throw 'Wrong exchange diagnostic filename.'
}
$clientEpf = M (P $c ExternalDataProcessors) Create @($ExternalProcessor, $false, $protection)
$client = M $clientEpf ВыполнитьСамопроверкуКлиентскихЖурналов
if (-not (P $client Выполнено)) { throw 'Client logging regression.' }
$serverEpf = M (P $c ExternalDataProcessors) Create @($ExternalProcessor, $false, $protection)
[string]$logDir = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot ('..\build\log-routing-' + [guid]::NewGuid().ToString('N'))))
M $serverEpf ВыполнитьСамопроверкуСерверныхЖурналов @($logDir, $false) | Out-Null
M $serverEpf ВыполнитьСамопроверкуСерверныхЖурналов @($logDir, $true) | Out-Null
if (@(Get-ChildItem -LiteralPath $logDir -Filter '99-other*').Count) { throw 'Server produced other log.' }
[ordered]@{
    passed = $true; version = (M $epf ВерсияМигратора); events = $routes.Count
    distinctFiles = $routes.Count; clientLogging = $true; serverLogging = $true
    anonymization = $true; routes = $routes
} | ConvertTo-Json -Depth 5
