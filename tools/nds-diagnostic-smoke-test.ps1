[CmdletBinding()]
param(
    [string]$InfoBase = 'C:\1c-dbs\.tmp-deferred-init-session-20260923',
    [string]$SourceInfoBase = 'C:\1c-dbs\.tmp-deferred-init-history-source-20260929',
    [string]$ExternalProcessor = 'C:\gitlab-repos\1c-migrator-custom\build\ret-analysis-20260930\nds.epf',
    [string]$OutputDirectory = 'C:\gitlab-repos\1c-migrator-custom\build\ret-analysis-20260930'
)
$ErrorActionPreference = 'Stop'
foreach ($path in @($InfoBase, $SourceInfoBase)) {
    if ((Split-Path -Leaf $path) -notlike '.tmp-deferred-init-*') { throw 'Dedicated test database required.' }
}
function M($t, $n, [object[]]$a = @()) { return ,$t.GetType().InvokeMember($n, [Reflection.BindingFlags]::InvokeMethod, $null, $t, $a) }
function P($t, $n) { return ,$t.GetType().InvokeMember($n, [Reflection.BindingFlags]::GetProperty, $null, $t, $null) }
function S($t, $n, $v) { $t.GetType().InvokeMember($n, [Reflection.BindingFlags]::SetProperty, $null, $t, @($v)) | Out-Null }
function Open-Processor($connection) {
    $protection = M $connection 'NewObject' @('UnsafeOperationProtectionDescription')
    S $protection 'UnsafeOperationWarnings' $false
    return ,(M (P $connection 'ExternalDataProcessors') 'Create' @($ExternalProcessor, $false, $protection))
}
$target = (New-Object -ComObject V85.COMConnector).Connect('File="' + $InfoBase + '";')
$source = (New-Object -ComObject V85.COMConnector).Connect('File="' + $SourceInfoBase + '";')
$processor = Open-Processor $target
$sourceProcessor = Open-Processor $source
. (Join-Path $PSScriptRoot 'assert-migrator-version.ps1')
Assert-MigratorVersion -Processor $processor
Assert-MigratorVersion -Processor $sourceProcessor
$missing = M $processor 'СнимокОкругленияНДС' @('aa935f6e-3f8d-4459-a6ec-c5f0600bba7b')
if ((M (P $missing 'Ошибки') 'Count') -ne 1) { throw 'Missing document must be explicit.' }
M $target 'BeginTransaction' | Out-Null
try {
    M $source 'BeginTransaction' | Out-Null
    try {
        $reference = M $processor 'ПодготовитьОперациюДляСамопроверкиНДС' @($false)
        M $sourceProcessor 'ПодготовитьОперациюДляСамопроверкиНДС' | Out-Null
        $result = M $processor 'ДиагностикаОкругленияНДС' @($reference, $source)
        $html = [string](P $result 'HTML')
        [IO.File]::WriteAllText((Join-Path $OutputDirectory 'nds-smoke.html'), $html, [Text.UTF8Encoding]::new($false))
        $json = [string](P $result 'JSON')
        [IO.File]::WriteAllText((Join-Path $OutputDirectory 'nds-smoke.json'), $json, [Text.UTF8Encoding]::new($false))
        $data = $json | ConvertFrom-Json
        foreach ($side in @('Источник', 'Приемник')) {
            $snapshot = P $result $side
            $errors = P $snapshot 'Ошибки'
            $errorCount = M $errors 'Count'
            for ($i=0; $i -lt $errorCount; $i++) { Write-Output ($side + ': ' + (M $errors 'Get' @($i))) }
        }
        if ($html.Contains('PRIVATE_NDS_FIXTURE')) { throw 'Private name leaked into report.' }
        if ($html.Contains('Проверка неполная')) { throw 'Native snapshot failed; see diagnostics above.' }
        if (-not $html.Contains('Документов с различиями: 1')) { throw 'Changed document not detected.' }
        if ([decimal]$data.Источник.Итоги.СохраненнаяСумма99_09_68_02 -ne [decimal]'-0.18' -or [decimal]$data.Приемник.Итоги.СохраненнаяСумма99_09_68_02 -ne [decimal]'0.24') { throw 'Saved rounding values lost.' }
        if ([decimal]$data.Приемник.Итоги.ОборотКтМинусДт - [decimal]$data.Источник.Итоги.ОборотКтМинусДт -ne [decimal]'0.42') { throw 'Wrong turnover delta.' }
        if ($data.Источник.Итоги.Строк68_02 -ne 2 -or $data.Приемник.Итоги.Строк68_02 -ne 2) { throw 'Period filter failed.' }
        # A matched total must not suppress a difference in the underlying rows.
        $left = P $result 'Источник'; $right = P $result 'Приемник'
        $key = @($data.Источник.Документы.PSObject.Properties.Name)[0]
        $leftDoc = M (P $left 'Документы') 'Get' @($key)
        $rightDoc = M (P $right 'Документы') 'Get' @($key)
        if ((P $leftDoc 'Исключено') -ne 1) { throw 'Cash-account exclusion failed.' }
        S $rightDoc 'Оборот' (P $leftDoc 'Оборот')
        M (P $right 'Параметры') 'Insert' @('TestEscape','<script>alert(1)</script>') | Out-Null
        $changed = [string](M $processor 'HTMLДиагностикиНДС' @($left,$right))
        if (-not $changed.Contains('Документов с различиями: 1')) { throw 'Equal totals concealed changed rows.' }
        if ($changed.Contains('<script>') -or -not $changed.Contains('&lt;script&gt;')) { throw 'Unsafe HTML interpolation.' }
        $summary = [ordered]@{ passed=$true; nativeQueries=$true; sourceCOM=$true; delta042=$true; exclusionsAndPeriod=$true; rowDifferenceWithEqualTotals=$true; htmlEscaped=$true; missingDocumentReported=$true; fixtureRolledBack=$true }
        $summary | ConvertTo-Json | Set-Content -LiteralPath (Join-Path $OutputDirectory 'nds-smoke-result.json') -Encoding utf8
        $summary | ConvertTo-Json
    } finally { M $source 'RollbackTransaction' | Out-Null }
} finally { M $target 'RollbackTransaction' | Out-Null }
