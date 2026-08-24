[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$InfoBase,

    [Parameter(Mandatory = $true)]
    [string]$ExternalProcessor,

    [string]$COMConnector = 'V85.COMConnector',

    [switch]$FullPreflight
)

$ErrorActionPreference = 'Stop'

function Invoke-COMMethod {
    param($Target, [string]$Name, [object[]]$Arguments = @())
    $result = $Target.GetType().InvokeMember(
        $Name,
        [System.Reflection.BindingFlags]::InvokeMethod,
        $null,
        $Target,
        $Arguments)
    return ,$result
}

function Get-COMProperty {
    param($Target, [string]$Name)
    $result = $Target.GetType().InvokeMember(
        $Name,
        [System.Reflection.BindingFlags]::GetProperty,
        $null,
        $Target,
        $null)
    return ,$result
}

function Set-COMProperty {
    param($Target, [string]$Name, $Value)
    $Target.GetType().InvokeMember(
        $Name,
        [System.Reflection.BindingFlags]::SetProperty,
        $null,
        $Target,
        @($Value)) | Out-Null
}

if (-not (Test-Path -LiteralPath $ExternalProcessor -PathType Leaf)) {
    throw "EPF для smoke-теста не найден: $ExternalProcessor"
}

$connectionString = if ($InfoBase -match '^\s*File\s*=') {
    $InfoBase
} else {
    'File="' + $InfoBase.Replace('"', '""') + '";'
}

$connector = New-Object -ComObject $COMConnector
$connection = $connector.Connect($connectionString)

$protection = Invoke-COMMethod $connection 'NewObject' @('UnsafeOperationProtectionDescription')
Set-COMProperty $protection 'UnsafeOperationWarnings' $false

$externalProcessors = Get-COMProperty $connection 'ExternalDataProcessors'
$processor = Invoke-COMMethod $externalProcessors 'Create' @($ExternalProcessor, $false, $protection)

$mapping = Invoke-COMMethod $processor 'СоздатьТаблицуСоответствий'
$analysis = Invoke-COMMethod $processor 'СоздатьТаблицуРезультатаАнализа'
$journal = Invoke-COMMethod $processor 'СоздатьТаблицуЖурнала'
$phasePlan = Invoke-COMMethod $processor 'СформироватьПланМиграции'
$referenceMap = Invoke-COMMethod $processor 'СоздатьТаблицуКартыСсылок'
$checkpoints = Invoke-COMMethod $processor 'СоздатьТаблицуКонтрольныхТочек'
$migrationParameters = Invoke-COMMethod $processor 'СоздатьПараметрыМиграции'
$policy = Invoke-COMMethod $processor 'ПолучитьПолитикуМиграции'
$connectors = Invoke-COMMethod $processor 'ПолучитьПорядокCOMСоединителей' @('Unknown.COMConnector')

$mappingColumns = Get-COMProperty $mapping 'Columns'
$analysisColumns = Get-COMProperty $analysis 'Columns'
$journalColumns = Get-COMProperty $journal 'Columns'
$referenceMapColumns = Get-COMProperty $referenceMap 'Columns'
$checkpointColumns = Get-COMProperty $checkpoints 'Columns'

$result = [pscustomobject]@{
    MappingColumns = Invoke-COMMethod $mappingColumns 'Count'
    AnalysisColumns = Invoke-COMMethod $analysisColumns 'Count'
    JournalColumns = Invoke-COMMethod $journalColumns 'Count'
    MigrationPhases = Invoke-COMMethod $phasePlan 'Count'
    ReferenceMapColumns = Invoke-COMMethod $referenceMapColumns 'Count'
    CheckpointColumns = Invoke-COMMethod $checkpointColumns 'Count'
}

if ($result.MappingColumns -ne 3 -or $result.AnalysisColumns -ne 7 -or $result.JournalColumns -ne 7 -or
    $result.MigrationPhases -ne 7 -or $result.ReferenceMapColumns -ne 7 -or $result.CheckpointColumns -ne 7) {
    throw "Runtime-smoke test вернул неожиданную структуру: $($result | ConvertTo-Json -Compress)"
}

if ((Get-COMProperty $migrationParameters 'РазмерПорции') -le 0 -or
    -not (Get-COMProperty $migrationParameters 'ОстанавливатьПослеОшибкиФазы')) {
    throw 'Нарушены безопасные параметры многофазной миграции.'
}

$loadMode = Get-COMProperty $policy 'ОбменДаннымиЗагрузка'
$repostDocuments = Get-COMProperty $policy 'ПерепроводитьДокументы'
$recalculateMovements = Get-COMProperty $policy 'ПересчитыватьДвижения'
$fallbackConnector = Get-COMProperty $policy 'РезервныйCOMСоединитель'
$connectorCount = Invoke-COMMethod $connectors 'Count'
$v83Fallback = Invoke-COMMethod $connectors 'Get' @(1)
if (-not $loadMode -or $repostDocuments -or $recalculateMovements -or
    $fallbackConnector -ne 'V83.COMConnector' -or $connectorCount -lt 2 -or $v83Fallback -ne 'V83.COMConnector') {
    throw 'Нарушена обязательная политика миграции: только режим загрузки, без перепроведения и пересчета движений.'
}

if ($FullPreflight) {
    $logProbe = [System.IO.Path]::ChangeExtension(
        [System.IO.Path]::GetFullPath($ExternalProcessor), '.smoke.jsonl')
    Invoke-COMMethod $processor 'НачатьОперативныйЖурнал' @($logProbe, 'File="probe";Pwd=must-not-leak;') | Out-Null
    $preflight = Invoke-COMMethod $processor 'ВыполнитьПредварительныйАнализ' @(
        $connectionString, '', '', $COMConnector, $mapping)
    $preflightObjects = Get-COMProperty $preflight 'Объекты'
    $preflightJournal = Get-COMProperty $preflight 'Журнал'
    $preflightHasErrors = Get-COMProperty $preflight 'ЕстьОшибки'
    $preflightObjectCount = Invoke-COMMethod $preflightObjects 'Count'
    $preflightEventCount = Invoke-COMMethod $preflightJournal 'Count'

    if ($preflightHasErrors -or $preflightObjectCount -eq 0) {
        throw "Полный preflight на идентичной конфигурации не пройден: объектов=$preflightObjectCount, событий=$preflightEventCount, ошибки=$preflightHasErrors"
    }

    $probeMetadata = Invoke-COMMethod $preflightObjects 'Get' @(0)
    $probeSourceName = Get-COMProperty $probeMetadata 'ПолноеИмяИсточника'
    $probeTargetName = Get-COMProperty $probeMetadata 'ПолноеИмяПриемника'
    $probeCount = Invoke-COMMethod $processor 'ПолучитьКоличествоЗаписей' @(
        $connectionString, $probeSourceName, $probeTargetName, '', '', $COMConnector)
    if (-not (Get-COMProperty $probeCount 'Совпадает')) {
        throw "Read-only сверка количества не пройдена для $probeSourceName"
    }

    $predefinedMapResult = Invoke-COMMethod $processor 'ПостроитьКартуПредопределенныхСсылок' @(
        $connectionString, '', '', $COMConnector, $mapping, $preflight, 50)
    $predefinedLinks = Get-COMProperty $predefinedMapResult 'Ссылки'
    $predefinedHasErrors = Get-COMProperty $predefinedMapResult 'ЕстьОшибки'
    $predefinedCount = Invoke-COMMethod $predefinedLinks 'Count'
    if ($predefinedHasErrors -or $predefinedCount -eq 0) {
        throw "Карта предопределенных ссылок на идентичной конфигурации не построена: ссылок=$predefinedCount, ошибки=$predefinedHasErrors"
    }

    Invoke-COMMethod $processor 'ЗавершитьОперативныйЖурнал' @($true) | Out-Null
    $logLines = Get-Content -LiteralPath $logProbe -Encoding UTF8
    if ($logLines.Count -lt 4 -or ($logLines -join "`n") -match 'must-not-leak' -or
        ($logLines -join "`n") -notmatch '<redacted>') {
        throw "Компактный JSONL-журнал не прошел проверку полноты или удаления секретов: $logProbe"
    }
    foreach ($logLine in $logLines) {
        $null = $logLine | ConvertFrom-Json
    }
    Remove-Item -LiteralPath $logProbe -Force

    Write-Output "Полный preflight пройден: объектов=$preflightObjectCount, событий=$preflightEventCount, ошибок=0; предопределенных ссылок=$predefinedCount; счетчик $probeSourceName совпал"
}

Write-Output "Runtime-smoke test пройден: $($result | ConvertTo-Json -Compress)"
