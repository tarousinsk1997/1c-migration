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
$policy = Invoke-COMMethod $processor 'ПолучитьПолитикуМиграции'
$connectors = Invoke-COMMethod $processor 'ПолучитьПорядокCOMСоединителей' @('Unknown.COMConnector')

$mappingColumns = Get-COMProperty $mapping 'Columns'
$analysisColumns = Get-COMProperty $analysis 'Columns'
$journalColumns = Get-COMProperty $journal 'Columns'

$result = [pscustomobject]@{
    MappingColumns = Invoke-COMMethod $mappingColumns 'Count'
    AnalysisColumns = Invoke-COMMethod $analysisColumns 'Count'
    JournalColumns = Invoke-COMMethod $journalColumns 'Count'
}

if ($result.MappingColumns -ne 3 -or $result.AnalysisColumns -ne 7 -or $result.JournalColumns -ne 7) {
    throw "Runtime-smoke test вернул неожиданную структуру: $($result | ConvertTo-Json -Compress)"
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

    Write-Output "Полный preflight пройден: объектов=$preflightObjectCount, событий=$preflightEventCount, ошибок=0"
}

Write-Output "Runtime-smoke test пройден: $($result | ConvertTo-Json -Compress)"
