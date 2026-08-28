[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$SourceInfoBase,

    [Parameter(Mandatory = $true)]
    [string]$TargetInfoBase,

    [Parameter(Mandatory = $true)]
    [string]$ExternalProcessor,

    [string]$COMConnector = 'V85.COMConnector',

    [ValidateSet('ReferenceShells', 'ObjectData', 'Constants', 'Full')]
    [string]$Phase = 'ReferenceShells',

    [switch]$SeedSyntheticCatalog,

    [string]$SyntheticCatalogName = 'Валюты'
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

$sourcePath = [System.IO.Path]::GetFullPath($SourceInfoBase)
$targetPath = [System.IO.Path]::GetFullPath($TargetInfoBase)
$sourceName = [System.IO.Path]::GetFileName($sourcePath.TrimEnd('\'))
$targetName = [System.IO.Path]::GetFileName($targetPath.TrimEnd('\'))
if ($sourcePath -eq $targetPath) {
    throw 'Источник и приемник write-smoke совпадают.'
}
if (-not $sourceName.StartsWith('.tmp-', [System.StringComparison]::OrdinalIgnoreCase) -or
    -not $targetName.StartsWith('.tmp-', [System.StringComparison]::OrdinalIgnoreCase)) {
    throw 'Write-smoke разрешен только между базами, каталоги которых начинаются с .tmp-.'
}
if (-not (Test-Path -LiteralPath (Join-Path $sourcePath '1Cv8.1CD') -PathType Leaf) -or
    -not (Test-Path -LiteralPath (Join-Path $targetPath '1Cv8.1CD') -PathType Leaf)) {
    throw 'Для write-smoke нужны две существующие файловые базы 1С.'
}
if (-not (Test-Path -LiteralPath $ExternalProcessor -PathType Leaf)) {
    throw "EPF не найден: $ExternalProcessor"
}

$sourceConnectionString = 'File="' + $sourcePath.Replace('"', '""') + '";'
$targetConnectionString = 'File="' + $targetPath.Replace('"', '""') + '";'
$runRoot = Join-Path ([System.IO.Path]::GetDirectoryName($targetPath)) (
    '.tmp-write-phase-logs-' + (Get-Date -Format 'yyyyMMdd-HHmmss'))
$run1Log = Join-Path $runRoot 'run-1'
$run2Log = Join-Path $runRoot 'run-2'

$connector = New-Object -ComObject $COMConnector
if ($SeedSyntheticCatalog) {
    $seedStage = 'connect source'
    try {
        $sourceForSeed = $connector.Connect($sourceConnectionString)
        $seedStage = 'create query'
        $seedQueryText = @"
ВЫБРАТЬ ПЕРВЫЕ 1
    МиграторSeed.Ссылка КАК Ссылка
ИЗ Справочник.$SyntheticCatalogName КАК МиграторSeed
ГДЕ МиграторSeed.Код = &Код
"@
        $seedQuery = Invoke-COMMethod $sourceForSeed 'NewObject' @('Query', $seedQueryText)
        $seedStage = 'set query parameter'
        Invoke-COMMethod $seedQuery 'SetParameter' @('Код', 'Z99') | Out-Null
        $seedStage = 'execute query'
        $seedResult = Invoke-COMMethod $seedQuery 'Execute'
        $seedSelection = Invoke-COMMethod $seedResult 'Select'
        $seedExists = Invoke-COMMethod $seedSelection 'Next'
        if (-not $seedExists) {
            $seedStage = 'get catalogs'
            $sourceCatalogs = Get-COMProperty $sourceForSeed 'Catalogs'
            $seedStage = 'get catalog manager'
            $seedManager = Get-COMProperty $sourceCatalogs $SyntheticCatalogName
            $seedStage = 'create item'
            $seedObject = Invoke-COMMethod $seedManager 'CreateItem'
            $seedStage = 'set exchange mode'
            $seedExchangeData = Get-COMProperty $seedObject 'DataExchange'
            Set-COMProperty $seedExchangeData 'Load' $true
            $seedStage = 'set fields'
            Set-COMProperty $seedObject 'Code' 'Z99'
            Set-COMProperty $seedObject 'Description' 'MIGRATOR IDEMPOTENCY SMOKE'
            $seedStage = 'write item'
            Invoke-COMMethod $seedObject 'Write' | Out-Null
        }
    } catch {
        throw "Не удалось подготовить синтетическую строку ($seedStage): $($_.Exception.Message)"
    }
}
$target = $connector.Connect($targetConnectionString)
$protection = Invoke-COMMethod $target 'NewObject' @('UnsafeOperationProtectionDescription')
Set-COMProperty $protection 'UnsafeOperationWarnings' $false
$externalProcessors = Get-COMProperty $target 'ExternalDataProcessors'
$processor = Invoke-COMMethod $externalProcessors 'Create' @(
    $ExternalProcessor, $false, $protection)

function Invoke-WritePhase {
    param([string]$LogDirectory)
    $mapping = Invoke-COMMethod $processor 'СоздатьТаблицуСоответствий'
    $source = Invoke-COMMethod $processor 'ОткрытьИсточникДляДиагностики' @(
        $sourceConnectionString, '', '', $COMConnector)
    if ($Phase -eq 'Constants') {
        return Invoke-COMMethod $processor 'ВыполнитьПереносКонстант' @(
            $sourceConnectionString, '', '', $COMConnector, $mapping,
            '', $LogDirectory, $source)
    }
    if ($Phase -eq 'ObjectData') {
        return Invoke-COMMethod $processor 'ВыполнитьЗаполнениеСсылочныхОбъектов' @(
            $sourceConnectionString, '', '', $COMConnector, $mapping,
            '', $LogDirectory, $source)
    }
    if ($Phase -eq 'Full') {
        return Invoke-COMMethod $processor 'ВыполнитьБазовыйПолныйТестЗаписи' @(
            $sourceConnectionString, '', '', $COMConnector, $mapping,
            '', $LogDirectory, 500, $source)
    }
    return Invoke-COMMethod $processor 'ВыполнитьСозданиеСсылочныхОбъектов' @(
            $sourceConnectionString, '', '', $COMConnector, $mapping,
            '', $LogDirectory, 500, $source)
}

$first = Invoke-WritePhase $run1Log
$second = Invoke-WritePhase $run2Log

function Get-WriteStats {
    param($Result)
    if ($Phase -ne 'Full') {
        return [pscustomobject]@{
            Read = Get-COMProperty $Result 'СтрокПрочитано'
            Created = Get-COMProperty $Result 'СтрокСоздано'
            Existing = Get-COMProperty $Result 'СтрокУжеСуществовало'
            Errors = Get-COMProperty $Result 'ОшибокЗаписи'
            Allowed = Get-COMProperty $Result 'ЗаписьРазрешена'
        }
    }
    $shells = Get-COMProperty $Result 'ReferenceShells'
    $objectData = Get-COMProperty $Result 'ObjectData'
    $constants = Get-COMProperty $Result 'Constants'
    return [pscustomobject]@{
        Read = (Get-COMProperty $shells 'СтрокПрочитано') +
            (Get-COMProperty $objectData 'СтрокПрочитано') +
            (Get-COMProperty $constants 'СтрокПрочитано')
        Created = (Get-COMProperty $shells 'СтрокСоздано') +
            (Get-COMProperty $objectData 'СтрокСоздано') +
            (Get-COMProperty $constants 'СтрокСоздано')
        Existing = (Get-COMProperty $shells 'СтрокУжеСуществовало') +
            (Get-COMProperty $objectData 'СтрокУжеСуществовало') +
            (Get-COMProperty $constants 'СтрокУжеСуществовало')
        Errors = (Get-COMProperty $shells 'ОшибокЗаписи') +
            (Get-COMProperty $objectData 'ОшибокЗаписи') +
            (Get-COMProperty $constants 'ОшибокЗаписи')
        Allowed = (Get-COMProperty $shells 'ЗаписьРазрешена') -and
            (Get-COMProperty $objectData 'ЗаписьРазрешена') -and
            (Get-COMProperty $constants 'ЗаписьРазрешена')
    }
}

$firstStats = Get-WriteStats $first
$secondStats = Get-WriteStats $second
$firstCreated = $firstStats.Created
$secondCreated = $secondStats.Created
$firstRead = $firstStats.Read
$secondRead = $secondStats.Read
$secondExisting = $secondStats.Existing
$firstAllowed = $firstStats.Allowed
$secondAllowed = $secondStats.Allowed
if (-not $firstAllowed -or -not $secondAllowed) {
    throw 'Защитный контур не разрешил запись между различными .tmp-базами.'
}
if ($firstRead -ne $secondRead -or $secondCreated -ne 0 -or
    $secondExisting -lt $firstCreated) {
    throw "Идемпотентность не подтверждена: firstRead=$firstRead; secondRead=$secondRead; firstCreated=$firstCreated; secondCreated=$secondCreated; secondExisting=$secondExisting"
}

$logText = (Get-ChildItem -LiteralPath $runRoot -Recurse -File -Filter '*.jsonl' |
    ForEach-Object { Get-Content -LiteralPath $_.FullName -Raw -Encoding UTF8 }) -join "`n"
if ($logText -match '(?i)\b[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}\b' -or
    $logText -match '(?i)(Код|Наименование|fieldValue|rawValue)=') {
    throw 'В write-журналах обнаружен фактический UUID или значение поля.'
}

[pscustomobject]@{
    Source = $sourcePath
    Target = $targetPath
    Phase = $Phase
    FirstRead = $firstRead
    FirstCreated = $firstCreated
    FirstErrors = $firstStats.Errors
    SecondRead = $secondRead
    SecondCreated = $secondCreated
    SecondExisting = $secondExisting
    SecondErrors = $secondStats.Errors
    LogDirectory = $runRoot
} | ConvertTo-Json -Compress
