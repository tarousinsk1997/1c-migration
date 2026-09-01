[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$SourceInfoBase,

    [Parameter(Mandatory = $true)]
    [string]$TargetInfoBase,

    [Parameter(Mandatory = $true)]
    [string]$ExternalProcessor,

    [string]$COMConnector = 'V85.COMConnector',

    [string]$SourceUser = '',

    [string]$SourcePassword = '',

    [string]$TargetUser = '',

    [string]$TargetPassword = '',

    [ValidateSet('ReferenceShells', 'ObjectData', 'Constants', 'Registers', 'RegisterInventory', 'Recalculations', 'RegisterTotals', 'Sequences', 'ExchangeRegistrations', 'NumberingState', 'SystemStorages', 'AdministrativeData', 'FinalValidation', 'PlatformUsers', 'Full')]
    [string]$Phase = 'ReferenceShells',

    [switch]$SeedSyntheticCatalog,

    [switch]$SeedSuppliedProfileIdentity,

    [switch]$UseFullXDTO,

    [bool]$WriteMismatchedRegisters = $true,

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
$sourceDirectConnectionString = $sourceConnectionString
if (-not [string]::IsNullOrWhiteSpace($SourceUser)) {
    $sourceDirectConnectionString += 'Usr="' + $SourceUser.Replace('"', '""') + '";'
    $sourceDirectConnectionString += 'Pwd="' + $SourcePassword.Replace('"', '""') + '";'
}
$targetConnectionString = 'File="' + $targetPath.Replace('"', '""') + '";'
$targetDirectConnectionString = $targetConnectionString
if (-not [string]::IsNullOrWhiteSpace($TargetUser)) {
    $targetDirectConnectionString += 'Usr="' + $TargetUser.Replace('"', '""') + '";'
    $targetDirectConnectionString += 'Pwd="' + $TargetPassword.Replace('"', '""') + '";'
}
$runRoot = Join-Path ([System.IO.Path]::GetDirectoryName($targetPath)) (
    '.tmp-write-phase-logs-' + (Get-Date -Format 'yyyyMMdd-HHmmss'))
$run1Log = Join-Path $runRoot 'run-1'
$run2Log = Join-Path $runRoot 'run-2'

$connector = New-Object -ComObject $COMConnector
$suppliedProfileKeyText = $null
$sourceSuppliedProfileRefText = $null
$targetSuppliedProfileRefText = $null

function Get-SuppliedProfileByKey {
    param($Connection, $StableKey)

    $queryText = @"
ВЫБРАТЬ ПЕРВЫЕ 2
    МиграторПрофиль.Ссылка КАК Ссылка
ИЗ Справочник.ПрофилиГруппДоступа КАК МиграторПрофиль
ГДЕ МиграторПрофиль.ИдентификаторПоставляемыхДанных = &СтабильныйКлюч
"@
    $query = Invoke-COMMethod $Connection 'NewObject' @('Query', $queryText)
    Invoke-COMMethod $query 'SetParameter' @('СтабильныйКлюч', $StableKey) | Out-Null
    $selection = Invoke-COMMethod (Invoke-COMMethod $query 'Execute') 'Select'
    if (-not (Invoke-COMMethod $selection 'Next')) {
        return $null
    }
    $result = Get-COMProperty $selection 'Ссылка'
    if (Invoke-COMMethod $selection 'Next') {
        throw 'Синтетическому стабильному ключу соответствуют несколько профилей.'
    }
    return $result
}

function New-SuppliedProfileForSmoke {
    param($Connection, $StableKey)

    $catalogs = Get-COMProperty $Connection 'Catalogs'
    $manager = Get-COMProperty $catalogs 'ПрофилиГруппДоступа'
    $profile = Invoke-COMMethod $manager 'CreateItem'
    $exchangeData = Get-COMProperty $profile 'DataExchange'
    Set-COMProperty $exchangeData 'Load' $true
    Set-COMProperty $profile 'Description' 'MIGRATOR STABLE IDENTITY SMOKE'
    Set-COMProperty $profile 'ИдентификаторПоставляемыхДанных' $StableKey
    Invoke-COMMethod $profile 'Write' | Out-Null
    return Get-SuppliedProfileByKey $Connection $StableKey
}

if ($SeedSuppliedProfileIdentity) {
    $profileSeedStage = 'connect source and target'
    try {
        $sourceForProfileSeed = $connector.Connect($sourceDirectConnectionString)
        $targetForProfileSeed = $connector.Connect($targetDirectConnectionString)
        $suppliedProfileKeyText = [guid]::NewGuid().ToString()
        $profileSeedStage = 'create stable key values'
        $sourceStableKey = Invoke-COMMethod $sourceForProfileSeed 'NewObject' @(
            'UUID', $suppliedProfileKeyText)
        $targetStableKey = Invoke-COMMethod $targetForProfileSeed 'NewObject' @(
            'UUID', $suppliedProfileKeyText)
        $profileSeedStage = 'seed source profile'
        $sourceSuppliedProfile = New-SuppliedProfileForSmoke `
            $sourceForProfileSeed $sourceStableKey
        $profileSeedStage = 'seed target profile'
        $targetSuppliedProfile = New-SuppliedProfileForSmoke `
            $targetForProfileSeed $targetStableKey
        if ($null -eq $sourceSuppliedProfile -or $null -eq $targetSuppliedProfile) {
            throw 'Синтетический поставляемый профиль не записан.'
        }
        $profileSeedStage = 'compare initial references'
        $sourceSuppliedProfileRefText = Invoke-COMMethod `
            $sourceForProfileSeed 'XMLString' @($sourceSuppliedProfile)
        $targetSuppliedProfileRefText = Invoke-COMMethod `
            $targetForProfileSeed 'XMLString' @($targetSuppliedProfile)
        if ($sourceSuppliedProfileRefText -eq $targetSuppliedProfileRefText) {
            throw 'Синтетические профили неожиданно получили одинаковые ссылки.'
        }
    } catch {
        throw "Не удалось подготовить разные ссылки поставляемого профиля ($profileSeedStage): $($_.Exception.Message)"
    }
}

if ($SeedSyntheticCatalog) {
    $seedStage = 'connect source'
    try {
        $sourceForSeed = $connector.Connect($sourceDirectConnectionString)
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
$target = $connector.Connect($targetDirectConnectionString)
$protection = Invoke-COMMethod $target 'NewObject' @('UnsafeOperationProtectionDescription')
Set-COMProperty $protection 'UnsafeOperationWarnings' $false
$externalProcessors = Get-COMProperty $target 'ExternalDataProcessors'
$processor = Invoke-COMMethod $externalProcessors 'Create' @(
    $ExternalProcessor, $false, $protection)
Invoke-COMMethod $processor 'УстановитьИспользованиеПолногоXDTO' @([bool]$UseFullXDTO) | Out-Null
Invoke-COMMethod $processor 'УстановитьЗаписьРегистровПриНесоответствииСтруктуры' @(
    [bool]$WriteMismatchedRegisters) | Out-Null

function Invoke-WritePhase {
    param([string]$LogDirectory)
    $mapping = Invoke-COMMethod $processor 'СоздатьТаблицуСоответствий'
    $source = Invoke-COMMethod $processor 'ОткрытьИсточникДляДиагностики' @(
        $sourceConnectionString, $SourceUser, $SourcePassword, $COMConnector)
    if ($Phase -eq 'Constants') {
        return Invoke-COMMethod $processor 'ВыполнитьПереносКонстант' @(
            $sourceConnectionString, $SourceUser, $SourcePassword, $COMConnector, $mapping,
            '', $LogDirectory, $source)
    }
    if ($Phase -eq 'ObjectData') {
        return Invoke-COMMethod $processor 'ВыполнитьЗаполнениеСсылочныхОбъектов' @(
            $sourceConnectionString, $SourceUser, $SourcePassword, $COMConnector, $mapping,
            '', $LogDirectory, $source)
    }
    if ($Phase -eq 'Registers') {
        return Invoke-COMMethod $processor 'ВыполнитьПереносРегистров' @(
            $sourceConnectionString, $SourceUser, $SourcePassword, $COMConnector, $mapping,
            '', $LogDirectory, $source)
    }
    if ($Phase -eq 'RegisterInventory') {
        return Invoke-COMMethod $processor 'ВыполнитьИнвентаризациюЗаписейРегистров' @(
            $sourceConnectionString, $SourceUser, $SourcePassword, $COMConnector, $mapping,
            '', $LogDirectory, $source)
    }
    if ($Phase -eq 'Recalculations') {
        return Invoke-COMMethod $processor 'ВыполнитьПереносПерерасчетовРегистровРасчета' @(
            $sourceConnectionString, $SourceUser, $SourcePassword, $COMConnector, $mapping,
            '', $LogDirectory, $source)
    }
    if ($Phase -eq 'RegisterTotals') {
        return Invoke-COMMethod $processor 'ВыполнитьПересчетИтоговРегистров' @(
            $sourceConnectionString, $SourceUser, $SourcePassword, $COMConnector, $mapping,
            '', $LogDirectory, $source)
    }
    if ($Phase -eq 'Sequences') {
        return Invoke-COMMethod $processor 'ВыполнитьПереносПоследовательностей' @(
            $sourceConnectionString, $SourceUser, $SourcePassword, $COMConnector, $mapping,
            '', $LogDirectory, $source)
    }
    if ($Phase -eq 'ExchangeRegistrations') {
        return Invoke-COMMethod $processor 'ВыполнитьПереносРегистрацийИзменений' @(
            $sourceConnectionString, $SourceUser, $SourcePassword, $COMConnector, $mapping,
            '', $LogDirectory, $source)
    }
    if ($Phase -eq 'NumberingState') {
        return Invoke-COMMethod $processor 'ВыполнитьВалидациюСостоянияНумерации' @(
            $sourceConnectionString, $SourceUser, $SourcePassword, $COMConnector, $mapping,
            '', $LogDirectory, $source)
    }
    if ($Phase -eq 'SystemStorages') {
        return Invoke-COMMethod $processor 'ВыполнитьПереносСистемныхХранилищ' @(
            $sourceConnectionString, $SourceUser, $SourcePassword, $COMConnector, $mapping,
            '', $LogDirectory, $source)
    }
    if ($Phase -eq 'AdministrativeData') {
        return Invoke-COMMethod $processor 'ВыполнитьПереносАдминистративныхДанных' @(
            $sourceConnectionString, $SourceUser, $SourcePassword, $COMConnector, $mapping,
            '', $LogDirectory, $source)
    }
    if ($Phase -eq 'PlatformUsers') {
        return Invoke-COMMethod $processor 'ВыполнитьПереносПользователейИБ' @(
            $sourceConnectionString, $SourceUser, $SourcePassword, $COMConnector, $mapping,
            '', $LogDirectory, $source)
    }
    if ($Phase -eq 'FinalValidation') {
        return Invoke-COMMethod $processor 'ВыполнитьИтоговуюВалидациюЗаписи' @(
            $sourceConnectionString, $SourceUser, $SourcePassword, $COMConnector, $mapping,
            '', $LogDirectory, $source)
    }
    if ($Phase -eq 'Full') {
        return Invoke-COMMethod $processor 'ВыполнитьБазовыйПолныйТестЗаписи' @(
            $sourceConnectionString, $SourceUser, $SourcePassword, $COMConnector, $mapping,
            '', $LogDirectory, 500, $source)
    }
    return Invoke-COMMethod $processor 'ВыполнитьСозданиеСсылочныхОбъектов' @(
            $sourceConnectionString, $SourceUser, $SourcePassword, $COMConnector, $mapping,
            '', $LogDirectory, 500, $source)
}

$first = Invoke-WritePhase $run1Log
$second = Invoke-WritePhase $run2Log

$firstObjectDataContext = if ($Phase -eq 'Full') {
    Get-COMProperty $first 'ObjectData'
} elseif ($Phase -eq 'ObjectData') {
    $first
} else {
    $null
}
$secondObjectDataContext = if ($Phase -eq 'Full') {
    Get-COMProperty $second 'ObjectData'
} elseif ($Phase -eq 'ObjectData') {
    $second
} else {
    $null
}
if ($null -ne $firstObjectDataContext) {
    $firstXDTOAttempts = Get-COMProperty $firstObjectDataContext 'XDTOПопыток'
    $secondXDTOAttempts = Get-COMProperty $secondObjectDataContext 'XDTOПопыток'
    $firstXDTOFallbacks = Get-COMProperty $firstObjectDataContext 'XDTOFallback'
    $firstXDTODisabledTypes = Get-COMProperty $firstObjectDataContext 'XDTOТиповОтключено'
    if (-not $UseFullXDTO -and
        ($firstXDTOAttempts -ne 0 -or $secondXDTOAttempts -ne 0 -or
         $firstXDTOFallbacks -ne 0 -or $firstXDTODisabledTypes -ne 0)) {
        throw 'ObjectData вызвала XDTO-first при выключенном флаге.'
    }
}

function Get-WriteStats {
    param($Result)
    if ($Phase -ne 'Full') {
        return [pscustomobject]@{
            Read = Get-COMProperty $Result 'СтрокПрочитано'
            Created = Get-COMProperty $Result 'СтрокСоздано'
            Deleted = Get-COMProperty $Result 'СтрокУдалено'
            Existing = Get-COMProperty $Result 'СтрокУжеСуществовало'
            Errors = Get-COMProperty $Result 'ОшибокЗаписи'
            Allowed = Get-COMProperty $Result 'ЗаписьРазрешена'
        }
    }
    $shells = Get-COMProperty $Result 'ReferenceShells'
    $objectData = Get-COMProperty $Result 'ObjectData'
    $constants = Get-COMProperty $Result 'Constants'
    $registers = Get-COMProperty $Result 'Registers'
    $recalculations = Get-COMProperty $Result 'Recalculations'
    $registerTotals = Get-COMProperty $Result 'RegisterTotals'
    $sequences = Get-COMProperty $Result 'Sequences'
    $exchangeRegistrations = Get-COMProperty $Result 'ExchangeRegistrations'
    $numberingState = Get-COMProperty $Result 'NumberingState'
    $systemStorages = Get-COMProperty $Result 'SystemStorages'
    $administrativeData = Get-COMProperty $Result 'AdministrativeData'
    $platformUsers = Get-COMProperty $Result 'PlatformUsers'
	$finalValidation = Get-COMProperty $Result 'FinalValidation'
    return [pscustomobject]@{
        Read = (Get-COMProperty $shells 'СтрокПрочитано') +
            (Get-COMProperty $objectData 'СтрокПрочитано') +
            (Get-COMProperty $constants 'СтрокПрочитано') +
            (Get-COMProperty $registers 'СтрокПрочитано') +
            (Get-COMProperty $recalculations 'СтрокПрочитано') +
            (Get-COMProperty $sequences 'СтрокПрочитано') +
            (Get-COMProperty $exchangeRegistrations 'СтрокПрочитано') +
            (Get-COMProperty $numberingState 'СтрокПрочитано') +
            (Get-COMProperty $systemStorages 'СтрокПрочитано') +
            (Get-COMProperty $administrativeData 'СтрокПрочитано') +
            (Get-COMProperty $platformUsers 'СтрокПрочитано') +
			(Get-COMProperty $finalValidation 'СтрокПрочитано')
        Created = (Get-COMProperty $shells 'СтрокСоздано') +
            (Get-COMProperty $objectData 'СтрокСоздано') +
            (Get-COMProperty $constants 'СтрокСоздано') +
            (Get-COMProperty $registers 'СтрокСоздано') +
            (Get-COMProperty $recalculations 'СтрокСоздано') +
            (Get-COMProperty $sequences 'СтрокСоздано') +
            (Get-COMProperty $exchangeRegistrations 'СтрокСоздано') +
            (Get-COMProperty $numberingState 'СтрокСоздано') +
            (Get-COMProperty $systemStorages 'СтрокСоздано') +
            (Get-COMProperty $administrativeData 'СтрокСоздано') +
            (Get-COMProperty $platformUsers 'СтрокСоздано')
        Deleted = Get-COMProperty $registers 'СтрокУдалено'
        Existing = (Get-COMProperty $shells 'СтрокУжеСуществовало') +
            (Get-COMProperty $objectData 'СтрокУжеСуществовало') +
            (Get-COMProperty $constants 'СтрокУжеСуществовало') +
            (Get-COMProperty $registers 'СтрокУжеСуществовало') +
            (Get-COMProperty $recalculations 'СтрокУжеСуществовало') +
            (Get-COMProperty $sequences 'СтрокУжеСуществовало') +
            (Get-COMProperty $exchangeRegistrations 'СтрокУжеСуществовало') +
            (Get-COMProperty $numberingState 'СтрокУжеСуществовало') +
            (Get-COMProperty $systemStorages 'СтрокУжеСуществовало') +
            (Get-COMProperty $administrativeData 'СтрокУжеСуществовало') +
            (Get-COMProperty $platformUsers 'СтрокУжеСуществовало')
        Errors = (Get-COMProperty $shells 'ОшибокЗаписи') +
            (Get-COMProperty $objectData 'ОшибокЗаписи') +
            (Get-COMProperty $constants 'ОшибокЗаписи') +
            (Get-COMProperty $registers 'ОшибокЗаписи') +
            (Get-COMProperty $recalculations 'ОшибокЗаписи') +
            (Get-COMProperty $registerTotals 'ОшибокЗаписи') +
            (Get-COMProperty $sequences 'ОшибокЗаписи') +
            (Get-COMProperty $exchangeRegistrations 'ОшибокЗаписи') +
            (Get-COMProperty $numberingState 'ОшибокЗаписи') +
            (Get-COMProperty $systemStorages 'ОшибокЗаписи') +
            (Get-COMProperty $administrativeData 'ОшибокЗаписи') +
            (Get-COMProperty $platformUsers 'ОшибокЗаписи') +
			(Get-COMProperty $finalValidation 'ОшибокЗаписи')
        Allowed = (Get-COMProperty $shells 'ЗаписьРазрешена') -and
            (Get-COMProperty $objectData 'ЗаписьРазрешена') -and
            (Get-COMProperty $constants 'ЗаписьРазрешена') -and
            (Get-COMProperty $registers 'ЗаписьРазрешена') -and
            (Get-COMProperty $recalculations 'ЗаписьРазрешена') -and
            (Get-COMProperty $registerTotals 'ЗаписьРазрешена') -and
            (Get-COMProperty $sequences 'ЗаписьРазрешена') -and
            (Get-COMProperty $exchangeRegistrations 'ЗаписьРазрешена') -and
            (Get-COMProperty $numberingState 'ЗаписьРазрешена') -and
            (Get-COMProperty $systemStorages 'ЗаписьРазрешена') -and
            (Get-COMProperty $administrativeData 'ЗаписьРазрешена') -and
            (Get-COMProperty $platformUsers 'ЗаписьРазрешена') -and
			(Get-COMProperty $finalValidation 'ЗаписьРазрешена')
    }
}

$firstStats = Get-WriteStats $first
$secondStats = Get-WriteStats $second
$firstCreated = $firstStats.Created
$secondCreated = $secondStats.Created
$firstRead = $firstStats.Read
$secondRead = $secondStats.Read
$secondExisting = $secondStats.Existing
$firstDeleted = $firstStats.Deleted
$secondDeleted = $secondStats.Deleted
$firstAllowed = $firstStats.Allowed
$secondAllowed = $secondStats.Allowed
if (-not $firstAllowed -or -not $secondAllowed) {
    throw 'Защитный контур не разрешил запись между различными .tmp-базами.'
}
if ($firstRead -ne $secondRead -or
    ($Phase -ne 'RegisterTotals' -and $secondCreated -ne 0) -or
    ($Phase -ne 'RegisterTotals' -and $secondExisting -lt $firstCreated) -or
    $secondDeleted -ne 0 -or
    $firstStats.Errors -ne 0 -or $secondStats.Errors -ne 0) {
    throw "Идемпотентность не подтверждена: firstRead=$firstRead; secondRead=$secondRead; firstCreated=$firstCreated; firstDeleted=$firstDeleted; secondCreated=$secondCreated; secondDeleted=$secondDeleted; secondExisting=$secondExisting"
}

if ($SeedSuppliedProfileIdentity) {
    $targetStableKey = Invoke-COMMethod $target 'NewObject' @(
        'UUID', $suppliedProfileKeyText)
    $targetSuppliedProfileAfter = Get-SuppliedProfileByKey $target $targetStableKey
    if ($null -eq $targetSuppliedProfileAfter) {
        throw 'После двух прогонов поставляемый профиль не найден по стабильному ключу.'
    }
    $targetSuppliedProfileRefAfter = Invoke-COMMethod `
        $target 'XMLString' @($targetSuppliedProfileAfter)
    if ($targetSuppliedProfileRefAfter -ne $targetSuppliedProfileRefText) {
        throw 'Миграция заменила исходную ссылку поставляемого профиля приемника.'
    }
    if ($targetSuppliedProfileRefAfter -eq $sourceSuppliedProfileRefText) {
        throw 'В приемник ошибочно перенесена ссылка поставляемого профиля источника.'
    }
}

$logText = (Get-ChildItem -LiteralPath $runRoot -Recurse -File -Filter '*.jsonl' |
    ForEach-Object { Get-Content -LiteralPath $_.FullName -Raw -Encoding UTF8 }) -join "`n"
$expectedXDTOFlag = if ($UseFullXDTO) { 'true' } else { 'false' }
if ($logText -notmatch ('"fullXDTOEnabled"\s*:\s*' + $expectedXDTOFlag)) {
    throw 'В write-журналах отсутствует фактическое значение режима полного XDTO.'
}
if ($logText -match '(?i)\b[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}\b' -or
    $logText -match '(?i)(Код|Наименование|fieldValue|rawValue)=') {
    throw 'В write-журналах обнаружен фактический UUID или значение поля.'
}

[pscustomobject]@{
    Source = $sourcePath
    Target = $targetPath
    Phase = $Phase
    FullXDTOEnabled = [bool]$UseFullXDTO
    XDTOAttempts = if ($null -ne $firstObjectDataContext) { $firstXDTOAttempts } else { 0 }
    XDTOFallbacks = if ($null -ne $firstObjectDataContext) { $firstXDTOFallbacks } else { 0 }
    XDTODisabledTypes = if ($null -ne $firstObjectDataContext) { $firstXDTODisabledTypes } else { 0 }
    FirstRead = $firstRead
    FirstCreated = $firstCreated
    FirstDeleted = $firstDeleted
    FirstErrors = $firstStats.Errors
    SecondRead = $secondRead
    SecondCreated = $secondCreated
    SecondDeleted = $secondDeleted
    SecondExisting = $secondExisting
    SecondErrors = $secondStats.Errors
    LogDirectory = $runRoot
} | ConvertTo-Json -Compress
