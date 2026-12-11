[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$InfoBase,

    [Parameter(Mandatory = $true)]
    [string]$ExternalProcessor,

    [string]$COMConnector = 'V85.COMConnector',

    [switch]$FullPreflight,

    [switch]$UseFullXDTO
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
. (Join-Path $PSScriptRoot 'assert-migrator-version.ps1')
Assert-MigratorVersion -Processor $processor
Invoke-COMMethod $processor 'УстановитьИспользованиеПолногоXDTO' @([bool]$UseFullXDTO) | Out-Null
Invoke-COMMethod $processor 'УстановитьЗаписьРегистровПриНесоответствииСтруктуры' @($true) | Out-Null

$extensionCheck = Invoke-COMMethod $processor 'ВыполнитьПроверкуРаботоспособностиРасширений'
$extensionsReady = Get-COMProperty $extensionCheck 'Успешно'
$checkedExtensions = Get-COMProperty $extensionCheck 'Проверки'
$checkedExtensionCount = Invoke-COMMethod $checkedExtensions 'Count'
if (-not $extensionsReady -or $checkedExtensionCount -ne 2) {
    $extensionDiagnostics = @()
    for ($extensionIndex = 0; $extensionIndex -lt $checkedExtensionCount; $extensionIndex++) {
        $checkedExtension = Invoke-COMMethod $checkedExtensions 'Get' @($extensionIndex)
        $extensionDiagnostics += [pscustomobject]@{
            Name = Get-COMProperty $checkedExtension 'ИмяРасширения'
            Success = Get-COMProperty $checkedExtension 'Успешно'
            CodeCalled = Get-COMProperty $checkedExtension 'КодРасширенияВызван'
            MetadataInitialized = Get-COMProperty $checkedExtension 'УникальныеМетаданныеИнициализированы'
            Error = Get-COMProperty $checkedExtension 'Ошибка'
            Details = Get-COMProperty $checkedExtension 'Подробности'
        }
    }
    throw "Проверка фактической работоспособности двух расширений не пройдена: $($extensionDiagnostics | ConvertTo-Json -Compress -Depth 3)"
}
for ($extensionIndex = 0; $extensionIndex -lt $checkedExtensionCount; $extensionIndex++) {
    $checkedExtension = Invoke-COMMethod $checkedExtensions 'Get' @($extensionIndex)
    if (-not (Get-COMProperty $checkedExtension 'Успешно') -or
        -not (Get-COMProperty $checkedExtension 'КодРасширенияВызван') -or
        -not (Get-COMProperty $checkedExtension 'УникальныеМетаданныеИнициализированы')) {
        throw "Расширение не прошло runtime-проверку: $(Get-COMProperty $checkedExtension 'ИмяРасширения')"
    }
}

$mapping = Invoke-COMMethod $processor 'СоздатьТаблицуСоответствий'
$analysis = Invoke-COMMethod $processor 'СоздатьТаблицуРезультатаАнализа'
$journal = Invoke-COMMethod $processor 'СоздатьТаблицуЖурнала'
$phasePlan = Invoke-COMMethod $processor 'СформироватьПланМиграции'
$referenceMap = Invoke-COMMethod $processor 'СоздатьТаблицуКартыСсылок'
$staticValueMap = Invoke-COMMethod $processor 'СоздатьТаблицуКартыСтатическихЗначений'
$valueCheck = Invoke-COMMethod $processor 'СоздатьТаблицуПроверкиЗначений'
$checkpoints = Invoke-COMMethod $processor 'СоздатьТаблицуКонтрольныхТочек'
$writeBatches = Invoke-COMMethod $processor 'СоздатьТаблицуПакетовЗаписи'
$registerState = Invoke-COMMethod $processor 'СоздатьТаблицуСостоянияРегистров'
$exchangeChanges = Invoke-COMMethod $processor 'СоздатьТаблицуРегистрацииИзменений'
$numberingState = Invoke-COMMethod $processor 'СоздатьТаблицуСостоянияНумерации'
$administrativeChannels = Invoke-COMMethod $processor 'СоздатьТаблицуАдминистративныхКаналов'
$writeContext = Invoke-COMMethod $processor 'СоздатьКонтекстЗаписывающихФаз' @('smoke-token')
$registerProjectionSelfTest = Invoke-COMMethod $processor 'ВыполнитьСамопроверкуПроекцииРегистров'
$registerInventoryKeySelfTest = Invoke-COMMethod $processor 'ВыполнитьСамопроверкуКлючейИнвентаризацииРегистров'
$finalValidationTypesSelfTest = Invoke-COMMethod $processor 'ВыполнитьСамопроверкуТиповИтоговойВалидации'
$valueStorageSelfTest = Invoke-COMMethod $processor 'ВыполнитьСамопроверкуВложенногоХранилищаЗначения'
$migrationParameters = Invoke-COMMethod $processor 'СоздатьПараметрыМиграции'
$policy = Invoke-COMMethod $processor 'ПолучитьПолитикуМиграции'
$connectors = Invoke-COMMethod $processor 'ПолучитьПорядокCOMСоединителей' @('Unknown.COMConnector')
$fileConnectionProbe = Invoke-COMMethod $processor 'СформироватьСтрокуСоединенияИсточника' @(
    '', '"C:\Bases\Quoted Path"')
$serverConnectionProbe = Invoke-COMMethod $processor 'СформироватьСтрокуСоединенияИсточника' @(
    '"server01"', '"accounting"')

$mappingColumns = Get-COMProperty $mapping 'Columns'
$analysisColumns = Get-COMProperty $analysis 'Columns'
$journalColumns = Get-COMProperty $journal 'Columns'
$referenceMapColumns = Get-COMProperty $referenceMap 'Columns'
$staticValueMapColumns = Get-COMProperty $staticValueMap 'Columns'
$valueCheckColumns = Get-COMProperty $valueCheck 'Columns'
$checkpointColumns = Get-COMProperty $checkpoints 'Columns'
$writeBatchColumns = Get-COMProperty $writeBatches 'Columns'
$registerStateColumns = Get-COMProperty $registerState 'Columns'
$exchangeChangesColumns = Get-COMProperty $exchangeChanges 'Columns'
$numberingStateColumns = Get-COMProperty $numberingState 'Columns'
$administrativeChannelColumns = Get-COMProperty $administrativeChannels 'Columns'

$result = [pscustomobject]@{
    MappingColumns = Invoke-COMMethod $mappingColumns 'Count'
    AnalysisColumns = Invoke-COMMethod $analysisColumns 'Count'
    JournalColumns = Invoke-COMMethod $journalColumns 'Count'
    MigrationPhases = Invoke-COMMethod $phasePlan 'Count'
    ReferenceMapColumns = Invoke-COMMethod $referenceMapColumns 'Count'
    StaticValueMapColumns = Invoke-COMMethod $staticValueMapColumns 'Count'
    ValueCheckColumns = Invoke-COMMethod $valueCheckColumns 'Count'
    CheckpointColumns = Invoke-COMMethod $checkpointColumns 'Count'
    WriteBatchColumns = Invoke-COMMethod $writeBatchColumns 'Count'
    RegisterStateColumns = Invoke-COMMethod $registerStateColumns 'Count'
    ExchangeChangesColumns = Invoke-COMMethod $exchangeChangesColumns 'Count'
    NumberingStateColumns = Invoke-COMMethod $numberingStateColumns 'Count'
    AdministrativeChannelColumns = Invoke-COMMethod $administrativeChannelColumns 'Count'
    ValueStorageSelfTestStorages = Get-COMProperty $valueStorageSelfTest 'ХранилищПроверено'
    ValueStorageSelfTestNested = Get-COMProperty $valueStorageSelfTest 'ВложенныхЗначенийПроверено'
    ValueStorageSelfTestBinarySHA256 = Get-COMProperty $valueStorageSelfTest 'ДвоичныхДанныхSHA256Проверено'
    WriteContextAllowed = Get-COMProperty $writeContext 'ЗаписьРазрешена'
    FullXDTOEnabled = Invoke-COMMethod $processor 'ИспользованиеПолногоXDTOРазрешено'
    RegisterProjectionEnabled = Invoke-COMMethod $processor 'ЗаписьРегистровПриНесоответствииСтруктурыРазрешена'
    RegisterProjectionEnabledMode = Get-COMProperty $registerProjectionSelfTest 'ВключенныйРежим'
    RegisterProjectionDisabledMode = Get-COMProperty $registerProjectionSelfTest 'ВыключенныйРежим'
    RegisterCollisionLogPrefix = Get-COMProperty $registerProjectionSelfTest 'ПрефиксЖурналаКоллизий'
    RegisterInventoryPeriodKey = Get-COMProperty $registerInventoryKeySelfTest 'ПериодВходитВКлюч'
    RegisterInventoryLineKey = Get-COMProperty $registerInventoryKeySelfTest 'НомерСтрокиВходитВКлюч'
    RegisterInventoryKeysRedacted = Get-COMProperty $registerInventoryKeySelfTest 'КлючиНеСодержатОткрытыхЗначений'
    FinalValidationTypeQuery = Get-COMProperty $finalValidationTypesSelfTest 'ЗапросВыполнен'
    FinalValidationTypeFields = Get-COMProperty $finalValidationTypesSelfTest 'ПолейПроверено'
    FinalValidationReferenceTypes = Get-COMProperty $finalValidationTypesSelfTest 'РаспределениеСсылкиНепустое'
    FinalValidationCodeTypes = Get-COMProperty $finalValidationTypesSelfTest 'РаспределениеКодаНепустое'
    FinalValidationVTFiltered = Get-COMProperty $finalValidationTypesSelfTest 'СлужебнаяVTОтфильтрована'
    FinalValidationLeadingCKFiltered = Get-COMProperty $finalValidationTypesSelfTest 'СлужебнаяLeadingCKОтфильтрована'
    FinalValidationNormalFieldKept = Get-COMProperty $finalValidationTypesSelfTest 'ОбычноеПолеНеОтфильтровано'
}

# Seven data columns plus the structural-log path and client-buffer delivery marker.
if ($result.MappingColumns -ne 3 -or $result.AnalysisColumns -ne 7 -or $result.JournalColumns -ne 9 -or
    $result.MigrationPhases -ne 23 -or $result.ReferenceMapColumns -ne 7 -or
    $result.StaticValueMapColumns -ne 7 -or $result.ValueCheckColumns -ne 13 -or
    $result.CheckpointColumns -ne 7 -or $result.WriteBatchColumns -ne 16 -or
    $result.RegisterStateColumns -ne 27 -or
    $result.ExchangeChangesColumns -ne 16 -or
    $result.NumberingStateColumns -ne 11 -or
    $result.AdministrativeChannelColumns -ne 11 -or
    -not $result.RegisterProjectionEnabled -or
    -not $result.RegisterProjectionEnabledMode -or
    -not $result.RegisterProjectionDisabledMode -or
    $result.RegisterCollisionLogPrefix -ne 'register-key-collisions' -or
    -not $result.RegisterInventoryPeriodKey -or
    -not $result.RegisterInventoryLineKey -or
    -not $result.RegisterInventoryKeysRedacted -or
    -not $result.FinalValidationTypeQuery -or
    $result.FinalValidationTypeFields -ne 2 -or
    -not $result.FinalValidationVTFiltered -or
    -not $result.FinalValidationLeadingCKFiltered -or
    -not $result.FinalValidationNormalFieldKept -or
    $result.ValueStorageSelfTestStorages -ne 2 -or
    $result.ValueStorageSelfTestNested -lt 9 -or
    $result.ValueStorageSelfTestBinarySHA256 -ne 1 -or
    $result.WriteContextAllowed -or $result.FullXDTOEnabled -ne [bool]$UseFullXDTO) {
    throw "Runtime-smoke test вернул неожиданную структуру: $($result | ConvertTo-Json -Compress)"
}

$systemDataProbe = Invoke-COMMethod $processor 'ВыполнитьДиагностикуСистемныхДанных' @(
    $connectionString, '', '', $COMConnector)
$systemDataChecked = Get-COMProperty $systemDataProbe 'Проверено'
$systemDataHasErrors = Get-COMProperty $systemDataProbe 'ЕстьОшибки'
$systemDataJournal = Get-COMProperty $systemDataProbe 'Журнал'
$systemDataEvents = Invoke-COMMethod $systemDataJournal 'Count'
if ($systemDataChecked -ne 7 -or $systemDataHasErrors -or $systemDataEvents -lt 8) {
    throw "Диагностика системных данных не пройдена: каналов=$systemDataChecked; событий=$systemDataEvents; ошибки=$systemDataHasErrors"
}
$systemDataLogArguments = [object[]]::new(1)
$systemDataLogArguments[0] = $systemDataJournal
$systemDataLogText = Invoke-COMMethod $processor 'СформироватьТекстЖурнала' $systemDataLogArguments
if ($systemDataLogText -notmatch '"details"' -or
    $systemDataLogText -notmatch 'ИсточникКоличество=' -or
    $systemDataLogText -notmatch 'ПровереноКаналов=7' -or
    $systemDataLogText -notmatch 'НастройкиПоУмолчанию') {
    throw 'Информационные события системной диагностики не сохранили поле details.'
}

# Повторяем серверный путь отдельной кнопки формы: один свежий источник
# передается в preflight и выбранную фазу, не пересекая границу клиент/сервер.
$singlePhaseSource = Invoke-COMMethod $processor 'ОткрытьИсточникДляДиагностики' @(
    $connectionString, '', '', $COMConnector)
$singlePhaseMapping = Invoke-COMMethod $processor 'СоздатьТаблицуСоответствий'
$typeDescriptionSelfTest = Invoke-COMMethod $processor `
    'ВыполнитьСамопроверкуОписанияТиповБезПолногоXDTO' @(
        $singlePhaseSource, $singlePhaseMapping)
if ((Get-COMProperty $typeDescriptionSelfTest 'ТиповПроверено') -le 0 -or
    (Get-COMProperty $typeDescriptionSelfTest 'Ошибок') -ne 0 -or
    (Get-COMProperty $typeDescriptionSelfTest 'ПолныйXDTOИспользован')) {
    throw 'Ручное преобразование ОписанияТипов без полного XDTO не прошло smoke-test.'
}
$fullXDTOSelfTest = Invoke-COMMethod $processor `
    'ВыполнитьСамопроверкуПолногоXDTO' @($singlePhaseSource)
$objectDataXDTOSelfTest = Invoke-COMMethod $processor `
    'ВыполнитьСамопроверкуПереназначенияСсылокXDTOObjectData'
if ($UseFullXDTO) {
    if (-not (Get-COMProperty $fullXDTOSelfTest 'Выполнено') -or
        -not (Get-COMProperty $fullXDTOSelfTest 'Совпало')) {
        throw 'Включенный полный XDTO не прошел smoke-test ОписанияТипов.'
    }
    if (-not (Get-COMProperty $objectDataXDTOSelfTest 'Выполнено') -or
        (Get-COMProperty $objectDataXDTOSelfTest 'СсылокПереназначено') -ne 3 -or
        -not (Get-COMProperty $objectDataXDTOSelfTest 'CircuitBreaker')) {
        throw 'XDTO-first ObjectData не прошел переназначение ссылок или circuit breaker.'
    }
} elseif ((Get-COMProperty $fullXDTOSelfTest 'Выполнено')) {
    throw 'Полный XDTO был выполнен при выключенном флаге.'
} elseif ((Get-COMProperty $objectDataXDTOSelfTest 'Выполнено')) {
    throw 'XDTO-first ObjectData был выполнен при выключенном флаге.'
}
$singlePhasePreflight = Invoke-COMMethod $processor 'ВыполнитьПредварительныйАнализ' @(
    $connectionString, '', '', $COMConnector, $singlePhaseMapping, $singlePhaseSource)
$singlePhaseSystemData = Invoke-COMMethod $processor 'ВыполнитьДиагностикуСистемныхДанных' @(
    $connectionString, '', '', $COMConnector, $singlePhaseSource)
$singlePhaseAdministrativeState = Invoke-COMMethod $processor 'ВыполнитьДиагностикуАдминистративныхКаналов' @(
    $connectionString, '', '', $COMConnector, $singlePhasePreflight,
    $singlePhaseMapping, $singlePhaseSource)
$singlePhaseAdministrativeChannels = Get-COMProperty $singlePhaseAdministrativeState 'Каналы'
if ((Get-COMProperty $singlePhasePreflight 'ЕстьОшибки') -or
    (Get-COMProperty $singlePhaseSystemData 'ЕстьОшибки') -or
    (Get-COMProperty $singlePhaseSystemData 'Проверено') -ne 7 -or
    # Канал 2FA исключён по правилу UNUSED_2FA_V1.
    (Invoke-COMMethod $singlePhaseAdministrativeChannels 'Count') -ne 16) {
    $administrativeJournal = Get-COMProperty $singlePhaseAdministrativeState 'Журнал'
    $administrativeLogArguments = [object[]]::new(1)
    $administrativeLogArguments[0] = $administrativeJournal
    $administrativeLogText = Invoke-COMMethod $processor 'СформироватьТекстЖурнала' $administrativeLogArguments
    throw ('Отдельная диагностическая фаза не смогла переиспользовать один явно переданный COM-источник. ' +
        'preflightErrors=' + (Get-COMProperty $singlePhasePreflight 'ЕстьОшибки') +
        '; systemErrors=' + (Get-COMProperty $singlePhaseSystemData 'ЕстьОшибки') +
        '; systemChecked=' + (Get-COMProperty $singlePhaseSystemData 'Проверено') +
        '; administrativeErrors=' + (Get-COMProperty $singlePhaseAdministrativeState 'ЕстьОшибки') +
        '; administrativeChannels=' + (Invoke-COMMethod $singlePhaseAdministrativeChannels 'Count') +
        '; administrativeLog=' + $administrativeLogText)
}

$connectionProbe = Invoke-COMMethod $processor 'ВыполнитьДиагностикуПодключения' @(
    $connectionString, '', '', '', $COMConnector)
$connectionProbeJournal = Get-COMProperty $connectionProbe 'Журнал'
$connectionLogArguments = [object[]]::new(1)
$connectionLogArguments[0] = $connectionProbeJournal
$connectionLogText = Invoke-COMMethod $processor 'СформироватьТекстЖурнала' $connectionLogArguments
$expectedXDTOFlag = if ($UseFullXDTO) { 'true' } else { 'false' }
if ($connectionLogText -notmatch ('"fullXDTOEnabled"\s*:\s*' + $expectedXDTOFlag) -or
    $connectionLogText -notmatch 'ВерсияКонфигурацииИсточника=' -or
    $connectionLogText -notmatch '"details"') {
    throw 'Журнал проверки подключения не сохранил версию конфигурации источника.'
}

if ((Get-COMProperty $migrationParameters 'РазмерПорции') -le 0 -or
    (Get-COMProperty $migrationParameters 'ОстанавливатьПослеОшибкиФазы')) {
    throw 'Нарушены безопасные параметры многофазной миграции.'
}

# Публичная записывающая фаза обязана отказаться от записи, если источник и
# текущая база совпадают. Этот probe не изменяет данные и одновременно
# подтверждает доступность runtime API проверки строки соединения.
$writeGuardLogDirectory = Join-Path ([System.IO.Path]::GetTempPath()) '1c-migrator-write-guard'
$writeGuardContext = Invoke-COMMethod $processor 'ВыполнитьСозданиеСсылочныхОбъектов' @(
    $connectionString, '', '', $COMConnector, $mapping, '', $writeGuardLogDirectory)
if (-not (Get-COMProperty $writeGuardContext 'ЕстьОшибки') -or
    (Get-COMProperty $writeGuardContext 'ЗаписьРазрешена') -or
    (Get-COMProperty $writeGuardContext 'СтрокСоздано') -ne 0 -or
    (Get-COMProperty $writeGuardContext 'ОшибкаЗапуска') -notmatch 'источник совпадает') {
    throw 'Защита записывающей фазы не заблокировала запись источника в самого себя.'
}

if ($fileConnectionProbe -ne 'File="C:\Bases\Quoted Path";' -or
    $serverConnectionProbe -ne 'Srvr="server01";Ref="accounting";') {
    throw "Неверно сформированы строки соединения: file=$fileConnectionProbe; server=$serverConnectionProbe"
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
    $artifactDirectory = [System.IO.Path]::GetDirectoryName(
        [System.IO.Path]::GetFullPath($ExternalProcessor))
    $logProbe = [System.IO.Path]::GetFullPath(
        [System.IO.Path]::Combine($artifactDirectory, 'COMMigrator.smoke-logs'))
    if ([System.IO.Path]::GetDirectoryName($logProbe) -ne $artifactDirectory) {
        throw "Небезопасный путь каталога smoke-журналов: $logProbe"
    }
    if (Test-Path -LiteralPath $logProbe) {
        Remove-Item -LiteralPath $logProbe -Recurse -Force
    }
    $diagnostic = Invoke-COMMethod $processor 'ВыполнитьДиагностическийПрогон' @(
        $connectionString, $logProbe, '', '', $COMConnector, $mapping, 50, 2, 3)
    if (-not (Get-COMProperty $diagnostic 'РежимТолькоЧтение') -or
        -not (Get-COMProperty $diagnostic 'ГотовностьКЗаписывающимФазам') -or
        (Get-COMProperty $diagnostic 'ЕстьОшибки')) {
        throw 'Полный тест на идентичной конфигурации завершился ошибкой.'
    }

    $preflight = Get-COMProperty $diagnostic 'ПредварительныйАнализ'
    $preflightObjects = Get-COMProperty $preflight 'Объекты'
    $preflightJournal = Get-COMProperty $preflight 'Журнал'
    $preflightHasErrors = Get-COMProperty $preflight 'ЕстьОшибки'
    $preflightObjectCount = Invoke-COMMethod $preflightObjects 'Count'
    $preflightEventCount = Invoke-COMMethod $preflightJournal 'Count'

    if ($preflightHasErrors -or $preflightObjectCount -eq 0) {
        throw "Полный preflight на идентичной конфигурации не пройден: объектов=$preflightObjectCount, событий=$preflightEventCount, ошибки=$preflightHasErrors"
    }

    $diagnosticJournal = Get-COMProperty $diagnostic 'Журнал'
    $clientLogPackage = Invoke-COMMethod $processor 'СформироватьПакетКлиентскихЖурналов' @(
        $diagnosticJournal, 'client log smoke; Pwd="alpha;secret-tail";Password="beta""quote;second-tail";Usr="smoke-user-secret";User="second-user-secret";', $true)
    $clientLogFiles = Get-COMProperty $clientLogPackage 'Файлы'
    $clientLogFileCount = Invoke-COMMethod $clientLogFiles 'Count'
    if ($clientLogFileCount -lt 2 -or (Get-COMProperty $clientLogPackage 'КоличествоОшибок') -ne 0) {
        throw "Клиентский пакет JSONL неполон: файлов=$clientLogFileCount"
    }
    $compactLogFound = $false
    for ($fileIndex = 0; $fileIndex -lt $clientLogFileCount; $fileIndex++) {
        $clientLogFile = Invoke-COMMethod $clientLogFiles 'Get' @($fileIndex)
        $clientLogFileName = Get-COMProperty $clientLogFile 'ИмяФайла'
        $isCompactLog = $clientLogFileName.StartsWith('00-diagnostic-compact-')
        if ($isCompactLog) {
            $compactLogFound = $true
        }
        if ($clientLogFileName -match '[\\/]' -or $clientLogFileName -match '\.\.') {
            throw "Клиентский пакет содержит небезопасное имя файла: $clientLogFileName"
        }
        $clientLogLines = Get-COMProperty $clientLogFile 'Строки'
        $clientLogLineCount = Invoke-COMMethod $clientLogLines 'Count'
        $minimumLineCount = if ($isCompactLog) { 2 } else { 3 }
        if ($clientLogLineCount -lt $minimumLineCount) {
            throw "Клиентский JSONL-файл неполон: $clientLogFileName"
        }
        for ($lineIndex = 0; $lineIndex -lt $clientLogLineCount; $lineIndex++) {
            $clientLogLine = Invoke-COMMethod $clientLogLines 'Get' @($lineIndex)
            $parsedClientLogLine = $clientLogLine | ConvertFrom-Json
            if ($clientLogLine -match 'alpha|secret-tail|beta|second-tail|smoke-user-secret|second-user-secret') {
                throw "Клиентский пакет не удалил тестовый секрет: $clientLogFileName"
            }
            if ($lineIndex -eq 0 -and $parsedClientLogLine.writer -ne 'client') {
                throw "В заголовке клиентского журнала отсутствует writer=client: $clientLogFileName"
            }
            if ($isCompactLog -and $parsedClientLogLine.type -eq 'event' -and
                $parsedClientLogLine.level -eq 'Информация') {
                throw "Компактный журнал содержит подробное информационное событие: $clientLogFileName"
            }
        }
    }
    if (-not $compactLogFound) {
        throw 'В клиентском пакете отсутствует компактный диагностический журнал.'
    }

    $dryRunLogDirectory = Join-Path $logProbe 'dry-run'
    New-Item -ItemType Directory -Path $dryRunLogDirectory -Force | Out-Null
    $dryRunLogPathArgument = [string]$dryRunLogDirectory
    $dryRunId = 'smoke' + [guid]::NewGuid().ToString('N')
    $dryRunProcessor = Invoke-COMMethod $externalProcessors 'Create' @(
        $ExternalProcessor, $false, $protection)
    $dryRunMapping = Invoke-COMMethod $dryRunProcessor 'СоздатьТаблицуСоответствий'
    $dryRunPreflight = Invoke-COMMethod $dryRunProcessor 'ВыполнитьПредварительныйАнализ' @(
        $connectionString, '', '', $COMConnector, $dryRunMapping)
    $dryRunStateBefore = Invoke-COMMethod $dryRunProcessor 'СостояниеПромежуточногоЖурналаDryRun'
    $dryRunStateBeforeText = "active=$(Get-COMProperty $dryRunStateBefore 'Активен'); path=$(Get-COMProperty $dryRunStateBefore 'ПутьТекущейЧасти'); catalog=$(Get-COMProperty $dryRunStateBefore 'Каталог')"
    $dryRunProbe = Invoke-COMMethod $dryRunProcessor 'ВыполнитьПроверкуПереносимостиЗначенийСЖурналом' @(
        $connectionString, '', '', $COMConnector, $dryRunMapping,
        $dryRunPreflight, 1, 1, $true, $dryRunLogPathArgument, $dryRunId, 10)
    $dryRunProbeHasErrors = Get-COMProperty $dryRunProbe 'ЕстьОшибки'
    $dryRunRequestedDirectory = Get-COMProperty $dryRunProbe 'ЗапрошенныйКаталогПромежуточныхЖурналов'
    $dryRunRequestedId = Get-COMProperty $dryRunProbe 'ЗапрошенныйИдентификаторЗапуска'
    $dryRunWasStarted = Get-COMProperty $dryRunProbe 'ПромежуточныйЖурналНачат'
    $dryRunLastPart = Get-COMProperty $dryRunProbe 'ПутьПоследнейЧастиDryRun'
    $dryRunLogState = Invoke-COMMethod $dryRunProcessor 'СостояниеПромежуточногоЖурналаDryRun'
    if (Get-COMProperty $dryRunLogState 'Активен') {
        throw 'Промежуточный журнал dry-run остался активен после завершения.'
    }
    $dryRunLogFiles = @(Get-ChildItem -LiteralPath $dryRunLogDirectory -File -Filter '*.jsonl')
    if ($dryRunLogFiles.Count -ne 1 -or
        $dryRunLogFiles[0].Name -notmatch "^06-data-dry-run-$dryRunId-\d{8}-\d{6}-part-0001\.jsonl$") {
        $dryRunStateAfterText = "active=$(Get-COMProperty $dryRunLogState 'Активен'); path=$(Get-COMProperty $dryRunLogState 'ПутьТекущейЧасти'); catalog=$(Get-COMProperty $dryRunLogState 'Каталог')"
        throw "Промежуточный журнал dry-run имеет неожиданный состав: $($dryRunLogFiles.Name -join ', '); before=[$dryRunStateBeforeText]; after=[$dryRunStateAfterText]; directory=$dryRunLogDirectory; requestedDirectory=$dryRunRequestedDirectory; requestedId=$dryRunRequestedId; started=$dryRunWasStarted; lastPart=$dryRunLastPart"
    }
    $dryRunLines = @(Get-Content -LiteralPath $dryRunLogFiles[0].FullName -Encoding UTF8)
    if ($dryRunLines.Count -lt 3) {
        throw "Промежуточный журнал dry-run неполон: $($dryRunLogFiles[0].FullName)"
    }
    $dryRunHeader = $dryRunLines[0] | ConvertFrom-Json
    $dryRunFooter = $dryRunLines[-1] | ConvertFrom-Json
    if ($dryRunHeader.writer -ne 'server-live' -or
        $dryRunHeader.runId -ne $dryRunId -or
        $dryRunHeader.rotationIntervalSeconds -ne 600 -or
        -not $dryRunFooter.runCompleted) {
        throw "Неверные header/footer промежуточного журнала dry-run: $($dryRunLogFiles[0].FullName)"
    }
    foreach ($dryRunLine in $dryRunLines) {
        $null = $dryRunLine | ConvertFrom-Json
    }

    $compactOnlyPackage = Invoke-COMMethod $processor 'СформироватьПакетКлиентскихЖурналов' @(
        $diagnosticJournal, 'compact-only smoke', $true, $true)
    $compactOnlyFiles = Get-COMProperty $compactOnlyPackage 'Файлы'
    $compactOnlyFileCount = Invoke-COMMethod $compactOnlyFiles 'Count'
    if ($compactOnlyFileCount -ne 1) {
        throw "Компактный клиентский пакет должен содержать один файл: файлов=$compactOnlyFileCount"
    }
    $compactOnlyFile = Invoke-COMMethod $compactOnlyFiles 'Get' @(0)
    $compactOnlyName = Get-COMProperty $compactOnlyFile 'ИмяФайла'
    if (-not $compactOnlyName.StartsWith('00-diagnostic-compact-')) {
        throw "Компактный клиентский пакет содержит неожидаемый файл: $compactOnlyName"
    }

    $probeMetadata = Invoke-COMMethod $preflightObjects 'Get' @(0)
    $probeSourceName = Get-COMProperty $probeMetadata 'ПолноеИмяИсточника'
    $probeTargetName = Get-COMProperty $probeMetadata 'ПолноеИмяПриемника'
    $probeCount = Invoke-COMMethod $processor 'ПолучитьКоличествоЗаписей' @(
        $connectionString, $probeSourceName, $probeTargetName, '', '', $COMConnector)
    if (-not (Get-COMProperty $probeCount 'Совпадает')) {
        throw "Read-only сверка количества не пройдена для $probeSourceName"
    }

    $predefinedLinks = Get-COMProperty $diagnostic 'КартаПредопределенныхСсылок'
    $predefinedCount = Invoke-COMMethod $predefinedLinks 'Count'
    $staticValues = Get-COMProperty $diagnostic 'КартаСтатическихЗначений'
    $staticValueCount = Invoke-COMMethod $staticValues 'Count'
    $inventory = Get-COMProperty $diagnostic 'Инвентаризация'
    $inventoryCount = Invoke-COMMethod $inventory 'Count'
    $valueCheckResult = Get-COMProperty $diagnostic 'ПроверкаЗначений'
    $valueCheckCount = Invoke-COMMethod $valueCheckResult 'Count'
    if ($staticValueCount -eq 0 -or $predefinedCount -eq 0 -or
        $inventoryCount -eq 0 -or $valueCheckCount -eq 0) {
        throw "Диагностика на идентичной конфигурации неполна: статических значений=$staticValueCount, ссылок=$predefinedCount, инвентаризация=$inventoryCount, таблиц данных=$valueCheckCount"
    }

    $logFiles = @(Get-ChildItem -LiteralPath $logProbe -Filter '*.jsonl' -File)
    $requiredPrefixes = @(
        '00-diagnostic-summary-', '00-diagnostic-events-', '02-preflight-',
        '03-static-values-', '04-predefined-references-', '05-inventory-', '05-system-data-',
        '05-register-state-', '05-exchange-changes-', '05-numbering-',
        '05-administrative-state-',
        '06-data-dry-run-')
    foreach ($requiredPrefix in $requiredPrefixes) {
        if (-not ($logFiles.Name | Where-Object { $_.StartsWith($requiredPrefix) })) {
            throw "В комплекте журналов отсутствует файл с префиксом $requiredPrefix"
        }
    }
    $eventSources = @{}
    $duplicateEventCount = 0
    $sharedConnectionEventCount = 0
    foreach ($logFile in $logFiles) {
        $logLines = Get-Content -LiteralPath $logFile.FullName -Encoding UTF8
        if ($logLines.Count -lt 3) {
            throw "Фазовый JSONL-журнал неполон: $($logFile.FullName)"
        }
        $liveHeader = $logLines[0] | ConvertFrom-Json
        if ($liveHeader.writer -ne 'server-live') {
            throw "В заголовке потокового журнала отсутствует writer=server-live: $($logFile.FullName)"
        }
        foreach ($logLine in $logLines) {
            $logRecord = $logLine | ConvertFrom-Json
            if ($logRecord.type -eq 'event') {
                $eventSignature = @(
                    $logRecord.phase,
                    $logRecord.level,
                    $logRecord.metadataObject,
                    $logRecord.objectKey,
                    $logRecord.message,
                    $logRecord.details
                ) -join ([char]31)
                if ($eventSources.ContainsKey($eventSignature)) {
                    if ($eventSources[$eventSignature] -ne $logFile.FullName) {
                        $duplicateEventCount++
                    }
                } else {
                    $eventSources[$eventSignature] = $logFile.FullName
                }
                if ($logRecord.phase -eq 'ПолныйТест' -and
                    $logRecord.details -match 'COM-соединение с источником открыто один раз') {
                    $sharedConnectionEventCount++
                }
            }
        }
    }
    if ($duplicateEventCount -ne 0) {
        throw "Комплект журналов содержит бесполезные межфайловые дубли событий: $duplicateEventCount"
    }
    if ($sharedConnectionEventCount -ne 1) {
        throw "Полный тест не подтвердил единственное общее COM-соединение: событий=$sharedConnectionEventCount"
    }
    Remove-Item -LiteralPath $logProbe -Recurse -Force

    $redactionProbe = [System.IO.Path]::ChangeExtension(
        [System.IO.Path]::GetFullPath($ExternalProcessor), '.redaction-smoke.jsonl')
    Invoke-COMMethod $processor 'НачатьОперативныйЖурнал' @(
        $redactionProbe, 'File="probe";Pwd="must-not;leak";Password="second""secret;tail";') | Out-Null
    Invoke-COMMethod $processor 'ЗавершитьОперативныйЖурнал' @($true) | Out-Null
    $redactionText = Get-Content -LiteralPath $redactionProbe -Raw -Encoding UTF8
    if ($redactionText -match 'must-not|leak|second|secret|tail' -or $redactionText -notmatch '<redacted>') {
        throw "JSONL-журнал не прошел проверку удаления секретов: $redactionProbe"
    }
    Remove-Item -LiteralPath $redactionProbe -Force

    Write-Output "Read-only диагностика пройдена: объектов=$preflightObjectCount, событий=$preflightEventCount, ошибок=0; статических значений=$staticValueCount; предопределенных ссылок=$predefinedCount; инвентаризация=$inventoryCount; таблиц данных=$valueCheckCount; счетчик $probeSourceName совпал"
}

Write-Output "Runtime-smoke test пройден: $($result | ConvertTo-Json -Compress)"
